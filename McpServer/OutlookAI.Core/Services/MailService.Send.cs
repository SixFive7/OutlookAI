// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>Sending a draft: the preview with its code, the send itself and the record of both.</summary>
    public sealed partial class MailService
    {
        /// <summary>
        /// How much of the text a preview shows: enough for a mail, not for a whole conversation. An answer with less
        /// than all says so, and read gives the rest.
        /// </summary>
        public const int SendPreviewBodyChars = 4_000;

        /// <summary>What a preview tells the AI. It names no way around the question to the user.</summary>
        public const string SendPreviewWarning =
            "NOT SENT. Unless the user has already told you to send without asking, show them the account it goes out from, "
            + "the recipients, the subject, the text below and any attachments by name, ask whether to send it, and wait for "
            + "the answer. Then call send again with this id and confirm_token. It has no time limit, fits the draft as it is "
            + "now, and works once.";

        /// <summary>What comes before the sentences of <see cref="SendNotices.BeforeTheSend"/>.</summary>
        internal const string SendPreviewAlsoTell = " Tell them this about it too: ";

        /// <summary>What a preview adds when its text was cut.</summary>
        public const string SendPreviewBodyCutNote =
            " The text below is only the start of the mail (bodyTotalChars is its length): read the draft for the rest.";

        /// <summary>
        /// What a call gets whose code was for this draft as it was, or for the draft in another name: the two look the same.
        /// </summary>
        internal const string DraftChangedSinceCodeMessage =
            "This confirm_token no longer fits: the draft is not as it was when the token was given, or sent_on_behalf_of is not "
            + "the same. Nothing was sent. Call send again without confirm_token, and with sent_on_behalf_of when the mail goes "
            + "out for somebody: that shows the mail as it is now, with a new confirm_token.";

        /// <summary>What a call gets whose code was not for this draft.</summary>
        internal const string WrongConfirmCodeMessage =
            "This confirm_token was not given for this draft. Nothing was sent. Call send again without confirm_token: that "
            + "shows the mail with the confirm_token that fits it.";

        /// <summary>
        /// Sends a saved draft that was not sent yet.
        /// <para>
        /// Without <paramref name="confirmToken"/> and <paramref name="userDirection"/> nothing is sent. The answer
        /// shows what goes out: the account, the recipients, the subject, the text, the attachments and how it is
        /// delivered (<see cref="SendNotices"/>), with the code that sends it (<see cref="SendApproval"/>). The code fits
        /// for as long as the draft is unchanged and the preview would warn of nothing more
        /// (<see cref="SendContentHash.Covering"/>).
        /// </para>
        /// <para>
        /// With <paramref name="userDirection"/>, the user's own words to send without asking, one call sends, and the
        /// words go into the audit log. A code beside them that does not fit is set aside and not refused
        /// (<c>confirmTokenIgnored</c>).
        /// </para>
        /// <para>
        /// Either way the account that sends is the one whose mailbox holds the draft, set and read back right before
        /// <c>Send()</c>. The content is compared again in that same call to Outlook. An item that reads as sent is
        /// never sent, and <c>send_started</c> is written before Outlook is asked. So a call that is repeated after an
        /// answer was lost never sends twice. Refusals come as <see cref="SendRefusedException"/>.
        /// </para>
        /// <para>
        /// A draft in Deleted Items was thrown away once, and a draft can go out from another account than the user thinks.
        /// The preview says so. A call with the user's words is held back once for it
        /// (<see cref="SendNotices.ToThinkAboutFirst"/>), and goes through with <paramref name="heldBackCode"/> from that
        /// answer. A confirm code that fits needs no other: its preview said the same, and the user said yes after it. The
        /// preview does not give the held-back code, which would be a way past its own question.
        /// </para>
        /// </summary>
        public SendOutcome Send(
            string id, string? confirmToken = null, string? sentOnBehalfOf = null, string? userDirection = null, string? heldBackCode = null)
        {
            bool heldUnsaved = false;
            try
            {
                return Send(id, confirmToken, sentOnBehalfOf, userDirection, heldBackCode, ref heldUnsaved);
            }
            catch (SendRefusedException refused) when (heldUnsaved)
            {
                // Nothing was sent, and yet something changed: what stood unsaved in the window of the draft is in the draft.
                throw new SendRefusedException(refused.Reason, WindowHeldChanges + refused.Message);
            }
        }

        /// <param name="heldUnsaved">Set once what the user had not saved in the window of the draft was saved.</param>
        private SendOutcome Send(
            string id, string? confirmToken, string? sentOnBehalfOf, string? userDirection, string? heldBackCode, ref bool heldUnsaved)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException(
                    "id is required (the draft EntryID returned by a draft tool, or a hit id of a saved unsent draft).", nameof(id));
            }

            sentOnBehalfOf = string.IsNullOrWhiteSpace(sentOnBehalfOf) ? null : sentOnBehalfOf!.Trim();
            string? code = string.IsNullOrWhiteSpace(confirmToken) ? null : confirmToken!.Trim();
            string? direction = SendApproval.NormaliseUserDirection(userDirection);

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);

            // Before anything else, and before Outlook is asked: a draft that is known to be sent went out, whatever the item reads
            // as now. So a repeat cannot send it again, not even before Outlook marks it as submitted. And a mail that still
            // waits in the Outbox is not opened, because a program that touches it can keep it from being sent.
            SendHistoryEntry? earlier = EarlierSend(entryId);
            if (earlier?.WasSent == true)
            {
                return AlreadySent(entryId, hitId, earlier, null);
            }

            // The state of the draft that is sent or shown.
            string? openError = null;
            string? ofItsWindow = null;
            bool savedNow = false;
            ComSendableDraftState? found = _gateway.Run(s =>
            {
                string? error = null;
                ComSendableDraftState? st = s.TryGetSendableDraftState(entryId, storeId, out error);
                if (ShouldSearchOtherStores(storeId, st != null, error))
                {
                    // Only while the draft does not open. "Not a mail item" is about the draft that was found, and
                    // another mailbox would put "not found" in its place.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        st = s.TryGetSendableDraftState(entryId, store.StoreId, out error);
                        if (!KeepSearchingStores(st != null, error))
                        {
                            break;
                        }
                    }
                }

                openError = error;
                if (st == null || st.IsSent || !st.SentRead || !s.TrySaveOpenDraft(st.EntryId, st.StoreId, out ofItsWindow))
                {
                    return st;
                }

                // The user had unsaved changes in the window of this draft. They are saved now, so what is shown and
                // sent is what stands there. That it differs from what was saved cannot be found out: Outlook LTSC 2024
                // gives the text of the window also for the draft opened by its id.
                savedNow = true;
                AuditSavedWindow(st);
                return s.TryGetSendableDraftState(st.EntryId, st.StoreId, out openError);
            });
            heldUnsaved = savedNow;

            // The log has a draft under the id it reads, which can be written in another way than the one that was given.
            if (found != null && !string.Equals(found.EntryId, entryId, StringComparison.OrdinalIgnoreCase))
            {
                earlier = EarlierSend(found.EntryId) ?? earlier;
                if (earlier?.WasSent == true)
                {
                    return AlreadySent(found.EntryId, hitId, earlier, found);
                }
            }

            if (found == null)
            {
                if (earlier != null && string.Equals(openError, ItemNotFoundToken, StringComparison.Ordinal))
                {
                    AuditSendNotDone(entryId, null, null, hitId, "earlier_send_unconfirmed");
                    throw new OperationOutcomeException(Com.MutationOutcome.Unchanged, DescribeEarlierSendUnconfirmed(earlier));
                }

                throw new InvalidOperationException(
                    "The draft could not be opened (" + (openError ?? "unknown")
                    + "). It may have been deleted, moved, or already sent - re-check with read or re-run search.");
            }

            ComSendableDraftState state = found;
            if (state.IsSent)
            {
                // When an earlier call gave this draft to Outlook, that is the mail the caller asks about, and it went
                // once.
                if (earlier != null)
                {
                    return AlreadySent(state.EntryId, hitId, earlier, state);
                }

                throw RefuseSend("not_an_unsent_draft", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                    "This item has already been sent, is waiting in the Outbox, or is not a saved draft. Only saved, unsent "
                    + "drafts can be sent.");
            }

            string? unread = state.UnreadPart();
            if (unread != null)
            {
                throw RefuseUnreadDraft(unread, state, sendStarted: false);
            }

            if (state.ResolvedAccountSmtp == null)
            {
                throw RefuseWithoutAccount(state, state.AccountNotOpened, sendStarted: false);
            }

            if (RefuseItsWindow(ofItsWindow, state, sendStarted: false) is SendRefusedException itsWindow)
            {
                throw itsWindow;
            }

            string? windowsNotRead = Com.ComErrorTokens.TryRead(ofItsWindow, Com.ComErrorTokens.WindowsNotRead, out string whyNot) ? whyNot : null;

            string shown = SendContentHash.AsShown(state, sentOnBehalfOf, windowsNotRead != null);
            string? onBehalfOf = sentOnBehalfOf ?? state.Delivery.OnBehalfOf;
            string? thrownAway = state.InDeletedItems ? DescribeDraftInDeletedItems(state) : null;
            if (code == null && direction == null)
            {
                return PreviewSend(state, shown, entryId, hitId, onBehalfOf, thrownAway, heldUnsaved, windowsNotRead);
            }

            // A code that does not fit refuses the call only when it comes alone. With the user's words beside it, they
            // decide: the draft is sent as it is now, and both lines in the audit log say why the code was set aside.
            string? codeSetAside = null;
            if (code != null)
            {
                // The hash the code was given for, when that preview covers the draft as it is now.
                string? FitsOneOf(bool notRead) => SendContentHash.Covering(state, sentOnBehalfOf, notRead)
                    .FirstOrDefault(hash => SendApproval.Check(code, state.EntryId, hash) == SendCodeFit.Fits);
                if (FitsOneOf(windowsNotRead != null) is string seen)
                {
                    shown = seen;
                }
                else
                {
                    bool onlyTheWindows = windowsNotRead != null && FitsOneOf(false) != null;
                    bool ofThisDraft = SendApproval.Check(code, state.EntryId, shown) == SendCodeFit.DraftChanged;
                    codeSetAside = onlyTheWindows ? WindowsNotReadReason : ofThisDraft ? "draft_changed" : "wrong_confirm_token";
                    if (direction == null)
                    {
                        throw onlyTheWindows
                            ? RefuseWindowsNotRead(windowsNotRead!, state, sendStarted: false)
                            : RefuseSend(
                                codeSetAside, state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                                ofThisDraft ? DraftChangedSinceCodeMessage : WrongConfirmCodeMessage);
                    }
                }
            }

            bool codeApproved = code != null && codeSetAside == null;
            string heldBackAs = HeldBackAs(state, SendContentHash.Of(state, sentOnBehalfOf));
            using HeldBackOnce.Attempt attempt = _heldBack.Begin(heldBackCode);
            IReadOnlyList<(string Name, string Why)> first = codeApproved
                ? Array.Empty<(string, string)>()
                : SendNotices.ToThinkAboutFirst(state, thrownAway, windowsNotRead);
            if (first.Count > 0 && attempt.HoldBack(heldBackAs, first.Select(r => r.Name).ToArray()) is string codeNeeded)
            {
                try
                {
                    Audit.AuditLog.Append(
                        "send_held_back",
                        ("entryId", state.EntryId),
                        ("store", state.StoreDisplayName),
                        ("account", state.ResolvedAccountSmtp),
                        ("reason", string.Join(",", first.Select(r => r.Name))),
                        ("hitId", hitId),
                        ("userDirection", direction));
                }
                catch (InvalidOperationException)
                {
                    // Nothing was sent, and the code to go on with is in this answer alone, so the answer has to come
                    // through.
                }

                throw new HeldBackException(
                    "the mail was not sent, because " + string.Join(" Also, ", first.Select(r => r.Why))
                        + (heldUnsaved ? " " + WindowHeldChanges.TrimEnd() : string.Empty),
                    codeNeeded);
            }

            string approvedBy = codeApproved && direction != null ? "confirm_token+user_direction"
                : codeApproved ? "confirm_token"
                : "user_direction";

            // One send of a draft at a time, until its outcome is in the log. Another call can have sent it since the look above, and
            // the draft can go on reading as unsent for a moment.
            using ProcessClaim? claim = ClaimTheSend(state);
            if (EarlierSend(state.EntryId) is SendHistoryEntry meanwhile && meanwhile.WasSent)
            {
                return AlreadySent(state.EntryId, hitId, meanwhile, state);
            }

            AuditSendStarted(state, hitId, onBehalfOf, approvedBy, direction, codeSetAside);

            // One call to Outlook: compare the content, set and check the account, send.
            string? sendError = null;
            ComSendResult? sent;
            try
            {
                sent = _gateway.Run(s => s.TrySendDraft(state.EntryId, state.StoreId, shown, sentOnBehalfOf, out sendError));
            }
            catch (Exception ex) when (IsSendRoundTripFailure(ex))
            {
                // The deadline can end the COM host after Outlook took the mail and before the answer came. A host that
                // dies, or an answer that cannot be read, leaves the same doubt.
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unknown, AuditSendOutcomeUnknown(state, hitId, ex.GetType().Name, ex.Message), ex);
            }
            catch (Exception)
            {
                // It failed before Outlook was asked. Nothing was sent, and this line says so, so that a later call
                // does not read the start above as a mail that may be on its way.
                AuditSendNotDone(
                    state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp, hitId, "send_not_dispatched", sendStarted: true);
                throw;
            }

            if (sent == null)
            {
                throw MapSendFailure(sendError, state, hitId);
            }

            attempt.WentThrough(heldBackAs);
            DateTime now = DateTime.UtcNow;
            DateTime? deliverAfter = SendNotices.DeliverAfter(state, now);
            _sentHere[sent.EntryIdAtSend] =
                (sent, new SendHistoryEntry(SendHistory.Sent, now, sent.StoreDisplayName, sent.AccountSmtp, deliverAfter));
            AuditSend(sent, hitId, approvedBy, direction, codeSetAside, deliverAfter);
            IReadOnlyList<RecipientView> sentRecipients = CapRecipients(sent.Recipients, out int sentTotal, out bool sentTruncated);
            return new SendOutcome
            {
                Status = "sent",
                Sent = true,
                Warning = SendNotices.AfterTheSend(state, heldUnsaved, windowsNotRead, now),
                Id = hitId,
                EntryId = sent.EntryIdAtSend,
                Store = sent.StoreDisplayName,
                Account = sent.AccountSmtp,
                AccountVerified = true,
                SentOnBehalfOf = sent.SentOnBehalfOfName,
                ReplyTo = ReplyToOf(state),
                DeliverAfterUtc = deliverAfter,
                ReadReceiptRequested = TrueOrNull(state.Delivery.ReadReceiptRequested),
                DeliveryReceiptRequested = TrueOrNull(state.Delivery.DeliveryReceiptRequested),
                Importance = SendNotices.ImportanceOf(state),
                Subject = sent.Subject,
                Recipients = sentRecipients,
                RecipientsTruncated = sentTruncated ? true : (bool?)null,
                RecipientsTotal = sentTruncated ? sentTotal : (int?)null,
                UserDirection = direction,
                ConfirmTokenIgnored = codeSetAside,
            };
        }

        /// <summary>
        /// What a caller is told when a send was given to Outlook and no answer came back. It says to call with the
        /// same id, which never sends twice, and never to write the mail again, which would.
        /// </summary>
        public static string DescribeSendOutcomeUnknown(string causeMessage)
        {
            return "WHETHER THE MAIL WAS SENT IS UNKNOWN: the send was handed to Outlook and its answer never came back. "
                + "It may have gone out, or MAY BE SITTING IN THE OUTBOX and go out when Outlook next runs. Call send again "
                + "with the SAME id: if the mail went out, or is in the Outbox, that call says so and sends nothing; if the "
                + "draft is still unsent, it sends it, once. If that call cannot tell either, look in Sent Items and the "
                + "Outbox. Never write the mail again as a new draft. (Underlying failure: " + causeMessage + ")";
        }

        /// <summary>
        /// What a caller is told when Outlook answered <c>Send()</c> with an error and the draft still reads as not
        /// sent. It names the causes that can stop a mail the user asked for.
        /// </summary>
        public static string DescribeRefusedSendCall(string failure)
        {
            return "Outlook refused to send the mail (" + failure + "). The draft still reads as unsent - neither sent nor "
                + "waiting in the Outbox - so the mail most probably did not go out, though that is not certain. The usual "
                + "causes: a recipient Outlook cannot resolve to an address; Outlook's own warning that a program is trying "
                + "to send mail, denied or left unanswered at this PC; or another add-in that stops the send. Tell the user, "
                + "fix what you can, and then call send again with the SAME id: if the mail did go out, that call says so "
                + "and sends nothing. Do not write the mail again.";
        }

        /// <summary>
        /// What a repeated call is told when the draft is gone and an earlier send of it never got its answer.
        /// </summary>
        public static string DescribeEarlierSendUnconfirmed(SendHistoryEntry earlier)
        {
            if (earlier == null)
            {
                throw new ArgumentNullException(nameof(earlier));
            }

            return "Nothing was sent by this call. An earlier send call handed this draft to Outlook at "
                + UtcText(earlier.TimestampUtc)
                + " and its answer never came back, and the draft can no longer be found, as happens to a draft once "
                + "it is sent: the mail very probably went out. Look for it in Sent Items and the Outbox (search) and tell "
                + "the user what you find. Do not write or send the mail again.";
        }

        /// <summary>
        /// Whether after this failure of the one call that sends nobody knows if the mail went. Left out is what is
        /// decided before that call reaches Outlook (<see cref="WasNeverSent"/>), and a refusal.
        /// </summary>
        private static bool IsSendRoundTripFailure(Exception ex)
        {
            return !(WasNeverSent(ex) || ex is SendRefusedException || ex is ArgumentException);
        }

        /// <summary>Where a draft in Deleted Items lies and who put it there, as far as the audit log knows.</summary>
        private string DescribeDraftInDeletedItems(ComSendableDraftState state)
        {
            string who = !_sendHistory.TryFindDiscard(state.EntryId, out DateTime? discardedUtc) ? "."
                : discardedUtc is DateTime at ? ": discard_draft put it there at " + UtcText(at) + "."
                : ", and OutlookAI has no record of putting it there: most probably the user or another program did.";
            return "lies in Deleted Items (folder '" + (state.ParentFolderName ?? "unknown") + "')" + who;
        }

        /// <summary>
        /// What <see cref="HeldBackOnce"/> knows a send by: the draft and its content. The user's words are not part of
        /// it, so the same code also goes with new words. Nor is what it is held back for, which
        /// <see cref="HeldBackOnce"/> keeps itself: a reason that is over holds nothing back again.
        /// </summary>
        private static string HeldBackAs(ComSendableDraftState state, string contentHash) => "send " + state.EntryId + " " + contentHash;

        private static bool? TrueOrNull(bool value) => value ? true : (bool?)null;

        private static IReadOnlyList<string>? ReplyToOf(ComSendableDraftState state) =>
            state.Delivery.ReplyTo.Count == 0 ? null : state.Delivery.ReplyTo;

        private SendOutcome PreviewSend(
            ComSendableDraftState state,
            string shown,
            string askedFor,
            string? hitId,
            string? onBehalfOf,
            string? thrownAway,
            bool heldUnsaved,
            string? windowsNotRead)
        {
            string code = SendApproval.CodeFor(state.EntryId, shown);
            try
            {
                Audit.AuditLog.Append(
                    "send_token_issued",
                    ("entryId", state.EntryId),
                    ("store", state.StoreDisplayName),
                    ("account", state.ResolvedAccountSmtp),
                    ("recipients", state.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("onBehalfOf", onBehalfOf),
                    ("token", code));
            }
            catch (InvalidOperationException ex)
            {
                // No code is given that the log does not have.
                throw new InvalidOperationException(
                    "The send confirmation code could not be audit-logged and was NOT given: " + ex.Message, ex);
            }

            string text = state.BodyText ?? string.Empty;
            (int _, string window, bool cut) = ComputeBodyWindow(text, 0, SendPreviewBodyChars);
            if (cut)
            {
                // read goes on from here: with this text, and not with that of an earlier read.
                _bodies.Put(state.EntryId, text, "text");
                _bodies.Put(askedFor, text, "text");
            }

            IReadOnlyList<AttachmentView> attachments = CapAttachments(state.Attachments, out int attachmentTotal, out bool attachmentsCut);
            string warning = cut ? SendPreviewWarning + SendPreviewBodyCutNote : SendPreviewWarning;
            DateTime now = DateTime.UtcNow;
            IReadOnlyList<string> tell = SendNotices.BeforeTheSend(state, onBehalfOf, windowsNotRead, now);
            if (tell.Count > 0)
            {
                warning += SendPreviewAlsoTell + string.Join(" ", tell);
            }

            IReadOnlyList<string> noAddress = SendNotices.WithoutAddress(state);
            if (heldUnsaved)
            {
                warning += " " + WindowHeldChanges + "This is the mail with those changes: say so when you ask.";
            }

            if (thrownAway != null)
            {
                warning += " This draft " + thrownAway + " Find out why it was thrown away, and tell the user when you ask.";
            }

            return new SendOutcome
            {
                Status = "confirmation_required",
                Sent = false,
                Warning = warning,
                ConfirmToken = code,
                Id = hitId,
                EntryId = state.EntryId,
                Store = state.StoreDisplayName,
                Folder = state.ParentFolderName,
                Account = state.ResolvedAccountSmtp,
                SentOnBehalfOf = onBehalfOf,
                ReplyTo = ReplyToOf(state),
                DeliverAfterUtc = SendNotices.DeliverAfter(state, now),
                ReadReceiptRequested = TrueOrNull(state.Delivery.ReadReceiptRequested),
                DeliveryReceiptRequested = TrueOrNull(state.Delivery.DeliveryReceiptRequested),
                Importance = SendNotices.ImportanceOf(state),
                Subject = state.Subject,
                Recipients = CapRecipients(state.Recipients, out int total, out bool truncated),
                RecipientsTruncated = truncated ? true : (bool?)null,
                RecipientsTotal = truncated ? total : (int?)null,
                UnresolvedRecipients = noAddress.Count == 0 ? null : noAddress.Take(UnresolvedRecipientsCap).ToList(),
                Body = window,
                BodyTotalChars = text.Length,
                BodyTruncated = cut ? true : (bool?)null,
                Attachments = attachments.Count > 0 ? attachments : null,
                AttachmentsTruncated = attachmentsCut ? true : (bool?)null,
                AttachmentsTotal = attachmentsCut ? attachmentTotal : (int?)null,
            };
        }

        internal static string UtcText(DateTime utc) => utc.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " UTC";

        /// <summary>What this server sent, by the id of its draft, so that a repeated call hears of it without Outlook.</summary>
        private readonly ConcurrentDictionary<string, (ComSendResult Mail, SendHistoryEntry Record)> _sentHere =
            new ConcurrentDictionary<string, (ComSendResult, SendHistoryEntry)>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// What is known of an earlier send of this draft, or null: what this server sent itself, also when the line of it could
        /// not be written, and otherwise what the audit log has.
        /// </summary>
        private SendHistoryEntry? EarlierSend(string entryId) =>
            _sentHere.TryGetValue(entryId, out (ComSendResult Mail, SendHistoryEntry Record) own) ? own.Record : _sendHistory.Latest(entryId);

        /// <summary>
        /// The claim on sending this draft, over every server on this PC: two AI apps can have the same draft and the same yes.
        /// Refuses while another call has it. Null when no claim can be made, which stops no mail.
        /// </summary>
        private static ProcessClaim? ClaimTheSend(ComSendableDraftState state)
        {
            try
            {
                return ProcessClaim.Take(ProcessClaim.NameFor("Send", Audit.AuditLog.EffectiveLogPath + "." + state.EntryId), TimeSpan.Zero)
                    ?? throw RefuseSend("being_sent", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                        "Another call is sending this draft at this moment, so this one sent nothing. Call send again with the SAME id: if the "
                        + "mail went out, that call says so and sends nothing.");
            }
            catch (Exception ex) when (ProcessClaim.CannotBeMade(ex))
            {
                return null;
            }
        }

        /// <summary>
        /// The answer to a call for a draft that an earlier one sent: when it went, as the audit log has it, and what it was
        /// where that is known. Nothing is sent, so the call does not fail when its own line cannot be written.
        /// </summary>
        private SendOutcome AlreadySent(string entryId, string? hitId, SendHistoryEntry earlier, ComSendableDraftState? state)
        {
            ComSendResult? sent = _sentHere.TryGetValue(entryId, out (ComSendResult Mail, SendHistoryEntry Record) own) ? own.Mail : null;
            string? store = sent?.StoreDisplayName ?? state?.StoreDisplayName ?? earlier.Store;
            string? account = sent?.AccountSmtp ?? state?.ResolvedAccountSmtp ?? earlier.Account;
            AuditSendNotDone(entryId, store, account, hitId, "already_sent");

            // Of a mail that waits in the Outbox no recipient was read, and a list that is empty would say that it has none.
            IReadOnlyList<ComRecipientInfo>? people = sent?.Recipients ?? state?.Recipients;
            bool someMissing = sent == null && state?.RecipientsComplete == false;
            people = someMissing && people!.Count == 0 ? null : people;
            int total = 0;
            bool truncated = false;
            string when = UtcText(earlier.TimestampUtc);
            DateTime? deliverAfter = earlier.DeliverAfterUtc > DateTime.UtcNow ? earlier.DeliverAfterUtc : null;
            return new SendOutcome
            {
                Status = "already_sent",
                Sent = true,
                Warning = earlier.WasSent
                    ? "ALREADY SENT: this draft went out at " + when + ", by an earlier send call. Nothing was sent by this "
                        + "call. Do not write or send the mail again."
                        + (deliverAfter is DateTime at ? " " + SendNotices.WaitsUntil(at) : string.Empty)
                    : "ALREADY SENT: an earlier send call handed this draft to Outlook at " + when + ", and it now reads as "
                        + "sent or waiting in the Outbox. Nothing was sent by this call. Do not write or send the mail again.",
                Id = hitId,
                EntryId = entryId,
                Store = store,
                Account = account,
                SentOnBehalfOf = sent?.SentOnBehalfOfName,
                DeliverAfterUtc = deliverAfter,
                Subject = sent?.Subject ?? state?.Subject,
                Recipients = people == null ? null : CapRecipients(people, out total, out truncated),
                RecipientsTruncated = people != null && (truncated || someMissing) ? true : (bool?)null,
                RecipientsTotal = truncated ? total : (int?)null,
                SentAtUtc = earlier.WasSent ? earlier.TimestampUtc : (DateTime?)null,
            };
        }

        /// <summary>
        /// Writes a refusal to the audit log and makes the exception. Nothing was sent. <paramref name="sendStarted"/>
        /// is for a refusal after <c>send_started</c>: the send was stopped before Outlook was asked, and
        /// <see cref="SendHistory"/> reads it as the end of that start.
        /// </summary>
        private static SendRefusedException RefuseSend(
            string reason, string? entryId, string? store, string? account, string message, bool sendStarted = false)
        {
            AuditSendNotDone(entryId, store, account, hitId: null, reason, sendStarted);
            return new SendRefusedException(reason, message);
        }

        /// <summary>
        /// The refusal of a draft Outlook did not give whole, in the preview and at the send itself: the user's yes, or
        /// words given up front, cannot cover a recipient, a file or a text that was not read. A draft that does not say
        /// whether it was sent is refused as well: it may have gone, or not.
        /// </summary>
        private static SendRefusedException RefuseUnreadDraft(string unread, ComSendableDraftState state, bool sendStarted)
        {
            return RefuseSend("draft_not_read_whole", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                "Outlook did not give " + unread + " of this draft, so nothing was sent: call send again, or have the user "
                + "look at the draft in Outlook.",
                sendStarted);
        }

        /// <summary>
        /// What the preview, the answer of a send and its refusal say when the window of the draft had unsaved changes, by
        /// the user or by the pane beside it.
        /// </summary>
        internal const string WindowHeldChanges =
            "The user has this draft open in Outlook with changes that were not saved, so they were saved first. ";

        /// <summary>
        /// The line for a draft that was saved in the user's window before it was shown or sent. Without it the call
        /// goes on.
        /// </summary>
        private static void AuditSavedWindow(ComSendableDraftState state)
        {
            try
            {
                Audit.AuditLog.Append("draft_window_saved", ("entryId", state.EntryId), ("store", state.StoreDisplayName));
            }
            catch (InvalidOperationException)
            {
                // The send writes lines of its own and stops when it cannot.
            }
        }

        /// <summary>
        /// The refusal for what <c>TrySaveOpenDraft</c> and the send itself say of the window of the draft; null when nothing
        /// stops it. Windows that did not read are not refused here: the preview says it, and a send on the user's words is held
        /// back once for it (<see cref="RefuseWindowsNotRead"/>).
        /// </summary>
        private static SendRefusedException? RefuseItsWindow(string? error, ComSendableDraftState state, bool sendStarted)
        {
            if (string.Equals(error, Com.ComErrorTokens.OpenInReadingPane, StringComparison.Ordinal))
            {
                return RefuseSend("open_in_reading_pane", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                    "The user has this draft open in Outlook's reading pane, and Outlook lets no program send a mail from there. "
                    + "Nothing was sent. Ask them to press Send there, or Pop Out, which opens it in a window of its own, and then "
                    + "call send again.",
                    sendStarted);
            }

            // What stands there is not what is stored.
            return !Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.OpenWindowNotSaved, out string reason) ? null
                : RefuseSend("open_window_not_saved", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                    "The user has this draft open in Outlook with changes that are not saved, and Outlook would not save them ("
                    + reason + "). What would go out is not what they see, so nothing was sent. Ask them to save the draft with "
                    + "Ctrl+S, or to close its window, and then call send again.",
                    sendStarted);
        }

        /// <summary>The refusal's code when a window of Outlook did not say which mail it shows, and nobody was told that.</summary>
        private const string WindowsNotReadReason = "windows_not_read";

        /// <summary>
        /// The refusal of a send whose preview said nothing of a window that gives no answer now: what the user typed there would
        /// not go out. Most often it answers the next time.
        /// </summary>
        private static SendRefusedException RefuseWindowsNotRead(string why, ComSendableDraftState state, bool sendStarted)
        {
            return RefuseSend(
                WindowsNotReadReason, state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                SendNotices.WindowsNotRead(why) + " Nothing was sent. Send the same call again. When this comes back, call send without "
                + "confirm_token: that preview says it, and its confirm_token sends the mail all the same.",
                sendStarted);
        }

        /// <summary>
        /// The line for a call that sent nothing. That it cannot be written does not fail the call.
        /// <paramref name="sendStarted"/> as for <see cref="RefuseSend"/>.
        /// </summary>
        private static void AuditSendNotDone(
            string? entryId, string? store, string? account, string? hitId, string reason, bool sendStarted = false)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.Refused,
                    ("entryId", entryId),
                    ("store", store),
                    ("account", account),
                    ("reason", reason),
                    ("hitId", hitId),
                    (SendHistory.SendStartedField, sendStarted ? "true" : null));
            }
            catch (InvalidOperationException)
            {
                // That nothing was sent is true also without this line. outlook_health reports a log that cannot be
                // written, and the next send refuses on it.
            }
        }

        /// <summary>
        /// The line before Outlook is asked to send; without it nothing is sent. It says how the send was approved, by
        /// the code, the user's words or both, and holds the words. A repeated call reads it when the answer to this
        /// one was lost. <paramref name="codeSetAside"/> is why a code beside the words did not fit
        /// (<c>draft_changed</c>, <c>windows_not_read</c> or <c>wrong_confirm_token</c>), written as <c>confirmTokenIgnored</c>; null when there
        /// was none or it fitted.
        /// </summary>
        private static void AuditSendStarted(
            ComSendableDraftState state, string? hitId, string? onBehalfOf, string approvedBy, string? direction,
            string? codeSetAside)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.Started,
                    ("entryId", state.EntryId),
                    ("store", state.StoreDisplayName),
                    ("account", state.ResolvedAccountSmtp),
                    ("recipients", state.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("onBehalfOf", onBehalfOf),
                    ("approvedBy", approvedBy),
                    ("confirmTokenIgnored", codeSetAside),
                    ("userDirection", direction),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The send could not be audit-logged, so it was not started: " + ex.Message + " Nothing was sent. "
                    + "outlook_health shows the audit log's state.",
                    ex);
            }
        }

        /// <summary>
        /// The refusal of a draft that no account sends. <paramref name="notOpened"/> is what Outlook answered for an account
        /// it did not open, which then can be the one; null when they all opened.
        /// </summary>
        private static SendRefusedException RefuseWithoutAccount(ComSendableDraftState state, string? notOpened, bool sendStarted)
        {
            string store = "the store holding this draft ('" + (state.StoreDisplayName ?? "unknown") + "')";
            return RefuseSend("no_sending_account", state.EntryId, state.StoreDisplayName, null,
                notOpened == null
                    ? "No profile account delivers into " + store + ", so there is no account to send it from. Nothing was sent. Make the "
                        + "mail anew with new_draft, in an account from list_accounts."
                    : "Outlook did not open one of its accounts (" + notOpened + "), and none of the others delivers into " + store
                        + ", so that one may be the account that sends it. Nothing was sent. list_accounts shows whether it opens now; "
                        + "then call send again.",
                sendStarted: sendStarted);
        }

        private static Exception MapSendFailure(string? sendError, ComSendableDraftState state, string? hitId)
        {
            string entryId = state.EntryId;
            string? store = state.StoreDisplayName;
            string? account = state.ResolvedAccountSmtp;
            if (sendError != null && sendError.StartsWith(OutlookComSession.DraftNotReadWholePrefix, StringComparison.Ordinal))
            {
                return RefuseUnreadDraft(sendError.Substring(OutlookComSession.DraftNotReadWholePrefix.Length), state, sendStarted: true);
            }

            if (RefuseItsWindow(sendError, state, sendStarted: true) is SendRefusedException itsWindow)
            {
                return itsWindow;
            }

            if (ComErrorTokens.TryRead(sendError, ComErrorTokens.WindowsNotRead, out string notRead))
            {
                return RefuseWindowsNotRead(notRead, state, sendStarted: true);
            }

            if (sendError == "ContentChangedSinceToken")
            {
                return RefuseSend("draft_changed", entryId, store, account,
                    "The draft changed while it was being sent, so the send was stopped before Outlook was asked. Nothing was "
                    + "sent. Call send again without confirm_token: that shows the mail as it is now.",
                    sendStarted: true);
            }

            if (sendError == "AlreadySent" || sendError == "NotAMailItem")
            {
                return RefuseSend("not_an_unsent_draft", entryId, store, account,
                    "The item is no longer a saved, unsent draft: it has been sent, is waiting in the Outbox, or is not a "
                    + "mail. Nothing was sent by this call.",
                    sendStarted: true);
            }

            if (ComErrorTokens.TryRead(sendError, OutlookComSession.NoSendingAccountForStore, out string notOpened))
            {
                return RefuseWithoutAccount(state, sendError == OutlookComSession.NoSendingAccountForStore ? null : notOpened, sendStarted: true);
            }

            if (sendError == "SendIdentityVerificationFailed")
            {
                // The draft gets back the account it had, in the same way that has just failed. So it can be changed although
                // nothing was sent.
                return RefuseSend("identity_verification_failed", entryId, store, account,
                    "Outlook did not take over the account this draft has to go out from, so the send was stopped before it could leave "
                    + "from another one. Nothing was sent. This attempt may have CHANGED the account the draft is sent from: open it "
                    + "with open_in_outlook and ask the user to check From before you do anything else with it.",
                    sendStarted: true);
            }

            if (sendError != null && sendError.StartsWith(OutlookComSession.SendCallFailedDraftUnsentPrefix, StringComparison.Ordinal))
            {
                // Outlook gave an error and the draft reads as not sent. That is how a refused send looks, but it is no
                // proof. The same id again settles it.
                string failure = sendError.Substring(OutlookComSession.SendCallFailedDraftUnsentPrefix.Length);
                _ = AuditSendOutcomeUnknown(state, hitId, "SendCallFailed", failure);
                return new OperationOutcomeException(Com.MutationOutcome.Unknown, DescribeRefusedSendCall(failure));
            }

            if (sendError != null && sendError.StartsWith(OutlookComSession.SendCallFailedPrefix, StringComparison.Ordinal))
            {
                string failure = sendError.Substring(OutlookComSession.SendCallFailedPrefix.Length);
                _ = AuditSendOutcomeUnknown(state, hitId, "SendCallFailed", failure);
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unknown,
                    "Outlook's Send call failed (" + failure + "), and the draft no longer reads as unsent. The mail MAY be "
                    + "sitting in the Outbox or already sent. Call send again with the SAME id: if the mail went out, that "
                    + "call says so and sends nothing. Do not write the mail again.");
            }

            // Any other failure, between opening the draft and <c>Send()</c>. That one is caught by itself, so nothing
            // was sent.
            AuditSendNotDone(entryId, store, account, hitId, "send_abandoned", sendStarted: true);
            return new OperationOutcomeException(
                Com.MutationOutcome.Unchanged,
                "The send was abandoned before Outlook was asked to send (" + (sendError ?? "unknown")
                + "). Nothing was sent. The attempt may have CHANGED the account the draft is sent from: open it with open_in_outlook "
                + "and ask the user to check From before you try again.");
        }

        /// <summary>
        /// Writes down a send of which nobody can say how it ended, and makes the message for it. Together with the
        /// <c>send_started</c> before it, this is what a repeated call reads. That the log cannot be written does not
        /// take the place of the message: the mail may have gone already.
        /// </summary>
        private static string AuditSendOutcomeUnknown(ComSendableDraftState state, string? hitId, string reason, string causeMessage)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.OutcomeUnknown,
                    ("entryId", state.EntryId),
                    ("store", state.StoreDisplayName),
                    ("account", state.ResolvedAccountSmtp),
                    ("recipients", state.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("reason", reason),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException)
            {
                // outlook_health reports a log that cannot be written.
            }

            return DescribeSendOutcomeUnknown(causeMessage);
        }

        /// <summary>
        /// The line for a mail that was sent. When it cannot be written the call fails, and its message says that the
        /// mail went.
        /// </summary>
        private static void AuditSend(
            ComSendResult sent, string? hitId, string approvedBy, string? direction, string? codeSetAside, DateTime? deliverAfterUtc)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.Sent,
                    ("entryId", sent.EntryIdAtSend),
                    ("store", sent.StoreDisplayName),
                    ("account", sent.AccountSmtp),
                    ("accountVerified", "true"),
                    ("recipients", sent.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("onBehalfOf", sent.SentOnBehalfOfName),
                    (SendHistory.DeliverAfterField, deliverAfterUtc?.ToString("o", CultureInfo.InvariantCulture)),
                    ("approvedBy", approvedBy),
                    ("confirmTokenIgnored", codeSetAside),
                    ("userDirection", direction),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The mail WAS SENT (draft EntryID " + sent.EntryIdAtSend
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }
    }
}
