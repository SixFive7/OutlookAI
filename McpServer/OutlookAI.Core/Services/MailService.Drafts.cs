// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>Drafts: making, changing and discarding one, and what is said when that fails.</summary>
    public sealed partial class MailService
    {
        /// <summary>
        /// Refuses a subject longer than <see cref="SubjectCharsCap"/>; one of exactly that length is fine. The tool
        /// descriptions do not name the limit, because a longer subject is rare. So the message has to hold all an app
        /// needs to do it right the second time.
        /// </summary>
        private static void RequireSubjectWithinCap(string? subject, string parameterName)
        {
            if (subject != null && subject.Length > SubjectCharsCap)
            {
                throw new ArgumentException(BuildOverlongSubjectMessage(subject.Length), parameterName);
            }
        }

        /// <summary>
        /// What the refusal of a long subject says: the limit, the length that was given and not the subject itself,
        /// that nothing was written, and how to call again. T1 holds it to all four.
        /// </summary>
        public static string BuildOverlongSubjectMessage(int suppliedLength)
        {
            return "subject is too long: " + suppliedLength.ToString(CultureInfo.InvariantCulture)
                + " characters supplied, max " + SubjectCharsCap.ToString(CultureInfo.InvariantCulture)
                + " characters. Nothing was created or changed - call again with a subject of "
                + SubjectCharsCap.ToString(CultureInfo.InvariantCulture) + " characters or fewer.";
        }

        /// <summary>
        /// Makes a draft in the Drafts folder of <paramref name="account"/>, with the sender and the signature of that
        /// account, and shows it unless told otherwise. It never sends.
        /// </summary>
        public DraftOutcome NewDraft(
            string account,
            string? to,
            string? cc,
            string? subject,
            string? body,
            bool display = true,
            string? signature = null,
            string? bcc = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? bodyHtml = null,
            IReadOnlyList<string>? attachments = null)
        {
            if (string.IsNullOrWhiteSpace(account))
            {
                throw new ArgumentException("account is required (a sending account SMTP address from list_accounts).", nameof(account));
            }

            IReadOnlyList<string> toList = Text.RecipientList.Read(to);
            IReadOnlyList<string> ccList = Text.RecipientList.Read(cc);
            IReadOnlyList<string> bccList = Text.RecipientList.Read(bcc);
            if (toList.Count == 0)
            {
                throw new ArgumentException("to is required: one or more recipient addresses separated by ';' or ','.", nameof(to));
            }

            subject = AsShown(subject);
            if (string.IsNullOrWhiteSpace(subject))
            {
                throw new ArgumentException("subject is required.", nameof(subject));
            }

            RequireSubjectWithinCap(subject, nameof(subject));

            ComDraftBody draftBody = ResolveDraftBody(body, bodyHtml, "the signature", out IReadOnlyList<string> htmlAdjustments);
            IReadOnlyList<DraftAttachmentFile> files = DraftAttachments.Validate(attachments);

            ComSignatureOverride? signatureOverride = ResolveSignatureOverride(signature, account, replyOrForward: false);
            ComDraftOptions options = new(
                ccList, bccList, subjectOverride: null, ParseImportance(importance), requestReadReceipt,
                files.Select(f => f.Path).ToList());
            ComDraftCreateResult created = _gateway.Run(s =>
            {
                ComDraftCreateResult? r = s.TryCreateNewDraft(
                    account, toList, subject!, draftBody, display, signatureOverride, options,
                    out string? savedEntryId, out string? error);

                // Before the failure is looked at: a draft is there as soon as it is saved, and steps follow that can
                // fail. discard_draft takes only drafts that are registered here. For a draft that was made well this
                // does no harm.
                RegisterWritten(savedEntryId, draftBody);
                return r ?? throw DraftNotAsAsked.OfACreatedDraft("new_draft", error, savedEntryId)
                    ?? BuildDraftCreationFailure(error, account, savedEntryId);
            });

            return Made("new_draft", "new", created, requestedAccount: account, hitId: null, sourceEntryId: null, draftBody, htmlAdjustments, files);
        }

        /// <summary>What follows when a draft was made: it is registered under the id it has now, and logged, and then told.</summary>
        private DraftOutcome Made(
            string operation,
            string kind,
            ComDraftCreateResult created,
            string? requestedAccount,
            string? hitId,
            string? sourceEntryId,
            ComDraftBody body,
            IReadOnlyList<string> htmlAdjustments,
            IReadOnlyList<DraftAttachmentFile> files)
        {
            RegisterWritten(created.Draft.EntryId, body);
            AuditDraft(operation, created, requestedAccount, sourceEntryId, body, files);
            return ToDraftOutcome(kind, created, hitId, sourceEntryId, body, htmlAdjustments, files);
        }

        /// <summary>
        /// Reads the attachments of a draft that was just saved in a call of its own, and gives the better of the two
        /// readings. Within the call that makes the draft, Outlook gives the size of a picture it just put in, such as
        /// the logo of a signature, as 0 bytes, or does not list it at all. When this reading fails, the first one
        /// stands.
        /// </summary>
        private (IReadOnlyList<Com.ComAttachmentInfo> List, bool Complete) VerifiedAttachments(
            Com.ComDraftInfo draft,
            IReadOnlyList<Com.ComAttachmentInfo> inHand,
            bool inHandComplete)
        {
            if (inHandComplete && !Com.AttachmentSnapshotMerge.HasUnsizedAttachment(inHand) && inHand.Count > 0)
            {
                return (inHand, true);
            }

            try
            {
                bool freshComplete = false;
                IReadOnlyList<Com.ComAttachmentInfo> fresh =
                    _gateway.Run(s => s.SnapshotAttachmentsById(draft.EntryId, draft.StoreId, out freshComplete));
                return Com.AttachmentSnapshotMerge.IsBetter(fresh, inHand) || (freshComplete && !inHandComplete)
                    ? (fresh, freshComplete)
                    : (inHand, inHandComplete);
            }
            catch (Exception)
            {
                // The draft is made; a list of its attachments is no reason to fail.
                return (inHand, inHandComplete);
            }
        }

        /// <summary>
        /// Fills in what every draft tool says of the draft as it was saved: where it is, who gets it, which files are on it
        /// and its options. What the files weigh is told only when every file was read with its size.
        /// </summary>
        /// <param name="attached">The files of this call that are on the draft.</param>
        private T OfTheSavedDraft<T>(
            T outcome,
            ComDraftInfo draft,
            IReadOnlyList<string> unresolvedRecipients,
            IReadOnlyList<ComAttachmentInfo> attachments,
            bool attachmentsComplete,
            IReadOnlyList<DraftAttachmentFile> attached)
            where T : DraftOutcomeBase
        {
            outcome.EntryId = draft.EntryId;
            outcome.Store = draft.StoreDisplayName;
            outcome.Folder = draft.ParentFolderName;
            outcome.Account = draft.SendUsingAccountSmtp;
            outcome.Subject = draft.Subject;
            outcome.ConversationId = draft.ConversationId;
            outcome.Importance = ImportanceName(draft.Importance) is string name && name != "normal" ? name : null;
            outcome.ReadReceiptRequested = draft.ReadReceiptRequested ? true : (bool?)null;

            outcome.Recipients = CapRecipients(draft.Recipients, out int total, out bool truncated);
            outcome.RecipientsTruncated = truncated || !draft.RecipientsComplete ? true : (bool?)null;
            outcome.RecipientsTotal = truncated ? total : (int?)null;

            outcome.UnresolvedRecipients = CapUnresolvedRecipients(unresolvedRecipients, out int unresolvedTotal, out bool unresolvedTruncated);
            outcome.UnresolvedRecipientsTruncated = unresolvedTruncated ? true : (bool?)null;
            outcome.UnresolvedRecipientsTotal = unresolvedTruncated ? unresolvedTotal : (int?)null;
            outcome.UnresolvedRecipientsAdvice = DescribeUnresolvedRecipientCap(unresolvedTotal, unresolvedTruncated);

            (IReadOnlyList<ComAttachmentInfo> verified, bool complete) = VerifiedAttachments(draft, attachments, attachmentsComplete);
            verified = DraftAttachments.WithFileSizes(verified, attached);
            IReadOnlyList<AttachmentView> views = CapAttachments(verified, out int files, out bool cut);
            outcome.Attachments = views.Count > 0 ? views : null;
            outcome.AttachmentsTruncated = cut || !complete ? true : (bool?)null;
            outcome.AttachmentsTotal = cut && complete ? files : (int?)null;
            outcome.AttachmentsTotalBytes = verified.Count > 0 && complete && verified.All(a => a.SizeBytes != null)
                ? verified.Sum(a => a.SizeBytes!.Value)
                : (long?)null;
            return outcome;
        }

        /// <summary>A text for a draft without what the draft would not show to the person who checks it.</summary>
        private static string? AsShown(string? text) => text == null ? null : UnseenCharacters.Without(text);

        /// <summary>
        /// Takes the one body a call gave: <paramref name="body"/> as plain text or <paramref name="bodyHtml"/>. HTML
        /// goes through <see cref="Text.HtmlFragmentNormalizer"/> before Outlook is asked, and what was changed in it
        /// is told to the caller.
        /// </summary>
        private static ComDraftBody ResolveDraftBody(string? body, string? bodyHtml, string placementHint, out IReadOnlyList<string> htmlAdjustments)
        {
            body = AsShown(body);
            htmlAdjustments = Array.Empty<string>();
            bool hasText = !string.IsNullOrWhiteSpace(body);
            bool hasHtml = !string.IsNullOrWhiteSpace(bodyHtml);

            if (hasText && hasHtml)
            {
                throw new ArgumentException(
                    "body and body_html are mutually exclusive - supply exactly one. Use body for plain text, body_html for formatted HTML.",
                    nameof(bodyHtml));
            }

            if (!hasText && !hasHtml)
            {
                throw new ArgumentException(
                    "A body is required: supply either body (plain text) or body_html (formatted HTML). Either one is placed above "
                    + placementHint + ".",
                    nameof(body));
            }

            if (!hasHtml)
            {
                return ComDraftBody.FromText(body!);
            }

            Text.HtmlNormalizationResult normalized = Text.HtmlFragmentNormalizer.Normalize(bodyHtml);
            if (!normalized.HasVisibleContent)
            {
                throw new ArgumentException(
                    "body_html holds no usable content: no text, only markup that is taken out. Send HTML with text in it, or use body "
                    + "for plain text.",
                    nameof(bodyHtml));
            }

            htmlAdjustments = normalized.Adjustments;
            return ComDraftBody.FromHtml(normalized.Html);
        }

        /// <summary>
        /// Registers a draft made here that holds <paramref name="written"/>, with the tables that came with it.
        /// </summary>
        private void RegisterWritten(string? entryId, ComDraftBody written)
        {
            _draftRegistry.Register(entryId);
            _draftRegistry.RememberTables(entryId, TableContent.InHtml(written.Html));
        }

        /// <summary>
        /// Makes a reply, or a reply to all, to a mail. Outlook keeps the conversation and the quoted text, and the new
        /// text stands above it. The draft is saved in the Drafts folder of the mailbox the mail is in. It never sends.
        /// </summary>
        public DraftOutcome ReplyDraft(
            string id,
            string? body,
            bool replyAll = false,
            bool display = true,
            string? signature = null,
            string? cc = null,
            string? bcc = null,
            string? subject = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? bodyHtml = null,
            IReadOnlyList<string>? attachments = null)
        {
            return CreateDerived(
                id,
                replyAll ? ComDerivedDraftKind.ReplyAll : ComDerivedDraftKind.Reply,
                to: null,
                body,
                display,
                signature,
                cc,
                bcc,
                subject,
                importance,
                requestReadReceipt,
                bodyHtml,
                attachments);
        }

        /// <summary>
        /// Forwards a mail as a draft. Outlook keeps the quoted text and the attachments, and the new text stands above
        /// them. The draft is saved in the Drafts folder of the mailbox the mail is in. It never sends.
        /// </summary>
        public DraftOutcome ForwardDraft(
            string id,
            string? body,
            string? to,
            bool display = true,
            string? signature = null,
            string? cc = null,
            string? bcc = null,
            string? subject = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? bodyHtml = null,
            IReadOnlyList<string>? attachments = null)
        {
            IReadOnlyList<string> toList = Text.RecipientList.Read(to);
            if (toList.Count == 0)
            {
                throw new ArgumentException("to is required for forward_draft: one or more recipient addresses separated by ';' or ','.", nameof(to));
            }

            return CreateDerived(
                id, ComDerivedDraftKind.Forward, toList, body, display, signature, cc, bcc, subject, importance, requestReadReceipt, bodyHtml, attachments);
        }

        private DraftOutcome CreateDerived(
            string id,
            ComDerivedDraftKind kind,
            IReadOnlyList<string>? to,
            string? body,
            bool display,
            string? signature,
            string? cc,
            string? bcc,
            string? subject,
            string? importance,
            bool? requestReadReceipt,
            string? bodyHtml,
            IReadOnlyList<string>? attachments)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required (a hit id from search/thread or a full EntryID).", nameof(id));
            }

            ComDraftBody draftBody = ResolveDraftBody(body, bodyHtml, "the quoted mail", out IReadOnlyList<string> htmlAdjustments);
            IReadOnlyList<DraftAttachmentFile> files = DraftAttachments.Validate(attachments);

            subject = AsShown(subject);
            RequireSubjectWithinCap(subject, nameof(subject));

            // The account that sends a reply or forward is the one whose mailbox the mail is in. Only the COM host
            // knows it, and checks there that it can use the signature.
            ComSignatureOverride? signatureOverride = ResolveSignatureOverride(signature, knownSendingAccount: null, replyOrForward: true);
            ComDraftOptions options = new(
                Text.RecipientList.Read(cc),
                Text.RecipientList.Read(bcc),
                string.IsNullOrWhiteSpace(subject) ? null : subject!.Trim(),
                ParseImportance(importance),
                requestReadReceipt,
                files.Select(f => f.Path).ToList());
            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            IReadOnlyList<string> toList = to ?? Array.Empty<string>();
            ComDraftCreateResult created = _gateway.Run(s =>
            {
                ComDraftCreateResult? r = s.TryCreateDerivedDraft(
                    entryId, storeId, kind, toList, draftBody, display, signatureOverride, options,
                    out string? savedEntryId, out string? error);
                RegisterWritten(savedEntryId, draftBody);
                if (ShouldSearchOtherStores(storeId, r != null, error))
                {
                    // Only while the mail does not open. After any other failure a draft may have been saved, and a
                    // repeat would leave another one in every mailbox.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        r = s.TryCreateDerivedDraft(
                            entryId, store.StoreId, kind, toList, draftBody, display, signatureOverride, options,
                            out savedEntryId, out error);

                        // Also a draft that was saved before a failure is registered, so that discard_draft can take it
                        // away.
                        RegisterWritten(savedEntryId, draftBody);
                        if (!KeepSearchingStores(r != null, error))
                        {
                            break;
                        }
                    }
                }

                return r ?? throw DraftNotAsAsked.OfACreatedDraft(DerivedOperation(kind), error, savedEntryId)
                    ?? BuildDerivedDraftFailure(error, savedEntryId);
            });

            return Made(
                DerivedOperation(kind), DerivedKind(kind), created, requestedAccount: null, hitId, entryId, draftBody, htmlAdjustments, files);
        }

        /// <summary>
        /// Where the check of a <c>signature</c> argument reads the signatures, the policy and the roaming state of
        /// this PC. A test puts one of its own here.
        /// </summary>
        internal Func<SignatureEnvironment> ReadSignatureEnvironment { get; set; } = () => SignatureEnvironment.ReadCurrent();

        /// <summary>
        /// Checks the <c>signature</c> of a draft tool before Outlook is asked. Left out it gives null: the default of
        /// the sending account, which the COM host works out, and for update_draft the signature that is there. "none"
        /// is no signature. A name has to be installed and allowed by policy, and usable by
        /// <paramref name="knownSendingAccount"/> where that is known; the other tools learn the account only in the
        /// COM host, which checks it there. A refusal lists the signatures that can be used.
        /// </summary>
        private ComSignatureOverride? ResolveSignatureOverride(string? signature, string? knownSendingAccount, bool? replyOrForward)
        {
            SignatureRequest request = SignatureRequest.Parse(signature);
            if (request.Kind == SignatureRequestKind.AccountDefault)
            {
                return null;
            }

            SignatureInfo? resolved = SignatureSelector.Validate(
                ReadSignatureEnvironment(), request, knownSendingAccount, replyOrForward);
            return request.Kind == SignatureRequestKind.None
                ? ComSignatureOverride.NoSignature()
                : new ComSignatureOverride(resolved!.Name, resolved.PreferredFilePath!);
        }

        /// <summary>
        /// Reads the <c>importance</c> of a draft tool before Outlook is asked: nothing leaves Outlook's default, and
        /// "low", "normal" and "high" are 0, 1 and 2 of OlImportance. Anything else is refused with the values that are
        /// allowed.
        /// </summary>
        public static int? ParseImportance(string? importance)
        {
            if (string.IsNullOrWhiteSpace(importance))
            {
                return null;
            }

            switch (importance!.Trim().ToLowerInvariant())
            {
                case "low":
                    return 0;
                case "normal":
                    return 1;
                case "high":
                    return 2;
                default:
                    throw new ArgumentException(
                        "importance must be 'low', 'normal' or 'high' (got '" + importance.Trim() + "').",
                        nameof(importance));
            }
        }

        /// <summary>An OlImportance value as the word the tools use.</summary>
        internal static string? ImportanceName(int? importance)
        {
            return importance switch
            {
                0 => "low",
                1 => "normal",
                2 => "high",
                _ => null,
            };
        }

        /// <summary>
        /// What new_draft answers when it failed, and whether a draft can be there. <c>Save()</c> makes the draft, and
        /// after it come closing the hidden window, moving it to Drafts, showing it and reading it back. After a
        /// failure in one of those the draft exists, and a repeat would make a second one. Each failure that is named
        /// here comes before anything that can save, so then no draft exists.
        /// </summary>
        private static Exception BuildDraftCreationFailure(string? error, string account, string? savedDraftEntryId)
        {
            if (error == "AccountNotFound")
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Account '" + account + "' was not found in the Outlook profile. Nothing was created. "
                    + "Use list_accounts for the exact account SMTP addresses.");
            }

            if (error == "AccountHasNoDeliveryStore")
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Account '" + account + "' delivers its mail in no store of this profile, so there is no Drafts folder for it. "
                        + "Nothing was created. Use another account from list_accounts.");
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.DraftsFolderUnavailable, out string lookupFailure))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged, DescribeDraftsFolderFailure(account, lookupFailure));
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.DraftNotStarted, out string earlyFailure))
            {
                return new OperationOutcomeException(Com.MutationOutcome.Unchanged, DescribeDraftNotStarted(earlyFailure));
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.SignatureRefused, out string signatureRefusal))
            {
                // Before anything was saved.
                return new SignatureRefusedException("signature_not_usable", signatureRefusal + " No draft was created.");
            }

            return new OperationOutcomeException(Com.MutationOutcome.Unknown, DescribeDraftCreationOutcomeUnknown(error, savedDraftEntryId));
        }

        /// <summary>
        /// What new_draft answers when the Drafts folder could not be opened. That comes before Outlook is given
        /// anything to save, so no draft exists.
        /// </summary>
        public static string DescribeDraftsFolderFailure(string account, string? comError)
        {
            if (Com.ComGateway.DescribesOutlookEnded(comError))
            {
                return DescribeOutlookWentAway(comError) + " NO DRAFT WAS CREATED: the failure came at the Drafts folder of "
                    + "account '" + account + "', before Outlook was given anything to save, so there is nothing to look "
                    + "for in Drafts." + RetryOnceOutlookRunsAgainClause;
            }

            return "Outlook failed while opening the Drafts folder of account '" + account + "' ("
                + (comError ?? "unknown") + "), so NO DRAFT WAS CREATED: the failure came before Outlook was given "
                + "anything to save, so there is nothing to look for in Drafts." + RetryCannotDuplicateClause;
        }

        /// <summary>
        /// What a draft tool answers when it failed before anything that can save a draft: Outlook would not make the
        /// reply or forward, or would not take the account or the new item. No draft exists.
        /// </summary>
        public static string DescribeDraftNotStarted(string? comError)
        {
            if (Com.ComGateway.DescribesOutlookEnded(comError))
            {
                return DescribeOutlookWentAway(comError)
                    + " NO DRAFT WAS SAVED: the failure came before Outlook was given anything to save, so there is nothing "
                    + "to look for in Drafts." + RetryOnceOutlookRunsAgainClause;
            }

            return "The draft could not be created (" + (comError ?? "unknown") + "), and NO DRAFT WAS SAVED: the failure "
                + "came before Outlook was given anything to save, so there is nothing to look for in Drafts."
                + RetryCannotDuplicateClause;
        }

        /// <summary>What helps after a failure that left no draft.</summary>
        private const string RetryCannotDuplicateClause =
            " Retrying cannot leave a second draft; check outlook_health first if Outlook may be busy.";

        /// <summary>
        /// <see cref="RetryCannotDuplicateClause"/> after Outlook went away, which has to run again first.
        /// </summary>
        private const string RetryOnceOutlookRunsAgainClause =
            " Retrying cannot leave a second draft once Outlook runs again; check outlook_health first.";

        /// <summary>
        /// What to check after Outlook went away and may have left a draft. The sentence before it says where to look.
        /// </summary>
        private const string CheckOnceOutlookRunsAgainClause = " Outlook has to run again first; check outlook_health.";

        /// <summary>
        /// The first sentence of a draft failure that came because Outlook went away, with the failure as it was
        /// recorded. Outlook can crash while a reply or forward is made. A failed call cannot tell a crash from a
        /// close, so the sentence names both.
        /// <para>
        /// It is used for a failure inside the call (<see cref="Com.ComGateway.DescribesOutlookEnded"/>) and, by the
        /// tools of the server, for a draft whose connection was already let go
        /// (<see cref="Com.ComSessionOperations.MakesADraft"/>, <see cref="Com.ComGateway.IsDisconnectException"/>).
        /// </para>
        /// </summary>
        public static string DescribeOutlookWentAway(string? failure)
        {
            return "Outlook went away (it crashed or was closed) while the draft was being made (" + (failure ?? "unknown") + ").";
        }

        /// <summary>
        /// What reply_draft, replyall_draft and forward_draft answer when they failed, as
        /// <see cref="BuildDraftCreationFailure"/> does for new_draft.
        /// </summary>
        private static Exception BuildDerivedDraftFailure(string? error, string? savedDraftEntryId)
        {
            if (string.Equals(error, Com.ComErrorTokens.ItemNotFound, StringComparison.Ordinal))
            {
                // Nothing was made before the mail is open.
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The source mail could not be opened, so no draft was created. Re-run search - the item may have moved.");
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.SignatureRefused, out string signatureRefusal))
            {
                // The account that sends cannot use the signature, or policy forbids it. This comes before anything was
                // saved.
                return new SignatureRefusedException("signature_not_usable", signatureRefusal + " No draft was created.");
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.DraftNotStarted, out string earlyFailure))
            {
                // Outlook did not make the reply or forward, or did not take the account. This comes before anything
                // was saved.
                return new OperationOutcomeException(Com.MutationOutcome.Unchanged, DescribeDraftNotStarted(earlyFailure));
            }

            if (Com.ComGateway.DescribesOutlookEnded(error))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unknown,
                    DescribeOutlookWentAway(error) + " " + DescribeSavedDraftResidue(savedDraftEntryId)
                    + CheckOnceOutlookRunsAgainClause);
            }

            return new OperationOutcomeException(
                Com.MutationOutcome.Unknown,
                "The source mail could not be opened or the draft could not be created ("
                + (error ?? "unknown") + "). " + DescribeSavedDraftResidue(savedDraftEntryId));
        }

        /// <summary>What a draft tool answers when a draft may have been saved before the failure.</summary>
        public static string DescribeDraftCreationOutcomeUnknown(string? comError, string? savedDraftEntryId)
        {
            if (Com.ComGateway.DescribesOutlookEnded(comError))
            {
                return DescribeOutlookWentAway(comError) + " "
                    + DescribeSavedDraftResidue(savedDraftEntryId) + CheckOnceOutlookRunsAgainClause;
            }

            return "The draft creation did not complete (" + (comError ?? "unknown") + "). "
                + DescribeSavedDraftResidue(savedDraftEntryId);
        }

        /// <summary>
        /// What is there after such a failure and what to do about it: a draft with a known id can be read and
        /// discarded, any other has to be looked for.
        /// </summary>
        private static string DescribeSavedDraftResidue(string? savedDraftEntryId)
        {
            return savedDraftEntryId != null
                ? "A DRAFT WAS ALREADY SAVED before the failure and it is still in Drafts, with entryId "
                    + savedDraftEntryId + " - read it to see what it holds, and discard_draft it if it is not wanted. "
                    + "Do NOT simply retry, or the mailbox ends up with two."
                : "A DRAFT MAY HAVE BEEN SAVED to Drafts before the failure - check Drafts before retrying, because "
                    + "retrying can leave a second one.";
        }

        /// <summary>
        /// Writes a line to the audit log for a draft that was made. When that fails, the call fails, and its message
        /// names the EntryID of the draft.
        /// </summary>
        private static void AuditDraft(
            string operation,
            ComDraftCreateResult created,
            string? requestedAccount,
            string? sourceEntryId,
            ComDraftBody body,
            IReadOnlyList<DraftAttachmentFile> attachments)
        {
            try
            {
                Audit.AuditLog.Append(
                    operation,
                    ("attachments", attachments.Count > 0 ? attachments.Count.ToString(CultureInfo.InvariantCulture) : null),
                    ("attachmentBytes", attachments.Count > 0
                        ? DraftAttachments.TotalBytes(attachments).ToString(CultureInfo.InvariantCulture)
                        : null),
                    ("entryId", created.Draft.EntryId),
                    ("store", created.Draft.StoreDisplayName),
                    ("account", created.Draft.SendUsingAccountSmtp ?? requestedAccount),
                    ("accountResolved", created.AccountResolved ? "true" : "false"),
                    ("signatureInjected", created.SignatureInjected ? "true" : "false"),
                    ("signature", created.SignatureOverrideName),
                    ("signatureApplied", created.SignatureOverrideName != null ? (created.SignatureOverrideApplied ? "true" : "false") : null),
                    ("signatureSource", created.SignatureOutcome?.Source),
                    ("signatureProfile", created.SignatureOutcome?.Profile),
                    ("bodyPlacement", created.BodyPlacedViaWordEditor ? "wordEditor" : "html"),
                    // On every draft, with the reason when Outlook's editor was not used.
                    ("composeSurface", created.BodyPlacedViaWordEditor
                        ? (created.ComposeSurfacePromoted ? "wordEditorPromoted" : "wordEditor")
                        : "htmlFallback"),
                    ("composeSurfaceError", created.BodyPlacedViaWordEditor ? null : created.ComposeSurfaceError),
                    ("bodyFormat", body.FormatName),
                    ("displayed", created.Displayed ? "true" : "false"),
                    ("recipients", created.Draft.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("unresolvedRecipients", CountOrNothing(created.UnresolvedRecipients.Count)),
                    ("conversationTopicPreserved", created.ConversationTopicPreserved?.ToString().ToLowerInvariant()),
                    ("movedToDrafts", created.MovedToDrafts ? "true" : "false"),
                    ("initialFolder", created.InitialSaveFolderName),
                    ("sourceEntryId", sourceEntryId));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The draft was created (EntryID " + created.Draft.EntryId
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }

        /// <summary>A count for the log, or null - and so no field - when there is none.</summary>
        private static string? CountOrNothing(int count)
        {
            return count > 0 ? count.ToString(CultureInfo.InvariantCulture) : null;
        }

        /// <summary>The tool that makes a draft of this kind, as the log names it.</summary>
        private static string DerivedOperation(ComDerivedDraftKind kind)
        {
            return kind switch
            {
                ComDerivedDraftKind.Forward => "forward_draft",
                ComDerivedDraftKind.ReplyAll => "replyall_draft",
                _ => "reply_draft",
            };
        }

        /// <summary>The same kind as the answer names it.</summary>
        private static string DerivedKind(ComDerivedDraftKind kind)
        {
            return kind switch
            {
                ComDerivedDraftKind.Forward => "forward",
                ComDerivedDraftKind.ReplyAll => "replyall",
                _ => "reply",
            };
        }

        internal DraftOutcome ToDraftOutcome(
            string kind,
            ComDraftCreateResult created,
            string? hitId,
            string? sourceEntryId,
            ComDraftBody body,
            IReadOnlyList<string> htmlAdjustments,
            IReadOnlyList<DraftAttachmentFile> attachments)
        {
            DraftOutcome outcome = new DraftOutcome
            {
                AttachmentsRequested = attachments.Count > 0 ? attachments.Count : (int?)null,
                ReplyToAdvice = created.ReplyToAdvice,
                Kind = kind,
                Id = hitId,
                SourceEntryId = sourceEntryId,
                AccountResolved = created.AccountResolved,
                SignatureInjected = created.SignatureInjected,
                Signature = created.SignatureOverrideName,
                SignatureApplied = created.SignatureOverrideName != null ? created.SignatureOverrideApplied : (bool?)null,
                SignatureError = created.SignatureOverrideName != null ? created.SignatureOverrideError : null,
                SignatureSource = created.SignatureOutcome?.Source,
                SignatureReason = DescribeSignatureOutcome(created),
                SignatureProfile = created.SignatureOutcome?.Profile,
                SignatureSuggestion = created.SignatureOutcome?.Suggestion,
                SignatureSuggestionReason = created.SignatureOutcome?.SuggestionReason,
                Displayed = created.Displayed,
                RecipientsAdvice = kind == "reply" && GoesOnlyToItsSender(created.Draft) ? ReplyToOneselfAdvice : null,
                ConversationTopicPreserved = created.ConversationTopicPreserved,
                BodyFormat = body.FormatName,
                BodyPlacement = created.BodyPlacedViaWordEditor ? "wordEditor" : "html",
                ComposeSurfacePromoted = created.ComposeSurfacePromoted ? true : (bool?)null,
                ComposeSurfaceError = created.BodyPlacedViaWordEditor ? null : created.ComposeSurfaceError,
                ComposeSurfaceAdvice = created.BodyPlacedViaWordEditor ? null : ComposeSurfaceDegradedAdvice,
                HtmlAdjustments = htmlAdjustments.Count > 0 ? htmlAdjustments : null,
                LinkedPicturesAdvice = DescribeLinkedPictures(created.LinkedPictures),
            };

            // A draft that was made has every file that was asked for: one that Outlook refused is an error.
            return OfTheSavedDraft(
                outcome, created.Draft, created.UnresolvedRecipients, created.Attachments, created.AttachmentsComplete, attachments);
        }

        private static bool GoesOnlyToItsSender(ComDraftInfo draft) =>
            draft.SendUsingAccountSmtp is string own
            && draft.Recipients.Count > 0
            && draft.Recipients.All(r => string.Equals(r.Address, own, StringComparison.OrdinalIgnoreCase));

        /// <summary>
        /// What is told of a reply that nobody but its own sender gets. That is how Outlook makes one to a mail the user sent,
        /// because it answers the sender.
        /// </summary>
        internal const string ReplyToOneselfAdvice =
            "This reply goes to nobody but the account it is sent from. Outlook addresses a reply to the sender of the mail, and for a "
            + "mail the user sent that is the user. If the people that mail went to are meant, discard_draft this one and use "
            + "replyall_draft, or give them in to with update_draft.";

        /// <summary>
        /// Why the draft has the signature it has. When the signature that was asked for could not be put in, it says
        /// that there is none and how to try again.
        /// </summary>
        private static string? DescribeSignatureOutcome(ComDraftCreateResult created)
        {
            string? reason = created.SignatureOutcome?.Reason;
            if (created.SignatureOverrideName == null || created.SignatureOverrideApplied)
            {
                return reason;
            }

            return (reason == null ? string.Empty : reason + "; ")
                + "it could not be inserted (" + (created.SignatureOverrideError ?? "unknown") + "), so the draft has NO signature - "
                + "update_draft with signature=\"" + created.SignatureOverrideName + "\" retries it";
        }

        /// <summary>
        /// What is told when a draft was written without Outlook's editor: everything that it lacks for that reason.
        /// </summary>
        internal const string ComposeSurfaceDegradedAdvice =
            "Outlook's editor did not open, or did not keep the text (EditNotKept), so this draft was written without it. The draft is "
            + "there and none of your text is lost, but it does not have the message's own style, a signature named in the call was not "
            + "put in, and pictures of a signature that are linked to a file are missing. To make it anew: discard_draft it first, "
            + "because the same call again makes a second draft, open an Outlook window with goto_folder, and make the draft while that "
            + "window is open.";

        /// <summary>
        /// The drafts this server made or changed last, which are the ones <c>discard_draft</c> takes. For tests.
        /// </summary>
        public ServerDraftRegistry DraftRegistry => _draftRegistry;

        /// <summary>
        /// Changes a draft that is there and was not sent. What is not given stays as it is.
        /// <para>
        /// Recipients that are given replace the ones of the draft, other than with the tools that make a draft: a
        /// caller has to be able to take one out, and names the whole list for that.
        /// </para>
        /// <para>
        /// Attachments are added, and <paramref name="removeAttachments"/> names those to take out. To replace a file,
        /// name it in both. Adding goes first, and only the copies the draft already had are taken out.
        /// </para>
        /// </summary>
        public UpdateDraftOutcome UpdateDraft(
            string id,
            string? body = null,
            string? bodyHtml = null,
            string? subject = null,
            string? to = null,
            string? cc = null,
            string? bcc = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? signature = null,
            IReadOnlyList<string>? attachments = null,
            IReadOnlyList<string>? removeAttachments = null,
            bool display = true,
            IReadOnlyList<string>? removeObjects = null)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException(
                    "id is required (the entryId a draft tool returned, or a hit id of a saved unsent draft).", nameof(id));
            }

            IReadOnlyList<string> objectsToRemove = removeObjects ?? Array.Empty<string>();
            if (objectsToRemove.Any(string.IsNullOrWhiteSpace))
            {
                throw new ArgumentException(
                    "remove_objects holds an empty name. Give each object's whole marker from objectsKept, such as "
                    + "\"[[table:2 holding: Item | Cost]]\".",
                    nameof(removeObjects));
            }

            // A body is not needed here, but never both, and a blank one does not say whether the text is to go or to stay.
            ComDraftBody? draftBody = null;
            IReadOnlyList<string> htmlAdjustments = Array.Empty<string>();
            if (body != null || bodyHtml != null)
            {
                if (string.IsNullOrWhiteSpace(body) && string.IsNullOrWhiteSpace(bodyHtml))
                {
                    throw new ArgumentException(
                        "body and body_html must not be blank - omit them to keep the draft's text, or give the new text.",
                        body != null ? nameof(body) : nameof(bodyHtml));
                }

                draftBody = ResolveDraftBody(body, bodyHtml, "the signature", out htmlAdjustments);
            }

            subject = AsShown(subject);
            if (subject != null && subject.Trim().Length == 0)
            {
                throw new ArgumentException(
                    "subject must not be blank - omit it to keep the draft's current subject.", nameof(subject));
            }

            RequireSubjectWithinCap(subject, nameof(subject));

            IReadOnlyList<string>? toList = to == null ? null : Text.RecipientList.Read(to);
            IReadOnlyList<string>? ccList = cc == null ? null : Text.RecipientList.Read(cc);
            IReadOnlyList<string>? bccList = bcc == null ? null : Text.RecipientList.Read(bcc);
            if (toList != null && toList.Count == 0)
            {
                throw new ArgumentException(
                    "to was supplied but holds no usable address. update_draft REPLACES the To list, so an empty value would "
                    + "leave the draft with no recipient - omit to to keep the current list.",
                    nameof(to));
            }

            int? parsedImportance = ParseImportance(importance);
            ComSignatureOverride? signatureOverride = ResolveSignatureOverride(signature, knownSendingAccount: null, replyOrForward: null);
            IReadOnlyList<DraftAttachmentFile> files = DraftAttachments.Validate(attachments);
            IReadOnlyList<string> removeNames = DraftAttachments.ValidateRemoveNames(removeAttachments);

            if (draftBody == null && subject == null && toList == null && ccList == null && bccList == null
                && parsedImportance == null && requestReadReceipt == null && signatureOverride == null
                && files.Count == 0 && removeNames.Count == 0 && objectsToRemove.Count == 0)
            {
                throw new ArgumentException(
                    "Nothing to update: supply at least one of body / body_html / subject / to / cc / bcc / importance / "
                    + "request_read_receipt / signature / attachments / remove_attachments / remove_objects.",
                    nameof(id));
            }

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            IReadOnlyList<string> attachmentPaths = files.Select(f => f.Path).ToList();
            if (draftBody != null || objectsToRemove.Count > 0)
            {
                // An earlier body of this server can have put tables in the draft. A new body replaces those with the
                // text. Whatever else the draft holds goes only when the caller names it.
                DraftWriteOptions options = new DraftWriteOptions(
                    objectsToRemove, draftBody == null ? Array.Empty<string>() : _draftRegistry.TablesOf(entryId));
                draftBody = draftBody == null ? ComDraftBody.NoText(options) : draftBody.With(options);
            }

            // What tells a repeat of the same request from a new change. It is made from the request
            // (DraftUpdateIntents.KeyFor).
            string intentKey = DraftUpdateIntents.KeyFor(
                entryId, draftBody, subject?.Trim(), toList, ccList, bccList, parsedImportance,
                requestReadReceipt, signatureOverride, attachmentPaths, removeNames, display);
            ComDraftUpdateResume? resume = _updateIntents.Resume(intentKey, entryId);
            bool resumed = resume != null;
            string? resolvedStoreId = storeId;
            if (resumed && draftBody is { IsHtml: true })
            {
                // The call that did not answer may have written its tables already: then those are the ones to replace.
                draftBody = draftBody.With(new DraftWriteOptions(
                    objectsToRemove, draftBody.Options.OwnTables.Concat(TableContent.InHtml(draftBody.Html)).ToList()));
            }

            // The text that was read before is not the draft's any more, also when this call ends without an answer.
            _bodies.Invalidate(entryId);
            ComDraftUpdateResult updated;
            string? lastComError = null;
            try
            {
                updated = _gateway.Run(s =>
                {
                    // Kept before the first change, so that it is there when the process that makes the change is
                    // ended. Nothing is kept of a call that takes objects out: they are named by their number, and
                    // after the first try the same number names another object.
                    if (!resumed)
                    {
                        ComDraftUpdateResume? preImage = objectsToRemove.Count > 0
                            ? null
                            : CapturePreImage(s, entryId, ref resolvedStoreId, subject, attachmentPaths);
                        if (preImage != null)
                        {
                            _updateIntents.Begin(intentKey, entryId, preImage);
                        }
                        else
                        {
                            // What an earlier call left is of the draft before this change, and no repeat may go by it.
                            _updateIntents.Forget(entryId);
                        }
                    }

                    string? error = null;
                    ComDraftUpdateResult? r = s.TryUpdateDraft(
                        entryId, resolvedStoreId, draftBody, subject?.Trim(), toList, ccList, bccList,
                        parsedImportance, requestReadReceipt, signatureOverride,
                        attachmentPaths, removeNames, resume, display, out error);

                    if (ShouldSearchOtherStores(resolvedStoreId, r != null, error))
                    {
                        // Only while the draft does not open. update_draft adds files and can put a signature in, and a
                        // repeat would do that twice. The reading above has found the mailbox already unless no mailbox
                        // could read the draft.
                        foreach (ComStoreDetail store in GetStoreDetails(s))
                        {
                            r = s.TryUpdateDraft(
                                entryId, store.StoreId, draftBody, subject?.Trim(), toList, ccList, bccList,
                                parsedImportance, requestReadReceipt, signatureOverride,
                                attachmentPaths, removeNames, resume, display, out error);
                            if (!KeepSearchingStores(r != null, error))
                            {
                                break;
                            }
                        }
                    }

                    lastComError = error;
                    return r ?? throw DraftNotAsAsked.OfAnUpdatedDraft(error, entryId)
                        ?? BuildDraftRefusal("update_draft", error, entryId);
                });
            }
            catch (Exception) when (string.Equals(lastComError, ComErrorTokens.ItemNotFound, StringComparison.Ordinal))
            {
                // The draft opened in no mailbox, so nothing was changed and there is nothing to finish.
                _updateIntents.Settle(intentKey);
                throw;
            }
            catch (DraftRefusedException refusal) when (string.Equals(refusal.Reason, ComFailureRefusal, StringComparison.Ordinal))
            {
                // The one refusal that does not say that the draft was left alone: it can come after the body was saved
                // or an attachment was taken out. So the record of this change stays, for the repeat that can finish
                // it, and the message says what is known.
                throw new DraftRefusedException(
                    refusal.Reason, AuditUpdateOutcomeUnknown(intentKey, entryId, hitId, resumed, refusal));
            }
            catch (DraftRefusedException refusal)
            {
                // Every other refusal comes before anything is written, or after a body that could not be replaced was
                // thrown away with its window (BuildDraftRefusal). A draft that reads back otherwise than asked
                // (DraftNotAsAsked) went through every step. So nothing is left to finish.
                _updateIntents.Settle(intentKey);
                if (refusal.Reason == DraftNotAsAsked.Reason && draftBody is { LeavesText: false } saved)
                {
                    // It was changed and saved all the same, so the tables that went in are the next call's to replace.
                    RegisterWritten(entryId, saved);
                }

                throw;
            }
            catch (Exception ex) when (WasNeverSent(ex))
            {
                // A record this call made has nothing to finish; one of an earlier call still has.
                if (!resumed)
                {
                    _updateIntents.Settle(intentKey);
                }

                throw;
            }
            catch (Exception ex) when (ex is not ArgumentException)
            {
                // Everything else, such as a deadline at which the COM host is ended, leaves the record. Nobody can say
                // what was done, so it has to be there for the repeat that can finish it.
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unknown, AuditUpdateOutcomeUnknown(intentKey, entryId, hitId, resumed, ex), ex);
            }

            _updateIntents.Settle(intentKey);

            // An EntryID can change. The registry follows, so that discard_draft still knows this draft.
            _draftRegistry.Replace(entryId, updated.Draft.EntryId);
            _bodies.Invalidate(updated.Draft.EntryId);
            ComDraftBody? written = draftBody is { LeavesText: false } ? draftBody : null;
            if (written != null)
            {
                RegisterWritten(updated.Draft.EntryId, written);
            }

            if (!string.Equals(entryId, updated.Draft.EntryId, StringComparison.OrdinalIgnoreCase))
            {
                // The record goes by the EntryID, and the draft is no longer at the old one.
                _updateIntents.Forget(entryId);
            }

            AuditUpdate(updated, written, hitId, resumed);
            return ToUpdateOutcome(updated, hitId, written, htmlAdjustments, files, removeNames, resumed);
        }

        /// <summary>
        /// The one refusal that does not say that the draft was left alone. It comes from anywhere in the steps of a
        /// change, and not from a check before the first one. The tools read it too: every other refusal comes with the
        /// advice that nothing was changed.
        /// </summary>
        public const string ComFailureRefusal = "com_failure";

        /// <summary>
        /// Reads, before the first change, what a repeat of this call could not find out later. Null when it could not
        /// be read; then no record is made.
        /// <para>
        /// The index and the topic of the conversation are needed when the subject changes, because Outlook makes a new
        /// index then. The names of the attachments are needed when files are added: by name, a copy from the first try
        /// and one that was always there are the same.
        /// </para>
        /// <para>
        /// It also finds the mailbox of a draft, so that the change goes straight to the right one.
        /// </para>
        /// </summary>
        private ComDraftUpdateResume? CapturePreImage(
            IOutlookSession session,
            string entryId,
            ref string? storeId,
            string? subject,
            IReadOnlyList<string> attachmentPaths)
        {
            if (subject == null && attachmentPaths.Count == 0)
            {
                // Every step of this request can be repeated without harm, so there is nothing to keep.
                return new ComDraftUpdateResume();
            }

            string? error = null;
            ComDraftInfo? info = session.TryGetMailInfo(entryId, storeId, out error);
            if (info == null && ShouldSearchOtherStores(storeId, false, error))
            {
                foreach (ComStoreDetail store in GetStoreDetails(session))
                {
                    info = session.TryGetMailInfo(entryId, store.StoreId, out error);
                    if (!KeepSearchingStores(info != null, error))
                    {
                        if (info != null)
                        {
                            storeId = store.StoreId;
                        }

                        break;
                    }
                }
            }

            if (info == null)
            {
                return null;
            }

            storeId ??= info.StoreId;

            IReadOnlyList<string> attachmentNames = Array.Empty<string>();
            if (attachmentPaths.Count > 0)
            {
                IReadOnlyList<ComAttachmentInfo> there = session.SnapshotAttachmentsById(info.EntryId, storeId, out bool complete);
                if (!complete || there.Any(a => string.IsNullOrEmpty(a.FileName) && a.DisplayName == null))
                {
                    // A repeat counts by these names which files are in the draft already. With one missing it would take
                    // a file that was always there for the one it was to add.
                    return null;
                }

                attachmentNames = there.Select(a => a.FileName ?? string.Empty).ToList();
            }

            return new ComDraftUpdateResume(
                attachmentNames,
                subject == null ? null : info.ConversationIndex,
                subject == null ? null : info.ConversationTopic);
        }

        /// <summary>
        /// Writes down a change of which nobody can say what was done, and makes the message for it. The line in the
        /// log for a change is written after it, so without this one a change that was cut off would leave no trace.
        /// That the log cannot be written does not take the place of the message.
        /// </summary>
        private string AuditUpdateOutcomeUnknown(string intentKey, string entryId, string? hitId, bool wasResume, Exception cause)
        {
            bool resumable = _updateIntents.Resume(intentKey, entryId) != null;
            try
            {
                Audit.AuditLog.Append(
                    "update_draft_outcome_unknown",
                    ("entryId", entryId),
                    ("hitId", hitId),
                    ("resumable", resumable ? "true" : "false"),
                    ("wasResume", wasResume ? "true" : null),
                    ("reason", cause.GetType().Name));
            }
            catch (InvalidOperationException)
            {
                // outlook_health reports a log that cannot be written.
            }

            return DescribeUpdateOutcomeUnknown(cause.Message, resumable);
        }

        /// <summary>
        /// What a caller is told when a change did not answer. With <paramref name="resumable"/> the same call again is
        /// what helps: it finishes the first one, and no file is attached twice. Without it, the caller has to look at
        /// the draft first.
        /// </summary>
        public static string DescribeUpdateOutcomeUnknown(string causeMessage, bool resumable)
        {
            string opening = "The update did not answer, so WHETHER IT WAS APPLIED IS UNKNOWN: some of its steps may be done and others "
                + "not. ";
            string remedy = resumable
                ? "RE-ISSUE THIS EXACT CALL, same id and same arguments: it FINISHES what the first one started, and a file that is "
                + "attached already is not attached twice. With any other argument it is a NEW update, so read the draft first if you "
                + "want something else. "
                : "Do NOT simply retry it: read the draft, and decide by what it holds now. ";

            return opening + remedy + "(Underlying failure: " + causeMessage + ")";
        }

        /// <summary>
        /// Throws away a draft that this server made or changed last. It moves to Deleted Items, as with the Delete key
        /// in Outlook. It has to stand in a Drafts folder and not be sent. Nothing is deleted for good, and nothing in
        /// Deleted Items is touched. Every refusal is told and written to the audit log.
        /// </summary>
        public DiscardDraftOutcome DiscardDraft(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException(
                    "id is required (the entryId a draft tool returned for a draft created or revised in THIS session).", nameof(id));
            }

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);

            // Only drafts of this server process, checked before Outlook is asked. The id as given counts as well as
            // the EntryID, so the id of a hit for such a draft works too.
            if (!_draftRegistry.Contains(entryId) && !_draftRegistry.Contains(id))
            {
                throw RefuseDraft(
                    "not_created_by_this_server",
                    "discard_draft",
                    entryId,
                    "This draft was not made or revised by this server session, so discard_draft cannot throw it away. It takes only a "
                    + "draft that a draft tool returned in THIS session: not another draft of the user's, no received or sent mail, and "
                    + "no draft of an earlier session. Ask the user to delete it in Outlook.");
            }

            ComDraftDiscardResult discarded = _gateway.Run(s =>
            {
                string? error = null;
                ComDraftDiscardResult? r = s.TryDiscardDraft(entryId, storeId, out error);
                if (ShouldSearchOtherStores(storeId, r != null, error))
                {
                    // Only while the draft does not open. A mailbox that opened it and refused has answered.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        r = s.TryDiscardDraft(entryId, store.StoreId, out error);
                        if (!KeepSearchingStores(r != null, error))
                        {
                            break;
                        }
                    }
                }

                return r ?? throw BuildDraftRefusal("discard_draft", error, entryId);
            });

            AuditDiscard(discarded, hitId);
            _draftRegistry.Replace(entryId, discarded.NewEntryId);

            // A draft that was thrown away has no update to finish, also where it kept its EntryID.
            _updateIntents.Forget(entryId);
            return new DiscardDraftOutcome
            {
                Status = "discarded",
                Discarded = true,
                Id = hitId,
                EntryId = discarded.OldEntryId,
                NewEntryId = discarded.NewEntryId,
                Store = discarded.StoreDisplayName,
                FromFolder = discarded.FromFolder,
                FromFolderId = OutlookIds.FolderIdFromEntryId(discarded.FromFolderEntryId),
                ToFolder = discarded.ToFolder,
                Subject = discarded.Subject,
                Advice = discarded.NewEntryId != null && discarded.FromFolderEntryId != null
                    ? "Soft delete only - the draft is in " + (discarded.ToFolder ?? "Deleted Items")
                        + " and can be restored with move_mail using newEntryId and folder_id='"
                        + OutlookIds.FolderIdFromEntryId(discarded.FromFolderEntryId) + "'."
                    : "Soft delete only - the draft was moved to " + (discarded.ToFolder ?? "Deleted Items")
                        + " and can be restored from there in Outlook.",
            };
        }

        /// <summary>
        /// The refusal of a discard that failed before the delete was given to Outlook: the draft is still there.
        /// <see cref="ComFailureRefusal"/> cannot say that, because it also stands for a delete that failed.
        /// </summary>
        public const string DiscardNotStartedRefusal = "outlook_failed_before_delete";

        /// <summary>
        /// What discard_draft answers when Outlook failed while the draft, its folder or its mailbox was read, before
        /// the delete.
        /// </summary>
        public static string DescribeDiscardNotStarted(string? comError)
        {
            return "Outlook failed while preparing to discard the draft (" + (comError ?? "unknown") + "), BEFORE the "
                + "delete was issued - so the draft was NOT deleted: it is still where it was, unchanged, and there is "
                + "nothing to look for in Deleted Items. Retrying is safe; check outlook_health first if Outlook may be busy.";
        }

        /// <summary>
        /// The refusal for a code that the COM side gives update_draft or discard_draft. Every code that is named here
        /// comes before the first change, so nothing was changed or deleted.
        /// <para>
        /// The last one, for all else, cannot say that. With discard_draft the failure can be that of
        /// <c>MailItem.Delete()</c>, and an error such as RPC_S_CALL_FAILED does not tell whether Outlook has done it.
        /// </para>
        /// </summary>
        private static Exception BuildDraftRefusal(string operation, string? comError, string entryId)
        {
            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotStarted, out string earlyFailure))
            {
                // TryDiscardDraft gives this only before its Delete().
                return RefuseDraft(DiscardNotStartedRefusal, operation, entryId, DescribeDiscardNotStarted(earlyFailure));
            }

            // The code carries the failure of the editor behind it, and the refusal quotes it whole.
            string? refusal = Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NoWordEditor, out _)
                || Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.ActivateFailed, out _)
                ? Com.ComErrorTokens.NoWordEditor
                : comError;
            switch (refusal)
            {
                case "NotAMailItem":
                    return RefuseDraft("not_a_mail_item", operation, entryId,
                        "That id is not a mail item (it may be an appointment, contact or task). "
                        + (operation == "discard_draft" ? "discard_draft" : "update_draft") + " works on mail drafts only.");
                case "AlreadySent":
                    return RefuseDraft("not_an_unsent_draft", operation, entryId,
                        "That item has already been sent, so it is no longer a draft and cannot be "
                        + (operation == "discard_draft" ? "discarded" : "revised")
                        + ". Only saved, UNSENT drafts can be. A sent mail can never be changed or deleted by this server.");
                case Com.ComErrorTokens.OpenWithUnsavedChanges:
                    return RefuseDraft("open_with_unsaved_changes", operation, entryId,
                        "The user has this draft open in Outlook with changes that are not saved: they are working in it. Nothing "
                        + "was deleted. Ask them whether it may go; if so, they save the draft or close its window, and then the call "
                        + "goes through.");
                case Com.ComErrorTokens.OpenInReadingPane:
                    return RefuseDraft("open_in_reading_pane", operation, entryId,
                        "The user has this draft open in Outlook's reading pane, and Outlook lets no program delete a mail from there. "
                        + "Nothing was deleted. Ask them to press Discard there, or Pop Out, which opens it in a window of its own, and "
                        + "then call again.");
                case string windows when Com.ComErrorTokens.TryRead(windows, Com.ComErrorTokens.WindowsNotRead, out string unanswered):
                    return RefuseDraft("windows_not_read", operation, entryId,
                        "A window of Outlook did not say which mail it shows (" + unanswered + "), so the user can have this draft open "
                        + "there and be working in it. Nothing was deleted. Call again; if it keeps happening, ask them to close the "
                        + "draft and any message Outlook waits on.");
                case "NotInDraftsFolder":
                    return RefuseDraft("not_in_drafts_folder", operation, entryId,
                        "That item does not stand in a Drafts folder, so it is not a draft this server may touch. "
                        + (operation == "discard_draft"
                            ? "Ask the user to delete it in Outlook."
                            : "If it really is an unfinished message, move it to the Drafts folder of its mailbox first, with "
                            + "move_mail, and go on with its newEntryId."));
                case SpecialFolderGuards.ItemFolderUnreadable:
                    return RefuseDraft("item_folder_unreadable", operation, entryId,
                        "Whether that item lives in its mailbox's Drafts folder could not be checked - Outlook did not give the "
                        + "folder it stands in, or one above that - so it was refused, as an item outside Drafts is. Retry when "
                        + "Outlook is responsive (see outlook_health).");
                case SpecialFolderGuards.DraftsFolderUnreadable:
                    return RefuseDraft("drafts_folder_unreadable", operation, entryId,
                        "Whether that item lives in its mailbox's Drafts folder could not be checked - Outlook would not say which "
                        + "folder that is - so it was refused, as an item outside Drafts is. Retry when Outlook is responsive (see "
                        + "outlook_health).");
                case "NoInspector":
                case Com.ComErrorTokens.NoWordEditor:
                    return RefuseDraft("compose_surface_unavailable", operation, entryId,
                        "Outlook would not open the draft's editor (" + comError + "), so the body could not be replaced. The draft is "
                        + "unchanged. Ask the user to close the window that has this draft open and any message Outlook waits on, and "
                        + "call again. outlook_health says whether Outlook answers.");
                case string unmarked when Com.ComErrorTokens.TryRead(unmarked, Com.ComErrorTokens.PartNotInEditor, out string part):
                    return RefuseDraft("compose_surface_unavailable", operation, entryId,
                        "Outlook's editor does not show where the draft's " + part + " begins, so a new text would have taken its place. "
                        + "The draft is unchanged. It can only be changed in Outlook itself: ask the user to do it, or make a new draft.");
                case Com.ComErrorTokens.EditNotKept:
                    return RefuseDraft("edit_not_kept", operation, entryId,
                        "The new text was written in Outlook's editor, but the saved draft, opened again, still holds what it held "
                        + "before. The draft is unchanged. Call again: the next call takes another way into the editor. If it keeps "
                        + "happening, check outlook_health.");
                case ComposeDocument.SignatureFileMissing:
                    return RefuseDraft("signature_file_missing", operation, entryId,
                        "The requested signature's file is missing on disk. The draft is unchanged; see list_signatures.");
                case ComposeDocument.SignatureFileEmpty:
                    return RefuseDraft("signature_not_usable", operation, entryId,
                        "The signature's file has nothing in it that Outlook could put in. The draft is unchanged; see list_signatures.");
                case string refused when Com.ComErrorTokens.TryRead(refused, Com.ComErrorTokens.SignatureRefused, out string why):
                    // Before the editor was touched.
                    return RefuseDraft("signature_not_usable", operation, entryId, why + " The draft is unchanged.");
                case string unsaved when Com.ComErrorTokens.TryRead(unsaved, Com.ComErrorTokens.RevisionNotSaved, out string cause):
                    return RefuseDraft("revision_not_applied", operation, entryId, DescribeRevisionNotSaved(cause));
                case ComErrorTokens.ItemNotFound:
                    return new InvalidOperationException(
                        "The draft could not be opened - it may have been deleted, moved or already sent. "
                        + "Re-check with read, or re-run search for a fresh id.");
                default:
                    // A failure without a name can come in the middle, after the body was saved or an attachment was
                    // taken out. What helps differs: for update_draft the same call again, for discard_draft a look in
                    // Deleted Items.
                    return RefuseDraft(ComFailureRefusal, operation, entryId,
                        operation == "discard_draft"
                            ? "Outlook failed while discarding the draft (" + (comError ?? "unknown")
                                + "). WHETHER THE DRAFT WAS DELETED IS UNKNOWN. LOOK IN DELETED ITEMS for it before you do anything "
                                + "else: if it is there, move_mail can put it back. Check outlook_health too."
                            : "Outlook failed in the middle of the update (" + (comError ?? "unknown")
                                + "). Check outlook_health.");
            }
        }

        /// <summary>What update_draft says when its edit ended before anything was saved.</summary>
        public static string DescribeRevisionNotSaved(string cause)
        {
            string why = (cause ?? string.Empty).Trim().TrimEnd('.');
            return "NOTHING OF THIS CALL WAS SAVED: the draft's text and everything else in the mailbox are as they were. Why: "
                + (why.Length == 0 ? "unknown" : why) + ".";
        }

        /// <summary>
        /// Writes a refusal to the audit log and makes the exception. Whether the draft was left alone is in the reason
        /// (<see cref="BuildDraftRefusal"/>).
        /// </summary>
        private static DraftRefusedException RefuseDraft(string reason, string operation, string? entryId, string message)
        {
            try
            {
                Audit.AuditLog.Append(
                    operation + "_refused",
                    ("entryId", entryId),
                    ("reason", reason));
            }
            catch (InvalidOperationException)
            {
                // Nothing was changed, so the refusal is what the caller has to see, also without its line.
            }

            return new DraftRefusedException(reason, message);
        }

        private static void AuditUpdate(ComDraftUpdateResult updated, ComDraftBody? body, string? hitId, bool resumed)
        {
            try
            {
                Audit.AuditLog.Append(
                    "update_draft",
                    ("entryId", updated.Draft.EntryId),
                    ("hitId", hitId),
                    ("resumed", resumed ? "true" : null),
                    ("store", updated.Draft.StoreDisplayName),
                    ("folder", updated.Draft.ParentFolderName),
                    ("account", updated.Draft.SendUsingAccountSmtp),
                    ("changed", updated.ChangedFields.Count > 0 ? string.Join("+", updated.ChangedFields) : "none"),
                    ("bodyFormat", body?.FormatName),
                    ("bodyPlacement", updated.BodyReplaced ? (updated.BodyPlacedViaWordEditor ? "wordEditor" : "html") : null),
                    ("objectsKept", CountOrNothing(updated.Objects?.Kept.Count ?? 0)),
                    ("objectsRemoved", CountOrNothing(updated.Objects?.Removed.Count ?? 0)),
                    ("signature", updated.SignatureOverrideName),
                    ("signatureRemoved", updated.SignatureOutcome?.Removed?.ToString().ToLowerInvariant()),
                    ("attachmentsAdded", CountOrNothing(updated.AttachmentsAdded.Count)),
                    ("attachmentsRemoved", CountOrNothing(updated.AttachmentsRemoved.Count)),
                    ("attachmentsFailed", CountOrNothing(updated.AttachmentsFailed.Count)),
                    ("attachmentsTotal", updated.Attachments.Count.ToString(CultureInfo.InvariantCulture)),
                    ("recipients", updated.Draft.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("unresolvedRecipients", CountOrNothing(updated.UnresolvedRecipients.Count)),
                    ("conversationTopicPreserved", updated.ConversationTopicPreserved?.ToString().ToLowerInvariant()),
                    ("inlineImagesDropped", updated.InlineImagesDropped > 0
                        ? updated.InlineImagesDropped.ToString(CultureInfo.InvariantCulture)
                        : null),
                    ("displayed", updated.Displayed ? "true" : "false"));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The draft was updated (EntryID " + updated.Draft.EntryId
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }

        private static void AuditDiscard(ComDraftDiscardResult discarded, string? hitId)
        {
            try
            {
                Audit.AuditLog.Append(
                    "discard_draft",
                    ("entryId", discarded.OldEntryId),
                    ("newEntryId", discarded.NewEntryId),
                    ("hitId", hitId),
                    ("store", discarded.StoreDisplayName),
                    ("fromFolder", discarded.FromFolder),
                    ("toFolder", discarded.ToFolder),
                    ("mode", "soft"));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The draft was discarded (EntryID " + discarded.OldEntryId
                    + ", now in " + (discarded.ToFolder ?? "Deleted Items")
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }

        internal UpdateDraftOutcome ToUpdateOutcome(
            ComDraftUpdateResult updated,
            string? hitId,
            ComDraftBody? body,
            IReadOnlyList<string> htmlAdjustments,
            IReadOnlyList<DraftAttachmentFile> files,
            IReadOnlyList<string> requestedRemovals,
            bool resumed)
        {
            // A name of which the draft has more files than this call put there still has one that was to go.
            IReadOnlyList<string> kept = requestedRemovals
                .Where(n => updated.Attachments.Count(a => SameName(a.FileName, n)) > updated.AttachmentsAdded.Count(a => SameName(a, n)))
                .ToList();
            IReadOnlyList<string> notFound = requestedRemovals
                .Where(n => !updated.AttachmentsRemoved.Any(r => SameName(r, n)))
                .Except(kept)
                .ToList();

            UpdateDraftOutcome outcome = new UpdateDraftOutcome
            {
                Status = "updated",
                Resumed = resumed ? true : (bool?)null,
                ResumedAdvice = resumed ? ResumedUpdateAdvice : null,
                Id = hitId,
                Changed = updated.ChangedFields.Count > 0 ? updated.ChangedFields : null,
                Displayed = updated.Displayed,
                WindowAdvice = updated.WindowsNotRead ? WindowsNotReadAdvice : null,
                ConversationTopicPreserved = updated.ConversationTopicPreserved,
                Signature = updated.SignatureOverrideName,
                SignatureApplied = updated.SignatureOverrideName != null && updated.SignatureOutcome?.Removed == null
                    ? updated.SignatureOverrideApplied
                    : (bool?)null,
                SignatureRemoved = updated.SignatureOutcome?.Removed,
                SignatureReason = updated.SignatureOutcome?.Reason,
                SignatureSuggestion = updated.SignatureOutcome?.Suggestion,
                BodyFormat = body?.FormatName,
                BodyPlacement = updated.BodyReplaced ? (updated.BodyPlacedViaWordEditor ? "wordEditor" : "html") : null,
                HtmlAdjustments = htmlAdjustments.Count > 0 ? htmlAdjustments : null,
                ObjectsKept = updated.Objects is { Kept: { Count: > 0 } stayed } ? stayed : null,
                ObjectsRemoved = updated.Objects is { Removed: { Count: > 0 } gone } ? gone : null,
                ObjectsAdvice = DescribeObjects(updated.Objects),
                AttachmentsAdded = updated.AttachmentsAdded.Count > 0 ? updated.AttachmentsAdded : null,
                AttachmentsRemoved = updated.AttachmentsRemoved.Count > 0 ? updated.AttachmentsRemoved : null,
                AttachmentsNotFound = notFound.Count > 0 ? notFound : null,
                AttachmentsFailed = updated.AttachmentsFailed.Count > 0 ? updated.AttachmentsFailed : null,
                AttachmentsKept = kept.Count > 0 ? kept : null,
                InlineImagesDropped = updated.InlineImagesDropped > 0 ? updated.InlineImagesDropped : (int?)null,
                InlineImagesAdvice = updated.InlineImagesDropped > 0 ? InlineImagesDroppedAdvice : null,
                LinkedPicturesAdvice = DescribeLinkedPictures(updated.LinkedPictures),
            };

            // A file that Outlook refused lends its size to no other of that name.
            IReadOnlyList<DraftAttachmentFile> attached = files
                .Where(f => !updated.AttachmentsFailed.Any(n => SameName(n, f.FileName)))
                .ToList();
            return OfTheSavedDraft(
                outcome, updated.Draft, updated.UnresolvedRecipients, updated.Attachments, updated.AttachmentsComplete, attached);
        }

        private static bool SameName(string? one, string? other) => string.Equals(one, other, StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// What a caller is told about the pictures, tables and other objects its update left in the draft: that they
        /// are there on purpose, how to take one out, and which of its markers did nothing. Null when there is nothing
        /// to say.
        /// </summary>
        public static string? DescribeObjects(DraftWriteReport? objects)
        {
            if (objects == null || objects.Kept.Count + objects.OutOfOrder.Count + objects.UnknownTokens.Count == 0)
            {
                return null;
            }

            List<string> advice = new List<string>();
            if (objects.Kept.Count > 0)
            {
                advice.Add("The draft still holds what objectsKept lists: update_draft never takes out something it did not put in "
                    + "itself. If your new body takes the place of one of them, or the user wants it gone, call update_draft with "
                    + "remove_objects and its marker.");
            }

            if (objects.OutOfOrder.Count > 0)
            {
                advice.Add("The text around " + string.Join(", ", objects.OutOfOrder.Select(n => "number " + n.ToString(CultureInfo.InvariantCulture)))
                    + " is not where your body put it: an object is not moved, and above a table at the top of the draft there may be "
                    + "no room for text.");
            }

            if (objects.UnknownTokens.Count > 0)
            {
                advice.Add("These markers name nothing in the draft, or one thing twice, and were left out of the text: "
                    + string.Join(", ", objects.UnknownTokens) + ".");
            }

            return string.Join(" ", advice);
        }

        /// <summary>
        /// What is told when a window of Outlook did not say which mail it shows. Where it is this draft, the window still has
        /// the text from before.
        /// </summary>
        internal const string WindowsNotReadAdvice =
            "A window of Outlook did not say which mail it shows. If the user has this draft open there, that window still shows it as "
            + "it was, and saving it puts that back: ask them to close the draft without saving, and then open it again with "
            + "open_in_outlook.";

        /// <summary>
        /// What is told when this call finished an earlier one. Then "changed" lists how the draft is now, and not only
        /// what this call wrote itself.
        /// </summary>
        internal const string ResumedUpdateAdvice =
            "This call FINISHED an earlier update_draft that never answered. The draft is now as that call asked for: nothing was "
            + "applied twice, no file was attached twice, and it is still in its conversation.";

        /// <summary>
        /// What helps when a change lost a picture in the text: with <c>signature</c> given, the file of the signature
        /// is put in again, and its pictures are embedded with it.
        /// </summary>
        internal const string InlineImagesDroppedAdvice =
            "The draft lost pictures in the text with this update. Mostly they belong to the signature: call update_draft again with "
            + "signature set, and it is put in anew with its pictures. A picture the user pasted does not come back that way: tell the "
            + "user, who has to paste it again.";

        /// <summary>
        /// What is told of a draft, and of a mail before it goes, that holds pictures which Outlook did not store: Word
        /// refuses that for some, and they stay links to a file. Null when there are none.
        /// </summary>
        internal static string? DescribeLinkedPictures(int count)
        {
            if (count == 0)
            {
                return null;
            }

            string which = count == 1
                ? "One picture in the text is only a link to a file"
                : count.ToString(CultureInfo.InvariantCulture) + " pictures in the text are only links to files";
            return which + ", because Outlook did not store the picture itself. Who gets the mail does not see it, and can read where the "
                + "file lies. Tell the user, who can take it out of the open draft and put it in again with Insert, Pictures.";
        }

        /// <summary>
        /// The addresses for an answer that Outlook could not find, at most <see cref="UnresolvedRecipientsCap"/>; null
        /// when there are none. <paramref name="total"/> says how many there are: each has to be put right, and a list
        /// that is cut without a word would hide the rest.
        /// </summary>
        public static IReadOnlyList<string>? CapUnresolvedRecipients(
            IReadOnlyList<string>? unresolved, out int total, out bool truncated)
        {
            total = unresolved?.Count ?? 0;
            truncated = total > UnresolvedRecipientsCap;
            if (total == 0)
            {
                return null;
            }

            return unresolved!.Take(truncated ? UnresolvedRecipientsCap : total).ToList();
        }

        /// <summary>
        /// What is said when the list of addresses that Outlook could not find was cut; null when it was not.
        /// </summary>
        public static string? DescribeUnresolvedRecipientCap(int total, bool truncated)
        {
            if (!truncated)
            {
                return null;
            }

            return "Outlook could not resolve " + total.ToString(CultureInfo.InvariantCulture)
                + " of this draft's addresses, and unresolvedRecipients names only the first "
                + UnresolvedRecipientsCap.ToString(CultureInfo.InvariantCulture) + " - the other "
                + (total - UnresolvedRecipientsCap).ToString(CultureInfo.InvariantCulture)
                + " are on the draft and are NOT listed here. Do not tell the user this list is all of them. "
                + "Every one of them stays on the draft and will fail on send; open_in_outlook shows the user "
                + "the whole recipient line.";
        }
    }
}
