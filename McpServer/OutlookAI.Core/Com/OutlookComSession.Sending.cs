// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // Sending a draft, and everything that is looked at before it goes.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// When a person has this draft open in a window, saves what they changed there, so that a send shows and sends
        /// the draft as it is in the window. Returns whether anything was saved. <paramref name="error"/> is what
        /// <see cref="SaveItsWindow"/> says.
        /// </summary>
        public bool TrySaveOpenDraft(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            bool saved = _runner.Run(() =>
            {
                object? item = null;
                object? inWindow = null;
                try
                {
                    item = OpenItem(entryIdHex, storeId);
                    bool savedNow = false;
                    if (IsMailItem(item!) && ReadsSentOrSubmitted(item!) == false)
                    {
                        capturedError = SaveItsWindow(entryIdHex, storeId, ref item, out inWindow, out savedNow);
                    }

                    return savedNow;
                }
                catch (Exception ex) when (IsComCallFailure(ex) && !ComObjects.IsDisconnect(ex))
                {
                    capturedError = ComErrorTokens.With(ComErrorTokens.OpenWindowNotSaved, DescribeComFailure(ex));
                    return false;
                }
                finally
                {
                    Release(inWindow);
                    Release(item);
                }
            });

            error = capturedError;
            return saved;
        }

        /// <summary>
        /// Saves the window that shows <paramref name="item"/> when it holds something unsaved. <paramref name="item"/>
        /// is then opened again, because it still has the mail as it was before. Returns null, or what a send has to
        /// know: <see cref="ComErrorTokens.OpenWindowNotSaved"/>, <see cref="ComErrorTokens.OpenInReadingPane"/> or
        /// <see cref="ComErrorTokens.WindowsNotRead"/>.
        /// </summary>
        /// <param name="inWindow">
        /// The mail in that window, which the caller releases; null when no window shows it.
        /// </param>
        private string? SaveItsWindow(string entryIdHex, string? storeId, ref object? item, out object? inWindow, out bool saved)
        {
            saved = false;
            inWindow = MailInItsWindow(item!, out _, out object? mainWindow, out string? notRead);
            Release(mainWindow);
            if (notRead != null)
            {
                return ComErrorTokens.With(ComErrorTokens.WindowsNotRead, notRead);
            }

            if (mainWindow != null)
            {
                return ComErrorTokens.OpenInReadingPane;
            }

            if (inWindow == null || !OpenDraftWindow.HoldsUnsaved(item!, inWindow))
            {
                return null;
            }

            string? error = OpenDraftWindow.Save(inWindow);
            if (error != null)
            {
                return ComErrorTokens.With(ComErrorTokens.OpenWindowNotSaved, error);
            }

            Release(item);
            item = null;
            item = OpenItem(entryIdHex, storeId);
            saved = true;
            return null;
        }

        /// <summary>
        /// What the send tool needs to know of a draft: what it shows, whether it was sent already, and the account it
        /// goes out from. Changes nothing.
        /// </summary>
        public ComSendableDraftState? TryGetSendableDraftState(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComSendableDraftState? result = _runner.Run<ComSendableDraftState?>(() =>
            {
                object? item = null;
                object? account = null;
                try
                {
                    // Only a failure to open the draft gives ItemNotFound, because the caller then tries the other
                    // stores. What goes wrong later is about a draft that was found.
                    capturedError = OpenMailItem(entryIdHex, storeId, out item);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    bool? isSent = ReadsSentOrSubmitted(item!);
                    if (isSent == null || (isSent == true && ComObjects.TryGetValue(() => (bool)((dynamic)item!).Submitted) != false))
                    {
                        // It waits in the Outbox, or does not say. Nothing else of it is read: a program that touches a
                        // waiting mail can keep it from being sent.
                        return new ComSendableDraftState(
                            entryIdHex, storeId, null, null, null, isSent == true, null, null, Array.Empty<ComRecipientInfo>(), recipientsComplete: false,
                            sentRead: isSent != null);
                    }

                    return ReadToSend(item!, isSent == true, isSent == false && IsInDeletedItems(item!, _namespace!), out account);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(account);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Everything a send shows of a draft and its content hash covers, with the account it goes out from, which the
        /// caller releases. The preview and the send itself both use it. Runs on the STA thread.
        /// </summary>
        private ComSendableDraftState ReadToSend(object item, bool isSent, bool inDeletedItems, out object? account)
        {
            ComDraftInfo info = SnapshotDraft(item);
            object? sender = FindSendingAccount(
                item, info.StoreId, info.StoreDisplayName, out IReadOnlyList<string> others, out string? inFrom, out string? notOpened);
            account = sender;
            return ReadSendable(
                item,
                info,
                isSent,
                sender == null ? null : TryGetString(() => (string?)((dynamic)sender).SmtpAddress),
                inDeletedItems,
                ComDraftDelivery.Read(item, () => NamesOf(sender), TimeZoneInfo.Local),
                others,
                inFrom,
                notOpened);
        }

        /// <summary>The name of the account a draft is for, as Outlook keeps it with the draft (PidLidInternetAccountName).</summary>
        private const string AccountNameSchema = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/8580001F";

        /// <summary>
        /// The account that a mail in this mailbox goes out from, which the caller releases; null when no account
        /// delivers into the mailbox. Of several it is the one the mail itself names: in its <c>SendUsingAccount</c>, or, because
        /// that is empty once a draft is opened again, in the account's name that Outlook keeps with the draft. When it names none
        /// of them, it is Outlook's first. Runs on the STA thread.
        /// </summary>
        /// <param name="others">The addresses of the other ones, when the mail does not say which it is for.</param>
        /// <param name="inFrom">The address of the account the mail names, when that one delivers into another mailbox.</param>
        /// <param name="notOpened">What Outlook answered for an account it did not open, when it can be the one.</param>
        private object? FindSendingAccount(
            object mail,
            string? storeId,
            string? storeDisplayName,
            out IReadOnlyList<string> others,
            out string? inFrom,
            out string? notOpened)
        {
            others = Array.Empty<string>();
            inFrom = null;
            notOpened = null;
            if (storeId == null && storeDisplayName == null)
            {
                return null;
            }

            // Outlook has the account on the mail itself. Among the others it is not looked for: when Outlook does not open it there,
            // only its neighbour is left.
            object? own = TryGetSendUsingAccount(mail);
            if (own != null && AccountsDeliveringInto(storeId, storeDisplayName, new[] { DeliveryStoreOf(own) }, IsOneMailboxesName).Count > 0)
            {
                return own;
            }

            string? TextOrNone(string? text) => string.IsNullOrWhiteSpace(text) ? null : text!.Trim();
            string? address = own == null ? null : TextOrNone(AddressOf(own));
            Release(own);
            List<object> delivering = FindAccountsByDeliveryStore(storeId, storeDisplayName, out notOpened);
            try
            {
                if (delivering.Count == 0)
                {
                    return null;
                }

                string? name = address == null ? TextOrNone(TryGetPropertyString(mail, AccountNameSchema)) : null;
                object? account = name == null ? delivering.Find(a => Same(AddressOf(a), address)) : TheOneCalled(delivering, name);
                if (account == null)
                {
                    account = delivering[0];
                    others = delivering.Skip(1).Select(a => AddressOrName(a) ?? "an account that does not say its address").ToList();
                    inFrom = name == null ? address : delivering.Exists(a => Same(NameOf(a), name)) ? null : AddressOfTheAccount(name);
                }

                delivering.Remove(account);
                return account;
            }
            finally
            {
                delivering.ForEach(Release);
            }
        }

        /// <summary>
        /// The one of these accounts that a stored account name means: the only one with that name, or else the one with that
        /// address. Null when several have the name, or none. A name is free text, and can be the address of another account.
        /// </summary>
        private static object? TheOneCalled(List<object> accounts, string name)
        {
            List<object> called = accounts.FindAll(a => Same(NameOf(a), name));
            return called.Count == 1 ? called[0] : accounts.Find(a => Same(AddressOf(a), name));
        }

        /// <summary>
        /// The address of the account of the profile that goes by this name, and null when none does. When an account did not
        /// open it can be that one, and the name is the answer. Runs on the STA thread.
        /// </summary>
        private string? AddressOfTheAccount(string name)
        {
            try
            {
                object? account = FindAccount(a => Same(NameOf(a), name)) ?? FindAccount(a => Same(AddressOf(a), name));
                string? address = account == null ? null : AddressOrName(account);
                Release(account);
                return address;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return name;
            }
        }

        private static bool Same(string? one, string? other) => one != null && string.Equals(one, other, StringComparison.OrdinalIgnoreCase);

        private static string? AddressOf(object account) => TryGetString(() => (string?)((dynamic)account).SmtpAddress);

        private static string? NameOf(object account) => TryGetString(() => (string?)((dynamic)account).DisplayName);

        private static string? AddressOrName(object account) => AddressOf(account) ?? NameOf(account);

        /// <summary>
        /// Every name and address an account can stand under in the From of its own mail. The address Outlook has for its user can be
        /// another one than the account's, as with an alias.
        /// </summary>
        private static IReadOnlyCollection<string> NamesOf(object? account)
        {
            if (account == null)
            {
                return Array.Empty<string>();
            }

            dynamic mine = account;
            object? user = ComObjects.TryRead(() => (object?)mine.CurrentUser, out object? read) ? read : null;
            ComRecipientInfo? known = user == null ? null : MailRecipients.ReadOne(user);
            string?[] names =
            {
                TryGetString(() => (string?)mine.SmtpAddress),
                TryGetString(() => (string?)mine.DisplayName),
                TryGetString(() => (string?)mine.UserName),
                known?.Name,
                known?.Address,
            };
            Release(user);
            return names.Where(n => !string.IsNullOrWhiteSpace(n)).Select(n => n!.Trim()).ToList();
        }

        /// <summary>
        /// Reads what the mail holds, and which parts Outlook did not give
        /// (<see cref="ComSendableDraftState.UnreadPart"/>).
        /// </summary>
        internal static ComSendableDraftState ReadSendable(
            object item,
            ComDraftInfo info,
            bool isSent,
            string? accountSmtp,
            bool inDeletedItems = false,
            ComDraftDelivery? delivery = null,
            IReadOnlyList<string>? otherAccounts = null,
            string? accountInFrom = null,
            string? accountNotOpened = null)
        {
            // Read here and not taken from SnapshotDraft, which gives a subject that did not read as none. The preview
            // shows the text and the hash covers the HTML, so when one of them did not read, the text counts as unread.
            bool subjectRead = ComObjects.TryRead(() => (string?)((dynamic)item).Subject, out string? subject);
            bool textRead = ComObjects.TryRead(() => (string?)((dynamic)item).Body, out string? body)
                & ComObjects.TryRead(() => (string?)((dynamic)item).HTMLBody, out string? html);
            IReadOnlyList<ComAttachmentInfo> attachments = SnapshotAttachments(item, out bool attachmentsComplete, digests: true);
            return new ComSendableDraftState(
                info.EntryId,
                info.StoreId,
                info.StoreDisplayName,
                info.ParentFolderName,
                subject,
                isSent,
                body,
                accountSmtp,
                info.Recipients,
                attachments,
                SendContentHash.DigestHtml(html),
                info.RecipientsComplete,
                attachmentsComplete,
                subjectRead,
                textRead,
                inDeletedItems,
                delivery,
                otherAccounts,
                accountInFrom,
                html == null ? 0 : StoredBody.OfHtml(html).LinkedPictures,
                accountNotOpened);
        }

        /// <summary>
        /// Why an approved send may not go ahead, from the draft as it reads just before <c>Send()</c>, or null. A
        /// draft that did not read whole is stopped before the hashes are compared: two reads that miss the same
        /// recipient give the same hash, and the mail would still go to that recipient. The hash covers the attachments
        /// and the HTML too, and what the preview warned of (<see cref="SendContentHash.Covering"/>).
        /// </summary>
        /// <param name="ofItsWindow">What <see cref="SaveItsWindow"/> said, when a window did not say which mail it shows.</param>
        internal static string? WhatStopsTheSend(
            ComSendableDraftState now, string expectedContentHash, string? sentOnBehalfOfName, string? ofItsWindow = null)
        {
            string? unread = now.UnreadPart();
            if (unread != null)
            {
                return DraftNotReadWholePrefix + unread;
            }

            bool Covers(bool windowsNotRead) => SendContentHash.Covering(now, sentOnBehalfOfName, windowsNotRead).Contains(expectedContentHash, StringComparer.Ordinal);
            return Covers(ofItsWindow != null) ? null
                : ofItsWindow != null && Covers(false) ? ofItsWindow
                : "ContentChangedSinceToken";
        }

        /// <summary>
        /// The error when no account delivers into the draft's mailbox. What Outlook answered follows when it did not open one of
        /// them.
        /// </summary>
        public const string NoSendingAccountForStore = "NoSendingAccountForStore";

        /// <summary>The error when Outlook did not give the whole draft. The part it did not give follows.</summary>
        public const string DraftNotReadWholePrefix = "DraftNotReadWhole:";

        /// <summary>
        /// The name to write in the draft's <c>SentOnBehalfOfName</c>; null for none, and then the draft keeps its own. A
        /// name is written as the caller spelled it. <c>SentOnBehalfOfName</c> has an effect only with Exchange
        /// and a right to that mailbox, which no live test has, so a test without Outlook holds this.
        /// </summary>
        internal static string? OnBehalfOfToApply(string? requested)
        {
            return string.IsNullOrWhiteSpace(requested) ? null : requested;
        }

        /// <summary>
        /// Sends a draft that the user approved. It all happens in one piece on the STA thread, so that no other call
        /// of this session comes in between. Before the send it saves the window the user has the draft open in, checks
        /// that the draft was not sent, and compares its content with <paramref name="expectedContentHash"/>.
        /// <para>
        /// The sending account is one that delivers into the draft's own mailbox (<see cref="FindSendingAccount"/>),
        /// never one from the caller. It is set and then read back, because Outlook sends from the default account when
        /// setting it failed.
        /// </para>
        /// <para>
        /// Every refusal comes before the send. When <c>Send()</c> itself fails, the error starts with
        /// <see cref="SendCallFailedDraftUnsentPrefix"/> when the draft still reads as unsent, and with
        /// <see cref="SendCallFailedPrefix"/> when nobody can tell. A mail that did not go gets its own From back,
        /// because the person who has it open would send it from what stands there.
        /// </para>
        /// </summary>
        public ComSendResult? TrySendDraft(
            string entryIdHex,
            string? storeId,
            string expectedContentHash,
            string? sentOnBehalfOfName,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            if (string.IsNullOrWhiteSpace(expectedContentHash))
            {
                throw new ArgumentException("Expected content hash must not be blank.", nameof(expectedContentHash));
            }

            string? capturedError = null;
            ComSendResult? result = _runner.Run<ComSendResult?>(() =>
            {
                object? item = null;
                object? inWindow = null;
                object? account = null;
                object? ownAccount = null;
                try
                {
                    item = OpenItem(entryIdHex, storeId);

                    if (!IsMailItem(item!))
                    {
                        capturedError = "NotAMailItem";
                        return null;
                    }

                    bool? isSent = ReadsSentOrSubmitted(item!);
                    if (isSent != false)
                    {
                        capturedError = isSent == true ? "AlreadySent" : DraftNotReadWholePrefix + ComSendableDraftState.WhetherItWasSent;
                        return null;
                    }

                    // What the user typed in the draft's window after approving it counts: the hash then differs, and
                    // the send stops.
                    string? ofItsWindow = SaveItsWindow(entryIdHex, storeId, ref item, out inWindow, out _);
                    if (ofItsWindow != null && !ComErrorTokens.TryRead(ofItsWindow, ComErrorTokens.WindowsNotRead, out _))
                    {
                        capturedError = ofItsWindow;
                        return null;
                    }

                    // Read again just before the send. That a window gave no answer stops only a send of which nobody was told so.
                    ComSendableDraftState now = ReadToSend(item!, isSent: false, IsInDeletedItems(item!, _namespace!), out account);
                    string? accountSmtp = now.ResolvedAccountSmtp;
                    capturedError = account == null || string.IsNullOrWhiteSpace(accountSmtp)
                        ? now.AccountNotOpened == null
                            ? NoSendingAccountForStore
                            : ComErrorTokens.With(NoSendingAccountForStore, now.AccountNotOpened)
                        : WhatStopsTheSend(now, expectedContentHash, sentOnBehalfOfName, ofItsWindow);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    // Send the mail of the window itself. Sending another object of it would leave the window open with
                    // a draft that was sent, and saving that window would put the draft back.
                    object toSend = inWindow ?? item!;
                    string? onBehalfOf = OnBehalfOfToApply(sentOnBehalfOfName);
                    string? ownName = null;
                    if (onBehalfOf != null && !ComObjects.TryRead(() => (string?)((dynamic)toSend).SentOnBehalfOfName ?? string.Empty, out ownName))
                    {
                        // Writing over it would lose it: it could not be put back when Outlook refuses the send.
                        capturedError = DraftNotReadWholePrefix + ComDraftDelivery.NameInFrom;
                        return null;
                    }

                    bool ownAccountRead = ComObjects.TryRead(() => (object?)((dynamic)toSend).SendUsingAccount, out ownAccount);

                    // Read it back: when it did not take, the default account would send.
                    SetSendUsingAccount(toSend, account!);
                    string? readback = null;
                    object? pinned = null;
                    try
                    {
                        pinned = ((dynamic)toSend).SendUsingAccount;
                        if (pinned != null)
                        {
                            readback = TryGetString(() => (string?)((dynamic)pinned!).SmtpAddress);
                        }
                    }
                    finally
                    {
                        Release(pinned);
                    }

                    if (!string.Equals(readback, accountSmtp, StringComparison.OrdinalIgnoreCase))
                    {
                        _ = PutFromBack(toSend, ownAccountRead, ownAccount, null);
                        capturedError = "SendIdentityVerificationFailed";
                        return null;
                    }

                    // Only now that the account is right: a refusal above may not leave this name on the user's draft.
                    if (onBehalfOf != null)
                    {
                        ((dynamic)toSend).SentOnBehalfOfName = onBehalfOf;
                    }

                    // Made before the send, because the draft can no longer be read after it.
                    ComSendResult sendResult = new ComSendResult(
                        now.EntryId,
                        now.StoreDisplayName,
                        accountSmtp!,
                        onBehalfOf ?? now.Delivery.OnBehalfOf,
                        now.Subject,
                        now.Recipients);

                    try
                    {
                        ((dynamic)toSend).Send();
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // When the draft still reads as unsent, Outlook did not hand it on, and the caller can say so.
                        capturedError = ReadsSentOrSubmitted(toSend) != false
                            ? SendCallFailedPrefix + DescribeComFailure(ex)
                            : SendCallFailedDraftUnsentPrefix + DescribeComFailure(ex) + PutFromBack(toSend, ownAccountRead, ownAccount, ownName);
                        return null;
                    }

                    return sendResult;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(ownAccount);
                    Release(account);
                    Release(inWindow);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Gives a mail that was not sent the From it had. A null is a part that was not changed, or that the mail did not
        /// have. Returns nothing when that was done, and otherwise the words to add to the failure.
        /// </summary>
        /// <param name="accountRead">Whether Outlook said which account the mail had.</param>
        private static string PutFromBack(object mail, bool accountRead, object? account, string? onBehalfOf)
        {
            const string NotPutBack = ", and the From of the draft was not put back: ask the user to check it before they send it from its window";
            try
            {
                if (account != null)
                {
                    SetSendUsingAccount(mail, account);
                }

                if (onBehalfOf != null)
                {
                    ((dynamic)mail).SentOnBehalfOfName = onBehalfOf;
                }

                return accountRead ? string.Empty : NotPutBack;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return NotPutBack;
            }
        }

        /// <summary>
        /// The start of the error when <c>Send()</c> failed and the draft reads as sent, or does not read.
        /// </summary>
        public const string SendCallFailedPrefix = "SendCallFailed:";

        /// <summary>The start of the error when <c>Send()</c> failed and the draft still reads as unsent.</summary>
        public const string SendCallFailedDraftUnsentPrefix = "SendCallFailedDraftUnsent:";

        /// <summary>
        /// Whether an item was sent (<c>Sent</c>, also true for a mail that was received) or handed on for sending and
        /// usually waiting in the Outbox (<c>Submitted</c>). Null when it says neither: it is then not sent, because a mail
        /// may not be sent twice, and nobody is told that it went.
        /// </summary>
        private static bool? ReadsSentOrSubmitted(object item)
        {
            try
            {
                dynamic mail = item;
                bool? sent = ComObjects.TryGetValue(() => (bool)mail.Sent);
                bool? submitted = sent == true ? null : ComObjects.TryGetValue(() => (bool)mail.Submitted);
                return sent == true || submitted == true ? true : sent == null || submitted == null ? null : false;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                // Outlook was busy or went away.
                return null;
            }
        }
    }
}
