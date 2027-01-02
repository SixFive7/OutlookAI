// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // Sending a draft, and everything that is looked at before it goes.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// When a person has this draft open in a window, saves what they changed there, so that a send shows and sends
        /// the draft as it is in the window. Returns whether anything was saved.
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
                    if (IsMailItem(item!) && !ReadsSentOrSubmitted(item!))
                    {
                        capturedError = SaveItsWindow(entryIdHex, storeId, ref item, out inWindow, out savedNow);
                    }

                    return savedNow;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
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
        /// is then opened again, because it still has the mail as it was before. Returns why Outlook did not save it,
        /// or null.
        /// </summary>
        /// <param name="inWindow">
        /// The mail in that window, which the caller releases; null when no window shows it.
        /// </param>
        private string? SaveItsWindow(string entryIdHex, string? storeId, ref object? item, out object? inWindow, out bool saved)
        {
            saved = false;
            inWindow = OpenDraftWindow.MailIn(_application!, item!, out _, out object? mainWindow);
            Release(mainWindow);
            if (inWindow == null || !OpenDraftWindow.HoldsUnsaved(item!, inWindow))
            {
                return null;
            }

            string? error = OpenDraftWindow.Save(inWindow);
            if (error != null)
            {
                return error;
            }

            Release(item);
            item = null;
            item = OpenItem(entryIdHex, storeId);
            saved = true;
            return null;
        }

        /// <summary>
        /// What the send tool needs to know of a draft: what it shows, whether it was sent already, and the account
        /// that delivers into its mailbox. Changes nothing.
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

                    ComDraftInfo info = SnapshotDraft(item!);
                    bool isSent = ReadsSentOrSubmitted(item!);

                    string? accountSmtp = null;
                    if (info.StoreId != null || info.StoreDisplayName != null)
                    {
                        account = FindAccountByDeliveryStore(info.StoreId, info.StoreDisplayName);
                        if (account != null)
                        {
                            accountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                        }
                    }

                    return ReadSendable(item!, info, isSent, accountSmtp, !isSent && IsInDeletedItems(item!, _namespace!));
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
        /// Reads what a send shows and what its content hash covers, and which parts Outlook did not give
        /// (<see cref="ComSendableDraftState.UnreadPart"/>). The preview and the send itself both use it.
        /// </summary>
        internal static ComSendableDraftState ReadSendable(
            object item, ComDraftInfo info, bool isSent, string? accountSmtp, bool inDeletedItems = false)
        {
            // Read here and not taken from SnapshotDraft, which gives a subject that did not read as none. The preview
            // shows the text and the hash covers the HTML, so when one of them did not read, the text counts as unread.
            bool subjectRead = ComObjects.TryRead(() => (string?)((dynamic)item).Subject, out string? subject);
            bool textRead = ComObjects.TryRead(() => (string?)((dynamic)item).Body, out string? body)
                & ComObjects.TryRead(() => (string?)((dynamic)item).HTMLBody, out string? html);
            IReadOnlyList<ComAttachmentInfo> attachments = SnapshotAttachments(item, out bool attachmentsComplete);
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
                inDeletedItems);
        }

        /// <summary>
        /// Why an approved send may not go ahead, from the draft as it reads just before <c>Send()</c>, or null. A
        /// draft that did not read whole is stopped before the hashes are compared: two reads that miss the same
        /// recipient give the same hash, and the mail would still go to that recipient. The hash covers the attachments
        /// and the HTML too.
        /// </summary>
        internal static string? WhatStopsTheSend(ComSendableDraftState now, string expectedContentHash, string? sentOnBehalfOfName)
        {
            string? unread = now.UnreadPart();
            if (unread != null)
            {
                return DraftNotReadWholePrefix + unread;
            }

            string currentHash = SendContentHash.Compute(
                now.Subject, now.Recipients, now.BodyText, sentOnBehalfOfName, now.Attachments, now.BodyHtmlDigest);
            return string.Equals(currentHash, expectedContentHash, StringComparison.Ordinal) ? null : "ContentChangedSinceToken";
        }

        /// <summary>The error when Outlook did not give the whole draft. The part it did not give follows.</summary>
        public const string DraftNotReadWholePrefix = "DraftNotReadWhole:";

        /// <summary>
        /// The name to write in the draft's <c>SentOnBehalfOfName</c>, and to report as the one sent for; null for
        /// none. A name is written as the caller spelled it. <c>SentOnBehalfOfName</c> has an effect only with Exchange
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
        /// The sending account is the one that delivers into the draft's own mailbox, never one from the caller. It is
        /// set and then read back, because Outlook sends from the default account when setting it failed.
        /// </para>
        /// <para>
        /// Every refusal comes before the send. When <c>Send()</c> itself fails, the error starts with
        /// <see cref="SendCallFailedDraftUnsentPrefix"/> when the draft still reads as unsent, and with
        /// <see cref="SendCallFailedPrefix"/> when nobody can tell.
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
                try
                {
                    item = OpenItem(entryIdHex, storeId);

                    if (!IsMailItem(item!))
                    {
                        capturedError = "NotAMailItem";
                        return null;
                    }

                    if (ReadsSentOrSubmitted(item!))
                    {
                        capturedError = "AlreadySent";
                        return null;
                    }

                    // What the user typed in the draft's window after approving it counts: the hash then differs, and
                    // the send stops.
                    string? notSaved = SaveItsWindow(entryIdHex, storeId, ref item, out inWindow, out _);
                    if (notSaved != null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.OpenWindowNotSaved, notSaved);
                        return null;
                    }

                    // Read again just before the send.
                    ComDraftInfo info = SnapshotDraft(item!);
                    ComSendableDraftState now = ReadSendable(item!, info, isSent: false, accountSmtp: null);
                    capturedError = WhatStopsTheSend(now, expectedContentHash, sentOnBehalfOfName);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    account = FindAccountByDeliveryStore(info.StoreId, info.StoreDisplayName);
                    if (account == null)
                    {
                        capturedError = "NoSendingAccountForStore";
                        return null;
                    }

                    string? accountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                    if (string.IsNullOrWhiteSpace(accountSmtp))
                    {
                        capturedError = "NoSendingAccountForStore";
                        return null;
                    }

                    // Send the mail of the window itself. Sending another object of it would leave the window open with
                    // a draft that was sent, and saving that window would put the draft back.
                    object toSend = inWindow ?? item!;

                    // Read it back: when it did not take, the default account would send.
                    SetSendUsingAccount(toSend, account);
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
                        capturedError = "SendIdentityVerificationFailed";
                        return null;
                    }

                    // Only now that the account is right: a refusal above may not leave this name on the user's draft.
                    string? onBehalfOf = OnBehalfOfToApply(sentOnBehalfOfName);
                    if (onBehalfOf != null)
                    {
                        ((dynamic)toSend).SentOnBehalfOfName = onBehalfOf;
                    }

                    // Made before the send, because the draft can no longer be read after it.
                    ComSendResult sendResult = new ComSendResult(
                        info.EntryId,
                        info.StoreDisplayName,
                        accountSmtp!,
                        onBehalfOf,
                        now.Subject,
                        now.Recipients);

                    try
                    {
                        ((dynamic)toSend).Send();
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // When the draft still reads as unsent, Outlook did not hand it on, and the caller can say so.
                        capturedError = (ReadsSentOrSubmitted(toSend) ? SendCallFailedPrefix : SendCallFailedDraftUnsentPrefix)
                            + DescribeComFailure(ex);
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
                    Release(account);
                    Release(inWindow);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The start of the error when <c>Send()</c> failed and the draft reads as sent, or does not read.
        /// </summary>
        public const string SendCallFailedPrefix = "SendCallFailed:";

        /// <summary>The start of the error when <c>Send()</c> failed and the draft still reads as unsent.</summary>
        public const string SendCallFailedDraftUnsentPrefix = "SendCallFailedDraftUnsent:";

        /// <summary>
        /// Whether an item was sent (<c>Sent</c>, also true for a mail that was received) or handed on for sending and
        /// usually waiting in the Outbox (<c>Submitted</c>). One that does not read counts as sent, because a mail may
        /// not be sent twice.
        /// </summary>
        private static bool ReadsSentOrSubmitted(object item)
        {
            try
            {
                dynamic mail = item;
                return (bool)mail.Sent || (bool)mail.Submitted;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return true;
            }
        }
    }
}
