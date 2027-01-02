// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>Reading one mail, saving its attachments and opening it in Outlook.</summary>
    public sealed partial class MailService
    {
        /// <summary>
        /// Reads one item, by the id of a hit of search or thread or by an EntryID. A hit of the index is looked up in
        /// Outlook when it is first read, and its EntryID is kept as long as the server runs.
        /// </summary>
        public ReadOutcome Read(
            string id,
            int maxBodyChars = BodyCharsDefault,
            bool includeHeaders = false,
            int bodyOffset = 0,
            bool includeHtml = false,
            int maxHtmlChars = HtmlCharsDefault)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required.", nameof(id));
            }

            maxBodyChars = Math.Clamp(maxBodyChars, 0, BodyCharsCap);
            maxHtmlChars = Math.Clamp(maxHtmlChars, 0, BodyCharsCap);
            if (bodyOffset < 0)
            {
                bodyOffset = 0;
            }

            (string entryId, string? storeId, string? locatedVia, long locateMs, string? hitId) = ResolveToEntryId(id);

            // A read that goes on further into the body takes it from the cache and does not fetch it from Outlook
            // again. A read from the start always asks Outlook, and so does one of the HTML, so that the text beside it
            // is of the same moment.
            string cachedBody = string.Empty;
            string cachedOrigin = "none";
            bool haveCachedBody = bodyOffset > 0 && !includeHtml && _bodies.TryGet(entryId, out cachedBody, out cachedOrigin);

            long changesBefore = _bodies.Changes;
            ComItemDetail detail = _gateway.Run(s =>
            {
                ComItemDetail? d = s.TryReadItem(entryId, storeId, includeHeaders, includeBody: !haveCachedBody, out string? error, includeHtml);
                if (ShouldSearchOtherStores(storeId, d != null, error))
                {
                    // An EntryID without a known mailbox: try each one, and only while the item does not open. One that
                    // opened but could not be read would fail in the same way again.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        d = s.TryReadItem(entryId, store.StoreId, includeHeaders, includeBody: !haveCachedBody, out error, includeHtml);
                        if (!KeepSearchingStores(d != null, error))
                        {
                            break;
                        }
                    }
                }

                return d ?? throw new InvalidOperationException("The mail could not be opened. It may have been moved or deleted: search "
                    + "for it again. If Outlook does not answer, outlook_health says why. (Outlook: " + (error ?? "unknown") + ")."
                    + (error == ItemNotFoundToken ? DescribeUnopenedForNotFound(LastKnownStoreListing(), "item") : string.Empty));
            });

            string fullBody;
            string bodyOrigin;
            if (haveCachedBody)
            {
                fullBody = cachedBody;
                bodyOrigin = cachedOrigin;
            }
            else
            {
                fullBody = detail.Body;
                bodyOrigin = detail.BodyOrigin;
                foreach (string key in new[] { detail.EntryId, entryId })
                {
                    if (bodyOrigin == ComItemDetail.BodyUnreadable)
                    {
                        _bodies.Invalidate(key);
                    }
                    else
                    {
                        _bodies.Put(key, fullBody, bodyOrigin, changesBefore);
                    }
                }
            }

            (int windowStart, string window, bool moreBeyondWindow) = ComputeBodyWindow(fullBody, bodyOffset, maxBodyChars);

            string? headers = detail.Headers;
            bool? headersTruncated = null;
            if (headers != null)
            {
                headersTruncated = headers.Length > HeaderCharsCap;
                headers = TextCut.Start(headers, HeaderCharsCap);
            }

            // The start of the HTML and no paging: it is for looking at how the mail is built.
            string? bodyHtml = null;
            long? bodyHtmlTotalChars = null;
            bool? bodyHtmlTruncated = null;
            if (detail.HtmlBody is string html)
            {
                bodyHtmlTotalChars = html.Length;
                bodyHtmlTruncated = html.Length > maxHtmlChars;
                bodyHtml = TextCut.Start(html, maxHtmlChars);
            }

            return new ReadOutcome
            {
                Id = hitId,
                EntryId = detail.EntryId,
                Store = detail.StoreDisplayName,
                StoreId = OutlookIds.StoreIdOfEntryId(detail.FolderEntryId ?? detail.EntryId),
                Folder = DescribeReadFolder(detail.FolderPath, detail.StoreDisplayName),
                FolderId = OutlookIds.FolderIdFromEntryId(detail.FolderEntryId),
                Subject = detail.Subject,
                FromName = detail.SenderName,
                FromAddress = detail.SenderAddress,
                SentBy = detail.SentBy,
                ReceivedUtc = detail.ReceivedTime,
                SentUtc = detail.SentTime,
                Recipients = CapRecipients(detail.Recipients, out _, out _),
                RecipientsTruncated = detail.RecipientsComplete ? (bool?)null : true,
                RecipientsTotal = detail.RecipientsTotal,
                Body = window,
                BodyOffset = windowStart > 0 || bodyOffset > 0 || moreBeyondWindow ? windowStart : (int?)null,
                BodyTotalChars = fullBody.Length,
                BodyTruncated = moreBeyondWindow,
                BodyOrigin = bodyOrigin,
                BodyHtml = bodyHtml,
                BodyHtmlTotalChars = bodyHtmlTotalChars,
                BodyHtmlTruncated = bodyHtmlTruncated,
                SizeBytes = detail.SizeBytes,
                IsRead = detail.IsRead,
                ConversationId = detail.ConversationId,
                InternetMessageId = detail.InternetMessageId,
                Headers = headers,
                HeadersTruncated = headersTruncated,
                Attachments = CapAttachments(detail.Attachments, out _, out _),
                AttachmentsTruncated = detail.AttachmentsComplete ? (bool?)null : true,
                AttachmentsTotal = detail.AttachmentsTotal,
                Advice = ReadAdvice(detail, bodyOrigin, includeHtml),
                LocatedVia = locatedVia,
                LocateMs = locateMs > 0 ? locateMs : (long?)null,
            };
        }

        /// <summary>
        /// What to do instead where this is no mail, or what of it Outlook did not give; null when there is nothing to
        /// say.
        /// </summary>
        private static string? ReadAdvice(ComItemDetail detail, string bodyOrigin, bool includeHtml)
        {
            if (detail.ItemClass == OutlookComSession.ContactWork.OlContact || detail.ItemClass == OutlookComSession.ContactWork.OlDistributionList)
            {
                return "This is a contact, not a mail: read_contacts gives its fields.";
            }

            if (bodyOrigin == ComItemDetail.BodyUnreadable)
            {
                return "Outlook did not give the text of this mail, so it can have text that is not in this answer. Read it again; "
                    + "open_in_outlook shows it in Outlook.";
            }

            return includeHtml && detail.HtmlBody == null ? "Outlook gave no HTML for this item, so there is no bodyHtml. Its text is in body." : null;
        }

        /// <summary>
        /// The folder a read names: the names from the top of its mailbox down, joined by <c>/</c> as the other tools
        /// do, from Outlook's <c>\\Store\Inbox\Projects</c>. Null when Outlook gave no path.
        /// </summary>
        public static string? DescribeReadFolder(string? outlookFolderPath, string? storeDisplayName)
        {
            return outlookFolderPath == null
                ? null
                : OutlookComSession.ToStoreRelativeFolderPath(outlookFolderPath, storeDisplayName);
        }

        /// <summary>
        /// Saves one attachment to disk and gives its full path. It goes into OutlookAI's download folder or a folder
        /// inside it, and nowhere else (<see cref="AttachmentFileWriter"/>).
        /// </summary>
        /// <param name="targetDirectory">Null is the download folder; a relative path is a folder inside it; a full
        /// path has to lead into it. Anything else is refused with <see cref="AttachmentFolderRefusedException"/>
        /// before Outlook is asked.</param>
        public SaveAttachmentOutcome SaveAttachment(string id, int attachmentIndex, string? targetDirectory = null)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required.", nameof(id));
            }

            if (attachmentIndex < 1)
            {
                throw new ArgumentException("attachment_index is 1-based.", nameof(attachmentIndex));
            }

            // The folder is checked here before Outlook is started, again by the COM host, and by the writer right
            // before it writes. What is passed on is the folder as it was asked: the final path of a download folder on
            // a network share would be refused.
            AttachmentFileWriter.CheckFolder(targetDirectory);

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            (string path, long size) = _gateway.Run(s =>
            {
                string? saved = s.TrySaveAttachment(
                    entryId, storeId, attachmentIndex, targetDirectory, out long sizeBytes, out string? left, out string? error);
                if (ShouldSearchOtherStores(storeId, saved != null, error))
                {
                    // Only while the item does not open. After that this writes to disk: an attachment number that does
                    // not exist or a save that fails would be repeated in every mailbox, and could leave a file each
                    // time.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        saved = s.TrySaveAttachment(
                            entryId, store.StoreId, attachmentIndex, targetDirectory, out sizeBytes, out left, out error);
                        if (!KeepSearchingStores(saved != null, error))
                        {
                            break;
                        }
                    }
                }

                if (saved == null)
                {
                    throw BuildAttachmentSaveFailure(error, left);
                }

                return (saved, sizeBytes);
            });

            // When the line for the audit log cannot be written, the call fails, and its message names the file that
            // was saved.
            try
            {
                Audit.AuditLog.Append(
                    "save_attachment",
                    ("entryId", entryId),
                    ("path", PathForTheLog(path)),
                    ("bytes", size.ToString(CultureInfo.InvariantCulture)));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "Attachment was saved to '" + path + "' but the audit line could not be written: " + ex.Message, ex);
            }

            return new SaveAttachmentOutcome
            {
                Id = hitId,
                EntryId = entryId,
                AttachmentIndex = attachmentIndex,
                FileName = Path.GetFileName(path),
                SavedPath = path,
                SizeBytes = size,
            };
        }

        /// <summary>
        /// The path of a saved file as the audit log holds it. Outlook and other mail programs name the file of an
        /// attached mail after its subject, which the log never holds, so of such a file it has the folder and the
        /// kind, <c>*.msg</c>. The time and size in the line tell which file it is.
        /// </summary>
        internal static string PathForTheLog(string savedPath)
        {
            string ending = Path.GetExtension(savedPath);
            bool isMail = string.Equals(ending, ".msg", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ending, ".eml", StringComparison.OrdinalIgnoreCase);
            return isMail ? Path.Combine(Path.GetDirectoryName(savedPath)!, "*" + ending) : savedPath;
        }

        /// <summary>
        /// What save_attachment answers when the write failed, and what may be on the disk. A <c>SaveAsFile</c> that
        /// fails half way leaves what it had written, under a name the caller does not know because a number is added
        /// when the name is taken. The writer looks for that file, and the answer names it.
        /// </summary>
        private static Exception BuildAttachmentSaveFailure(string? comError, string? leftPath)
        {
            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.SaveFolderRefused, out string refusal))
            {
                // Refused before anything was written.
                return new AttachmentFolderRefusedException(refusal);
            }

            if (leftPath == null)
            {
                bool askedForWhatIsNotThere =
                    string.Equals(comError, Com.ComErrorTokens.ItemNotFound, StringComparison.Ordinal)
                    || (comError != null && comError.StartsWith("AttachmentIndexOutOfRange", StringComparison.Ordinal));
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The attachment could not be saved (" + (comError ?? "unknown") + "). Nothing was written to disk."
                    + (askedForWhatIsNotThere ? " Re-run read for a current attachment list, or re-run search for a fresh id." : string.Empty));
            }

            return new OperationOutcomeException(
                Com.MutationOutcome.Unknown,
                "The attachment save failed (" + (comError ?? "unknown") + "). A PARTIAL OR COMPLETE FILE MAY EXIST at "
                + leftPath
                + " - check it before retrying, and delete it if it is truncated. Retrying writes to a NEW name rather "
                + "than replacing it, because this tool never overwrites.");
        }

        /// <summary>Opens a mail in a window of its own in Outlook, by the id of a hit or an EntryID.</summary>
        public OpenInOutlookOutcome OpenInOutlook(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required.", nameof(id));
            }

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            ComOpenResult displayed = _gateway.Run(s =>
            {
                ComOpenResult? d = s.TryDisplayItem(entryId, storeId, out string? error);
                if (ShouldSearchOtherStores(storeId, d != null, error))
                {
                    // Only while the item does not open. Display puts a window on the screen and can mark the mail as
                    // read, and a repeat would do that once for every mailbox.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        d = s.TryDisplayItem(entryId, store.StoreId, out error);
                        if (!KeepSearchingStores(d != null, error))
                        {
                            break;
                        }
                    }
                }

                return d ?? throw BuildDisplayFailure(error);
            });

            // It changes no mail, so the call goes through also when the log cannot be written.
            try
            {
                Audit.AuditLog.Append("open_in_outlook", ("entryId", displayed.EntryId));
            }
            catch (InvalidOperationException)
            {
            }

            return new OpenInOutlookOutcome
            {
                Id = hitId,
                EntryId = displayed.EntryId,
                Subject = displayed.Subject,
                Displayed = true,
            };
        }

        /// <summary>
        /// What open_in_outlook answers when it failed. <c>Display()</c> is its last step, so after a failure there the
        /// window can be on the screen and the mail marked as read.
        /// </summary>
        private static Exception BuildDisplayFailure(string? comError)
        {
            if (string.Equals(comError, Com.ComErrorTokens.ItemNotFound, StringComparison.Ordinal))
            {
                // Nothing was opened, so nothing was shown or marked as read.
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The item could not be opened, so nothing was displayed. Re-run search - it may have moved "
                    + "(EntryIDs change on moves).");
            }

            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotStarted, out string earlyFailure))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Outlook failed while the item was opened (" + earlyFailure + "), so nothing was displayed and nothing was marked as "
                    + "read. Call again when Outlook responds (see outlook_health).");
            }

            return new OperationOutcomeException(
                Com.MutationOutcome.Unknown,
                "Displaying the item failed (" + (comError ?? "unknown") + "). IT MAY STILL HAVE OPENED on the user's "
                + "screen and been MARKED READ - Display is the last step, so a failure reported here can follow it. "
                + "Ask the user what they can see rather than opening it again.");
        }

        /// <summary>
        /// The recipients for an answer, at most <see cref="RecipientsCap"/>. Only the answer is cut: sending and its
        /// checks use all of them.
        /// </summary>
        public static IReadOnlyList<RecipientView> CapRecipients(
            IReadOnlyList<ComRecipientInfo> recipients, out int total, out bool truncated)
        {
            if (recipients == null)
            {
                throw new ArgumentNullException(nameof(recipients));
            }

            total = recipients.Count;
            truncated = total > RecipientsCap;
            return recipients
                .Take(truncated ? RecipientsCap : total)
                .Select(r => new RecipientView { Kind = r.Kind, Name = r.Name, Address = r.Address })
                .ToList();
        }

        /// <summary>
        /// The part of a body that a read gives: at most <paramref name="maxChars"/> characters from
        /// <paramref name="offset"/>, and whether more comes after it. It begins before an emoji that the offset is in the
        /// middle of, and ends before one that does not fit whole, except when it would then be empty: the next part begins
        /// where this one ended, and has to get past it.
        /// </summary>
        public static (int Start, string Window, bool MoreBeyondWindow) ComputeBodyWindow(string fullBody, int offset, int maxChars)
        {
            if (fullBody == null)
            {
                throw new ArgumentNullException(nameof(fullBody));
            }

            if (offset > 0 && offset < fullBody.Length && char.IsSurrogatePair(fullBody, offset - 1))
            {
                offset--;
            }

            // An offset past the end counts as the end, and a negative length as 0.
            PageWindow window = PageWindow.Of(fullBody.Length, offset, maxChars);

            // With two more than asked, which an emoji at the end can need.
            string rest = fullBody.Substring(window.Start, Math.Min(window.Count + 2, fullBody.Length - window.Start));
            string text = TextCut.Start(rest, window.Count);
            if (text.Length == 0 && window.Count > 0)
            {
                text = TextCut.Start(rest, 2);
            }

            return (window.Start, text, window.Start + text.Length < fullBody.Length);
        }

        /// <summary>
        /// The attachments for an answer, at most <see cref="AttachmentsCap"/>. Each keeps its number, so those that
        /// are left out can still be saved.
        /// </summary>
        public static IReadOnlyList<AttachmentView> CapAttachments(
            IReadOnlyList<ComAttachmentInfo> attachments, out int total, out bool truncated)
        {
            if (attachments == null)
            {
                throw new ArgumentNullException(nameof(attachments));
            }

            total = attachments.Count;
            truncated = total > AttachmentsCap;
            return attachments
                .Take(truncated ? AttachmentsCap : total)
                .Select(a => new AttachmentView { Index = a.Index, FileName = a.FileName, SizeBytes = a.SizeBytes })
                .ToList();
        }
    }
}
