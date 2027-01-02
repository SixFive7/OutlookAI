// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // One mail: opening it, reading it, its attachments, and what is stored of a draft.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// Opens an item by its EntryID and returns its subject and times. Returns null when it does not open, with the
        /// kind of failure and its HRESULT in <paramref name="error"/> and nothing of any mail.
        /// </summary>
        public ComOpenResult? TryOpenItem(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComOpenResult? result = _runner.Run<ComOpenResult?>(() =>
            {
                object? itemObject = null;
                try
                {
                    itemObject = OpenItem(entryIdHex, storeId);
                    return Snapshot(itemObject);
                }
                catch (Exception ex) when (IsRefusal(ex) || ex is InvalidOperationException)
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        private static ComOpenResult Snapshot(object? itemObject)
        {
            if (itemObject == null)
            {
                throw new InvalidOperationException("GetItemFromID returned null.");
            }

            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            string? subject = TryGetString(() => (string?)item.Subject);
            DateTime? received = ReceivedUtc(itemObject);
            int? itemClass = ComObjects.TryGetValue(() => (int)item.Class);
            return new ComOpenResult(entryId, subject, received, itemClass);
        }

        /// <summary>
        /// A moment; null when Outlook refuses it, and for 4501-01-01, by which Outlook means "none".
        /// </summary>
        private static DateTime? TryGetDateTime(Func<DateTime> getter)
        {
            return ComObjects.TryRead(getter, out DateTime value) && value.Year < 4500 ? value : (DateTime?)null;
        }

        /// <summary>
        /// Reads one item: its whole plain text (made from the HTML when Outlook has none), its recipients with their
        /// addresses, its attachments and, on request, its transport headers. MailService cuts the text into pages and
        /// keeps it, so a caller that has it already passes <paramref name="includeBody"/> false. Returns null on
        /// failure, with a reason that holds nothing of the mail.
        /// </summary>
        public ComItemDetail? TryReadItem(string entryIdHex, string? storeId, bool includeHeaders, bool includeBody, out string? error, bool includeHtml = false)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComItemDetail? result = _runner.Run<ComItemDetail?>(() =>
            {
                object? itemObject = null;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out itemObject, anyClass: true);
                    return capturedError == null ? SnapshotDetail(itemObject!, includeHeaders, includeBody, includeHtml) : null;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// What <c>read</c> shows of an item. Of its recipients and its attachments no more are opened than the answer names: each
        /// costs Outlook several questions, and a mail can go to many hundreds.
        /// </summary>
        internal static ComItemDetail SnapshotDetail(object itemObject, bool includeHeaders, bool includeBody, bool includeHtml = false)
        {
            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            int? itemClass = ComObjects.TryGetValue(() => (int)item.Class);
            string? subject = TryGetString(() => (string?)item.Subject);
            DateTime? received = ReceivedUtc(itemObject);
            DateTime? sent = MomentOf(itemObject, SubmitTimeProperty, () => (DateTime)item.SentOn);
            ComRecipientInfo from = ReadFrom(itemObject, out string? sentBy);
            string? conversationId = TryGetNonEmptyString(() => (string?)item.ConversationID);
            bool? isRead = ComObjects.TryGetValue(() => !(bool)item.UnRead);
            long? size = ComObjects.TryGetValue(() => (int)item.Size);

            string bodyOrigin = "none";
            string body = includeBody ? ReadText(itemObject, out bodyOrigin) : string.Empty;

            // On request only: the plain text does not show where a signature starts or a quote begins.
            string? htmlBody = includeHtml && ComObjects.TryRead(() => (string?)item.HTMLBody, out string? markup) ? markup ?? string.Empty : null;

            List<ComRecipientInfo> recipients = MailRecipients.Read(
                itemObject, Services.MailService.RecipientsCap, out bool recipientsComplete, out _, out int? recipientsTotal);
            IReadOnlyList<ComAttachmentInfo> attachmentInfos = SnapshotAttachments(
                itemObject, out bool attachmentsComplete, out int? attachmentsTotal, Services.MailService.AttachmentsCap);

            string? folderPath = null;
            string? folderEntryId = null;
            string? storeName = null;
            object? parent = null;
            object? parentStore = null;
            try
            {
                parent = item.Parent;
                if (parent != null)
                {
                    folderPath = TryGetString(() => (string?)((dynamic)parent).FolderPath);
                    folderEntryId = TryReadFolderEntryId(parent);
                    parentStore = ((dynamic)parent).Store;
                    if (parentStore != null)
                    {
                        storeName = TryGetString(() => (string?)((dynamic)parentStore).DisplayName);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(parentStore);
                Release(parent);
            }

            string? internetMessageId = TryGetPropertyString(item, "http://schemas.microsoft.com/mapi/proptag/0x1035001F");
            string? headers = includeHeaders
                ? TryGetPropertyString(item, "http://schemas.microsoft.com/mapi/proptag/0x007D001F")
                : null;

            return new ComItemDetail(
                entryId,
                storeName,
                folderPath,
                itemClass,
                subject,
                from.Name,
                from.Address,
                received,
                sent,
                recipients,
                body,
                bodyOrigin,
                attachmentInfos,
                size,
                isRead,
                conversationId,
                internetMessageId,
                headers,
                htmlBody,
                folderEntryId,
                recipientsComplete,
                attachmentsComplete,
                recipientsTotal,
                attachmentsTotal,
                sentBy);
        }

        /// <summary>An attachment that is a path to a file elsewhere, by its number in <c>Attachment.Type</c>.</summary>
        private const int OlByReference = 4;

        /// <summary>From and then Sender, each by its name, its address and its SMTP address.</summary>
        private static readonly object[] FromAndSenderProperties =
        {
            FromNameColumn, FromOwnAddressColumn, FromAddressColumn, SenderNameColumn, SenderOwnAddressColumn, SenderAddressColumn,
        };

        /// <summary>
        /// Who a mail is from: its From, as the index has it. <paramref name="sentBy"/> is its Sender when that is somebody
        /// else, who sent it for them.
        /// </summary>
        private static ComRecipientInfo ReadFrom(object item, out string? sentBy)
        {
            string?[] given = new string?[FromAndSenderProperties.Length];
            object? accessor = null;
            try
            {
                accessor = ((dynamic)item).PropertyAccessor;
                Array values = (Array)((dynamic)accessor!).GetProperties(FromAndSenderProperties);
                given = values.Length == given.Length ? values.Cast<object?>().Select(v => v is string { Length: > 0 } text ? text : null).ToArray() : given;
            }
            catch (Exception ex) when (IsRefusal(ex) && !ComObjects.IsBusy(ex))
            {
            }
            finally
            {
                Release(accessor);
            }

            // For somebody in Exchange the address is an X.500 name and no mail address, so the SMTP address goes first.
            return FromOf(
                (given[0], given[2] ?? given[1]),
                (given[3] ?? TryGetString(() => (string?)((dynamic)item).SenderName), given[5] ?? given[4] ?? TryGetString(() => (string?)((dynamic)item).SenderEmailAddress)),
                out sentBy);
        }

        /// <summary>
        /// From, with what only Sender says where the two are one person. They are when they have one mail address, or one name
        /// where not both have such an address. Pure.
        /// </summary>
        private static ComRecipientInfo FromOf((string? Name, string? Address) from, (string? Name, string? Address) sender, out string? sentBy)
        {
            bool byAddress = MailRecipients.IsSmtpAddress(from.Address) && MailRecipients.IsSmtpAddress(sender.Address);
            bool isOne = (from.Name ?? from.Address) == null || (sender.Name ?? sender.Address) == null
                || string.Equals(byAddress ? from.Address : from.Name, byAddress ? sender.Address : sender.Name, StringComparison.OrdinalIgnoreCase);
            sentBy = isOne ? null : ComDraftDelivery.Written(new ComRecipientInfo("sender", sender.Name, sender.Address));
            return isOne
                ? new ComRecipientInfo("from", from.Name ?? sender.Name, MailRecipients.IsSmtpAddress(from.Address) ? from.Address : sender.Address ?? from.Address)
                : new ComRecipientInfo("from", from.Name, from.Address);
        }

        /// <summary>
        /// An item's plain text. Outlook gives it in Body, also of an HTML mail. Where that is empty, it is made from the HTML.
        /// <paramref name="origin"/> is <see cref="ComItemDetail.BodyOrigin"/>.
        /// </summary>
        private static string ReadText(object item, out string origin)
        {
            bool read = ComObjects.TryRead(() => (string?)((dynamic)item).Body, out string? text);
            if (!string.IsNullOrEmpty(text))
            {
                origin = "text";
                return text!;
            }

            // A mail always has HTML to ask for. A contact or an appointment has none, and is without text when it has no Body.
            bool htmlRead = ComObjects.TryRead(() => (string?)((dynamic)item).HTMLBody, out string? html);
            origin = !string.IsNullOrEmpty(html) ? "html-converted"
                : read && (htmlRead || !IsMailItem(item)) ? "none"
                : ComItemDetail.BodyUnreadable;
            return string.IsNullOrEmpty(html) ? string.Empty : HtmlToText.Convert(html);
        }

        /// <summary>When a mail came in, in UTC; null for one that never did.</summary>
        private static DateTime? ReceivedUtc(object item) => MomentOf(item, DeliveryTimeColumn, () => (DateTime)((dynamic)item).ReceivedTime);

        /// <summary>
        /// A moment of an opened item in UTC, from the MAPI property. Outlook's own properties give local time, in
        /// which one hour comes twice when summer time ends, so <paramref name="onTheClock"/> is asked only when the
        /// item does not have the property.
        /// </summary>
        private static DateTime? MomentOf(object item, string property, Func<DateTime> onTheClock)
        {
            return ComDateValue.FromTableValue(TryGetProperty(item, property)) ?? ComDateValue.FromItemValue(TryGetDateTime(onTheClock));
        }

        /// <summary>
        /// Saves one attachment (counted from 1) in <paramref name="targetDirectory"/>, which is made when it does not
        /// exist and has to be OutlookAI's download folder or a folder inside it. An existing file is not overwritten:
        /// the new one gets a number behind its name. Returns the path of the saved file.
        /// <see cref="Services.AttachmentFileWriter"/> writes it.
        /// </summary>
        /// <param name="targetDirectory">
        /// The folder as the caller asked for it; null for the download folder itself. Do not resolve it first: a
        /// network share is refused when a caller asks for one, and the download folder itself may stand on one.
        /// </param>
        /// <param name="leftPath">
        /// The file that a <c>SaveAsFile</c> that failed halfway left behind; null when there is none. The caller
        /// cannot work out its name, because of the number.
        /// </param>
        public string? TrySaveAttachment(
            string entryIdHex,
            string? storeId,
            int attachmentIndex,
            string? targetDirectory,
            out long sizeBytes,
            out string? leftPath,
            out string? error)
        {
            EnsureNotDisposed();
            leftPath = null;
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            // The caller checks the folder too, but this is the process that writes. Done before Outlook is asked
            // anything, so a refused folder opens no item.
            try
            {
                Services.AttachmentFileWriter.CheckFolder(targetDirectory);
            }
            catch (Services.AttachmentFolderRefusedException refused)
            {
                sizeBytes = 0;
                error = ComErrorTokens.With(ComErrorTokens.SaveFolderRefused, refused.Message);
                return null;
            }

            long size = 0;
            string? left = null;
            string? failure = null;
            string? path = _runner.Run(() => SaveAttachment(_namespace!, entryIdHex, storeId, attachmentIndex, targetDirectory, out size, out left, out failure));
            sizeBytes = size;
            leftPath = left;
            error = failure;
            return path;
        }

        /// <summary>The same over Outlook's session, without the check of the folder. Runs on the STA thread.</summary>
        internal static string? SaveAttachment(
            object session, string entryIdHex, string? storeId, int attachmentIndex, string? targetDirectory, out long sizeBytes, out string? leftPath, out string? error)
        {
            sizeBytes = 0;
            leftPath = null;

            // Before anything that a failure is told of below: an Outlook that is gone has to be seen as gone, and not as a file that
            // was not saved.
            error = OpenMailItem(session, entryIdHex, storeId, out object? itemObject, anyClass: true);
            if (error != null)
            {
                return null;
            }

            string? left = null;
            object? attachments = null;
            object? attachment = null;
            try
            {
                attachments = ((dynamic)itemObject!).Attachments;
                dynamic attachmentCollection = (dynamic)attachments!;
                int count = attachmentCollection.Count;
                if (attachmentIndex < 1 || attachmentIndex > count)
                {
                    error = string.Format(CultureInfo.InvariantCulture, "AttachmentIndexOutOfRange (count={0})", count);
                    return null;
                }

                attachment = attachmentCollection[attachmentIndex];
                if (ComObjects.TryGetValue(() => (int)((dynamic)attachment!).Type) == OlByReference)
                {
                    // The path in it is the sender's choice, and a save would copy what stands there.
                    error = "it is a link to a file, and not a file in the mail";
                    return null;
                }

                (string savedPath, long savedSize) = Services.AttachmentFileWriter.Save(attachment!, targetDirectory, leftBehind => left = leftBehind);
                sizeBytes = savedSize;
                return savedPath;
            }
            catch (Services.AttachmentFolderRefusedException refused)
            {
                // The folder changed after it was checked. Nothing was made or written.
                error = ComErrorTokens.With(ComErrorTokens.SaveFolderRefused, refused.Message);
                return null;
            }
            catch (Exception ex) when (IsComCallFailure(ex) || ex is IOException)
            {
                error = WhyNotSaved(ex);
                return null;
            }
            finally
            {
                leftPath = left;
                Release(attachment);
                Release(attachments);
                Release(itemObject);
            }
        }

        /// <summary>
        /// Why a save failed: the kind of failure, then the words of Windows or Outlook, such as a full disk or a
        /// folder this account may not write in. They can hold the file's name, which the caller has read already.
        /// </summary>
        internal static string WhyNotSaved(Exception ex)
        {
            return DescribeComFailure(ex) + ": " + ex.Message;
        }

        /// <summary>
        /// The attachments of an item with their name, size and position, counted from 1, and in
        /// <paramref name="complete"/> whether these are all of them: Outlook gave the number, and of
        /// each at least a name or a size. Some attachments have no file name. One that does not read is left out, and
        /// the others keep their position. With <paramref name="digests"/> the content of each is read too, for its digest.
        /// </summary>
        internal static IReadOnlyList<ComAttachmentInfo> SnapshotAttachments(object itemObject, out bool complete, bool digests = false) =>
            SnapshotAttachments(itemObject, out complete, out _, int.MaxValue, digests);

        /// <summary>The same, but no more than <paramref name="most"/> are read, and an item with more is not complete.</summary>
        /// <param name="total">How many Outlook counted, when that is more than <paramref name="most"/>; else null.</param>
        private static IReadOnlyList<ComAttachmentInfo> SnapshotAttachments(
            object itemObject, out bool complete, out int? total, int most, bool digests = false)
        {
            List<ComAttachmentInfo> infos = new List<ComAttachmentInfo>();
            int unread = 0;
            total = null;
            complete = false;
            object? attachments = null;
            try
            {
                attachments = ((dynamic)itemObject).Attachments;
                dynamic collection = (dynamic)attachments!;
                int count = collection.Count;
                total = count > most ? count : null;
                for (int i = 1; i <= Math.Min(count, most); i++)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection[i];
                        dynamic a = (dynamic)attachment!;
                        string? fileName = TryGetString(() => (string?)a.FileName);
                        long? size = ComObjects.TryGetValue(() => (int)a.Size);
                        string? shownAs = string.IsNullOrEmpty(fileName) && ComObjects.TryRead(() => (string?)a.DisplayName, out string? shown)
                            ? shown ?? string.Empty
                            : null;
                        infos.Add(new ComAttachmentInfo(i, fileName, size, shownAs, digests ? DigestOfContent(attachment!) : null));
                        if (fileName == null && size == null)
                        {
                            unread++;
                        }
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        unread++;
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }

                complete = unread == 0 && count <= most;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                complete = attachments == null && MailRecipients.HasNoSuchList(itemObject, ex);
            }
            finally
            {
                Release(attachments);
            }

            return infos;
        }

        /// <summary>
        /// The digest of the file in an attachment, straight from the mail, which takes about 0.2 seconds for 10 MB. Null when it
        /// has none, as an attached mail, or Outlook or the memory of this process does not give it.
        /// </summary>
        private static string? DigestOfContent(object attachment)
        {
            try
            {
                return ComObjects.TryRead(() => ComObjects.GetProperty(attachment, DraftFileScan.Data), out object? read) && read is byte[] file
                    ? Hex.Sha256Lower(file)
                    : null;
            }
            catch (OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>The pause before an attachment that shows size 0 is read again.</summary>
        private const int AttachmentSizeSettleDelayMs = 250;

        /// <summary>How often the attachments are read before a size of 0 is reported as it is.</summary>
        private const int AttachmentSizeSettleAttempts = 4;

        /// <summary>
        /// The attachments of a draft that was just made. The object through which a draft was written gives size 0 for
        /// a picture that Outlook put in meanwhile, and so does the draft opened again within the same call. By the
        /// next call the size is right. So this is a call of its own, made after the one that made the draft, and the
        /// caller keeps the better of the two lists (<see cref="AttachmentSnapshotMerge"/>).
        /// </summary>
        public IReadOnlyList<ComAttachmentInfo> SnapshotAttachmentsById(string entryId, string? storeId, out bool complete)
        {
            IReadOnlyList<ComAttachmentInfo> best = Array.Empty<ComAttachmentInfo>();
            complete = false;
            if (string.IsNullOrEmpty(entryId))
            {
                return best;
            }

            for (int attempt = 0; attempt < AttachmentSizeSettleAttempts; attempt++)
            {
                if (attempt > 0)
                {
                    // It pumps messages, because Thread.Sleep on this thread would keep Outlook from storing the attachment.
                    PumpedStaRunner.PumpedWait(AttachmentSizeSettleDelayMs);
                }

                object? reopened = null;
                try
                {
                    reopened = OpenItem(entryId, string.IsNullOrEmpty(storeId) ? null : storeId);
                    IReadOnlyList<ComAttachmentInfo> fresh = SnapshotAttachments(reopened!, out bool all);
                    if (AttachmentSnapshotMerge.IsBetter(fresh, best) || (all && !complete))
                    {
                        best = fresh;
                        complete = all;
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    break;
                }
                finally
                {
                    Release(reopened);
                }

                if (complete && !AttachmentSnapshotMerge.HasUnsizedAttachment(best))
                {
                    break;
                }
            }

            return best;
        }

        /// <summary>
        /// Opens a mail again and reads what is stored of it: its sending account, its folder, its recipients and its
        /// place in the thread.
        /// </summary>
        public ComDraftInfo? TryGetMailInfo(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComDraftInfo? result = _runner.Run<ComDraftInfo?>(() =>
            {
                object? itemObject = null;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out itemObject, anyClass: true);
                    return capturedError == null ? SnapshotDraft(itemObject!) : null;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// What is stored of a mail: its subject, folder, sending account, recipients and place in the thread. The
        /// fallbacks are used for what does not read. Runs on the STA thread.
        /// </summary>
        internal static ComDraftInfo SnapshotDraft(object itemObject, string? fallbackStoreName = null, string? fallbackStoreId = null, string? fallbackFolderName = null, string? fallbackFolderEntryId = null, string? fallbackSendUsingSmtp = null)
        {
            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            string? subject = TryGetString(() => (string?)item.Subject);
            string? conversationIndex = TryGetString(() => (string?)item.ConversationIndex);
            string? conversationId = TryGetNonEmptyString(() => (string?)item.ConversationID);
            string? conversationTopic = TryGetString(() => (string?)item.ConversationTopic)
                ?? TryGetPropertyString(item, MailTitle.ConversationTopicProperty);
            int? importance = ComObjects.TryGetValue(() => (int)item.Importance);
            bool readReceiptRequested = ComObjects.TryGetValue(() => (bool)item.ReadReceiptRequested) ?? false;

            string? sendUsingSmtp = null;
            object? sendUsingAccount = TryGetSendUsingAccount(itemObject);
            try
            {
                sendUsingSmtp = sendUsingAccount == null ? null : TryGetString(() => (string?)((dynamic)sendUsingAccount).SmtpAddress);
            }
            finally
            {
                Release(sendUsingAccount);
            }

            string? folderName = null;
            string? folderEntryId = null;
            string? storeName = null;
            string? storeId = null;
            object? parent = null;
            object? parentStore = null;
            try
            {
                parent = item.Parent;
                if (parent != null)
                {
                    folderName = TryGetString(() => (string?)((dynamic)parent).Name);
                    folderEntryId = TryGetString(() => (string?)((dynamic)parent).EntryID);
                    parentStore = ((dynamic)parent).Store;
                    if (parentStore != null)
                    {
                        storeName = TryGetString(() => (string?)((dynamic)parentStore).DisplayName);
                        storeId = TryGetString(() => (string?)((dynamic)parentStore).StoreID);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(parentStore);
                Release(parent);
            }

            // The folder and the store can fail to read for a moment, shortly after Outlook started or while it is
            // busy. The caller then knows them. It passes the folder only when it saw the draft there
            // (RelocateToFolderIfNeeded).
            storeName ??= fallbackStoreName;
            storeId ??= fallbackStoreId;
            folderName ??= fallbackFolderName;
            folderEntryId ??= fallbackFolderEntryId;
            sendUsingSmtp ??= fallbackSendUsingSmtp; // passed only when the caller set this account on the mail

            List<ComRecipientInfo> recipients = MailRecipients.Read(itemObject, out bool recipientsComplete);

            return new ComDraftInfo(
                entryId,
                storeName,
                storeId,
                folderName,
                folderEntryId,
                subject,
                sendUsingSmtp,
                conversationIndex,
                conversationId,
                recipients,
                conversationTopic,
                importance,
                readReceiptRequested,
                recipientsComplete);
        }
    }
}
