// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // The Outbox and Drafts, for a search's check of new mail. Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// What <see cref="ComMailBrief.FolderKind"/> says of the Outbox. A sweep reads it whole
        /// (<see cref="IsReadWhole"/>), because nothing promises that Windows Search takes in a mail that waits to be
        /// sent.
        /// </summary>
        public const string WholeSweptFolderKind = "outbox";

        /// <summary>
        /// The same for Drafts. A draft gets its text a while after it was made, and another at every edit, and no
        /// number of mails shows either.
        /// </summary>
        public const string DraftsFolderKind = "drafts";

        /// <summary>
        /// The most mails of such a folder that a sweep reads: those that changed last. A row takes under a millisecond
        /// and no item is opened, so this stays under a second.
        /// </summary>
        public const int WholeFolderCap = 1000;

        /// <summary>
        /// How many of them one call asks for. Between two calls the sweep looks at the clock, and Outlook at its
        /// window.
        /// </summary>
        private const int WaitingRowsPerCall = 100;

        /// <summary>
        /// Whether a sweep reads a folder of this kind whenever its mails were written, and not only the newest ones, up to
        /// <see cref="WholeFolderCap"/> and the time it has.
        /// </summary>
        public static bool IsReadWhole(string? folderKind)
        {
            return folderKind == WholeSweptFolderKind || folderKind == DraftsFolderKind;
        }

        /// <summary>
        /// STA-side: whether mail of this mailbox waits in an Outbox of its own. In somebody else's mailbox and in public
        /// folders none does.
        /// </summary>
        private static bool MayHoldWaitingMail(ISpecialFolderStore store)
        {
            return store.ExchangeStoreType is not (StoreTypes.DelegateMailbox or StoreTypes.PublicFolders);
        }

        /// <summary>
        /// The columns of such a folder; only the first is needed. Without one of the texts a mail counts as not wholly
        /// read, and without its conversation's ID nobody can say which conversation it belongs to. Internal for the
        /// live test of the Outbox, which asks Outlook for exactly these.
        /// </summary>
        internal static readonly IReadOnlyList<string> WaitingMailColumns = new[]
        {
            "EntryID", "Subject", "MessageClass", MessageSizeColumn, LastChangeColumn, SenderNameColumn, SenderAddressColumn,
            ToColumn, CcColumn, BccColumn, HasAttachmentsColumn, FromNameColumn, FromAddressColumn,
            WaitingMailText, CategoriesProperty, PlaceProperty, ToDoTitleProperty, WaitingMailConversation, CreationTimeColumn,
            DeliveryTimeColumn,
        };

        private const string SenderNameColumn = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F"; // PR_SENDER_NAME_W
        private const string SenderAddressColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"; // PR_SENDER_SMTP_ADDRESS_W
        private const string ToColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E04001F"; // PR_DISPLAY_TO_W
        private const string CcColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E03001F"; // PR_DISPLAY_CC_W
        private const string BccColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E02001F"; // PR_DISPLAY_BCC_W
        private const string HasAttachmentsColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B"; // PR_HASATTACH

        // From, where somebody sends on another's behalf.
        private const string FromNameColumn = "http://schemas.microsoft.com/mapi/proptag/0x0042001F"; // PR_SENT_REPRESENTING_NAME_W
        internal const string FromAddressColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"; // PR_SENT_REPRESENTING_SMTP_ADDRESS_W

        // The same as Outlook has it, which for somebody in Exchange is no mail address. PR_SENDER_EMAIL_ADDRESS_W and PR_SENT_REPRESENTING_EMAIL_ADDRESS_W.
        private const string SenderOwnAddressColumn = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001F";
        private const string FromOwnAddressColumn = "http://schemas.microsoft.com/mapi/proptag/0x0065001F";

        /// <summary>
        /// PR_BODY_W. Not by the name "Body": Outlook 16.0.17932 takes that column and then refuses every row with
        /// 0x80070057, though Microsoft's list of what a table supports names it.
        /// </summary>
        internal const string WaitingMailText = "http://schemas.microsoft.com/mapi/proptag/0x1000001F";

        internal const string WaitingMailConversation = "http://schemas.microsoft.com/mapi/proptag/0x30130102"; // PR_CONVERSATION_ID

        /// <summary>
        /// STA-side: every item of the Outbox or of Drafts, the one that changed last first, from the folder's table
        /// alone. No item is opened, because a program that touches a mail in the Outbox can stop it from being sent.
        /// The table gives the first <see cref="TableTextLimit"/> characters of a text, so a longer one counts as cut.
        /// Where Outlook refuses the list, the folder is read once more without the columns it is refused for. Internal
        /// so T1 can hand it a folder.
        /// </summary>
        internal static SweepOutcome ReadWaitingMail(
            object folder, string folderKind, string storeName, string storeId, string? folderEntryId, string? folderPath, List<ComMailBrief> results,
            SweepTally tally, out int rowsUnreadable)
        {
            int readBefore = results.Count;
            SweepOutcome outcome = ReadWaitingMail(
                folder, WaitingMailColumns, folderKind, storeName, storeId, folderEntryId, folderPath, results, tally, out rowsUnreadable);
            if (outcome != SweepOutcome.Failed)
            {
                return outcome;
            }

            List<string> given = WaitingMailColumns.Where(name => GivesTableColumn(folder, name)).ToList();
            if (given.Count == WaitingMailColumns.Count || !given.Contains(WaitingMailColumns[0]))
            {
                return outcome;
            }

            results.RemoveRange(readBefore, results.Count - readBefore);
            return ReadWaitingMail(folder, given, folderKind, storeName, storeId, folderEntryId, folderPath, results, tally, out rowsUnreadable);
        }

        private static SweepOutcome ReadWaitingMail(
            object folder, IReadOnlyList<string> columns, string folderKind, string storeName, string storeId, string? folderEntryId, string? folderPath,
            List<ComMailBrief> results, SweepTally tally, out int rowsUnreadable)
        {
            rowsUnreadable = 0;
            string? folderName = TryGetString(() => (string?)((dynamic)folder).Name);
            object? table = null;
            try
            {
                table = ((dynamic)folder).GetTable();
                dynamic t = table!;
                SetTableColumns(table!, columns);
                TryOrderSweptTable(t, LastChangeSortProperties, out bool _, out bool sorted);
                int readBefore = results.Count;
                int taken = 0;
                while (!(bool)t.EndOfTable && taken < WholeFolderCap)
                {
                    if (taken > 0 && tally.CheckSweepDeadline())
                    {
                        return StopEarly(SweepOutcome.OutOfTime, results, readBefore, sorted, folderEntryId, tally);
                    }

                    Array page = ReadTableRows(t, Math.Min(WholeFolderCap - taken, WaitingRowsPerCall));
                    foreach (ComMailBrief? mail in WaitingMailOf(page, columns, folderKind, storeName, storeId, folderName, folderEntryId, folderPath))
                    {
                        taken++;
                        if (mail == null)
                        {
                            rowsUnreadable++;
                        }
                        else
                        {
                            results.Add(mail);
                        }
                    }
                }

                return (bool)t.EndOfTable
                    ? SweepOutcome.Complete
                    : StopEarly(SweepOutcome.ItemCapped, results, readBefore, sorted, folderEntryId, tally);
            }
            catch (Exception ex) when (IsRefusal(ex) || ex is InvalidOperationException)
            {
                return SweepOutcome.Failed;
            }
            finally
            {
                Release(table);
            }
        }

        /// <summary>
        /// STA-side: whether a list of this folder with this one column gives its first row. Outlook can take a column
        /// and then refuse the rows for it, so adding the column says too little.
        /// </summary>
        private static bool GivesTableColumn(object folder, string name)
        {
            object? table = null;
            try
            {
                table = ((dynamic)folder).GetTable();
                SetTableColumns(table!, new[] { name });
                if (!(bool)((dynamic)table!).EndOfTable)
                {
                    _ = ReadTableRows((dynamic)table!, 1);
                }

                return true;
            }
            catch (Exception ex) when (IsRefusal(ex) || ex is InvalidOperationException)
            {
                return false;
            }
            finally
            {
                Release(table);
            }
        }

        /// <summary>A table sorts by a property's own name and takes no address of one.</summary>
        private static readonly string[] LastChangeSortProperties = { "LastModificationTime" };

        /// <inheritdoc />
        public IReadOnlyList<ComMailBrief> ReadDrafts(
            string folderEntryId, string storeEntryId, string storeName, string? folderPath, IReadOnlyList<string> entryIds)
        {
            EnsureNotDisposed();
            HashSet<string> asked = new HashSet<string>(entryIds ?? throw new ArgumentNullException(nameof(entryIds)), StringComparer.OrdinalIgnoreCase);
            return _runner.Run<IReadOnlyList<ComMailBrief>>(() =>
            {
                List<ComMailBrief> drafts = new List<ComMailBrief>();
                object? folder = null;
                try
                {
                    folder = OpenFolderByEntryId(_namespace!, folderEntryId, storeEntryId)
                        ?? throw new InvalidOperationException("Outlook opens no folder with this id.");
                    object opened = folder;
                    string? folderName = TryGetString(() => (string?)((dynamic)opened).Name);
                    HashSet<string> here = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    ReadItemIds(folder, here);

                    // Only for the size of the answer. So few drafts need no clock, though one to many people takes
                    // half a second.
                    SweepTally tally = new SweepTally(timeBudgetMs: 0);
                    foreach (string id in here.Where(asked.Contains))
                    {
                        object? item = null;
                        try
                        {
                            item = ((dynamic)_namespace!).GetItemFromID(id, storeEntryId);
                            object draft = item!;
                            drafts.Add(SnapshotBrief(
                                _namespace!, draft, DraftsFolderKind, folderName, includeBody: true, storeName, storeEntryId, tally, folderEntryId, folderPath,
                                MomentOf(draft, CreationTimeColumn, () => (DateTime)((dynamic)draft).CreationTime)));
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            // Not in the answer. The search then does not know whether it matches, and says so.
                        }
                        finally
                        {
                            Release(item);
                        }
                    }

                    return drafts;
                }
                finally
                {
                    Release(folder);
                }
            });
        }

        /// <summary>
        /// A page of such a folder's table as mails, null for a row without an id. The table has neither the names of a
        /// mail's attachments nor the addresses of the people it goes to. A mail in the Outbox has the time of its last
        /// change, because nothing else is asked of it. A draft has the time the index files it under, so that a period
        /// gives the same drafts whichever of the two answers for one. Pure; internal so T1 can hand it a page.
        /// </summary>
        /// <param name="page">The rows, by <paramref name="columns"/>.</param>
        /// <param name="columns">
        /// Those of <see cref="WaitingMailColumns"/> that the table has, in the table's order.
        /// </param>
        internal static List<ComMailBrief?> WaitingMailOf(
            Array page, IReadOnlyList<string> columns, string folderKind, string storeName, string storeId, string? folderName, string? folderEntryId, string? folderPath)
        {
            List<ComMailBrief?> mails = new List<ComMailBrief?>(page.GetLength(0));
            Dictionary<string, int> places = columns.Select((name, place) => (name, place)).ToDictionary(c => c.name, c => page.GetLowerBound(1) + c.place);
            for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
            {
                object? At(string column) => places.TryGetValue(column, out int place) ? page.GetValue(r, place) : null;
                string? entryId = IdText(At("EntryID"));
                if (entryId == null)
                {
                    mails.Add(null);
                    continue;
                }

                // The table cuts a long text off without saying so. A text of that length therefore counts as not read
                // whole.
                bool ReadWhole(string column, List<string> into)
                {
                    if (!places.ContainsKey(column) || !TryReadTexts(At(column), out IReadOnlyList<string> found))
                    {
                        return false;
                    }

                    into.AddRange(found);
                    return found.All(text => text.Length < TableTextLimit);
                }

                List<string> shownRecipients = new List<string>();
                List<string> senderNames = new List<string>();
                List<string> senderAddresses = new List<string>();
                List<string> others = new List<string>();
                bool recipientsRead = ReadWhole(ToColumn, shownRecipients) & ReadWhole(CcColumn, shownRecipients) & ReadWhole(BccColumn, shownRecipients);
                bool othersRead = ReadWhole("Subject", new List<string>()) & ReadWhole(SenderNameColumn, senderNames) & ReadWhole(FromNameColumn, senderNames)
                    & ReadWhole(SenderAddressColumn, senderAddresses) & ReadWhole(FromAddressColumn, senderAddresses)
                    & ReadWhole(CategoriesProperty, others) & ReadWhole(PlaceProperty, others) & ReadWhole(ToDoTitleProperty, others);
                string? body = At(WaitingMailText) as string; // An empty one can be a text that stands in the mail's HTML alone.
                bool? hasAttachments = At(HasAttachmentsColumn) as bool?;
                DateTime? changed = ComDateValue.FromTableValue(At(LastChangeColumn));
                DateTime? created = ComDateValue.FromTableValue(At(CreationTimeColumn));
                string? senderName = At(SenderNameColumn) as string;
                string? senderAddress = At(SenderAddressColumn) as string;
                (string? Name, string? Address) fromOnly = (At(FromNameColumn) as string, At(FromAddressColumn) as string);
                ComRecipientInfo from = FromOf(fromOnly, (senderName, senderAddress), out _);
                List<string> recipients = shownRecipients.SelectMany(ShownNames).ToList();
                mails.Add(new ComMailBrief(
                    entryId,
                    storeName,
                    storeId,
                    folderName,
                    folderKind,
                    At("Subject") as string,
                    from.Name,
                    from.Address,
                    folderKind == DraftsFolderKind ? ComDateValue.FromTableValue(At(DeliveryTimeColumn)) ?? created : changed,
                    isRead: true,
                    hasAttachments,
                    At(MessageSizeColumn) is int size ? size : (long?)null,
                    body,
                    At("MessageClass") as string,
                    bodyTruncated: string.IsNullOrEmpty(body) || body!.Length >= TableTextLimit ? true : (bool?)null,
                    folderEntryId,
                    folderPath,
                    new ComSearchFields(
                        senderNames, senderAddresses.Where(MailRecipients.IsSmtpAddress).ToList(), recipients,
                        recipients.Where(MailRecipients.IsSmtpAddress).ToList(), others,
                        AllHaveAnAddress((senderName, senderAddress, null), (fromOnly.Name, fromOnly.Address, null)),
                        recipientsRead, recipientAddressesKnown: recipients.All(MailRecipients.IsSmtpAddress), attachmentsComplete: hasAttachments == false, othersRead),
                    conversationId: IdText(At(WaitingMailConversation)),
                    createdTime: created,
                    changedTime: changed));
            }

            return mails;
        }
    }
}
