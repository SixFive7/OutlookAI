using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // The Outbox and Drafts for a search's check of new mail (question 260). Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// What <see cref="ComMailBrief.FolderKind"/> says of the Outbox, which a sweep reads whole (<see cref="IsReadWhole"/>):
        /// nothing promises that Windows Search takes in a mail that is waiting to be sent.
        /// </summary>
        public const string WholeSweptFolderKind = "outbox";

        /// <summary>
        /// The same of Drafts: a draft gets its text a while after it was made, and gets another at every edit, and no number
        /// of mails shows either.
        /// </summary>
        public const string DraftsFolderKind = "drafts";

        /// <summary>
        /// The most mails of such a folder a sweep reads, those that changed last. A row takes under a millisecond and no
        /// item is opened, so this is some half a second at the very most.
        /// </summary>
        public const int WholeFolderCap = 1000;

        /// <summary>How many of them one call asks for: between two calls the sweep looks at the clock, and Outlook at its window.</summary>
        private const int WaitingRowsPerCall = 100;

        /// <summary>Whether a sweep reads a folder of this kind from its first item to its last, whenever each was written.</summary>
        public static bool IsReadWhole(string? folderKind)
        {
            return folderKind == WholeSweptFolderKind || folderKind == DraftsFolderKind;
        }

        /// <summary>
        /// The columns of such a folder, in the order <see cref="WaitingMailOf"/> reads them; those of <see cref="WaitingMailTexts"/>
        /// come after them. Internal for the live test of the Outbox.
        /// </summary>
        internal static readonly string[] WaitingMailColumns =
        {
            "EntryID", "Subject", "MessageClass", MessageSizeColumn, LastChangeColumn,
            "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F", // PR_SENDER_NAME_W
            "http://schemas.microsoft.com/mapi/proptag/0x5D01001F", // PR_SENDER_SMTP_ADDRESS_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E04001F", // PR_DISPLAY_TO_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E03001F", // PR_DISPLAY_CC_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E02001F", // PR_DISPLAY_BCC_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B", // PR_HASATTACH
            "http://schemas.microsoft.com/mapi/proptag/0x0042001F", // PR_SENT_REPRESENTING_NAME_W: From, where somebody sends on another's behalf
            "http://schemas.microsoft.com/mapi/proptag/0x5D02001F", // PR_SENT_REPRESENTING_SMTP_ADDRESS_W
        };

        /// <summary>
        /// The columns that come after the fixed ones, each where Outlook gives it. Without one of the texts a mail counts as not
        /// wholly read, and without its conversation's ID nobody can say which conversation it belongs to.
        /// </summary>
        internal static readonly IReadOnlyList<string> WaitingMailTexts = new[]
        {
            WaitingMailText, CategoriesProperty, PlaceProperty, ToDoTitleProperty, WaitingMailConversation, WaitingMailMade,
        };

        private const string WaitingMailText = "Body";
        internal const string WaitingMailConversation = "http://schemas.microsoft.com/mapi/proptag/0x30130102"; // PR_CONVERSATION_ID
        private const string WaitingMailMade = "http://schemas.microsoft.com/mapi/proptag/0x30070040"; // PR_CREATION_TIME

        /// <summary>
        /// STA-side: every item of the Outbox or of Drafts, from the folder's table alone, the one that changed last first. No
        /// item is opened, because a program that touches a mail in the Outbox can stop it from being sent. The table gives the
        /// first <see cref="TableTextLimit"/> characters of a text, so a longer one counts as cut.
        /// </summary>
        private static SweepOutcome ReadWaitingMail(
            object folder, string folderKind, string storeName, string storeId, string? folderEntryId, string? folderPath, List<ComMailBrief> results,
            SweepTally tally, out int rowsUnreadable)
        {
            rowsUnreadable = 0;
            string? folderName = TryGetString(() => (string?)((dynamic)folder).Name);
            object? table = null;
            try
            {
                table = ((dynamic)folder).GetTable();
                dynamic t = table!;
                SetTableColumns(table!, WaitingMailColumns);
                List<string> texts = WaitingMailTexts.Where(name => TryAddTableColumn(table!, name)).ToList();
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
                    foreach (ComMailBrief? mail in WaitingMailOf(page, texts, folderKind, storeName, storeId, folderName, folderEntryId, folderPath))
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
            catch (Exception ex) when (IsComCallFailure(ex) || ex is InvalidOperationException)
            {
                return SweepOutcome.Failed;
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
                object? table = null;
                try
                {
                    folder = OpenFolderByEntryId(_namespace!, folderEntryId, storeEntryId)
                        ?? throw new InvalidOperationException("Outlook opens no folder with this id.");
                    object opened = folder;
                    string? folderName = TryGetString(() => (string?)((dynamic)opened).Name);
                    table = ((dynamic)folder).GetTable();
                    dynamic t = table!;
                    SetTableColumns(table!, new[] { "EntryID" });
                    List<string> here = new List<string>();
                    while (!(bool)t.EndOfTable)
                    {
                        Array page = ReadTableRows(t, TableRowsPerCall);
                        for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
                        {
                            if (IdText(page.GetValue(r, page.GetLowerBound(1))) is string id && asked.Contains(id))
                            {
                                here.Add(id);
                            }
                        }
                    }

                    // Only for the size of the answer: so few drafts need no clock, though one to many people takes half a second.
                    SweepTally tally = new SweepTally(timeBudgetMs: 0);
                    foreach (string id in here)
                    {
                        object? item = null;
                        try
                        {
                            item = ((dynamic)_namespace!).GetItemFromID(id, storeEntryId);
                            object draft = item!;
                            drafts.Add(SnapshotBrief(
                                _namespace!, draft, DraftsFolderKind, folderName, includeBody: true, storeName, storeEntryId, tally, folderEntryId, folderPath,
                                TryGetDateTime(() => (DateTime)((dynamic)draft).LastModificationTime)));
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                            // Not in the answer: the search then does not know whether it matches, and says so.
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
                    Release(table);
                    Release(folder);
                }
            });
        }

        /// <summary>
        /// A page of such a folder's table as mails, null for a row without an id. The names of a mail's attachments are not in
        /// the table, and neither are the addresses of the people it goes to. Its time is its last change, as it was not sent
        /// yet. Pure; internal so T1 can hand it a page.
        /// </summary>
        /// <param name="page">The rows, by the fixed columns and then <paramref name="texts"/>.</param>
        /// <param name="texts">Which of <see cref="WaitingMailTexts"/> Outlook gave a column for, in that order.</param>
        internal static List<ComMailBrief?> WaitingMailOf(
            Array page, List<string> texts, string folderKind, string storeName, string storeId, string? folderName, string? folderEntryId, string? folderPath)
        {
            List<ComMailBrief?> mails = new List<ComMailBrief?>(page.GetLength(0));
            int first = page.GetLowerBound(1);
            for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
            {
                object? At(int column) => page.GetValue(r, first + column);
                string? entryId = IdText(At(0));
                if (entryId == null)
                {
                    mails.Add(null);
                    continue;
                }

                // The table cuts a long text off without a word, so one of that length is not read whole.
                bool ReadWhole(int column, List<string> into)
                {
                    if (column < 0 || !TryReadTexts(At(column), out IReadOnlyList<string> found))
                    {
                        return false;
                    }

                    into.AddRange(found);
                    return found.All(text => text.Length < TableTextLimit);
                }

                int ColumnOf(string name) => texts.IndexOf(name) is int place && place >= 0 ? WaitingMailColumns.Length + place : -1;
                object? Given(string name) => ColumnOf(name) is int column && column >= 0 ? At(column) : null;
                List<string> shownRecipients = new List<string>();
                List<string> senderNames = new List<string>();
                List<string> senderAddresses = new List<string>();
                List<string> others = new List<string>();
                bool recipientsRead = ReadWhole(7, shownRecipients) & ReadWhole(8, shownRecipients) & ReadWhole(9, shownRecipients);
                bool othersRead = ReadWhole(1, new List<string>()) & ReadWhole(5, senderNames) & ReadWhole(11, senderNames)
                    & ReadWhole(6, senderAddresses) & ReadWhole(12, senderAddresses)
                    & ReadWhole(ColumnOf(CategoriesProperty), others) & ReadWhole(ColumnOf(PlaceProperty), others) & ReadWhole(ColumnOf(ToDoTitleProperty), others);
                string? body = Given(WaitingMailText) as string;
                bool? hasAttachments = At(10) as bool?;
                List<string> recipients = shownRecipients.SelectMany(ShownNames).ToList();
                mails.Add(new ComMailBrief(
                    entryId,
                    storeName,
                    storeId,
                    folderName,
                    folderKind,
                    At(1) as string,
                    At(5) as string,
                    At(6) as string,
                    WallClock(ComDateValue.FromTableValue(At(4))),
                    isRead: true,
                    hasAttachments,
                    At(3) is int size ? size : (long?)null,
                    body,
                    At(2) as string,
                    bodyTruncated: body == null || body.Length >= TableTextLimit ? true : (bool?)null,
                    folderEntryId,
                    folderPath,
                    new ComSearchFields(
                        senderNames, senderAddresses.Where(MailRecipients.IsSmtpAddress).ToList(), recipients,
                        recipients.Where(MailRecipients.IsSmtpAddress).ToList(), others,
                        AllHaveAnAddress((At(5) as string, At(6) as string, null), (At(11) as string, At(12) as string, null)),
                        recipientsRead, recipientAddressesKnown: recipients.All(MailRecipients.IsSmtpAddress), attachmentsComplete: hasAttachments == false, othersRead),
                    conversationId: IdText(Given(WaitingMailConversation)),
                    createdTime: WallClock(ComDateValue.FromTableValue(Given(WaitingMailMade)))));
            }

            return mails;
        }

        /// <summary>STA-side: adds one column at the end; false when Outlook does not give it.</summary>
        private static bool TryAddTableColumn(object table, string name)
        {
            object? columns = null;
            object? column = null;
            try
            {
                columns = ((dynamic)table).Columns;
                column = ((dynamic)columns!).Add(name);
                return true;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return false;
            }
            finally
            {
                Release(column);
                Release(columns);
            }
        }
    }
}
