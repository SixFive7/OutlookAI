using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    // What the search check asks Outlook (question 260). Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>The longest text a folder table hands over; Outlook cuts a longer subject off there (Table object, Microsoft).</summary>
        public const int TableTextLimit = 255;

        /// <summary>
        /// Rows asked for in one call of the table. 110,000 rows took 2.5 s (measured 2026-12-26), so a thousand keep
        /// Outlook busy for about 25 ms, under the tenth of a second after which a person notices a window waiting.
        /// </summary>
        internal const int TableRowsPerCall = 1_000;

        private const string DeliveryTimeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E060040";
        private const string MessageSizeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E080003";
        private const string LastChangeColumn = "http://schemas.microsoft.com/mapi/proptag/0x30080040";

        /// <inheritdoc />
        public ComConnectionModes ReadConnectionModes()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                object ns = _namespace!;
                List<ComAccountConnection> found = new List<ComAccountConnection>();
                bool allRead = true;
                object? accounts = null;
                try
                {
                    accounts = ((dynamic)ns).Accounts;
                    int count = ((dynamic)accounts!).Count;
                    for (int i = 1; i <= count; i++)
                    {
                        object? account = null;
                        object? store = null;
                        try
                        {
                            account = ((dynamic)accounts!)[i];
                            object probe = account!;
                            string? address = TryGetString(() => (string?)((dynamic)probe).SmtpAddress);
                            int? mode = TryReadNumber(() => (int)((dynamic)probe).ExchangeConnectionMode);
                            int? type = TryReadNumber(() => (int)((dynamic)probe).AccountType);

                            string? storeId = null;
                            try
                            {
                                store = ((dynamic)probe).DeliveryStore;
                                object? delivery = store;
                                storeId = delivery == null ? null : TryGetString(() => (string?)((dynamic)delivery).StoreID);
                            }
                            catch (Exception ex) when (IsComCallFailure(ex))
                            {
                            }

                            found.Add(new ComAccountConnection(address, storeId, mode, type));
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                            allRead = false;
                        }
                        finally
                        {
                            Release(store);
                            Release(account);
                        }
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    allRead = false;
                }
                finally
                {
                    Release(accounts);
                }

                return new ComConnectionModes(TryReadConnectionMode(ns), found, allRead);
            });
        }

        private static int? TryReadNumber(Func<int> read)
        {
            try
            {
                return read();
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
        }

        /// <inheritdoc />
        public int CountStores()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                object stores = ((dynamic)_namespace!).Stores;
                try
                {
                    return StoreWalker.Count(stores);
                }
                finally
                {
                    Release(stores);
                }
            });
        }

        /// <summary>
        /// STA-side: the store with this ID, the caller's to release. Of a mailbox and its second view, which carry one ID
        /// (<see cref="StoreTwins"/>), Outlook opens by the ID whichever it likes, and one of the two reads from the server: so the
        /// one at the given position is taken, when it still has the ID.
        /// </summary>
        private object OpenStore(string storeEntryId, int? position)
        {
            if (position.HasValue)
            {
                object stores = ((dynamic)_namespace!).Stores;
                try
                {
                    object? there = StoreWalker.Open(stores, position.Value);
                    if (there != null)
                    {
                        if (string.Equals(TryGetString(() => (string?)((dynamic)there).StoreID), storeEntryId, StringComparison.OrdinalIgnoreCase))
                        {
                            return there;
                        }

                        Release(there);
                    }
                }
                finally
                {
                    Release(stores);
                }
            }

            return ((dynamic)_namespace!).GetStoreFromID(storeEntryId);
        }

        /// <summary>
        /// What the walks that count and find folders ask of one, in one call: its name, its number of items, whether it has folders
        /// below it, its id, what it is for, whether Outlook hides it, and its type.
        /// </summary>
        private static readonly object[] FolderFactProperties =
        {
            "http://schemas.microsoft.com/mapi/proptag/0x3001001F", // PR_DISPLAY_NAME_W
            "http://schemas.microsoft.com/mapi/proptag/0x36020003", // PR_CONTENT_COUNT
            "http://schemas.microsoft.com/mapi/proptag/0x360A000B", // PR_SUBFOLDERS
            "http://schemas.microsoft.com/mapi/proptag/0x0FFF0102", // PR_ENTRYID
            "http://schemas.microsoft.com/mapi/proptag/0x3613001F", // PR_CONTAINER_CLASS_W
            "http://schemas.microsoft.com/mapi/proptag/0x10F4000B", // PR_ATTR_HIDDEN
            "http://schemas.microsoft.com/mapi/proptag/0x36010003", // PR_FOLDER_TYPE
        };

        /// <summary><c>PR_FOLDER_TYPE</c> of a search folder (<c>FOLDER_SEARCH</c>).</summary>
        private const int SearchFolderType = 2;

        /// <summary>The container class of a contacts folder.</summary>
        private static readonly string[] ContactFolders = { "IPF.Contact" };

        /// <summary>The container classes of Outlook's folders for something else than mail.</summary>
        private static readonly string[] OtherFolders = { "IPF.Appointment", "IPF.Contact", "IPF.Task", "IPF.StickyNote", "IPF.Journal" };

        /// <summary>The message classes of what those folders hold, which a mail folder such as Deleted Items can hold too.</summary>
        private static readonly string[] OtherItems =
        {
            "IPM.Appointment", "IPM.Contact", "IPM.DistList", "IPM.Task", "IPM.StickyNote", "IPM.Activity",
        };

        /// <summary>
        /// Whether a folder of this container class is for mail: the folders the new-mail check reads, by a property that
        /// comes with the count instead of one more call for each folder (<c>DefaultItemType</c>). A folder without a
        /// class is one. Pure.
        /// </summary>
        internal static bool IsMailFolderClass(string? containerClass)
        {
            return !IsOneOf(OtherFolders, containerClass);
        }

        /// <summary>
        /// Whether an item of this message class is mail, for the one question whether a mailbox holds any: everything
        /// but a contact, an appointment and the like, and so a class that did not read. It decides nothing about what a
        /// search returns (<see cref="Mapi.MailItemAdmission"/>). Pure.
        /// </summary>
        internal static bool IsMailItemClass(string? messageClass)
        {
            return !IsOneOf(OtherItems, messageClass);
        }

        /// <summary>Whether a class is one of these or a form derived from one, as <c>IPM.Contact.Custom</c> is.</summary>
        private static bool IsOneOf(string[] classes, string? candidate)
        {
            return candidate != null && classes.Any(c =>
                candidate.StartsWith(c, StringComparison.OrdinalIgnoreCase) && (candidate.Length == c.Length || candidate[c.Length] == '.'));
        }

        /// <inheritdoc />
        public ComFolderCounts CountFolders(
            string storeEntryId, int? storePosition, string? folderEntryId, bool includeSubfolders, int maxFolders, bool untilMail, int timeBudgetMs)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeEntryId))
            {
                throw new ArgumentException("A store's entry id is required.", nameof(storeEntryId));
            }

            if (maxFolders < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(maxFolders));
            }

            return _runner.Run(() =>
            {
                object? store = null;
                object? start = null;
                IReadOnlyCollection<string>? syncIssues = null;
                string? outbox = null;
                try
                {
                    if (folderEntryId == null)
                    {
                        store = OpenStore(storeEntryId, storePosition);
                        start = ((dynamic)store!).GetRootFolder();
                        // Counting makes no folder, in a shared mailbox least of all. Where the store does not show which folder is its
                        // Outbox or "Sync Issues", every folder is counted.
                        ComSpecialFolderStore special = new ComSpecialFolderStore(store, _namespace!, storeEntryId, provenOnly: true);
                        syncIssues = LeftOutOfAWholeMailbox(special);
                        SpecialFolderGuards.ResolveEntryId(special, SpecialFolders.OlFolderOutbox, out outbox);
                    }
                    else
                    {
                        start = OpenFolderByEntryId(_namespace!, folderEntryId, storeEntryId);
                    }

                    if (start == null)
                    {
                        throw new InvalidOperationException("Outlook opens no folder with this id.");
                    }

                    return CountFrom(start, folderEntryId, includeSubfolders, maxFolders, untilMail, timeBudgetMs, syncIssues, outbox);
                }
                finally
                {
                    Release(start);
                    Release(store);
                }
            });
        }

        /// <inheritdoc />
        public IReadOnlyList<ComFolderCounts?> CountMailboxes(IReadOnlyList<ComMailboxToCount> mailboxes, int maxFolders, int timeLimitMs)
        {
            return ReadTables(mailboxes, onTheServer: false, timeLimitMs).Select(table => CountsOf(table, maxFolders)).ToList();
        }

        /// <inheritdoc />
        public IReadOnlyList<ComServerFolders> CountFoldersOnServer(IReadOnlyList<ComMailboxToCount> mailboxes, int timeLimitMs)
        {
            return ReadTables(mailboxes, onTheServer: true, timeLimitMs).Select(ComServerFolders.Of).ToList();
        }

        /// <summary>Off Outlook's own thread: only the profile's name is asked there.</summary>
        private IReadOnlyList<MailboxTable> ReadTables(IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer, int timeLimitMs)
        {
            if (mailboxes == null)
            {
                throw new ArgumentNullException(nameof(mailboxes));
            }

            if (timeLimitMs < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(timeLimitMs));
            }

            return MailboxTables.Read(GetProfileName(), mailboxes, onTheServer, timeLimitMs);
        }

        /// <summary>
        /// A mailbox's table as <see cref="CountFolders"/> says it: with the Outbox and "Sync Issues" marked where the mailbox names a
        /// folder that is there, and with the folders programs are asked not to show, which Outlook gives like any other (measured
        /// 2026-12-29). Null when the table is not all there is. Pure; internal for T1.
        /// </summary>
        internal static ComFolderCounts? CountsOf(MailboxTable table, int maxFolders)
        {
            if (table.NotReadBecause != null)
            {
                Debug.WriteLine("OutlookComSession.CountMailboxes: " + table.NotReadBecause);
                return null;
            }

            if (table.Folders.Count > maxFolders || table.Folders.Any(f => f.EntryId == null))
            {
                return null;
            }

            List<string> syncIssues = table.Folders.Where(f => f.EntryId != null && table.SyncIssues.Contains(f.EntryId, StringComparer.OrdinalIgnoreCase)).Select(f => f.Path).ToList();
            bool IsSyncIssues(string path) => syncIssues.Any(top =>
                path.StartsWith(top, StringComparison.Ordinal) && (path.Length == top.Length || path[top.Length] == '/'));
            return new ComFolderCounts(
                table.Folders.Select(f => new ComFolderCount(
                    f.Path, f.Name, f.EntryId, f.Items, f.IsMailFolder, IsSyncIssues(f.Path),
                    f.EntryId != null && string.Equals(f.EntryId, table.Outbox, StringComparison.OrdinalIgnoreCase))).ToList(),
                allRead: true);
        }

        /// <summary>
        /// STA-side: the folders a search of a whole mailbox leaves out, by entry id: "Sync Issues", with Outlook's logs and copies
        /// of conflicts, which Outlook's own box finds only when it is asked in that folder (measured 2026-12-28). This is the one
        /// place where that is decided. The query, the check of new mail, the count and the pairing
        /// go by what is marked here (<see cref="ComFolderCount.IsSyncIssues"/>), so with an empty list they take it in like any folder.
        /// </summary>
        private static IReadOnlyCollection<string> LeftOutOfAWholeMailbox(ISpecialFolderStore store) => SpecialFolders.SyncIssuesEntryIds(store);

        /// <summary>
        /// STA-side: the count from a folder that is open, itself included when <paramref name="ownEntryId"/> names it and
        /// left out when it is the top of a store. Internal so T1 can hand it folders of its own.
        /// </summary>
        internal static ComFolderCounts CountFrom(
            object start, string? ownEntryId, bool includeSubfolders, int maxFolders, bool untilMail, int timeBudgetMs,
            IReadOnlyCollection<string>? syncIssues = null, string? outboxEntryId = null)
        {
            FolderCounting counting = new FolderCounting(maxFolders, untilMail, timeBudgetMs, syncIssues ?? Array.Empty<string>(), outboxEntryId);
            if (ownEntryId != null)
            {
                counting.Add(start, string.Empty, ReadFolderFacts(start), ownEntryId, isSyncIssues: false);
            }

            if (ownEntryId == null || includeSubfolders)
            {
                counting.AddBelow(start, string.Empty, 1, inSyncIssues: false);
            }

            return counting.Outcome();
        }

        /// <summary>
        /// STA-side: one count of folders under way. It ends at the first mail when only that is asked, when its time is used
        /// up, and at the walk's own bounds.
        /// </summary>
        private sealed class FolderCounting
        {
            private readonly int _maxFolders;
            private readonly bool _untilMail;
            private readonly int _timeBudgetMs;
            private readonly IReadOnlyCollection<string> _syncIssues;
            private readonly string? _outboxEntryId;
            private readonly Stopwatch _clock = Stopwatch.StartNew();
            private readonly List<ComFolderCount> _counts = new List<ComFolderCount>();
            private bool _allRead = true;
            private bool _mailFound;
            private bool _timeUsedUp;

            internal FolderCounting(int maxFolders, bool untilMail, int timeBudgetMs, IReadOnlyCollection<string> syncIssues, string? outboxEntryId)
            {
                _outboxEntryId = outboxEntryId;
                _syncIssues = syncIssues;
                _maxFolders = maxFolders;
                _untilMail = untilMail;
                _timeBudgetMs = timeBudgetMs;
            }

            internal ComFolderCounts Outcome()
            {
                return new ComFolderCounts(_counts, _allRead && !_timeUsedUp, _mailFound, _timeUsedUp);
            }

            internal void Add(object folder, string path, FolderFacts facts, string? entryId, bool isSyncIssues)
            {
                bool isOutbox = entryId != null && string.Equals(entryId, _outboxEntryId, StringComparison.OrdinalIgnoreCase);
                _counts.Add(new ComFolderCount(path, facts.Name, entryId, facts.Items, facts.IsMailFolder, isSyncIssues, isOutbox));
                _mailFound = _untilMail && !isSyncIssues && !isOutbox && HoldsMail(folder, facts);
            }

            /// <summary>Adds every folder below this one.</summary>
            internal void AddBelow(object folder, string path, int depth, bool inSyncIssues)
            {
                if (Ended())
                {
                    return;
                }

                if (depth > FolderWalkDepthGuard)
                {
                    _allRead = false;
                    return;
                }

                object? children = null;
                try
                {
                    children = ((dynamic)folder).Folders;
                    int count = ((dynamic)children!).Count;
                    for (int i = 1; i <= count && !Ended(); i++)
                    {
                        if (_counts.Count >= _maxFolders)
                        {
                            _allRead = false;
                            return;
                        }

                        object? child = null;
                        try
                        {
                            child = ((dynamic)children!)[i];
                            FolderFacts facts = ReadFolderFacts(child!);
                            string childPath = path.Length == 0 ? facts.Name : path + "/" + facts.Name;
                            bool isSyncIssues = inSyncIssues
                                || (facts.EntryId != null && _syncIssues.Contains(facts.EntryId, StringComparer.OrdinalIgnoreCase));
                            Add(child!, childPath, facts, facts.EntryId, isSyncIssues);
                            if (facts.HasFolders)
                            {
                                AddBelow(child!, childPath, depth + 1, isSyncIssues);
                            }
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                            _allRead = false;
                        }
                        finally
                        {
                            Release(child);
                        }
                    }
                }
                finally
                {
                    Release(children);
                }
            }

            private bool Ended()
            {
                _timeUsedUp |= !_mailFound && SweepBudgetSpent(_timeBudgetMs, _clock.ElapsedMilliseconds);
                return _mailFound || _timeUsedUp;
            }

            /// <summary>
            /// Whether this folder holds a mail. Its table is read up to the first one, because a count does not tell a mail
            /// from the deleted contact in the Deleted Items of a file that holds only contacts.
            /// </summary>
            private bool HoldsMail(object folder, FolderFacts facts)
            {
                if (!facts.IsMailFolder || facts.Items == 0)
                {
                    return false;
                }

                object? table = null;
                try
                {
                    table = ((dynamic)folder).GetTable();
                    SetTableColumns(table!, new[] { "MessageClass" });
                    dynamic t = table!;
                    while (!(bool)t.EndOfTable && !Ended())
                    {
                        Array classes = ReadTableRows(t, TableRowsPerCall);
                        if (classes.Cast<object?>().Any(c => IsMailItemClass(c as string)))
                        {
                            return true;
                        }
                    }

                    return false;
                }
                finally
                {
                    Release(table);
                }
            }
        }

        /// <summary>
        /// STA-side: <see cref="FolderFactProperties"/> of one folder. A property the folder does not have comes back as
        /// an error number in its place: no count is then an unknown count, and an unknown "has folders" is a yes, so
        /// that nothing below it is missed. A folder without the hidden flag is not hidden.
        /// </summary>
        private static FolderFacts ReadFolderFacts(object folder)
        {
            object? accessor = null;
            try
            {
                accessor = ((dynamic)folder).PropertyAccessor;
                Array values = (Array)((dynamic)accessor!).GetProperties(FolderFactProperties);
                int first = values.GetLowerBound(0);
                string name = values.GetValue(first) as string ?? (string)((dynamic)folder).Name;
                return new FolderFacts(
                    name,
                    values.GetValue(first + 1) is int items && items >= 0 ? items : (long?)null,
                    !(values.GetValue(first + 2) is bool hasFolders) || hasFolders,
                    IdText(values.GetValue(first + 3)) ?? TryReadFolderEntryId(folder),
                    values.GetValue(first + 4) as string,
                    values.GetValue(first + 5) is bool hidden && hidden,
                    values.GetValue(first + 6) is int type && type == SearchFolderType);
            }
            finally
            {
                Release(accessor);
            }
        }

        /// <summary>An id as Outlook hands it over, as text or as bytes, in hex; null when there is none. Pure; internal for the live test of the Outbox.</summary>
        internal static string? IdText(object? value)
        {
            if (value is string text)
            {
                return text.Length > 0 ? text : null;
            }

            byte[]? bytes = BinaryValue(value);
            return bytes == null || bytes.Length == 0 ? null : Hex.Upper(bytes);
        }

        /// <summary>One folder's answer to <see cref="FolderFactProperties"/>.</summary>
        private sealed class FolderFacts
        {
            internal FolderFacts(string name, long? items, bool hasFolders, string? entryId, string? containerClass, bool hidden, bool isSearchFolder)
            {
                IsMailFolder = IsMailFolderClass(containerClass);
                IsContactsFolder = !isSearchFolder && IsOneOf(ContactFolders, containerClass);
                Hidden = hidden;
                IsSearchFolder = isSearchFolder;
                Name = name;
                Items = items;
                HasFolders = hasFolders;
                EntryId = entryId;
            }

            internal string Name { get; }

            internal long? Items { get; }

            internal bool HasFolders { get; }

            internal string? EntryId { get; }

            internal bool IsMailFolder { get; }

            /// <summary>Whether it holds contacts of its own; a search folder shows those of other folders.</summary>
            internal bool IsContactsFolder { get; }

            internal bool Hidden { get; }

            internal bool IsSearchFolder { get; }
        }

        /// <inheritdoc />
        public ComFolderRows ReadFolderRows(string folderEntryId, string? storeEntryId, int skipRows)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(folderEntryId))
            {
                throw new ArgumentException("A folder's entry id is required.", nameof(folderEntryId));
            }

            if (skipRows < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(skipRows));
            }

            return _runner.Run(() =>
            {
                (List<ComFolderRow> rows, int? next) = _folderTable.Read(
                    _namespace!, folderEntryId, storeEntryId, FolderRowColumns, skipRows, FolderRowsOf, EncodedRowByteCeiling);
                return new ComFolderRows(rows, next.HasValue);
            });
        }

        // STA-side only.
        private readonly FolderTable _folderTable = new FolderTable();

        /// <summary>
        /// STA-side: the table of one folder, read in pages of about a second each (<see cref="FolderReading{T}"/>). It stays open
        /// where a page stopped, for the call that goes on there, until its last row was read, a page failed, or another folder is asked
        /// for.
        /// </summary>
        internal sealed class FolderTable
        {
            private object? _reading;
            private string? _about;
            private object? _folder;
            private object? _table;

            /// <summary>
            /// One page, from row <paramref name="skipRows"/> on. It ends with the folder, after its second, or where the answer
            /// comes near the largest one the Outlook helper may send. Throws when no folder has the id.
            /// </summary>
            /// <param name="rowsOf">A block of the table, rows by columns, as rows; it may leave rows out.</param>
            /// <param name="bytesOf">The most bytes a row takes in the answer.</param>
            /// <returns>The rows, and what the next page passes over: null when this page is the last one.</returns>
            internal (List<T> Rows, int? NextSkipRows) Read<T>(
                object session, string folderEntryId, string? storeEntryId, string[] columns, int skipRows, Func<Array, List<T>> rowsOf, Func<T, long> bytesOf)
            {
                Stopwatch clock = Stopwatch.StartNew();
                string about = folderEntryId + "/" + storeEntryId;
                bool more = false;
                try
                {
                    if (!(_reading is FolderReading<T> reading) || _about != about || !reading.GoesOnAt(skipRows))
                    {
                        Close();
                        _folder = OpenFolderByEntryId(session, folderEntryId, storeEntryId)
                            ?? throw new InvalidOperationException("Outlook opens no folder with this id.");
                        _table = ((dynamic)_folder).GetTable();
                        dynamic t = _table!;
                        SetTableColumns(_table!, columns);
                        _about = about;
                        reading = new FolderReading<T>(
                            () => (bool)t.EndOfTable,
                            most =>
                            {
                                Array block = ReadTableRows(t, most);
                                return (block.GetLength(0), rowsOf(block));
                            },
                            FolderReading.ValuesAtOnce / columns.Length);
                        _reading = reading;
                    }

                    (List<T> Rows, int? NextSkipRows) page = reading.Step(skipRows, SweepBodyBytesBudget, bytesOf, () => clock.ElapsedMilliseconds);
                    more = page.NextSkipRows.HasValue;
                    return page;
                }
                finally
                {
                    if (!more)
                    {
                        Close();
                    }
                }
            }

            /// <summary>Lets go of the table a page stopped in.</summary>
            internal void Close()
            {
                _reading = null;
                Release(_table);
                Release(_folder);
                _table = null;
                _folder = null;
            }
        }

        /// <summary>
        /// A row's names, numbers, dates and quotes in an answer of the Outlook helper take 170 bytes; T1 holds the longest
        /// row that can be to <see cref="EncodedRowByteCeiling"/>.
        /// </summary>
        private const int RowBytesBesideTheTexts = 200;

        /// <summary>
        /// The most bytes a row takes in an answer of the Outlook helper. A page of rows ends at the latest once these reach half of
        /// what one answer may be (<see cref="SweepBodyBytesBudget"/>, as for a sweep). Pure.
        /// </summary>
        internal static long EncodedRowByteCeiling(ComFolderRow row)
        {
            return RowBytesBesideTheTexts + EncodedBodyByteCeiling(row.EntryId) + EncodedBodyByteCeiling(row.Subject) + EncodedBodyByteCeiling(row.MessageClass);
        }

        /// <summary>
        /// The columns of <see cref="ReadFolderRows"/>, in the order <see cref="FolderRowsOf"/> reads them. The two dates go
        /// by their MAPI tags, because a table hands those over in UTC and a date by its short name in local time (Q11).
        /// </summary>
        private static readonly string[] FolderRowColumns =
        {
            "EntryID", "Subject", "MessageClass", MessageSizeColumn, DeliveryTimeColumn, LastChangeColumn,
        };

        /// <summary>A page of the folder table, rows by columns, as rows. Pure; internal so T1 can hand it a page.</summary>
        internal static List<ComFolderRow> FolderRowsOf(Array page)
        {
            List<ComFolderRow> rows = new List<ComFolderRow>(page.GetLength(0));
            int column0 = page.GetLowerBound(1);
            for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
            {
                object? size = page.GetValue(r, column0 + 3);
                rows.Add(new ComFolderRow(
                    IdText(page.GetValue(r, column0)) ?? string.Empty,
                    page.GetValue(r, column0 + 1) as string,
                    page.GetValue(r, column0 + 2) as string,
                    size is int || size is long ? Convert.ToInt64(size, CultureInfo.InvariantCulture) : (long?)null,
                    ComDateValue.FromTableValue(page.GetValue(r, column0 + 4)),
                    ComDateValue.FromTableValue(page.GetValue(r, column0 + 5))));
            }

            return rows;
        }

        /// <summary>STA-side: the table's next rows as rows by columns. Never empty while the table has not ended.</summary>
        private static Array ReadTableRows(dynamic table, int rows)
        {
            object? read = table.GetArray(rows);
            return read is Array page && page.Rank == 2 && page.GetLength(0) > 0
                ? page
                : throw new InvalidOperationException("Outlook's folder table answered no rows before its end.");
        }

        /// <summary>STA-side: replaces a table's columns with these, in this order.</summary>
        private static void SetTableColumns(object table, IReadOnlyList<string> names)
        {
            object? columns = null;
            try
            {
                columns = ((dynamic)table).Columns;
                ((dynamic)columns!).RemoveAll();
                foreach (string name in names)
                {
                    object? column = null;
                    try
                    {
                        column = ((dynamic)columns!).Add(name);
                    }
                    finally
                    {
                        Release(column);
                    }
                }
            }
            finally
            {
                Release(columns);
            }
        }
    }
}
