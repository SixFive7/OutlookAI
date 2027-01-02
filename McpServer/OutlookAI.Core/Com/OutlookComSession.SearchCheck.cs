// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    // What the search check asks Outlook. Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// The longest text a folder's table hands over; Outlook cuts a longer one off there (Table object, Microsoft).
        /// </summary>
        public const int TableTextLimit = 255;

        /// <summary>
        /// Rows asked for in one call of the table. 110,000 rows took 2.5 s, so a thousand keep Outlook busy for about
        /// 25 ms: under the tenth of a second after which a person notices a window waiting.
        /// </summary>
        internal const int TableRowsPerCall = 1_000;

        private const string DeliveryTimeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E060040";
        private const string SubmitTimeProperty = "http://schemas.microsoft.com/mapi/proptag/0x00390040"; // PR_CLIENT_SUBMIT_TIME
        private const string MessageSizeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E080003";
        private const string CreationTimeColumn = "http://schemas.microsoft.com/mapi/proptag/0x30070040";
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
                            int? mode = ComObjects.TryGetValue(() => (int)((dynamic)probe).ExchangeConnectionMode);
                            int? type = ComObjects.TryGetValue(() => (int)((dynamic)probe).AccountType);

                            string? storeId = null;
                            try
                            {
                                store = ((dynamic)probe).DeliveryStore;
                                object? delivery = store;
                                storeId = delivery == null ? null : TryGetString(() => (string?)((dynamic)delivery).StoreID);
                            }
                            catch (Exception ex) when (IsRefusal(ex))
                            {
                            }

                            found.Add(new ComAccountConnection(address, storeId, mode, type));
                        }
                        catch (Exception ex) when (IsRefusal(ex))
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
                catch (Exception ex) when (IsRefusal(ex))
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
        /// STA-side: the store with this ID, the caller's to release. A mailbox and its second view carry one ID
        /// (<see cref="StoreTwins"/>). By that ID Outlook opens either of them, and one of the two reads from the
        /// server. So the one at the given position is taken, when it still has the ID.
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

        /// <summary>What the walks that count and find folders ask of each folder, in one call.</summary>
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

        /// <summary>
        /// The message classes of what those folders hold. A mail folder such as Deleted Items can hold them too.
        /// </summary>
        private static readonly string[] OtherItems =
        {
            "IPM.Appointment", "IPM.Contact", "IPM.DistList", "IPM.Task", "IPM.StickyNote", "IPM.Activity",
        };

        /// <summary>
        /// Whether a folder of this container class is for mail, which is what the new-mail check reads. The class
        /// comes with the count, where <c>DefaultItemType</c> takes one more call for each folder. A folder without a
        /// class is for mail. Pure.
        /// </summary>
        internal static bool IsMailFolderClass(string? containerClass)
        {
            return !IsOneOf(OtherFolders, containerClass);
        }

        /// <summary>
        /// Whether an item of this message class is mail, for the one question whether a mailbox holds any: everything
        /// but a contact, an appointment and the like, so also a class that did not read. What a search returns is
        /// decided by <see cref="Mapi.MailItemAdmission"/>. Pure.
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
                        // Counting makes no folder, least of all in a shared mailbox. So the Outbox is looked for only
                        // where the store shows that it
                        // is there. Elsewhere it is counted like any folder.
                        syncIssues = LeftOutOfAWholeMailbox(store, _namespace!, storeEntryId);
                        SpecialFolderGuards.ResolveEntryId(
                            new ComSpecialFolderStore(store, _namespace!, storeEntryId, provenOnly: true), SpecialFolders.OlFolderOutbox, out outbox);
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

        /// <summary>Runs off Outlook's own thread: only the profile's name is asked there.</summary>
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
        /// A mailbox's table as <see cref="CountFolders"/> says it. The Outbox and "Sync Issues" are marked where the
        /// mailbox names a folder that is there. Folders that programs are asked not to show are counted too, as
        /// Outlook itself gives them like any other. Null when the table is not all there is. Pure; internal for T1.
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

            // By the folder each stands in, which comes before it, and not by its path: a name can hold a "/".
            HashSet<string?> syncIssues = new HashSet<string?>(table.SyncIssues, OutlookIds.OneFolder);
            foreach (TableFolder folder in table.Folders)
            {
                if (folder.ParentId != null && syncIssues.Contains(folder.ParentId))
                {
                    syncIssues.Add(folder.EntryId);
                }
            }

            return new ComFolderCounts(
                table.Folders.Select(f => new ComFolderCount(
                    f.Path, f.Name, f.EntryId, f.Items, f.IsMailFolder, syncIssues.Contains(f.EntryId),
                    f.EntryId != null && OutlookIds.OneFolder.Equals(f.EntryId, table.Outbox))).ToList(),
                allRead: true);
        }

        /// <summary>
        /// STA-side: the entry ids of the folders that a search of a whole mailbox leaves out: "Sync Issues", with
        /// Outlook's logs and copies of conflicts. Outlook's own box also finds those only when it is asked in that
        /// folder. A mailbox's table names them by the same rule (<see cref="SpecialFolders.SyncIssuesEntryIds"/>). The
        /// query, the check of new mail, the count and the pairing go by what is marked by these ids
        /// (<see cref="ComFolderCount.IsSyncIssues"/>), so with an empty list they take the folder in like any other.
        /// <para>
        /// The Inbox names them, and every Exchange mailbox has an Inbox, so asking for it makes nothing. What the
        /// mailbox itself says of its folders is not relied on, because a shared mailbox can say nothing of them. Were
        /// the folder missed, a copy in "Conflicts" that the index lacks would stop every search over that mailbox.
        /// </para>
        /// </summary>
        internal static IReadOnlyCollection<string> LeftOutOfAWholeMailbox(object store, object session, string storeEntryId) =>
            SpecialFolders.SyncIssuesEntryIds(new ComSpecialFolderStore(store, session, storeEntryId));

        /// <summary>
        /// STA-side: the count from a folder that is open. That folder is included when <paramref name="ownEntryId"/>
        /// names it, and left out when it is the top of a store. Internal so T1 can hand it folders of its own.
        /// </summary>
        internal static ComFolderCounts CountFrom(
            object start, string? ownEntryId, bool includeSubfolders, int maxFolders, bool untilMail, int timeBudgetMs,
            IReadOnlyCollection<string>? syncIssues = null, string? outboxEntryId = null, TimeProvider? time = null)
        {
            FolderCounting counting = new FolderCounting(
                maxFolders, untilMail, timeBudgetMs, syncIssues ?? Array.Empty<string>(), outboxEntryId, time ?? TimeProvider.System);
            FolderWalk walk = new FolderWalk(
                folder =>
                {
                    bool isStart = folder.Names.Count == 0;
                    counting.Add(folder, isStart ? ownEntryId : folder.Facts.EntryId);
                    return !isStart || includeSubfolders;
                },
                counting.MayGoOn);
            if (ownEntryId == null)
            {
                walk.Below(start);
            }
            else
            {
                walk.From(start);
            }

            return counting.Outcome(walk.NotRead);
        }

        /// <summary>
        /// STA-side: one count of folders under way. It ends at the first mail when only that is asked, when its time
        /// is used up, and at the walk's own bounds.
        /// </summary>
        private sealed class FolderCounting
        {
            private readonly int _maxFolders;
            private readonly bool _untilMail;
            private readonly int _timeBudgetMs;
            private readonly IReadOnlyCollection<string> _syncIssues;
            private readonly string? _outboxEntryId;
            private readonly TimeProvider _time;
            private readonly long _began;
            private readonly List<ComFolderCount> _counts = new List<ComFolderCount>();
            private bool _mailFound;
            private bool _timeUsedUp;
            private bool _tooMany;

            /// <summary>How deep the folder of "Sync Issues" stands that the walk is in; null outside of them.</summary>
            private int? _inSyncIssues;

            internal FolderCounting(
                int maxFolders, bool untilMail, int timeBudgetMs, IReadOnlyCollection<string> syncIssues, string? outboxEntryId, TimeProvider time)
            {
                _time = time;
                _began = time.GetTimestamp();
                _outboxEntryId = outboxEntryId;
                _syncIssues = syncIssues;
                _maxFolders = maxFolders;
                _untilMail = untilMail;
                _timeBudgetMs = timeBudgetMs;
            }

            internal ComFolderCounts Outcome(IReadOnlyList<ComNotRead> notRead)
            {
                return new ComFolderCounts(_counts, notRead.Count == 0 && !_tooMany && !_timeUsedUp, _mailFound, _timeUsedUp, notRead);
            }

            internal void Add(WalkedFolder folder, string? entryId)
            {
                FolderFacts facts = folder.Facts;
                if (folder.Names.Count <= _inSyncIssues)
                {
                    _inSyncIssues = null;
                }

                if (_inSyncIssues == null && entryId != null && _syncIssues.Contains(entryId, OutlookIds.OneFolder))
                {
                    _inSyncIssues = folder.Names.Count;
                }

                bool isSyncIssues = _inSyncIssues != null;
                bool isOutbox = entryId != null && OutlookIds.OneFolder.Equals(entryId, _outboxEntryId);
                _counts.Add(new ComFolderCount(folder.Path, facts.Name, entryId, facts.Items, facts.IsMailFolder, isSyncIssues, isOutbox));
                _mailFound = _untilMail && !isSyncIssues && !isOutbox && HoldsMail(folder.Folder, facts);
            }

            internal bool MayGoOn()
            {
                if (Ended())
                {
                    return false;
                }

                _tooMany = _counts.Count >= _maxFolders;
                return !_tooMany;
            }

            private bool Ended()
            {
                _timeUsedUp |= !_mailFound && SweepBudgetSpent(_timeBudgetMs, (long)_time.GetElapsedTime(_began).TotalMilliseconds);
                return _mailFound || _timeUsedUp;
            }

            /// <summary>
            /// Whether this folder holds a mail. Its table is read up to the first one, because a count does not tell a
            /// mail from a deleted contact in the Deleted Items of a file that holds only contacts.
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
        /// STA-side: <see cref="FolderFactProperties"/> of one folder. A property the folder does not have comes back
        /// as an error number in its place. Without a count the count is unknown. Without an answer on folders below
        /// it, it counts as having them, so that none is missed. Without the hidden flag it is not hidden.
        /// </summary>
        internal static FolderFacts ReadFolderFacts(object folder)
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
        internal sealed class FolderFacts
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
        /// STA-side: the tables of folders, read in pages of about a second each (<see cref="FolderReading{T}"/>).
        /// Where a page stopped its table stays open for the call that goes on there, until its last row was read or a
        /// page failed. Two readers that take turns each have their own, also in one folder.
        /// </summary>
        internal sealed class FolderTable
        {
            /// <summary>
            /// The tables kept open at once. Past these the one that was used longest ago is closed, and its reader
            /// passes over the rows it had in a new one.
            /// </summary>
            internal const int KeptOpen = 4;

            /// <summary>The one used last stands last.</summary>
            private readonly List<OpenTable> _open = new List<OpenTable>();

            /// <summary>
            /// One page, from row <paramref name="skipRows"/> on. It ends with the folder, after its second, or where
            /// the answer comes near the largest one the Outlook helper may send. Throws when no folder has the id.
            /// </summary>
            /// <param name="rowsOf">A block of the table, rows by columns, as rows; it may leave rows out.</param>
            /// <param name="bytesOf">The most bytes a row takes in the answer.</param>
            /// <returns>The rows, and what the next page passes over: null when this page is the last one.</returns>
            internal (List<T> Rows, int? NextSkipRows) Read<T>(
                object session, string folderEntryId, string? storeEntryId, string[] columns, int skipRows, Func<Array, List<T>> rowsOf, Func<T, long> bytesOf)
            {
                Stopwatch clock = Stopwatch.StartNew();
                string about = folderEntryId + "/" + storeEntryId;

                // The one used last: an older one at the same row can be of a reading that nobody goes on with.
                OpenTable? open = _open.LastOrDefault(o => o.About == about && o.Reading is FolderReading<T> there && there.GoesOnAt(skipRows));
                bool more = false;
                try
                {
                    if (open != null)
                    {
                        _open.Remove(open);
                    }
                    else
                    {
                        if (_open.Count == KeptOpen)
                        {
                            _open[0].Close();
                            _open.RemoveAt(0);
                        }

                        open = new OpenTable(about);
                        open.Folder = OpenFolderByEntryId(session, folderEntryId, storeEntryId)
                            ?? throw new InvalidOperationException("Outlook opens no folder with this id.");
                        open.Table = ((dynamic)open.Folder).GetTable();
                        dynamic t = open.Table!;
                        SetTableColumns(open.Table!, columns);
                        open.Reading = new FolderReading<T>(
                            () => (bool)t.EndOfTable,
                            most =>
                            {
                                Array block = ReadTableRows(t, most);
                                return (block.GetLength(0), rowsOf(block));
                            },
                            FolderReading.ValuesAtOnce / columns.Length);
                    }

                    (List<T> Rows, int? NextSkipRows) page =
                        ((FolderReading<T>)open.Reading!).Step(skipRows, SweepBodyBytesBudget, bytesOf, () => clock.ElapsedMilliseconds);
                    more = page.NextSkipRows.HasValue;
                    return page;
                }
                finally
                {
                    if (more)
                    {
                        _open.Add(open!);
                    }
                    else
                    {
                        open?.Close();
                    }
                }
            }

            /// <summary>Lets go of every table a page stopped in.</summary>
            internal void Close()
            {
                _open.ForEach(open => open.Close());
                _open.Clear();
            }

            /// <summary>One table, where its last page stopped.</summary>
            private sealed class OpenTable
            {
                internal OpenTable(string about)
                {
                    About = about;
                }

                /// <summary>Which folder it is of.</summary>
                internal string About { get; }

                internal object? Folder { get; set; }

                internal object? Table { get; set; }

                /// <summary>Its <see cref="FolderReading{T}"/>.</summary>
                internal object? Reading { get; set; }

                internal void Close()
                {
                    Release(Table);
                    Release(Folder);
                }
            }
        }

        /// <summary>
        /// A row's names, numbers, dates and quotes take 170 bytes in an answer of the Outlook helper. T1 holds the
        /// longest row there can be to <see cref="EncodedRowByteCeiling(ComFolderRow)"/>.
        /// </summary>
        private const int RowBytesBesideTheTexts = 200;

        /// <summary>
        /// The most bytes a row takes in an answer of the Outlook helper. A page ends at the latest once these reach
        /// half of what one answer may be (<see cref="SweepBodyBytesBudget"/>, as for a sweep). Pure.
        /// </summary>
        internal static long EncodedRowByteCeiling(ComFolderRow row)
        {
            return RowBytesBesideTheTexts + EncodedBodyByteCeiling(row.EntryId) + EncodedBodyByteCeiling(row.Subject) + EncodedBodyByteCeiling(row.MessageClass);
        }

        /// <summary>
        /// The columns of <see cref="ReadFolderRows"/>, in the order <see cref="FolderRowsOf"/> reads them. The two
        /// dates go by their MAPI tags, because a table hands those over in UTC, and a date by its short name in local
        /// time.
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
