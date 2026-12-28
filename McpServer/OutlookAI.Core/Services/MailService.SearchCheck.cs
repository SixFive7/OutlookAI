using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // The search check (question 260): whether a search can find every mail, by comparing how many mails Outlook and
    // the Windows index hold per folder. It only reports; no search asks it yet. What it decides is in
    // OutlookAI.Core.SearchCheck, which asks nothing; what it asks is here.
    public sealed partial class MailService
    {
        private readonly WindowsSearchWatch _searchWatch = new WindowsSearchWatch();
        private readonly DifferenceWatch _differences = new DifferenceWatch();

        /// <summary>
        /// Where mail was found in a mailbox the index does not hold: the mailbox, and the folder when only that was asked
        /// about. Looking for the first mail of an Online Archive asks its server, so it is done once in the life of this
        /// process. One that is emptied after that stays unjudged until the next.
        /// </summary>
        private readonly ConcurrentDictionary<string, ComFolderCounts> _mailFound = new ConcurrentDictionary<string, ComFolderCounts>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Windows Search, which a test replaces.</summary>
        internal IWindowsSearch WindowsSearch { get; set; } = new LiveWindowsSearch();

        /// <summary>The clock the check measures standstills on - one that never goes back - which a test replaces.</summary>
        internal Func<DateTime> SearchCheckClock { get; set; } = () => MonotonicClock.UtcNow;

        /// <summary>The offline periods of the profile's accounts, which a test replaces.</summary>
        internal Func<MailboxOfflinePeriods?> ReadOfflinePeriods { get; set; } = MailboxOfflinePeriods.TryRead;

        /// <summary>
        /// Compares every mailbox Outlook has open with the index, for outlook_health. The list of mailboxes has health's own
        /// time limit. The counting stops by itself after <see cref="HealthPerStoreIndexBudgetMs"/>, between two folders, and
        /// a mailbox that was not counted whole is said to be so: past a call's own limit the Outlook helper is ended, and
        /// a large mailbox is no reason for that.
        /// </summary>
        public SearchCheckView CheckSearch()
        {
            return CheckSearch(new SearchCheckScope(), HealthIndexTimeoutSeconds, HealthProbeBudgetMs, HealthPerStoreIndexBudgetMs);
        }

        /// <summary>What a search's new-mail check read, for <see cref="SearchCheckScope.NewMail"/>: a sweep of this class's own shape.</summary>
        internal static NewMailRead NewMailOf(ComSweepResult sweep, Func<string, DateTime> sinceUtc)
        {
            return NewMailRead.Of(sweep, sinceUtc, SweepPerFolderCap, ToUtc);
        }

        /// <summary>
        /// Compares the folders one search covers with the index, together with what its new-mail check read: counted in
        /// Outlook are those folders and no others, because listing every folder of a large profile took 17 to 37 s.
        /// </summary>
        public SearchCheckView CheckSearch(SearchCheckScope scope)
        {
            return CheckSearch(scope ?? throw new ArgumentNullException(nameof(scope)), SearchIndexTimeoutSeconds, null, null);
        }

        /// <summary>Never throws for what it could not read: that is the verdict cannotJudge, with which step failed and why.</summary>
        private SearchCheckView CheckSearch(SearchCheckScope scope, int indexSeconds, int? outlookMs, int? foldersMs)
        {
            Stopwatch clock = Stopwatch.StartNew();
            if (WindowsSearch.IsRunning() == false)
            {
                return DescribeNotRunning(clock.ElapsedMilliseconds);
            }

            WindowsSearchCalls windowsSearch = new WindowsSearchCalls(WindowsSearch, indexSeconds);
            string step = "Outlook's list of mailboxes";
            try
            {
                IReadOnlyList<ComStoreDetail> open = AskOutlook(GetStoreListingNow, outlookMs);
                IReadOnlyList<ComStoreDetail> listing = ChooseStores(open, scope.StoreEntryId);
                step = "the folder";
                ComFolderDetail? folder = scope.FolderEntryId == null ? null : DescribeFolderToCheck(scope.FolderEntryId, outlookMs);
                step = "the index's list of mailboxes";
                StoreIndexMap? map = ReadStoreIndexMap(indexSeconds, outlookMs);
                IReadOnlyList<StoreScopeInfo> indexStores = IndexStoresOf(map);
                step = "the index's count per folder";
                IndexFolderCounts counts = IndexFolderCounts.Read(
                    _index.Value, IndexSearchService.CurrentUserMapiRoot(), indexStores, FolderWalkAbsoluteCap, indexSeconds);
                step = "Outlook's count per folder";
                List<MailboxToJudge> mailboxes = DescribeMailboxes(
                    listing, open, map, indexStores, counts, scope, folder, windowsSearch, indexSeconds,
                    () => foldersMs.HasValue ? foldersMs.Value - (int)clock.ElapsedMilliseconds : (int?)null);
                IReadOnlyList<string> sharedNames = open.Where(s => s.ExchangeStoreType == 1).Select(s => s.DisplayName).ToList();
                mailboxes.ForEach(m => m.SharedMailboxes = sharedNames);
                if (scope.NewMail != null)
                {
                    step = "the index's count of older mail";
                    foreach (MailboxToJudge mailbox in mailboxes)
                    {
                        AddNewMail(mailbox, scope.NewMail, indexSeconds);
                    }
                }

                // Windows Search is looked at after the counting: when it has work then, nothing it has not finished counts as final.
                step = "the state of Windows Search";
                WindowsSearchReading reading = windowsSearch.Read();
                DateTime now = SearchCheckClock();
                WindowsSearchCondition windows = _searchWatch.Observe(reading, counts.Total, now, out TimeSpan standstill);
                IReadOnlyList<MailboxVerdict> verdicts = SearchCompleteness.Judge(
                    mailboxes, counts, windows,
                    (key, inOutlook, inIndex) => _differences.StoodFor(key, inOutlook, inIndex, windows == WindowsSearchCondition.Done, now));
                return DescribeSearchCheck(verdicts, reading, windows, standstill, clock.ElapsedMilliseconds);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                WindowsSearchReading reading = windowsSearch.Read();
                if (!reading.Running)
                {
                    return DescribeNotRunning(clock.ElapsedMilliseconds);
                }

                return new SearchCheckView
                {
                    Verdict = NameOf(SearchVerdict.CannotJudge),
                    Message = "Whether searches find every mail could not be checked: " + step + " did not come (" + ComObjects.DescribeFailure(ex)
                        + ": " + ex.Message + ").",
                    Failure = ex,
                    WindowsSearch = DescribeWindowsSearch(reading, WindowsSearchWatch.ConditionOf(reading, TimeSpan.Zero), TimeSpan.Zero),
                    ElapsedMs = clock.ElapsedMilliseconds,
                };
            }
        }

        /// <summary>
        /// Outlook's mailboxes as they are now. The list every reader shares is up to five minutes old, and a data file
        /// opened since is on neither side of the comparison: so Outlook is asked how many there are, one short question, and
        /// another number than the list's makes both the list and the map to the index be read again. One closed and another
        /// opened within those minutes is not seen.
        /// </summary>
        private IReadOnlyList<ComStoreDetail> GetStoreListingNow(IOutlookSession session)
        {
            lock (_catalogLock)
            {
                if (_storeListing != null && session.CountStores() != _storeListing.Count)
                {
                    _storeDetailsFetchedUtc = DateTime.MinValue;
                    _storeIndexMapBuiltUtc = DateTime.MinValue;
                }

                return GetStoreListing(session);
            }
        }

        /// <summary>
        /// Every mailbox tied to its place in the index; null when the index holds no mailbox of this user. No map does
        /// not say which of two it is, that or a list that did not come, so the index is then asked once more: a list
        /// that does not come throws its own reason, and one that comes now makes the map after all.
        /// </summary>
        private StoreIndexMap? ReadStoreIndexMap(int indexSeconds, int? outlookMs)
        {
            StoreIndexMap? map = TryGetStoreIndexMap(indexSeconds, outlookMs, retryNow: true);
            if (map != null || _index.Value.ListStoreRoots(IndexSearchService.CurrentUserMapiRoot(), indexSeconds).Count == 0)
            {
                return map;
            }

            return TryGetStoreIndexMap(indexSeconds, outlookMs, retryNow: true)
                ?? throw new InvalidOperationException("Windows Search gives it one time and not the next");
        }

        private T AskOutlook<T>(Func<IOutlookSession, T> ask, int? limitMs)
        {
            return limitMs.HasValue ? _gateway.Run(ask, limitMs.Value) : _gateway.Run(ask);
        }

        /// <summary>The mailboxes to compare: the one asked for, or each once - a second view of a mailbox is judged through its own entry (decision 207 (b)).</summary>
        private static IReadOnlyList<ComStoreDetail> ChooseStores(IReadOnlyList<ComStoreDetail> listing, string? storeEntryId)
        {
            int[] keptEntryOf = StoreTwins.KeptEntryOf(listing);
            List<ComStoreDetail> chosen = listing
                .Where((store, i) => keptEntryOf[i] < 0
                    && (storeEntryId == null || string.Equals(store.StoreId, storeEntryId, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            return storeEntryId == null || chosen.Count > 0
                ? chosen
                : throw new InvalidOperationException("Outlook has no mailbox open with this ID.");
        }

        private ComFolderDetail DescribeFolderToCheck(string folderEntryId, int? outlookMs)
        {
            string? error = null;
            return AskOutlook(s => s.TryDescribeFolder(folderEntryId, out error), outlookMs)
                ?? throw new InvalidOperationException("Outlook opens no folder with this ID (" + (error ?? "no reason given") + ").");
        }

        /// <summary>
        /// Says for each folder of one mailbox in which the search's new-mail check read something what the search finds
        /// there: the mails the check read, and the older ones the index holds. The index is asked for those in one
        /// statement of their own, so that a mail it takes in meanwhile is counted on one side only.
        /// </summary>
        private void AddNewMail(MailboxToJudge mailbox, NewMailRead newMail, int indexSeconds)
        {
            DateTime? border = newMail.BorderUtc(mailbox.Folders.Select(f => f.EntryId));
            if (mailbox.IndexStore == null || border == null)
            {
                return;
            }

            IReadOnlyDictionary<string, long> older = IndexFolderCounts.Read(
                _index.Value, mailbox.IndexStore.StorePrefix, new[] { mailbox.IndexStore }, FolderWalkAbsoluteCap, indexSeconds, border).Of(mailbox.IndexStore);
            mailbox.Folders = mailbox.Folders
                .GroupBy(mailbox.IndexPathOf, StringComparer.OrdinalIgnoreCase)
                .SelectMany(together =>
                {
                    long? read = newMail.CountSince(together.Select(f => f.EntryId).ToList(), border.Value);
                    older.TryGetValue(together.Key, out long held);
                    return together.Select(f => new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.Items, held + read, f.IsMailFolder));
                })
                .ToList();
        }

        /// <summary>
        /// Names the mails of one folder that the index does not hold. It reads the folder's whole table from Outlook
        /// and the folder's whole list from the index, so it runs only when somebody asks for it, never in a search.
        /// </summary>
        public MissingMailsView FindMissingMails(string folderId)
        {
            if (!OutlookIds.TryDecodeFolderId(folderId, "folder_id", out string entryId, out string? problem))
            {
                throw new ArgumentException(problem, nameof(folderId));
            }

            string? error = null;
            ComFolderDetail folder = _gateway.Run(s => s.TryDescribeFolder(entryId, out error))
                ?? throw new ArgumentException("No folder has this ID (" + (error ?? "no reason given") + ").", nameof(folderId));
            IReadOnlyList<ComStoreDetail> stores = _gateway.Run(s => GetStoreDetails(s));
            StoreIndexMap? map = ReadStoreIndexMap(SearchIndexTimeoutSeconds, null);
            IReadOnlyList<StoreScopeInfo> indexStores = IndexStoresOf(map);
            IndexFolderCounts counts = IndexFolderCounts.Read(
                _index.Value, IndexSearchService.CurrentUserMapiRoot(), indexStores, FolderWalkAbsoluteCap, SearchIndexTimeoutSeconds);
            ComStoreDetail store = stores.FirstOrDefault(d => string.Equals(d.StoreId, folder.StoreEntryId, StringComparison.OrdinalIgnoreCase))
                ?? throw new InvalidOperationException("Outlook lists no mailbox for this folder.");
            MailboxToJudge mailbox = new MailboxToJudge { Name = store.DisplayName, StoreId = StoreIdOf(store) };
            FindInIndex(mailbox, store, stores, map, indexStores, counts, SearchIndexTimeoutSeconds);
            if (mailbox.IndexStore == null)
            {
                throw new InvalidOperationException("'" + store.DisplayName + "' is not in the index, so all of its mail is missing there.");
            }

            // Every Outlook folder the index files under the same path is read, or a namesake's mail would look like a leftover.
            string joined = FolderScopeResolver.JoinNames(folder.PathSegments);
            string indexPath = mailbox.IndexPathOf(new OutlookFolderCount(joined, folder.Name, folder.EntryId, folder.ItemCount));
            List<string> together = _gateway.Run(s => s.CountFolders(
                    store.StoreId, store.ProfilePosition, null, includeSubfolders: true, FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0)).Folders
                .Where(f => f.EntryId != null && string.Equals(
                    mailbox.IndexPathOf(new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.Items)), indexPath, StringComparison.OrdinalIgnoreCase))
                .Select(f => f.EntryId!)
                .ToList();
            if (together.Count == 0)
            {
                together.Add(folder.EntryId);
            }

            List<ComFolderRow> mails = together.SelectMany(id => ReadMails(id, store.StoreId)).ToList();
            IReadOnlyList<IndexFolderRow> entries = _index.Value.ReadFolderRows(
                mailbox.IndexStore.StorePrefix, "/" + mailbox.IndexStore.StoreDisplayName + "/" + indexPath, SearchIndexTimeoutSeconds);
            MissingMailsResult pairs = MissingMails.Pair(mails, entries);
            return new MissingMailsView
            {
                Folder = joined,
                Store = store.DisplayName,
                InOutlook = mails.Count,
                InIndex = entries.Count,
                Missing = pairs.Missing.Select(DescribeMissing).ToList(),
                IndexedAsTheyWere = pairs.IndexedAsItWas.Select(DescribeMissing).ToList(),
                Leftovers = pairs.Leftovers,
            };
        }

        /// <summary>
        /// Every mail of one folder as Outlook's table shows it, each once. A mail that comes in or goes between two pages
        /// shifts the rows, and then one is read twice or not at all; so a page begins with the last row of the one before
        /// it, and when another mail stands there the folder is read again from its start, once. Should it shift then too,
        /// the answer can lack a mail, but it never holds one twice: that would make a mail look missing that is not.
        /// </summary>
        private IReadOnlyList<ComFolderRow> ReadMails(string folderEntryId, string storeEntryId)
        {
            IReadOnlyList<ComFolderRow> mails = ReadPages(folderEntryId, storeEntryId, out bool shifted);
            return shifted ? ReadPages(folderEntryId, storeEntryId, out _) : mails;
        }

        private IReadOnlyList<ComFolderRow> ReadPages(string folderEntryId, string storeEntryId, out bool shifted)
        {
            List<ComFolderRow> mails = new List<ComFolderRow>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            shifted = false;
            int read = 0;
            string? last = null;
            ComFolderRows page;
            do
            {
                int skip = Math.Max(0, read - 1);
                page = _gateway.Run(s => s.ReadFolderRows(folderEntryId, storeEntryId, skip));
                shifted |= last != null && !string.Equals(page.Rows.FirstOrDefault()?.EntryId, last, StringComparison.OrdinalIgnoreCase);
                mails.AddRange(page.Rows.Where(row => seen.Add(row.EntryId)));
                read = skip + page.Rows.Count;
                last = page.Rows.LastOrDefault()?.EntryId;
            }
            while (page.More);
            return mails;
        }

        private static MissingMailView DescribeMissing(ComFolderRow mail)
        {
            return new MissingMailView { EntryId = mail.EntryId, Subject = mail.Subject, ReceivedUtc = mail.ReceivedUtc, SizeBytes = mail.Size };
        }

        /// <summary>Every store root the index lists, once: those tied to a mailbox, those claimed by two, and the rest.</summary>
        private static IReadOnlyList<StoreScopeInfo> IndexStoresOf(StoreIndexMap? map)
        {
            if (map == null)
            {
                return Array.Empty<StoreScopeInfo>();
            }

            return map.Stores.Where(m => m.Root != null).Select(m => m.Root!)
                .Concat(map.Stores.SelectMany(m => m.Contested))
                .Concat(map.Unclaimed)
                .GroupBy(r => r.StorePrefix, StringComparer.OrdinalIgnoreCase)
                .Select(g => g.First())
                .ToList();
        }

        /// <summary>
        /// Ties a mailbox to its place in the index. A mailbox the profile lists twice, as an account of its own and as a
        /// shared mailbox of another account, can be in the index twice as well (measured 2026-12-28): it goes by its own
        /// place, and by the shared one only when the index holds no other.
        /// </summary>
        private void FindInIndex(
            MailboxToJudge mailbox,
            ComStoreDetail store,
            IReadOnlyList<ComStoreDetail> open,
            StoreIndexMap? map,
            IReadOnlyList<StoreScopeInfo> indexStores,
            IndexFolderCounts counts,
            int indexSeconds)
        {
            mailbox.FiledAs = store.ExchangeStoreType == 1 ? store.DisplayName : null;
            mailbox.IndexStore = FindIndexStore(store, map, indexStores, counts, indexSeconds);
            ComStoreDetail? shared = mailbox.IndexStore != null
                ? null
                : open.FirstOrDefault(other => !ReferenceEquals(other, store) && other.OpenFailure == null && other.ExchangeStoreType == 1
                    && StoreTwins.SameMailbox(store, other) && FindIndexStore(other, map, indexStores, counts, indexSeconds) != null);
            if (shared != null)
            {
                mailbox.FiledAs = shared.DisplayName;
                mailbox.IndexStore = FindIndexStore(shared, map, indexStores, counts, indexSeconds);
            }
        }

        /// <summary>What ties a store to the index. The second view of a mailbox has the same ID as its own entry and is not asked.</summary>
        private static StoreIndexMatch? MatchOf(ComStoreDetail store, StoreIndexMap? map)
        {
            return map?.Stores.FirstOrDefault(m =>
                m.Store.SecondViewOf == null && string.Equals(m.Store.StoreEntryId, store.StoreId, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// The index store a mailbox's mail is filed under: its own, or for a shared mailbox the one account that holds
        /// folders below the mailbox's name. Null when there is none, or more than one.
        /// </summary>
        private StoreScopeInfo? FindIndexStore(
            ComStoreDetail store, StoreIndexMap? map, IReadOnlyList<StoreScopeInfo> indexStores, IndexFolderCounts counts, int indexSeconds)
        {
            StoreIndexMatch? match = MatchOf(store, map);
            if (store.ExchangeStoreType == 1)
            {
                IReadOnlyList<string> holding = counts.StoresHolding(store.DisplayName);
                return holding.Count == 1
                    ? indexStores.First(r => string.Equals(r.StorePrefix, holding[0], StringComparison.OrdinalIgnoreCase))
                    : null;
            }

            if (match?.Kind == StoreIndexMatchKind.NameRule && !store.NameUnreadable)
            {
                StoreScopeInfo? byName = FindByNameRule(store.DisplayName, indexSeconds);
                return byName == null
                    ? null
                    : indexStores.FirstOrDefault(r => string.Equals(r.StorePrefix, byName.StorePrefix, StringComparison.OrdinalIgnoreCase));
            }

            return match?.Root;
        }

        private List<MailboxToJudge> DescribeMailboxes(
            IReadOnlyList<ComStoreDetail> listing,
            IReadOnlyList<ComStoreDetail> open,
            StoreIndexMap? map,
            IReadOnlyList<StoreScopeInfo> indexStores,
            IndexFolderCounts counts,
            SearchCheckScope scope,
            ComFolderDetail? folder,
            WindowsSearchCalls windowsSearch,
            int indexSeconds,
            Func<int?> timeLeftMs)
        {
            ComConnectionModes connection = _gateway.Run(s => s.ReadConnectionModes());
            bool anyExchange = listing.Any(d => d.OpenFailure == null && d.ExchangeStoreType != 3);
            MailboxOfflinePeriods? periods = anyExchange ? ReadOfflinePeriods() : null;
            List<MailboxToJudge> mailboxes = new List<MailboxToJudge>();
            foreach (ComStoreDetail store in listing)
            {
                MailboxFacts facts = new MailboxFacts
                {
                    Opened = store.OpenFailure == null,
                    IsExchange = store.ExchangeStoreType.HasValue ? store.ExchangeStoreType.Value != 3 : (bool?)null,
                    IsShared = store.ExchangeStoreType == 1,
                    IsCached = store.IsCachedExchange,
                    IsServerCopy = connection.IsServerCopy(store.StoreId),
                };
                MailboxToJudge mailbox = new MailboxToJudge { Name = store.DisplayName, StoreId = StoreIdOf(store) };
                mailboxes.Add(mailbox);
                if (!facts.Opened)
                {
                    mailbox.Obstacles = MailboxReadiness.ObstaclesOf(facts);
                    continue;
                }

                if (facts.IsExchange == false || facts.IsCached == true || facts.IsShared)
                {
                    FindInIndex(mailbox, store, open, map, indexStores, counts, indexSeconds);
                }

                if (timeLeftMs() <= 0)
                {
                    facts.FoldersAllRead = false;
                    mailbox.FoldersNotReadBecause = CountingTimeUsedUp;
                }
                else
                {
                    bool listedTwice = open.Count(other => string.Equals(other.StoreId, store.StoreId, StringComparison.OrdinalIgnoreCase)) > 1;
                    ReadFolderCounts(store, listedTwice, mailbox, facts, counts, scope, folder, timeLeftMs);
                }

                facts.InTheIndex = mailbox.IndexStore != null;
                StoreIndexMatch? match = MatchOf(store, map);
                facts.SharesItsIndexStore = facts.IsShared
                    ? counts.StoresHolding(store.DisplayName).Count > 1
                    : match?.Kind == StoreIndexMatchKind.Ambiguous;
                facts.IndexedAtAnotherPlace = facts.IsExchange == false && !facts.InTheIndex && match != null
                    && map!.Unclaimed.Any(root => StoreIndexMatcher.NamesAgree(match.Store.OwnName, root));
                if (facts.IsShared && (facts.InTheIndex || facts.SharesItsIndexStore))
                {
                    // Outlook says "not cached" of a shared mailbox that is cached and indexed (measured, as list_accounts knows).
                    facts.IsCached = true;
                }

                if (facts.IsExchange == false || facts.IsCached == true)
                {
                    facts.InWindowsSearchScope = windowsSearch.Indexes(ScopeUrlOf(mailbox));
                    if (facts.IsExchange != false)
                    {
                        mailbox.NotEstablished = MailboxReadiness.DownloadNotEstablished;
                        ComAccountConnection? account = connection.AccountOf(store.StoreId);
                        facts.ConnectionMode = account?.Mode ?? connection.ProfileMode;

                        // Which account opened a shared mailbox is not known, so it follows them all: those that use Exchange,
                        // because no other has such a period or opens such a mailbox.
                        facts.KeepsAllMail = account != null
                            ? periods?.KeepsAllMail(account.SmtpAddress)
                            : periods?.SharedMailboxKeepsAllMail(connection.Accounts.Where(a => a.UsesExchange).Select(a => a.SmtpAddress));
                    }
                }

                mailbox.Obstacles = MailboxReadiness.ObstaclesOf(facts);
            }

            return mailboxes;
        }

        /// <summary>Why a mailbox was not counted, or not to its end, in outlook_health; a search takes the time it needs.</summary>
        private static readonly string CountingTimeUsedUp =
            "the " + (HealthPerStoreIndexBudgetMs / 1000).ToString(CultureInfo.InvariantCulture) + " seconds outlook_health has for it were used up";

        /// <summary>
        /// Counts the folders in scope as Outlook has them (PR_CONTENT_COUNT): no item is opened. Of a mailbox the index
        /// does not hold only one thing is asked, whether there is any mail to miss, and of an Exchange mailbox only until
        /// a mail was found (<see cref="_mailFound"/>). A count that fails or stops short
        /// leaves the mailbox unjudged, with the reason.
        /// <para>
        /// One folder of a shared mailbox is counted with the whole mailbox, and so is one of a mailbox the profile lists
        /// twice. The index files a shared mailbox's folders by their bare names, so what it holds of <c>A/2025</c> is
        /// what it holds of <c>B/2025</c> too; and a folder's id does not say in which of two entries of one mailbox it is
        /// opened, where the entry itself does.
        /// </para>
        /// </summary>
        private void ReadFolderCounts(
            ComStoreDetail store, bool listedTwice, MailboxToJudge mailbox, MailboxFacts facts, IndexFolderCounts counts, SearchCheckScope scope,
            ComFolderDetail? folder, Func<int?> timeLeftMs)
        {
            // The top of a mailbox is the mailbox: it has no folder path of its own.
            string above = folder == null || folder.IsStoreRoot ? string.Empty : FolderScopeResolver.JoinNames(folder.PathSegments);
            mailbox.WholeMailbox = above.Length == 0 && (folder == null || scope.IncludeSubfolders);
            ComFolderCounts Read(bool whole, bool untilMail) => _gateway.Run(s => s.CountFolders(
                store.StoreId, store.ProfilePosition, whole ? null : folder!.EntryId, whole || scope.IncludeSubfolders, FolderWalkAbsoluteCap, untilMail,
                timeLeftMs() is int left ? Math.Max(1, left) : 0));
            ComFolderCounts LookForMail(bool whole)
            {
                string place = store.StoreId + (whole ? string.Empty : "/" + folder!.EntryId + "/" + scope.IncludeSubfolders);
                if (facts.IsExchange != false && _mailFound.TryGetValue(place, out ComFolderCounts? before))
                {
                    return before;
                }

                ComFolderCounts looked = Read(whole, untilMail: true);
                if (looked.MailFound)
                {
                    _mailFound[place] = looked;
                }

                return looked;
            }

            static bool HoldsMail(IEnumerable<OutlookFolderCount> folders) => folders.Any(f => f.IsMailFolder && f.Items != 0);
            try
            {
                ComFolderCounts? read = null;
                bool? wholeHoldsMail = null;
                if (mailbox.IndexStore != null)
                {
                    bool whole = mailbox.WholeMailbox || mailbox.FiledAs != null || listedTwice;
                    read = Read(whole, untilMail: false);
                    List<OutlookFolderCount> all = read.Folders
                        .Select(f => new OutlookFolderCount(
                            whole || above.Length == 0 ? f.Path : f.Path.Length == 0 ? above : above + "/" + f.Path, f.Name, f.EntryId, f.Items,
                            isMailFolder: f.IsMailFolder))
                        .ToList();
                    wholeHoldsMail = whole ? HoldsMail(all) : (bool?)null;
                    mailbox.Folders = whole && !mailbox.WholeMailbox ? FiledWith(mailbox, all, folder!.EntryId, above, scope.IncludeSubfolders) : all;

                    // Of a shared mailbox Outlook can keep the calendar here and read the mail from the server. The index then
                    // holds the one and not the other, and that is no mail Windows Search failed to read.
                    IReadOnlyDictionary<string, long> held = counts.Of(mailbox.IndexStore);
                    if (mailbox.FiledAs != null && !all.Any(f => f.IsMailFolder && held.ContainsKey(mailbox.IndexPathOf(f))))
                    {
                        mailbox.IndexStore = null;
                        mailbox.Folders = Array.Empty<OutlookFolderCount>();
                        read = null;
                    }
                }

                facts.HoldsMail = HoldsMail(mailbox.Folders);
                if (read == null)
                {
                    read = LookForMail(mailbox.WholeMailbox);
                    facts.HoldsMail = read.MailFound;
                }

                mailbox.FoldersNotReadBecause = NotReadBecause(read, mailbox, counts);
                facts.FoldersAllRead = mailbox.FoldersNotReadBecause == null;
                if (facts.IsExchange != false && facts.FoldersAllRead && !facts.HoldsMail)
                {
                    // An empty folder says nothing about its mailbox, and an empty mailbox can be one whose mail is still to come.
                    ComFolderCounts? more = mailbox.WholeMailbox || wholeHoldsMail.HasValue ? null : LookForMail(whole: true);
                    facts.IsEmpty = more == null ? wholeHoldsMail != true : more.AllRead && !more.MailFound;
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                facts.FoldersAllRead = false;
                mailbox.FoldersNotReadBecause = ComObjects.DescribeFailure(ex) + ": " + ex.Message;
            }
        }

        /// <summary>Why a mailbox's folders cannot be compared; null when each was read and has its number.</summary>
        private static string? NotReadBecause(ComFolderCounts read, MailboxToJudge mailbox, IndexFolderCounts counts)
        {
            if (read.MailFound)
            {
                return null;
            }

            if (!read.AllRead)
            {
                return read.TimeUsedUp ? CountingTimeUsedUp : "Outlook did not open every folder";
            }

            OutlookFolderCount? uncounted = mailbox.Folders.FirstOrDefault(f => f.IsMailFolder && f.Items == null);
            if (uncounted != null)
            {
                return "Outlook does not say how many mails its folder '" + uncounted.Path + "' holds";
            }

            return counts.Cut && mailbox.IndexStore != null
                ? "the index has more than " + FolderWalkAbsoluteCap.ToString("N0", CultureInfo.InvariantCulture) + " folders, and only so many are read"
                : null;
        }

        /// <summary>
        /// Of a mailbox's folders the one that was asked for, with or without what is below it, and every other folder the
        /// index files under the same path as one of these.
        /// </summary>
        private static List<OutlookFolderCount> FiledWith(
            MailboxToJudge mailbox, IReadOnlyList<OutlookFolderCount> all, string folderEntryId, string path, bool includeSubfolders)
        {
            if (path.Length == 0)
            {
                // The top of the mailbox without its folders: no mail stands there.
                return new List<OutlookFolderCount>();
            }

            string top = all.FirstOrDefault(f => string.Equals(f.EntryId, folderEntryId, StringComparison.OrdinalIgnoreCase))?.Path ?? path;
            HashSet<string> filed = new HashSet<string>(
                all.Where(f => string.Equals(f.Path, top, StringComparison.OrdinalIgnoreCase)
                        || (includeSubfolders && f.Path.StartsWith(top + "/", StringComparison.OrdinalIgnoreCase)))
                    .Select(mailbox.IndexPathOf),
                StringComparer.OrdinalIgnoreCase);
            return filed.Count > 0
                ? all.Where(f => filed.Contains(mailbox.IndexPathOf(f))).ToList()
                : throw new InvalidOperationException("Outlook does not list the folder '" + path + "'");
        }

        /// <summary>The address Windows Search is asked about: the mailbox's own place in the index, or all of this user's mail.</summary>
        private static string ScopeUrlOf(MailboxToJudge mailbox)
        {
            if (mailbox.IndexStore == null)
            {
                return IndexSearchService.CurrentUserMapiRoot();
            }

            return (mailbox.FiledAs != null ? DelegateScope(mailbox.IndexStore, mailbox.FiledAs) : mailbox.IndexStore.StorePrefix) + "/";
        }

        /// <summary>
        /// One check's questions to the Windows Search service, each given up on after the time an index query has: health's
        /// four seconds, or a search's own. After the first that is late no other is asked. With ten mailboxes and a hung
        /// service that is one wait instead of eleven, and the check as a whole then says that Windows Search did not answer.
        /// </summary>
        private sealed class WindowsSearchCalls
        {
            private readonly IWindowsSearch _windowsSearch;
            private readonly int _seconds;
            private bool _late;

            internal WindowsSearchCalls(IWindowsSearch windowsSearch, int seconds)
            {
                _windowsSearch = windowsSearch;
                _seconds = seconds;
            }

            /// <summary>What it is doing; when it was late with this or an earlier answer, a reading that says so.</summary>
            internal WindowsSearchReading Read()
            {
                return Ask(_windowsSearch.Read, null)
                    ?? new WindowsSearchReading { Error = "no answer within " + _seconds.ToString(CultureInfo.InvariantCulture) + " seconds" };
            }

            /// <summary>
            /// Whether it is told to index this; null when it does not say. A late answer is no reason against one mailbox: it
            /// counts as a yes here, and <see cref="Read"/> says it of all of them.
            /// </summary>
            internal bool? Indexes(string url)
            {
                bool? included = Ask(() => _windowsSearch.Indexes(url), null);
                return _late ? true : included;
            }

            private T Ask<T>(Func<T> ask, T whenLate)
            {
                if (_late)
                {
                    return whenLate;
                }

                Task<T> asked = Task.Run(ask);
                _late = !asked.Wait(TimeSpan.FromSeconds(_seconds));
                return _late ? whenLate : asked.Result;
            }
        }

        /// <summary>The whole answer when the service does not run: the index takes nothing in, and nothing else is asked.</summary>
        private static SearchCheckView DescribeNotRunning(long elapsedMs)
        {
            WindowsSearchReading reading = new WindowsSearchReading { Running = false };
            return new SearchCheckView
            {
                Verdict = NameOf(SearchVerdict.Stopped),
                Message = "The Windows Search service does not run, so the index takes in no mail. It has to be started before searches can find new mail.",
                WindowsSearch = DescribeWindowsSearch(reading, WindowsSearchCondition.Stopped, TimeSpan.Zero),
                ElapsedMs = elapsedMs,
            };
        }

        private static SearchCheckView DescribeSearchCheck(
            IReadOnlyList<MailboxVerdict> verdicts, WindowsSearchReading reading, WindowsSearchCondition windows, TimeSpan standstill, long elapsedMs)
        {
            SearchVerdict worst = verdicts.Count == 0 ? SearchVerdict.CannotJudge : verdicts.Max(v => v.Verdict);
            return new SearchCheckView
            {
                Verdict = NameOf(worst),
                Message = verdicts.Count == 0 ? "Outlook has no mailbox open to check." : MessageFor(worst, verdicts, reading, windows),
                WindowsSearch = DescribeWindowsSearch(reading, windows, standstill),
                AskAgainInSeconds = NextLook(verdicts, windows)?.Seconds,
                Mailboxes = verdicts.Select(v => DescribeMailbox(v, windows)).ToList(),
                ElapsedMs = elapsedMs,
            };
        }

        /// <summary>
        /// While Windows Search is idle and a difference is too young to be final: in how many seconds to look again, and
        /// whether a difference that still stands then is final. The first time is when Windows Search has heard of the
        /// change as a rule, because a search that waits for it need not wait for the last word. Null in every other case.
        /// </summary>
        private static (int Seconds, bool Final)? NextLook(IReadOnlyList<MailboxVerdict> verdicts, WindowsSearchCondition windows)
        {
            List<FolderVerdict> young = windows != WindowsSearchCondition.Done
                ? new List<FolderVerdict>()
                : verdicts.SelectMany(v => v.Folders).Where(f => f.Verdict == SearchVerdict.Behind).ToList();
            if (young.Count == 0)
            {
                return null;
            }

            TimeSpan stood = young.Min(f => f.Stood);
            bool final = stood >= DifferenceWatch.LongestAnnouncementSeen;
            TimeSpan until = final ? DifferenceWatch.AnnouncementTime : DifferenceWatch.LongestAnnouncementSeen;
            return ((int)Math.Ceiling((until - stood).TotalSeconds), final);
        }

        private static WindowsSearchView DescribeWindowsSearch(WindowsSearchReading reading, WindowsSearchCondition windows, TimeSpan standstill)
        {
            bool hasWork = windows == WindowsSearchCondition.Working || windows == WindowsSearchCondition.Stuck;
            return new WindowsSearchView
            {
                Condition = NameOf(windows),
                Status = reading.StatusName,
                PausedBecause = reading.PausedBecause,
                Waiting = reading.Status == null ? (long?)null : reading.Waiting,
                SecondsWithoutProgress = hasWork ? (long)standstill.TotalSeconds : (long?)null,
                StuckAfterSeconds = hasWork ? (long)WindowsSearchWatch.StuckAfter.TotalSeconds : (long?)null,
                Error = reading.Error,
            };
        }

        private static MailboxCheckView DescribeMailbox(MailboxVerdict verdict, WindowsSearchCondition windows)
        {
            List<FolderVerdict> differing = verdict.Folders.Where(f => f.Verdict != SearchVerdict.Complete && f.InOutlook != f.InIndex).ToList();
            bool judged = verdict.Verdict != SearchVerdict.CannotJudge;

            // While Windows works or stands still every folder can differ, and none of that is about the folder.
            bool named = differing.Count > 0 && (windows == WindowsSearchCondition.Done
                || differing.Any(f => f.Verdict == SearchVerdict.MoreInIndex || f.Verdict == SearchVerdict.CannotJudge));
            return new MailboxCheckView
            {
                Store = verdict.Mailbox.Name,
                StoreId = verdict.Mailbox.StoreId,
                Verdict = NameOf(verdict.Verdict),
                Obstacles = verdict.Mailbox.Obstacles.Count == 0
                    ? null
                    : verdict.Mailbox.Obstacles.Select(o => MailboxReadiness.Describe(o, verdict.Mailbox.Name, verdict.Mailbox.FoldersNotReadBecause)).ToList(),
                NotEstablished = verdict.Mailbox.NotEstablished,
                FoldersCompared = verdict.Folders.Count,
                InOutlook = judged || verdict.Folders.Count > 0 ? verdict.InOutlook : (long?)null,
                InIndex = judged || verdict.Folders.Count > 0 ? verdict.InIndex : (long?)null,
                Missing = judged && verdict.Missing > 0 ? verdict.Missing : (long?)null,
                Leftover = judged && verdict.Leftover > 0 ? verdict.Leftover : (long?)null,
                FoldersDiffering = differing.Count > 0 ? differing.Count : (int?)null,
                Folders = !named
                    ? null
                    : differing.Select(f => new FolderCheckView
                    {
                        Folder = f.Path,
                        FolderIds = f.FolderEntryIds.Count == 0
                            ? null
                            : f.FolderEntryIds.Select(id => OutlookIds.FolderIdFromEntryId(id) ?? id).ToList(),
                        Verdict = NameOf(f.Verdict),
                        InOutlook = f.InOutlook,
                        InIndex = f.InIndex,
                    }).ToList(),
            };
        }

        /// <summary>
        /// The check's outcome in a sentence or two. It says what was compared and what was not; it does not say a search
        /// refuses, because none does yet.
        /// </summary>
        private static string MessageFor(
            SearchVerdict worst, IReadOnlyList<MailboxVerdict> verdicts, WindowsSearchReading reading, WindowsSearchCondition windows)
        {
            string NamesOf(Func<MailboxVerdict, bool> which) => string.Join(", ", verdicts.Where(which).Select(v => "'" + v.Mailbox.Name + "'"));
            string names = NamesOf(v => v.Verdict == worst);
            long missingMails = verdicts.Sum(v => v.Missing);
            string missing = missingMails.ToString(CultureInfo.InvariantCulture);
            string knownMissing = missingMails == 0 ? string.Empty : " " + missing + " mail(s) are not in the index, in " + names + ".";
            switch (worst)
            {
                case SearchVerdict.Complete:
                    long gone = verdicts.Sum(v => v.Leftover);
                    string notEstablished = NamesOf(v => v.Mailbox.NotEstablished != null);
                    return "Every folder that holds mail in Outlook on this PC holds as many in the index. That counts mails, not the words in them."
                        + (gone == 0
                            ? string.Empty
                            : " The index also holds " + gone.ToString(CultureInfo.InvariantCulture) + " entries of folders that are empty or gone in Outlook.")
                        + (notEstablished.Length == 0
                            ? string.Empty
                            : " Not checked: whether Outlook has everything of " + notEstablished + " from the server.");
                case SearchVerdict.MoreInIndex:
                    return "The index holds entries of mail that is no longer in Outlook, in " + names + ". Such an entry can hide that a mail is missing.";
                case SearchVerdict.UnreadableMails:
                    return "Windows Search is done and " + missing + " mail(s) are not in the index, in " + names
                        + ": it cannot read them. Searches do not find them.";
                case SearchVerdict.Behind when windows == WindowsSearchCondition.Done:
                    (int seconds, bool final) = NextLook(verdicts, windows)!.Value;
                    return "Outlook and the index do not hold the same mails in " + names + ", and " + missing + " mail(s) are not in the index. "
                        + "Windows Search is idle, but it hears of a change in Outlook only after a while. Ask again in "
                        + seconds.ToString(CultureInfo.InvariantCulture) + " seconds"
                        + (final ? ": if the numbers are still the same then, they stay so." : "; by then it has heard of it as a rule.");
                case SearchVerdict.Behind:
                    return "Windows Search is still working on " + names + ": " + missing + " mail(s) are not in the index yet, and "
                        + reading.Waiting.ToString(CultureInfo.InvariantCulture) + " item(s) wait"
                        + (reading.PausedBecause == null ? "." : ". It is paused because " + reading.PausedBecause + ", and goes on by itself.");
                case SearchVerdict.NoAnswer:
                    return "Windows Search did not say what it is doing (" + reading.Error + "), so whether the index still takes in mail is not known."
                        + knownMissing + " Ask again: a busy PC is late too.";
                case SearchVerdict.Stopped:
                    return (windows == WindowsSearchCondition.Stuck
                            ? "Windows Search has stopped moving. Restarting the Windows Search service has cured that before."
                            : reading.PausedBecause == null
                                ? "Windows Search is shutting down."
                                : "Windows Search is paused because " + reading.PausedBecause + ".")
                        + knownMissing + " Equal numbers say nothing meanwhile: mail that came can have taken the place of mail that went.";
                default:
                    return "Whether searches find every mail cannot be told for " + names + ". The reasons stand with each.";
            }
        }

        /// <summary>A value of one of the check's enums as the tool spells it: its name with a small first letter.</summary>
        private static string NameOf(Enum value)
        {
            string name = value.ToString();
            return char.ToLowerInvariant(name[0]) + name.Substring(1);
        }
    }
}
