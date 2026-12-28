using System;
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
    // the Windows index hold per folder. A search answers or refuses by it (MailService.SearchFrame.cs) and outlook_health
    // reports it. What it decides is in OutlookAI.Core.SearchCheck, which asks nothing; what it asks is here.
    public sealed partial class MailService
    {
        /// <summary>
        /// Rows of a folder's table per call to Outlook. An answer must fit the 64 MB one message to the Outlook helper
        /// may carry, and a row takes at most about 2,000 bytes there: 255 characters of subject at 6 bytes each when
        /// they are escaped, and some 400 for the rest. That is 33,000 rows, rounded down.
        /// </summary>
        internal const int FolderRowsPerCall = 30_000;

        private readonly WindowsSearchWatch _searchWatch = new WindowsSearchWatch();
        private readonly DifferenceWatch _differences = new DifferenceWatch();

        /// <summary>Windows Search, which a test replaces.</summary>
        internal IWindowsSearch WindowsSearch { get; set; } = new LiveWindowsSearch();

        /// <summary>The clock the check measures standstills on - one that never goes back - which a test replaces.</summary>
        internal Func<DateTime> SearchCheckClock { get; set; } = () => MonotonicClock.UtcNow;

        /// <summary>The offline periods of the profile's accounts, which a test replaces.</summary>
        internal Func<MailboxOfflinePeriods?> ReadOfflinePeriods { get; set; } = MailboxOfflinePeriods.TryRead;

        /// <summary>
        /// Compares every mailbox Outlook has open with the index, for outlook_health. Every call to Outlook has health's
        /// own time limit, and the mailboxes that are not reached within <see cref="HealthPerStoreIndexBudgetMs"/> are
        /// said to be so. The mailboxes the user left out of searches are named and not compared.
        /// </summary>
        public SearchCheckView CheckSearch()
        {
            IReadOnlyList<LeftOutMailbox> leftOut = LeftOut.Read();
            SearchCheckView check = CheckSearch(
                new SearchCheckScope { LeavingOut = leftOut.Select(m => m.StoreEntryId).ToList() },
                HealthIndexTimeoutSeconds, HealthProbeBudgetMs, HealthPerStoreIndexBudgetMs);
            NameLeftOut(check, leftOut);
            return check;
        }

        /// <summary>What a search's new-mail check read, for <see cref="SearchCheckScope.NewMail"/>: a sweep of this class's own shape.</summary>
        internal static NewMailRead NewMailOf(ComSweepResult sweep, Func<string?, DateTime> sinceUtc)
        {
            return NewMailRead.Of(sweep, sinceUtc, SweepPerFolderCap, ToUtc);
        }

        /// <summary>
        /// Compares the folders one search covers with the index, together with what its new-mail check read: counted in
        /// Outlook are those folders and no others, because listing every folder of a large profile took 17 to 37 s.
        /// </summary>
        public SearchCheckView CheckSearch(SearchCheckScope scope)
        {
            ForgetMailboxLists();
            return CheckSearch(scope ?? throw new ArgumentNullException(nameof(scope)), SearchIndexTimeoutSeconds, null, null);
        }

        private SearchCheckView CheckSearch(SearchCheckScope scope, int indexSeconds, int? outlookMs, int? foldersMs)
        {
            SearchJudgement judged = JudgeSearch(scope, indexSeconds, outlookMs, foldersMs);
            return judged.Failure == null
                ? DescribeSearchCheck(judged.Mailboxes, judged.Reading, judged.Windows, judged.Standstill, judged.ElapsedMs)
                : new SearchCheckView
                {
                    Verdict = NameOf(SearchVerdict.CannotJudge),
                    Message = "Whether searches find every mail could not be checked: " + judged.FailedStep + " did not come ("
                        + ComObjects.DescribeFailure(judged.Failure) + ": " + judged.Failure.Message + ").",
                    Failure = judged.Failure,
                    WindowsSearch = DescribeWindowsSearch(judged.Reading, judged.Windows, TimeSpan.Zero),
                    ElapsedMs = judged.ElapsedMs,
                };
        }

        /// <summary>The comparison itself, for whoever decides on it: a search that answers or refuses, and a repair that looks for itself.</summary>
        internal SearchJudgement JudgeSearch(SearchCheckScope scope)
        {
            ForgetMailboxLists();
            return JudgeSearch(scope ?? throw new ArgumentNullException(nameof(scope)), SearchIndexTimeoutSeconds, null, null);
        }

        /// <summary>
        /// What one comparison asks Outlook: the mailboxes it covers with their folders' numbers. A search keeps it while it
        /// asks the index again, because a folder's number takes Outlook 6 to 9 ms (measured 2026-12-26) and the index's
        /// numbers come together in a tenth of a second.
        /// </summary>
        private sealed class OutlookSide
        {
            internal OutlookSide(IReadOnlyList<StoreScopeInfo> indexStores, List<MailboxToJudge> mailboxes)
            {
                IndexStores = indexStores;
                Mailboxes = mailboxes;
            }

            /// <summary>The index stores that are counted.</summary>
            internal IReadOnlyList<StoreScopeInfo> IndexStores { get; }

            /// <summary>The mailboxes in scope.</summary>
            internal List<MailboxToJudge> Mailboxes { get; }
        }

        /// <summary>
        /// Asks Outlook once more for the numbers of these folders, by their entry ids: a search does that for the few in
        /// which something came in while it was looking.
        /// </summary>
        private void CountAgain(OutlookSide outlook, ICollection<string> folderEntryIds)
        {
            foreach (MailboxToJudge mailbox in outlook.Mailboxes)
            {
                mailbox.Folders = mailbox.Folders
                    .Select(f => f.EntryId == null || !folderEntryIds.Contains(f.EntryId)
                        ? f
                        : new OutlookFolderCount(f.Path, f.Name, f.EntryId, CountItems(mailbox.StoreEntryId!, f.EntryId), isMailFolder: f.IsMailFolder))
                    .ToList();
            }
        }

        private long? CountItems(string storeEntryId, string folderEntryId)
        {
            return _gateway.Run(s => s.CountFolders(storeEntryId, folderEntryId, includeSubfolders: false, maxFolders: 1, untilMail: false)).Folders[0].Items;
        }

        private IndexFolderCounts CountIndex(IReadOnlyList<StoreScopeInfo> indexStores, int indexSeconds)
        {
            return IndexFolderCounts.Read(
                _index.Value, IndexSearchService.CurrentUserMapiRoot(), indexStores, FolderWalkAbsoluteCap, indexSeconds);
        }

        private SearchJudgement JudgeSearch(SearchCheckScope scope, int indexSeconds, int? outlookMs, int? foldersMs)
        {
            OutlookSide? outlook = null;
            return JudgeSearch(scope, indexSeconds, outlookMs, foldersMs, null, ref outlook);
        }

        /// <summary>
        /// Never throws for what it could not read: that is <see cref="SearchJudgement.Failure"/>, with the step that failed.
        /// <paramref name="counts"/> is the count of the index to judge by, made here when it is null, and
        /// <paramref name="outlook"/> what Outlook gave, asked for when it is null: a search that goes round again has them.
        /// </summary>
        private SearchJudgement JudgeSearch(
            SearchCheckScope scope, int indexSeconds, int? outlookMs, int? foldersMs, IndexFolderCounts? counts, ref OutlookSide? outlook)
        {
            Stopwatch clock = Stopwatch.StartNew();
            string step = "Outlook's list of mailboxes";
            try
            {
                if (outlook == null)
                {
                    IReadOnlyList<ComStoreDetail> open = AskOutlook(GetStoreListing, outlookMs);
                    step = "the folder";
                    ComFolderDetail? folder = scope.FolderEntryId == null ? null : DescribeFolderToCheck(scope.FolderEntryId, outlookMs);
                    string? storeEntryId = scope.StoreEntryId ?? (scope.FolderEntryId == null ? null : StoreEntryIdOfFolder(scope.FolderEntryId, folder, open));
                    IReadOnlyList<ComStoreDetail> listing = ChooseStores(open, storeEntryId)
                        .Where(s => !scope.LeavingOut.Contains(s.StoreId, StringComparer.OrdinalIgnoreCase)
                            && (scope.Only == null || scope.Only.Contains(s.StoreId, StringComparer.OrdinalIgnoreCase)))
                        .ToList();
                    step = "the index's list of mailboxes";
                    StoreIndexMap? map = ReadStoreIndexMap(indexSeconds, outlookMs);
                    IReadOnlyList<StoreScopeInfo> indexStores = IndexStoresOf(map);
                    step = "the index's count per folder";
                    counts ??= CountIndex(indexStores, indexSeconds);
                    step = "Outlook's count per folder";
                    List<MailboxToJudge> mailboxesInScope = DescribeMailboxes(
                        listing, open, map, indexStores, counts, scope, folder, outlookMs, () => foldersMs.HasValue && clock.ElapsedMilliseconds > foldersMs.Value);
                    IReadOnlyList<string> sharedNames = open.Where(s => s.ExchangeStoreType == 1).Select(s => s.DisplayName).ToList();
                    mailboxesInScope.ForEach(m => m.SharedMailboxes = sharedNames);
                    outlook = new OutlookSide(indexStores, mailboxesInScope);
                }

                step = "the index's count per folder";
                counts ??= CountIndex(outlook.IndexStores, indexSeconds);
                List<MailboxToJudge> mailboxes = outlook.Mailboxes;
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
                WindowsSearchReading reading = ReadWindowsSearch();
                DateTime now = SearchCheckClock();
                WindowsSearchCondition windows = _searchWatch.Observe(reading, counts.Total, now, out TimeSpan standstill);
                IReadOnlyList<MailboxVerdict> verdicts = SearchCompleteness.Judge(
                    mailboxes, counts, windows,
                    (key, inOutlook, inIndex) => _differences.StoodFor(key, inOutlook, inIndex, windows == WindowsSearchCondition.Done, now));
                return new SearchJudgement(verdicts, reading, windows, standstill, clock.ElapsedMilliseconds, counts: counts);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return NotJudged(step, ex, clock.ElapsedMilliseconds);
            }
        }

        private SearchJudgement NotJudged(string step, Exception failure, long elapsedMs)
        {
            WindowsSearchReading reading = ReadWindowsSearch();
            return new SearchJudgement(
                Array.Empty<MailboxVerdict>(), reading, WindowsSearchWatch.ConditionOf(reading, TimeSpan.Zero), TimeSpan.Zero, elapsedMs, step, failure);
        }

        /// <summary>
        /// Every mailbox tied to its place in the index; null when the index holds no mailbox of this user. No map does
        /// not say which of two it is, that or a list that did not come, so the index is then asked once more: a list
        /// that does not come throws its own reason.
        /// </summary>
        private StoreIndexMap? ReadStoreIndexMap(int indexSeconds, int? outlookMs)
        {
            StoreIndexMap? map = TryGetStoreIndexMap(indexSeconds, outlookMs);
            return map != null || _index.Value.ListStoreRoots(IndexSearchService.CurrentUserMapiRoot(), indexSeconds).Count == 0
                ? map
                : throw new InvalidOperationException("Windows Search gave it only when it was asked a second time");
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

        /// <summary>
        /// The mailbox a folder stands in: the one Outlook names, or else the one whose own id the folder's id carries.
        /// </summary>
        private static string StoreEntryIdOfFolder(string folderEntryId, ComFolderDetail? folder, IReadOnlyList<ComStoreDetail> open)
        {
            if (!string.IsNullOrEmpty(folder?.StoreEntryId))
            {
                return folder!.StoreEntryId!;
            }

            string? provider = OutlookIds.ProviderUidHexOf(folderEntryId);
            return open.FirstOrDefault(s => provider != null
                    && string.Equals(OutlookIds.ProviderUidHexOf(s.RootFolderEntryId), provider, StringComparison.OrdinalIgnoreCase))?.StoreId
                ?? throw new InvalidOperationException("Outlook lists no mailbox for this folder.");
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
            mailbox.Folders = mailbox.Folders
                .Select(f => new OutlookFolderCount(
                    f.Path, f.Name, f.EntryId, f.Items, newMail.CountReadWhole(f.EntryId), f.IsMailFolder, newMail.CountReadWhole(f.EntryId) != null))
                .ToList();
            DateTime? border = newMail.BorderUtc(mailbox.Folders.Select(f => f.EntryId));
            mailbox.NewMailFromUtc = border;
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
                    return together.All(f => f.ReadWhole)
                        ? together
                        : together.Select(f => new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.Items, held + read, f.IsMailFolder));
                })
                .ToList();
        }

        /// <summary>
        /// Names the mails of one folder that the index does not hold. It reads the folder's whole table from Outlook
        /// and the folder's whole list from the index: a search does that only where its numbers leave open whether a mail
        /// is missing, and remembers what it found.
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
            IndexFolderCounts counts = CountIndex(indexStores, SearchIndexTimeoutSeconds);
            ComStoreDetail store = stores.FirstOrDefault(d => string.Equals(d.StoreId, folder.StoreEntryId, StringComparison.OrdinalIgnoreCase))
                ?? throw new InvalidOperationException("Outlook lists no mailbox for this folder.");
            MailboxToJudge mailbox = new MailboxToJudge { Name = store.DisplayName, StoreId = StoreIdOf(store) };
            FindInIndex(mailbox, store, stores, map, indexStores, counts);
            if (mailbox.IndexStore == null)
            {
                throw new InvalidOperationException("'" + store.DisplayName + "' is not in the index, so all of its mail is missing there.");
            }

            // Every Outlook folder the index files under the same path is read, or a namesake's mail would look like a leftover.
            string joined = FolderScopeResolver.JoinNames(folder.PathSegments);
            string indexPath = mailbox.IndexPathOf(new OutlookFolderCount(joined, folder.Name, folder.EntryId, folder.ItemCount));
            List<string> together = _gateway.Run(s => s.CountFolders(store.StoreId, null, includeSubfolders: true, FolderWalkAbsoluteCap, untilMail: false)).Folders
                .Where(f => f.EntryId != null && string.Equals(
                    mailbox.IndexPathOf(new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.Items)), indexPath, StringComparison.OrdinalIgnoreCase))
                .Select(f => f.EntryId!)
                .ToList();
            if (together.Count == 0)
            {
                together.Add(folder.EntryId);
            }

            return FindMissingMails(mailbox, store.StoreId, joined, indexPath, together);
        }

        /// <summary>
        /// The same for a folder that was already found in both: <paramref name="indexPath"/> in the index, and in Outlook
        /// every folder the index files there.
        /// </summary>
        private MissingMailsView FindMissingMails(
            MailboxToJudge mailbox, string storeEntryId, string folderPath, string indexPath, IReadOnlyList<string> folderEntryIds)
        {
            List<ComFolderRow> mails = new List<ComFolderRow>();
            foreach (string id in folderEntryIds)
            {
                int read = 0;
                ComFolderRows page;
                do
                {
                    int skip = read;
                    page = _gateway.Run(s => s.ReadFolderRows(id, storeEntryId, skip, FolderRowsPerCall));
                    mails.AddRange(page.Rows);
                    read += page.Rows.Count;
                }
                while (page.More);
            }

            IReadOnlyList<IndexFolderRow> entries = ReadIndexFolder(mailbox.IndexStore!, indexPath);
            MissingMailsResult pairs = MissingMails.Pair(mails, entries);
            return new MissingMailsView
            {
                Folder = folderPath,
                Store = mailbox.Name,
                InOutlook = mails.Count,
                InIndex = entries.Count,
                Missing = pairs.Missing.Select(DescribeMissing).ToList(),
                IndexedAsTheyWere = pairs.IndexedAsItWas.Select(DescribeMissing).ToList(),
                Leftovers = pairs.Leftovers,
                LeftoverEntries = pairs.LeftoverEntries,
            };
        }

        /// <summary>Every item the index holds of one folder.</summary>
        private IReadOnlyList<IndexFolderRow> ReadIndexFolder(StoreScopeInfo store, string indexPath)
        {
            return _index.Value.ReadFolderRows(store.StorePrefix, FolderPathInIndex(store, indexPath), SearchIndexTimeoutSeconds);
        }

        /// <summary>A folder's path as the index writes it: below the name of the place its mail is filed under.</summary>
        private static string FolderPathInIndex(StoreScopeInfo store, string indexPath) => "/" + store.StoreDisplayName + "/" + indexPath;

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
            IndexFolderCounts counts)
        {
            mailbox.FiledAs = store.ExchangeStoreType == 1 ? store.DisplayName : null;
            mailbox.IndexStore = FindIndexStore(store, map, indexStores, counts);
            ComStoreDetail? shared = mailbox.IndexStore != null
                ? null
                : open.FirstOrDefault(other => !ReferenceEquals(other, store) && other.OpenFailure == null && other.ExchangeStoreType == 1
                    && StoreTwins.SameMailbox(store, other) && FindIndexStore(other, map, indexStores, counts) != null);
            if (shared != null)
            {
                mailbox.FiledAs = shared.DisplayName;
                mailbox.IndexStore = FindIndexStore(shared, map, indexStores, counts);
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
            ComStoreDetail store, StoreIndexMap? map, IReadOnlyList<StoreScopeInfo> indexStores, IndexFolderCounts counts)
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
                StoreScopeInfo? byName = FindByNameRule(store.DisplayName, HealthIndexTimeoutSeconds);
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
            int? outlookMs,
            Func<bool> outOfTime)
        {
            bool anyExchange = listing.Any(d => d.OpenFailure == null && d.ExchangeStoreType != 3);
            ComConnectionModes? connection = anyExchange ? AskOutlook(s => s.ReadConnectionModes(), outlookMs) : null;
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
                };
                MailboxToJudge mailbox = new MailboxToJudge { Name = store.DisplayName, StoreId = StoreIdOf(store), StoreEntryId = store.StoreId };
                mailboxes.Add(mailbox);
                if (!facts.Opened)
                {
                    mailbox.Obstacles = MailboxReadiness.ObstaclesOf(facts);
                    continue;
                }

                if (facts.IsExchange == false || facts.IsCached == true || facts.IsShared)
                {
                    FindInIndex(mailbox, store, open, map, indexStores, counts);
                }

                StoreIndexMatch? match = MatchOf(store, map);
                ReadFacts(store, mailbox, facts, match, map, indexStores, counts, connection, periods);
                if (scope.ObstaclesFirst)
                {
                    // As if it held mail and every folder had been read: what still stands against it needs no count.
                    facts.HoldsMail = true;
                    mailbox.Obstacles = MailboxReadiness.ObstaclesOf(facts);
                    facts.HoldsMail = false;
                    if (mailbox.Obstacles.Count > 0)
                    {
                        continue;
                    }
                }

                if (outOfTime())
                {
                    facts.FoldersAllRead = false;
                    mailbox.FoldersNotReadBecause = "the time outlook_health has was used up by the mailboxes before it";
                }
                else
                {
                    ReadFolderCounts(store, mailbox, facts, counts, scope, folder, outlookMs);
                }

                ReadFacts(store, mailbox, facts, match, map, indexStores, counts, connection, periods);
                mailbox.Obstacles = MailboxReadiness.ObstaclesOf(facts);
            }

            return mailboxes;
        }

        /// <summary>
        /// What is known of a mailbox without counting its folders. It is asked again after the count, which can show that the
        /// index holds nothing of the mailbox's mail after all.
        /// </summary>
        private void ReadFacts(
            ComStoreDetail store,
            MailboxToJudge mailbox,
            MailboxFacts facts,
            StoreIndexMatch? match,
            StoreIndexMap? map,
            IReadOnlyList<StoreScopeInfo> indexStores,
            IndexFolderCounts counts,
            ComConnectionModes? connection,
            MailboxOfflinePeriods? periods)
        {
            mailbox.NotEstablished = null;
            facts.InTheIndex = mailbox.IndexStore != null;

            // Several index stores of one name, and nothing that ties the mailbox to one of them: a rebuilt data file leaves its
            // old copy in the index beside the new one, and counting one of the two says nothing about the other.
            facts.SharesItsIndexStore = facts.IsShared
                ? counts.StoresHolding(store.DisplayName).Count > 1
                : match?.Kind == StoreIndexMatchKind.Ambiguous
                    || (match?.Kind == StoreIndexMatchKind.NameRule
                        && indexStores.Count(r => string.Equals(r.StoreDisplayName, store.DisplayName, StringComparison.OrdinalIgnoreCase)) > 1);
            facts.IndexedAtAnotherPlace = facts.IsExchange == false && !facts.InTheIndex && match != null
                && map!.Unclaimed.Any(root => StoreIndexMatcher.NamesAgree(match.Store.OwnName, root));
            // Outlook says "not cached" of a shared mailbox that is cached and indexed (measured, as list_accounts knows).
            facts.IsCached = facts.IsShared && (facts.InTheIndex || facts.SharesItsIndexStore) ? true : store.IsCachedExchange;

            if (facts.IsExchange == false || facts.IsCached == true)
            {
                facts.InWindowsSearchScope ??= WithinIndexTime(() => WindowsSearch.Indexes(ScopeUrlOf(mailbox)), null);
                if (facts.IsExchange != false)
                {
                    mailbox.NotEstablished = MailboxReadiness.DownloadNotEstablished;
                    ComAccountConnection? account = AccountOf(store, connection);
                    facts.ConnectionMode = account?.Mode ?? connection?.ProfileMode;
                    IReadOnlyList<string?> follows = account != null
                        ? new[] { account.SmtpAddress }
                        : connection?.Accounts.Select(a => a.SmtpAddress).ToArray() ?? Array.Empty<string?>();
                    facts.KeepsAllMail = account != null ? periods?.KeepsAllMail(account.SmtpAddress) : periods?.SharedMailboxKeepsAllMail(follows);
                    facts.WaitsForRestart = facts.KeepsAllMail == false && periods!.WaitsForRestart(follows);
                }
            }
        }

        /// <summary>
        /// Counts the folders in scope as Outlook has them (PR_CONTENT_COUNT): no item is opened. Of a mailbox the index
        /// does not hold only one thing is asked, whether there is any mail to miss. A count that fails or stops short
        /// leaves the mailbox unjudged.
        /// </summary>
        private void ReadFolderCounts(
            ComStoreDetail store, MailboxToJudge mailbox, MailboxFacts facts, IndexFolderCounts counts, SearchCheckScope scope, ComFolderDetail? folder,
            int? outlookMs)
        {
            // The top of a mailbox is the mailbox: it has no folder path of its own.
            string above = folder == null || folder.IsStoreRoot ? string.Empty : FolderScopeResolver.JoinNames(folder.PathSegments);
            mailbox.WholeMailbox = above.Length == 0 && (folder == null || scope.IncludeSubfolders);
            string? from = above.Length == 0 && mailbox.WholeMailbox ? null : folder!.EntryId;
            ComFolderCounts Read(string? top, bool below, bool untilMail) => AskOutlook(
                s => s.CountFolders(store.StoreId, top, below, FolderWalkAbsoluteCap, untilMail), outlookMs);
            try
            {
                ComFolderCounts? read = null;
                if (mailbox.IndexStore != null)
                {
                    read = Read(from, scope.IncludeSubfolders, untilMail: false);
                    ILookup<bool, OutlookFolderCount> setAside = read.Folders
                        .Select(f => new OutlookFolderCount(
                            above.Length == 0 ? f.Path : f.Path.Length == 0 ? above : above + "/" + f.Path, f.Name, f.EntryId, f.Items,
                            isMailFolder: f.IsMailFolder))
                        .ToLookup(f => NotSearchableFolder.Holds(f.Path));
                    mailbox.Folders = setAside[false].ToList();
                    mailbox.NotSearchableMails = setAside[true].Sum(f => f.Items ?? 0);
                    facts.HoldsMail = mailbox.Folders.Any(f => f.IsMailFolder && f.Items != 0);

                    // Of a shared mailbox Outlook can keep the calendar here and read the mail from the server. The index then
                    // holds the one and not the other, and that is no mail Windows Search failed to read.
                    IReadOnlyDictionary<string, long> held = counts.Of(mailbox.IndexStore);
                    bool HoldsAny(IEnumerable<ComFolderCount> folders) => folders.Any(f =>
                        f.IsMailFolder && held.ContainsKey(mailbox.IndexPathOf(new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.Items))));
                    if (mailbox.FiledAs != null && !HoldsAny(read.Folders) && (mailbox.WholeMailbox || !HoldsAny(Read(null, true, untilMail: false).Folders)))
                    {
                        mailbox.IndexStore = null;
                        mailbox.Folders = Array.Empty<OutlookFolderCount>();
                        read = null;
                    }
                }

                if (read == null)
                {
                    read = Read(from, scope.IncludeSubfolders, untilMail: true);
                    facts.HoldsMail = read.MailFound;
                }

                facts.FoldersAllRead = read.AllRead || read.MailFound;
                mailbox.FoldersNotReadBecause = facts.FoldersAllRead ? null : "Outlook did not open every folder";
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                facts.FoldersAllRead = false;
                mailbox.FoldersNotReadBecause = ComObjects.DescribeFailure(ex) + ": " + ex.Message;
            }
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

        private WindowsSearchReading ReadWindowsSearch()
        {
            return WithinIndexTime(
                WindowsSearch.Read,
                new WindowsSearchReading
                {
                    Error = "no answer within " + HealthIndexTimeoutSeconds.ToString(CultureInfo.InvariantCulture) + " seconds",
                });
        }

        /// <summary>A call to the Windows Search service, given up on after the time health gives an index query.</summary>
        private static T WithinIndexTime<T>(Func<T> ask, T whenLate)
        {
            Task<T> asked = Task.Run(ask);
            return asked.Wait(TimeSpan.FromSeconds(HealthIndexTimeoutSeconds)) ? asked.Result : whenLate;
        }

        private static SearchCheckView DescribeSearchCheck(
            IReadOnlyList<MailboxVerdict> verdicts, WindowsSearchReading reading, WindowsSearchCondition windows, TimeSpan standstill, long elapsedMs)
        {
            SearchVerdict worst = verdicts.Count == 0 ? SearchVerdict.CannotJudge : verdicts.Max(v => v.Verdict);
            return new SearchCheckView
            {
                Verdict = NameOf(worst),
                Message = verdicts.Count == 0 ? "No mailbox is open in Outlook that searches cover." : MessageFor(worst, verdicts, reading, windows),
                WindowsSearch = DescribeWindowsSearch(reading, windows, standstill),
                AskAgainInSeconds = SecondsUntilFinal(verdicts, windows),
                Mailboxes = verdicts.Select(v => DescribeMailbox(v, windows)).ToList(),
                ElapsedMs = elapsedMs,
            };
        }

        /// <summary>
        /// While Windows Search is idle and a difference is too young to be final: how long until every one of them is
        /// (<see cref="DifferenceWatch.AnnouncementTime"/>), if it still stands then. Null in every other case.
        /// </summary>
        private static int? SecondsUntilFinal(IReadOnlyList<MailboxVerdict> verdicts, WindowsSearchCondition windows)
        {
            List<FolderVerdict> young = windows != WindowsSearchCondition.Done
                ? new List<FolderVerdict>()
                : verdicts.SelectMany(v => v.Folders).Where(f => f.Verdict == SearchVerdict.Behind).ToList();
            return young.Count == 0
                ? (int?)null
                : (int)Math.Ceiling((DifferenceWatch.AnnouncementTime - young.Min(f => f.Stood)).TotalSeconds);
        }

        private static WindowsSearchView DescribeWindowsSearch(WindowsSearchReading reading, WindowsSearchCondition windows, TimeSpan standstill)
        {
            return new WindowsSearchView
            {
                Condition = NameOf(windows),
                Status = reading.StatusName,
                PausedBecause = reading.PausedBecause,
                Waiting = reading.Status == null ? (long?)null : reading.Waiting,
                SecondsWithoutProgress = windows == WindowsSearchCondition.Working || windows == WindowsSearchCondition.Stuck
                    ? (long)standstill.TotalSeconds
                    : (long?)null,
                PatienceSeconds = reading.Patience.HasValue ? (long)reading.Patience.Value.TotalSeconds : (long?)null,
                Error = reading.Error,
            };
        }

        private static MailboxCheckView DescribeMailbox(MailboxVerdict verdict, WindowsSearchCondition windows)
        {
            List<FolderVerdict> differing = verdict.Folders.Where(f => f.Verdict != SearchVerdict.Complete).ToList();
            bool judged = verdict.Verdict != SearchVerdict.CannotJudge;

            // While Windows works or stands still every folder can differ, and none of that is about the folder.
            bool named = differing.Count > 0 && (windows == WindowsSearchCondition.Done
                || differing.Any(f => f.Verdict != SearchVerdict.Behind && f.Verdict != SearchVerdict.Stopped));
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

        /// <summary>The check's outcome in a sentence or two. It says what is so; it does not say a search refuses, because none does yet.</summary>
        private static string MessageFor(
            SearchVerdict worst, IReadOnlyList<MailboxVerdict> verdicts, WindowsSearchReading reading, WindowsSearchCondition windows)
        {
            string names = string.Join(", ", verdicts.Where(v => v.Verdict == worst).Select(v => "'" + v.Mailbox.Name + "'"));
            string missing = verdicts.Sum(v => v.Missing).ToString(CultureInfo.InvariantCulture);
            switch (worst)
            {
                case SearchVerdict.Complete:
                    long gone = verdicts.Sum(v => v.Leftover);
                    return "Every folder that holds mail in Outlook holds as many in the index, so searches can find every mail."
                        + (gone == 0
                            ? string.Empty
                            : " The index also holds " + gone.ToString(CultureInfo.InvariantCulture) + " entries of folders that are empty or gone in Outlook.");
                case SearchVerdict.MoreInIndex:
                    return "The index holds entries of mail that is no longer in Outlook, in " + names + ". Such an entry can hide that a mail is missing.";
                case SearchVerdict.UnreadableMails:
                    return "Windows Search is done and " + missing + " mail(s) are not in the index, in " + names
                        + ": it cannot read them. Searches do not find them.";
                case SearchVerdict.Behind when windows == WindowsSearchCondition.Done:
                    return "Outlook and the index do not hold the same mails in " + names + ", and " + missing + " mail(s) are not in the index. "
                        + "Windows Search is idle, but it hears of a change in Outlook only after a while. If the numbers are still the same in "
                        + SecondsUntilFinal(verdicts, windows)!.Value.ToString(CultureInfo.InvariantCulture) + " seconds, they stay so.";
                case SearchVerdict.Behind:
                    return "Windows Search is still working on " + names + ": " + missing + " mail(s) are not in the index yet, and "
                        + reading.Waiting.ToString(CultureInfo.InvariantCulture) + " item(s) wait"
                        + (reading.PausedBecause == null ? "." : ". It is paused because " + reading.PausedBecause + ", and goes on by itself.");
                case SearchVerdict.Stopped:
                    return "The index is not complete for " + names + ", " + missing + " mail(s) are missing, and "
                        + (windows == WindowsSearchCondition.NoAnswer
                            ? "Windows Search does not answer: " + reading.Error + "."
                            : windows == WindowsSearchCondition.Stuck
                                ? "Windows Search has stopped moving. Restarting the Windows Search service has cured that before."
                                : reading.PausedBecause == null
                                    ? "Windows Search is shutting down."
                                    : "Windows Search is paused because " + reading.PausedBecause + ".");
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
