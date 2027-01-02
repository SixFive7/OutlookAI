// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // The search check: whether a search can find every mail, by comparing how many mails Outlook and the Windows index
    // hold per folder. A search answers or refuses by it (MailService.SearchFrame.cs) and outlook_health reports it.
    // What it decides is in OutlookAI.Core.SearchCheck, which asks nothing; what it asks is here.
    public sealed partial class MailService
    {
        private readonly WindowsSearchWatch _searchWatch = new WindowsSearchWatch();
        private readonly DifferenceWatch _differences = new DifferenceWatch();

        /// <summary>The questions to Windows Search that are late and still open, of every caller together.</summary>
        internal LateWindowsSearchQuestions LateQuestions { get; } = new LateWindowsSearchQuestions();

        /// <summary>
        /// Where mail was found in a mailbox the index does not hold: the mailbox, and the folder when only that was asked
        /// about. Looking for the first mail of an Online Archive asks its server, so it is done once in the life of this
        /// process. One that is emptied after that stays unjudged until the next.
        /// </summary>
        private readonly ConcurrentDictionary<string, ComFolderCounts> _mailFound = new ConcurrentDictionary<string, ComFolderCounts>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Windows Search, which a test replaces.</summary>
        internal IWindowsSearch WindowsSearch { get; set; } = new LiveWindowsSearch();

        /// <summary>The clock the check measures standstills by, which never goes back; a test replaces it.</summary>
        internal Func<DateTime> SearchCheckClock { get; set; } = () => MonotonicClock.UtcNow;

        /// <summary>The offline periods of the accounts in the profile with this name, which a test replaces.</summary>
        internal Func<string?, MailboxOfflinePeriods?> ReadOfflinePeriods { get; set; } = MailboxOfflinePeriods.TryRead;

        /// <summary>What became of those periods, which a test replaces.</summary>
        internal Func<OfflinePeriodHistory> PeriodHistory { get; set; } =
            () => new OfflinePeriodHistory(WindowsRegistry.Live, OutlookProcesses.StampsInThisSession, DateTime.UtcNow);

        /// <summary>The name of the profile Outlook runs with, which need not be the one it starts with by itself.</summary>
        internal string? RunningProfile(int? limitMs = null) => AskOutlook(s => s.GetProfileName(), limitMs);

        /// <summary>
        /// Compares every mailbox Outlook has open with the index, for outlook_health. Every question to Outlook has health's own
        /// time limit, so that an Outlook that does not answer keeps no other tool waiting for minutes. The counting stops by
        /// itself after <see cref="HealthPerStoreIndexBudgetMs"/>, between two folders, and a mailbox that was not counted whole is
        /// said to be so: past a call's own limit the Outlook helper is ended, and a large mailbox is no reason for that, so a
        /// count has that limit beside the time it may take (<see cref="AskToCount"/>). The mailboxes the user left out of searches
        /// are named and not compared.
        /// </summary>
        public SearchCheckView CheckSearch()
        {
            IReadOnlyList<LeftOutMailbox> leftOut = LeftOut.Read();
            SearchCheckView check = DescribeJudgement(JudgeSearch(
                new SearchCheckScope { LeavingOut = leftOut.Select(m => m.StoreEntryId).ToList() },
                CheckIndexSeconds, HealthProbeBudgetMs, HealthPerStoreIndexBudgetMs));
            NameLeftOut(check, leftOut);
            return check;
        }

        /// <summary>
        /// Compares the folders one search covers with the index, together with what its new-mail check read. Outlook counts
        /// no more than it has to, because listing every folder of a large profile takes 17 to 37 s: those folders, or
        /// their whole mailbox where <see cref="ReadFolderCounts"/> says why.
        /// </summary>
        internal SearchCheckView CheckSearch(SearchCheckScope scope)
        {
            ForgetMailboxLists();
            return DescribeJudgement(JudgeSearch(scope));
        }

        private SearchCheckView DescribeJudgement(SearchJudgement judged)
        {
            if (!judged.Reading.Running)
            {
                return DescribeNotRunning(judged);
            }

            return judged.Failure == null
                ? DescribeSearchCheck(judged)
                : new SearchCheckView
                {
                    Verdict = NameOf(SearchVerdict.CannotJudge),
                    Message = "Whether searches find every mail could not be checked: " + judged.FailedStep + " did not come ("
                        + ComObjects.DescribeFailure(judged.Failure) + ": " + IndexFailures.ReasonOf(judged.Failure) + ").",
                    Failure = judged.Failure,
                    WindowsSearch = DescribeWindowsSearch(judged.Reading, judged.Windows, TimeSpan.Zero),
                    ElapsedMs = judged.ElapsedMs,
                };
        }

        /// <summary>
        /// What one comparison asks Outlook: the mailboxes it covers with their folders' numbers. A search keeps it while it
        /// asks the index again: only the folders in which something came in meanwhile are asked for once more (<see cref="CountAgain"/>).
        /// </summary>
        private sealed class OutlookSide
        {
            internal OutlookSide(IReadOnlyList<StoreScopeInfo> indexStores, List<MailboxToJudge> mailboxes, IReadOnlyList<string> publicFolders)
            {
                IndexStores = indexStores;
                Mailboxes = mailboxes;
                PublicFolders = publicFolders;
            }

            /// <summary>The index stores that are counted.</summary>
            internal IReadOnlyList<StoreScopeInfo> IndexStores { get; }

            /// <summary>The mailboxes in scope.</summary>
            internal List<MailboxToJudge> Mailboxes { get; }

            /// <summary>See <see cref="SearchJudgement.PublicFolders"/>.</summary>
            internal IReadOnlyList<string> PublicFolders { get; }
        }

        /// <summary>
        /// Asks Outlook once more for the numbers of these folders, by their entry ids, and says how many mailboxes it went
        /// through: a search does that for the few in which something came in while it was looking.
        /// </summary>
        private int CountAgain(OutlookSide outlook, ICollection<string> folderEntryIds)
        {
            foreach (MailboxToJudge mailbox in outlook.Mailboxes)
            {
                mailbox.Folders = mailbox.Folders
                    .Select(f => f.EntryId == null || !folderEntryIds.Contains(f.EntryId)
                        ? f
                        : f.With(CountItems(mailbox, f.EntryId), null))
                    .ToList();
            }

            return outlook.Mailboxes.Count;
        }

        private long? CountItems(MailboxToJudge mailbox, string folderEntryId)
        {
            return _gateway.Run(s => s.CountFolders(
                mailbox.StoreEntryId!, mailbox.ProfilePosition, folderEntryId, includeSubfolders: false, maxFolders: 1, untilMail: false, timeBudgetMs: 0)).Folders[0].Items;
        }

        private IndexFolderCounts CountIndex(IReadOnlyList<StoreScopeInfo> indexStores, int indexSeconds)
        {
            return IndexFolderCounts.Read(
                _index, IndexSearchService.CurrentUserMapiRoot(), indexStores, FolderWalkAbsoluteCap, indexSeconds);
        }

        /// <summary>The comparison itself, by numbers that are all asked for now. Without limits it takes the time a search has.</summary>
        private SearchJudgement JudgeSearch(
            SearchCheckScope scope, int indexSeconds = SearchIndexTimeoutSeconds, int? outlookMs = null, int? foldersMs = null)
        {
            OutlookSide? outlook = null;
            return JudgeSearch(scope, indexSeconds, outlookMs, foldersMs, null, ref outlook);
        }

        /// <summary>
        /// Never throws for what it could not read: that is <see cref="SearchJudgement.Failure"/>, with the step that failed.
        /// When the Windows Search service does not run, nothing else is asked and no mailbox stands in the judgement.
        /// <paramref name="counts"/> is the count of the index to judge by, made here when it is null, and
        /// <paramref name="outlook"/> what Outlook gave, asked for when it is null: a search that goes round again has them.
        /// </summary>
        private SearchJudgement JudgeSearch(
            SearchCheckScope scope, int indexSeconds, int? outlookMs, int? foldersMs, IndexFolderCounts? counts, ref OutlookSide? outlook)
        {
            Stopwatch clock = Stopwatch.StartNew();
            if (WindowsSearch.IsRunning() == false)
            {
                return NotRunning(clock.ElapsedMilliseconds);
            }

            WindowsSearchCalls windowsSearch = new WindowsSearchCalls(WindowsSearch, LateQuestions, indexSeconds);
            string step = "Outlook's list of mailboxes";
            try
            {
                if (outlook == null)
                {
                    IReadOnlyList<ComStoreDetail> open = WithUnopenedByPlace(AskOutlook(GetStoreListingNow, outlookMs));
                    step = "the folder";
                    ComFolderDetail? folder = scope.FolderEntryId == null ? null : DescribeFolderToCheck(scope.FolderEntryId, outlookMs);
                    string? storeEntryId = scope.StoreEntryId ?? (scope.FolderEntryId == null ? null : StoreEntryIdOfFolder(scope.FolderEntryId, folder, open));
                    List<ComStoreDetail> publicFolders = storeEntryId == null ? open.Where(IsPublicFolders).ToList() : new List<ComStoreDetail>();
                    IReadOnlyList<ComStoreDetail> listing = ChooseStores(open, storeEntryId)
                        .Except(publicFolders)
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
                        listing, open, map, counts, scope, folder, windowsSearch, outlookMs,
                        () => foldersMs.HasValue ? foldersMs.Value - (int)clock.ElapsedMilliseconds : (int?)null);
                    IReadOnlyList<string> sharedNames = open.Where(s => s.ExchangeStoreType == StoreTypes.DelegateMailbox).Select(s => s.DisplayName).ToList();
                    mailboxesInScope.ForEach(m => m.SharedMailboxes = sharedNames);
                    outlook = new OutlookSide(indexStores, mailboxesInScope, publicFolders.Select(s => s.DisplayName).ToList());
                }

                step = "the index's count per folder";
                counts ??= CountIndex(outlook.IndexStores, indexSeconds);
                List<MailboxToJudge> mailboxes = outlook.Mailboxes;
                if (scope.NewMail != null)
                {
                    step = "the index's count of older mail";
                    foreach (IGrouping<object, MailboxToJudge> atOnePlace in mailboxes
                        .GroupBy(m => m.FiledAs == null ? (object)m : (m.IndexStore?.StorePrefix, m.FiledAs.ToUpperInvariant())))
                    {
                        AddNewMail(atOnePlace.ToList(), scope.NewMail, indexSeconds);
                    }
                }

                // Windows Search is looked at after the counting: when it has work then, nothing it has not finished counts as final.
                step = "the state of Windows Search";
                WindowsSearchReading reading = windowsSearch.Read();
                DateTime now = SearchCheckClock();
                WindowsSearchCondition windows = Observe(reading, counts.Total, now, out TimeSpan standstill);
                IReadOnlyList<MailboxVerdict> verdicts = SearchCompleteness.Judge(
                    mailboxes, counts, windows,
                    (key, inOutlook, inIndex) => StoodApart(key, inOutlook, inIndex, reading, windows, now));
                return new SearchJudgement(verdicts, reading, windows, standstill, clock.ElapsedMilliseconds, counts: counts) { PublicFolders = outlook.PublicFolders };
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return NotJudged(step, ex, clock.ElapsedMilliseconds, windowsSearch);
            }
        }

        private SearchJudgement NotJudged(string step, Exception failure, long elapsedMs, WindowsSearchCalls? windowsSearch = null)
        {
            return LookAtWindowsSearch(windowsSearch ?? new WindowsSearchCalls(WindowsSearch, LateQuestions, CheckIndexSeconds), elapsedMs, step, failure);
        }

        /// <summary>
        /// Windows Search by itself, for the repair that restarts it: nothing is counted, so an Outlook or an index that does not
        /// answer is no hindrance. Windows Search itself has <paramref name="indexSeconds"/> for its answer.
        /// </summary>
        internal SearchJudgement LookAtWindowsSearch(int indexSeconds = SearchIndexTimeoutSeconds)
        {
            Stopwatch clock = Stopwatch.StartNew();
            return WindowsSearch.IsRunning() == false
                ? NotRunning(clock.ElapsedMilliseconds)
                : LookAtWindowsSearch(new WindowsSearchCalls(WindowsSearch, LateQuestions, indexSeconds), clock.ElapsedMilliseconds);
        }

        /// <summary>No mailbox stands in it. The look counts for the standstill as any other does.</summary>
        private SearchJudgement LookAtWindowsSearch(WindowsSearchCalls windowsSearch, long elapsedMs, string? failedStep = null, Exception? failure = null)
        {
            WindowsSearchReading reading = windowsSearch.Read();
            if (!reading.Running)
            {
                return NotRunning(elapsedMs);
            }

            DateTime now = SearchCheckClock();
            WindowsSearchCondition windows = Observe(reading, null, now, out TimeSpan standstill);
            return new SearchJudgement(Array.Empty<MailboxVerdict>(), reading, windows, standstill, elapsedMs, failedStep, failure)
            {
                StandsStillSinceUtc = windows == WindowsSearchCondition.Stuck ? now - standstill : (DateTime?)null,
            };
        }

        /// <summary>The whole judgement when the service does not run: the index takes nothing in, so no numbers say anything.</summary>
        private SearchJudgement NotRunning(long elapsedMs)
        {
            return new SearchJudgement(
                Array.Empty<MailboxVerdict>(), new WindowsSearchReading { Running = false, Disabled = WindowsSearch.IsDisabled() == true },
                WindowsSearchCondition.Stopped, TimeSpan.Zero, elapsedMs);
        }

        private WindowsSearchCondition Observe(WindowsSearchReading reading, long? mailsInIndex, DateTime now, out TimeSpan standstill)
        {
            WindowsSearchCondition windows = _searchWatch.Observe(reading, mailsInIndex, now, out standstill);
            reading.Disabled = windows == WindowsSearchCondition.Stuck && WindowsSearch.IsDisabled() == true;
            return windows;
        }

        /// <summary>
        /// How long a folder's two numbers have stood apart, by the indexer that runs now: one that was started anew is told again
        /// what the one before had been told, so every difference begins anew with it.
        /// </summary>
        private TimeSpan StoodApart(string key, long inOutlook, long inIndex, WindowsSearchReading reading, WindowsSearchCondition windows, DateTime now)
        {
            return _differences.StoodFor(reading.ProcessId + "\0" + key, inOutlook, inIndex, windows == WindowsSearchCondition.Done, now);
        }

        /// <summary>
        /// Outlook's mailboxes as they are now. The list every reader shares is up to five minutes old, and a data file
        /// opened since is on neither side of the comparison. So Outlook is asked how many there are, which is quick,
        /// and when that is another number than the list's, both the list and the map to the index are read again. One
        /// closed and another opened within those minutes is not seen.
        /// </summary>
        private IReadOnlyList<ComStoreDetail> GetStoreListingNow(IOutlookSession session)
        {
            IReadOnlyList<ComStoreDetail>? last = LastKnownStoreListing();
            if (last != null && session.CountStores() != last.Count)
            {
                ForgetMailboxLists();
            }

            return GetStoreListing(session);
        }

        /// <summary>
        /// Every mailbox tied to its place in the index; null when the index holds no mailbox of this user. No map can
        /// also mean that a list did not come, so the index is then asked once more: a list that still does not come
        /// throws its own reason, and one that comes now makes the map after all. Anything else Outlook does not give
        /// throws as well.
        /// </summary>
        private StoreIndexMap? ReadStoreIndexMap(int indexSeconds, int? outlookMs)
        {
            StoreIndexMap? map = TryGetStoreIndexMap(indexSeconds, outlookMs, retryNow: true);
            if (map != null || _index.ListStoreRoots(IndexSearchService.CurrentUserMapiRoot(), indexSeconds).Count == 0)
            {
                return map;
            }

            return TryGetStoreIndexMap(indexSeconds, outlookMs, retryNow: true)
                ?? throw new InvalidOperationException(NoStoreIndexMapBecause() ?? "Windows Search gives it one time and not the next");
        }

        private T AskOutlook<T>(Func<IOutlookSession, T> ask, int? limitMs)
        {
            return limitMs.HasValue ? _gateway.Run(ask, limitMs.Value) : _gateway.Run(ask);
        }

        /// <summary>A question that stops by itself after <paramref name="stopsAfterMs"/>; null is without a limit, as a search asks.</summary>
        private T AskToCount<T>(Func<IOutlookSession, T> ask, int? stopsAfterMs) => AskOutlook(ask, stopsAfterMs + HealthProbeBudgetMs);

        /// <summary>
        /// The mailboxes to compare: the one asked for, or each once. A second view of a mailbox is judged through its
        /// own entry.
        /// </summary>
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

            return StoreOfUid(folderEntryId, open)?.StoreId ?? throw new InvalidOperationException("Outlook lists no mailbox for this folder.");
        }

        /// <summary>The mailbox whose own id the id of a folder or a mail carries; null when Outlook lists none.</summary>
        private static ComStoreDetail? StoreOfUid(string entryId, IReadOnlyList<ComStoreDetail> open)
        {
            string? provider = OutlookIds.ProviderUidHexOf(entryId);
            return provider == null ? null : open.FirstOrDefault(
                s => string.Equals(OutlookIds.ProviderUidHexOf(s.RootFolderEntryId), provider, StringComparison.OrdinalIgnoreCase));
        }

        private ComFolderDetail DescribeFolderToCheck(string folderEntryId, int? outlookMs)
        {
            string? error = null;
            return AskOutlook(s => s.TryDescribeFolder(folderEntryId, out error), outlookMs)
                is ComFolderDetail folder
                    ? WithItsPlace(folder)
                    : throw new InvalidOperationException("Outlook opens no folder with this ID (" + (error ?? "no reason given") + ").");
        }

        /// <summary>
        /// Refuses a folder of which Outlook does not say where it stands. Without that its mail cannot be told from the rest of its
        /// mailbox, in the numbers and among the hits.
        /// </summary>
        private static ComFolderDetail WithItsPlace(ComFolderDetail folder)
        {
            return folder.PlaceKnown
                ? folder
                : throw new InvalidOperationException("Outlook does not say where this folder stands in its mailbox. A search of that mailbox, with store_id alone, does not need it.");
        }

        /// <summary>
        /// Says for each folder in which the search's new-mail check read something what the search finds there: the mails the check
        /// read, and the older ones the index holds. The index is asked for those in one statement of their own, so that a mail it
        /// takes in meanwhile is counted on one side only. <paramref name="atOnePlace"/> is one mailbox, or the shared ones of one name
        /// that the index has at one place: it counts their mail together, so their new mail is counted together too, from one moment
        /// on. With the new mail of one alone, a mail of the other is missing in the number, and can hide an entry of a mail that is gone.
        /// </summary>
        private void AddNewMail(IReadOnlyList<MailboxToJudge> atOnePlace, NewMailRead newMail, int indexSeconds)
        {
            foreach (MailboxToJudge mailbox in atOnePlace)
            {
                mailbox.Folders = mailbox.Folders
                    .Select(f => newMail.CountReadWhole(f.EntryId) is var read ? f.With(f.Items, read, readWhole: read != null) : f)
                    .ToList();
            }

            DateTime? border = newMail.BorderUtc(atOnePlace.SelectMany(m => m.Folders).Select(f => f.EntryId));
            foreach (MailboxToJudge mailbox in atOnePlace)
            {
                mailbox.NewMailFromUtc = border;
            }

            StoreScopeInfo? place = atOnePlace[0].IndexStore;
            if (place == null || border == null)
            {
                return;
            }

            IReadOnlyDictionary<string, long> older = IndexFolderCounts.Read(
                _index, place.StorePrefix, new[] { place }, FolderWalkAbsoluteCap, indexSeconds, border).Of(place);
            Dictionary<string, long?> found = new Dictionary<string, long?>(StringComparer.OrdinalIgnoreCase);
            foreach (var together in atOnePlace.SelectMany(m => m.Folders.Select(f => (Mailbox: m, Folder: f)))
                .GroupBy(f => f.Mailbox.IndexPathOf(f.Folder), StringComparer.OrdinalIgnoreCase)
                .Where(together => together.Any(f => !f.Folder.ReadWhole)))
            {
                List<long> read = together.GroupBy(f => f.Mailbox)
                    .Select(own => newMail.CountSince(own.Select(f => f.Folder.EntryId).ToList(), border.Value))
                    .OfType<long>()
                    .ToList();
                older.TryGetValue(together.Key, out long held);
                found[together.Key] = read.Count == 0 ? (long?)null : held + read.Sum();
            }

            foreach (MailboxToJudge mailbox in atOnePlace)
            {
                mailbox.Folders = mailbox.Folders
                    .Select(f => found.TryGetValue(mailbox.IndexPathOf(f), out long? finds) ? f.With(f.Items, finds) : f)
                    .ToList();
            }
        }

        /// <summary>
        /// Names the mails of one folder that the index does not hold. It reads the folder's whole list from the index,
        /// then its whole table from Outlook, and then asks the index again about what is still open. A search does
        /// that only where its numbers leave open whether a mail is missing, and remembers what it found.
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
            FindInIndex(mailbox, store, stores, map, counts, null);
            if (mailbox.IndexStore == null)
            {
                throw new InvalidOperationException(mailbox.NotToldApart
                    ? MailboxReadiness.Describe(MailboxObstacle.SharesItsIndexStore, store.DisplayName)
                    : "'" + store.DisplayName + "' is not in the index, so all of its mail is missing there.");
            }

            // Every Outlook folder the index files under the same path is read, or a namesake's mail would look like a leftover.
            mailbox.Folders = FiledWith(
                mailbox, CountWhole(store, inTheIndex: true).Folders.Select(f => new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.Items)).ToList(), folder, false);
            OutlookFolderCount asked = mailbox.Folders.First(f => f.IsAskedFor);
            string indexPath = mailbox.IndexPathOf(asked);
            return FindMissingMails(
                mailbox, asked.Path, indexPath, counts.CountOf(mailbox.IndexStore, indexPath),
                mailbox.Folders.Where(f => f.EntryId != null).Select(f => f.EntryId!).ToList(), _ => store.StoreId);
        }

        /// <summary>
        /// The same for a folder that was already found in both: <paramref name="indexPath"/> in the index, and in Outlook
        /// every folder the index files there, each in the mailbox <paramref name="storeOf"/> gives; <paramref name="held"/> is how many
        /// entries the index has of it.
        /// <paramref name="beforeStep"/> is called before each page, and ends the look by throwing.
        /// A mail the index held at neither time can be one that came and went while the folder was read, so Outlook's table is read
        /// once more then, and only what still stands there is missing.
        /// </summary>
        private MissingMailsView FindMissingMails(
            MailboxToJudge mailbox, string folderPath, string indexPath, long held, IReadOnlyList<string> folderEntryIds, Func<string, string> storeOf,
            Action? beforeStep = null)
        {
            List<(ComFolderRow Mail, string Folder)> ReadAll() => folderEntryIds
                .SelectMany(folder => ReadMails(folder, storeOf(folder), beforeStep).Select(mail => (mail, folder)))
                .ToList();
            StoreScopeInfo store = mailbox.IndexStore!;
            IReadOnlyList<IndexFolderRow> before = ReadIndexFolder(store, indexPath, SecondsToReadAFolder(held));
            List<(ComFolderRow Mail, string Folder)> read = ReadAll();
            List<ComFolderRow> mails = read.Select(r => r.Mail).ToList();
            Dictionary<ComFolderRow, string> folderOf = read.ToDictionary(r => r.Mail, r => r.Folder);
            MissingMailsResult pairs = MissingMails.Pair(mails, before, open => ReadIndexFolder(store, indexPath, SecondsToReadAFolder(held), open));
            HashSet<string>? there = pairs.Missing.Count == 0
                ? null
                : new HashSet<string>(ReadAll().Select(r => r.Mail.EntryId), StringComparer.OrdinalIgnoreCase);
            Func<string, string?> address = AddressesIn(mailbox, indexPath, mails, pairs.Missing, pairs.Entries);
            List<MissingMailView> missing = pairs.Missing.Where(m => there!.Contains(m.EntryId)).Select(Describe).ToList();
            MissingMailView Describe(ComFolderRow mail) =>
                DescribeMissing(mail, folderOf[mail], mailbox.PathOf(folderOf[mail], folderPath), address(mail.EntryId));
            return new MissingMailsView
            {
                Folder = folderPath,
                Store = mailbox.Name,
                InOutlook = mails.Count - (pairs.Missing.Count - missing.Count),
                InIndex = pairs.Entries.Count,
                Missing = missing,
                IndexedAsTheyWere = pairs.IndexedAsItWas.Select(Describe).ToList(),
                Leftovers = pairs.Leftovers,
                LeftoverEntries = pairs.LeftoverEntries,
            };
        }

        /// <summary>Every item the index holds of one folder, or those of <paramref name="arrived"/>.</summary>
        private IReadOnlyList<IndexFolderRow> ReadIndexFolder(StoreScopeInfo store, string indexPath, int seconds, Arrivals? arrived = null)
        {
            return _index.ReadFolderRows(store.StorePrefix, FolderPathInIndex(store, indexPath), seconds, arrived);
        }

        /// <summary>
        /// How long the index has to give the whole list of a folder: as long as any statement of a search, and on top
        /// of that ten times what its entries take, which is up to 0.65 ms each (57 seconds for 88,037).
        /// </summary>
        internal static int SecondsToReadAFolder(long held) => SearchIndexTimeoutSeconds + (int)Math.Min(int.MaxValue / 2, held / EntriesASecondAtLeast);

        private const int EntriesASecondAtLeast = 150;

        /// <summary>A folder's path as the index writes it: below the name of the place its mail is filed under.</summary>
        private static string FolderPathInIndex(StoreScopeInfo store, string indexPath) => "/" + store.StoreDisplayName + "/" + indexPath;

        /// <summary>
        /// Every mail of one folder as Outlook's table shows it, each once. A mail that comes in or goes between two pages
        /// shifts the rows, and then one is read twice or not at all; so a page begins with the last row of the one before
        /// it, and when another mail stands there the folder is read again from its start, once. Should it shift then too, this
        /// throws: a mail that was passed over would make its entry in the index look like one of a mail that is gone.
        /// </summary>
        private IReadOnlyList<ComFolderRow> ReadMails(string folderEntryId, string storeEntryId, Action? beforeStep)
        {
            IReadOnlyList<ComFolderRow> mails = ReadPages(folderEntryId, storeEntryId, beforeStep, out bool shifted);
            if (shifted)
            {
                mails = ReadPages(folderEntryId, storeEntryId, beforeStep, out shifted);
            }

            return shifted ? throw new InvalidOperationException("Mail came in or went there each time the list was read.") : mails;
        }

        private IReadOnlyList<ComFolderRow> ReadPages(string folderEntryId, string storeEntryId, Action? beforeStep, out bool shifted)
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
                beforeStep?.Invoke();
                page = _gateway.Run(s => s.ReadFolderRows(folderEntryId, storeEntryId, skip));
                if (page.Rows.Count == 0 && page.More)
                {
                    continue;
                }

                shifted |= last != null && !string.Equals(page.Rows.FirstOrDefault()?.EntryId, last, StringComparison.OrdinalIgnoreCase);
                mails.AddRange(page.Rows.Where(row => seen.Add(row.EntryId)));
                read = skip + page.Rows.Count;
                last = page.Rows.LastOrDefault()?.EntryId;
            }
            while (page.More);
            return mails;
        }

        private static MissingMailView DescribeMissing(ComFolderRow mail, string folderEntryId, string folderPath, string? indexUrl)
        {
            return new MissingMailView
            {
                EntryId = mail.EntryId, Subject = mail.Subject, ReceivedUtc = mail.ReceivedUtc, SizeBytes = mail.Size,
                Folder = folderPath, FolderId = FolderIdOf(folderEntryId), IndexUrl = indexUrl,
            };
        }

        /// <summary>
        /// <see cref="MissingMails.AddressesIn"/> for <paramref name="mails"/>, all of one folder. A shared mailbox's folder has an
        /// address of its own kind, which only an entry of it tells.
        /// </summary>
        private static Func<string, string?> AddressesIn(
            MailboxToJudge mailbox, string indexPath, IReadOnlyList<ComFolderRow> mails, IReadOnlyList<ComFolderRow> missing, IReadOnlyList<IndexFolderRow> entries)
        {
            return MissingMails.AddressesIn(
                mails.Except(missing).Select(m => m.EntryId).ToList(), entries,
                mailbox.FiledAs == null && mailbox.AddressOf(indexPath) is string address ? mailbox.IndexStore!.StorePrefix + "/0/" + address : null);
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
        /// Ties a mailbox to its place in the index. A mailbox the profile lists twice, as an account of its own and as
        /// a shared mailbox of another account, can be in the index twice as well: it goes by its own place, and by the
        /// shared one only when the index holds no other. It has none when the index holds none of either, or does not
        /// say whose it is, as when more than one account holds it (<see cref="MailboxToJudge.NotToldApart"/>).
        /// </summary>
        private void FindInIndex(
            MailboxToJudge mailbox, ComStoreDetail store, IReadOnlyList<ComStoreDetail> open, StoreIndexMap? map, IndexFolderCounts counts, int? timeLeftMs)
        {
            StoreIndexMatch? match = MatchOf(store, map);
            mailbox.FiledAs = store.ExchangeStoreType == StoreTypes.DelegateMailbox ? store.DisplayName : null;
            mailbox.IndexStore = match?.Root;
            if (match == null || match.Root != null)
            {
                return;
            }

            foreach (string sharedName in match.Store.SharedNames)
            {
                IReadOnlyList<StoreScopeInfo>? places = AccountsHolding(match, sharedName, open, map!, counts, timeLeftMs, out bool another);
                if (places?.Count == 1)
                {
                    mailbox.FiledAs = sharedName;
                    mailbox.IndexStore = places[0];
                    return;
                }

                mailbox.NotToldApart |= places == null || places.Count > 1;
                mailbox.NamesakeInTheIndex |= another;
            }
        }

        /// <summary>What ties a store to the index. The second view of a mailbox has the same ID as its own entry and is not asked.</summary>
        private static StoreIndexMatch? MatchOf(ComStoreDetail store, StoreIndexMap? map)
        {
            return map?.Stores.FirstOrDefault(m =>
                m.Store.SecondViewOf == null && string.Equals(m.Store.StoreEntryId, store.StoreId, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// The index stores of this profile's accounts that hold <paramref name="mailbox"/> below its shared name. Two open mailboxes can have
        /// that name, and then the numbers of mails tell whose these are (<see cref="MailboxesOfOneName"/>); null when they do not.
        /// <paramref name="another"/>: something stands below the name, and it is only another mailbox's.
        /// <para>
        /// <paramref name="counts"/> goes by paths, and a folder of that name in a data file or in an account's own mailbox has the same path as the
        /// shared mailbox. No shared mailbox stands in a data file, and of several accounts the index is asked which ones hold it as shared.
        /// </para>
        /// </summary>
        private IReadOnlyList<StoreScopeInfo>? AccountsHolding(
            StoreIndexMatch mailbox, string sharedName, IReadOnlyList<ComStoreDetail> open, StoreIndexMap map, IndexFolderCounts counts, int? timeLeftMs,
            out bool another)
        {
            another = false;
            IReadOnlyList<string> withTheName = counts.StoresHolding(sharedName);
            List<StoreScopeInfo> holding = map.Stores
                .Where(m => m.Root != null && m.Store.ExchangeStoreType != StoreTypes.NotExchange
                    && withTheName.Contains(m.Root.StorePrefix, StringComparer.OrdinalIgnoreCase))
                .Select(m => m.Root!)
                .ToList();
            if (holding.Count > 1)
            {
                int seconds = Math.Max(1, Math.Min(SearchIndexTimeoutSeconds, (timeLeftMs ?? int.MaxValue) / 1000));
                holding = holding.Where(account => _index.ScopeHasAnyItem(DelegateScope(account, sharedName), seconds)).ToList();
            }

            IReadOnlyList<StoreIndexMatch> called = MailboxesCalled(sharedName, map);
            if (holding.Count == 0 || called.Count == 1)
            {
                return holding;
            }

            IReadOnlyList<IReadOnlyDictionary<string, long>>? mails = holding.Any(counts.IsCut) ? null : MailsPerFolderName(called, open, timeLeftMs);
            if (mails == null)
            {
                return null;
            }

            List<StoreScopeInfo> own = new List<StoreScopeInfo>();
            foreach (StoreScopeInfo account in holding)
            {
                IReadOnlyCollection<int>? held = MailboxesOfOneName.HeldOf(mails, folder => counts.CountOf(account, sharedName + "/" + folder));
                if (held == null)
                {
                    return null;
                }

                another |= held.Count > 0;
                if (held.Any(i => ReferenceEquals(called[i], mailbox)))
                {
                    own.Add(account);
                }
            }

            another &= own.Count == 0;
            return own;
        }

        /// <summary>The open mailboxes the index can hold under this name below an account that opened them, each once.</summary>
        private static IReadOnlyList<StoreIndexMatch> MailboxesCalled(string sharedName, StoreIndexMap map)
        {
            return map.Stores
                .Where(m => m.Store.SecondViewOf == null && m.Store.SharedNames.Contains(sharedName, StringComparer.OrdinalIgnoreCase))
                .ToList();
        }

        /// <summary>How many mails Outlook has in the folders of each of these mailboxes, by the folder's name; null when it does not say of one.</summary>
        private IReadOnlyList<IReadOnlyDictionary<string, long>>? MailsPerFolderName(
            IReadOnlyList<StoreIndexMatch> mailboxes, IReadOnlyList<ComStoreDetail> open, int? timeLeftMs)
        {
            // One mailbox in two entries of the profile is not told apart by its numbers: the two can hold different ones.
            List<ComStoreDetail> entries = open
                .Where(s => mailboxes.Any(m => string.Equals(m.Store.StoreEntryId, s.StoreId, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            IReadOnlyDictionary<string, ComFolderCounts> tables = entries.Count == mailboxes.Count
                ? ReadFolderTables(entries, open, timeLeftMs)
                : new Dictionary<string, ComFolderCounts>();
            List<IReadOnlyDictionary<string, long>> mails = new List<IReadOnlyDictionary<string, long>>();
            foreach (StoreIndexMatch mailbox in mailboxes)
            {
                List<ComFolderCount>? forMail = tables.TryGetValue(mailbox.Store.StoreEntryId!, out ComFolderCounts? table) && table.AllRead
                    ? table.Folders.Where(f => f.IsMailFolder && !f.IsOutbox && !f.IsSyncIssues).ToList()
                    : null;
                if (forMail == null || forMail.Any(f => f.Items == null))
                {
                    return null;
                }

                mails.Add(forMail.GroupBy(f => f.Name, StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(g => g.Key, g => g.Sum(f => f.Items!.Value), StringComparer.OrdinalIgnoreCase));
            }

            return mails;
        }

        private static bool IsPublicFolders(ComStoreDetail store) => store.ExchangeStoreType == StoreTypes.PublicFolders;

        private List<MailboxToJudge> DescribeMailboxes(
            IReadOnlyList<ComStoreDetail> listing,
            IReadOnlyList<ComStoreDetail> open,
            StoreIndexMap? map,
            IndexFolderCounts counts,
            SearchCheckScope scope,
            ComFolderDetail? folder,
            WindowsSearchCalls windowsSearch,
            int? outlookMs,
            Func<int?> timeLeftMs)
        {
            ComConnectionModes connection = AskOutlook(s => s.ReadConnectionModes(), outlookMs);
            bool anyExchange = listing.Any(d => d.OpenFailure == null && d.ExchangeStoreType != StoreTypes.NotExchange);
            MailboxOfflinePeriods? periods = anyExchange ? ReadOfflinePeriods(RunningProfile(outlookMs)) : null;
            OfflinePeriodHistory? history = periods == null ? null : PeriodHistory();
            List<MailboxToJudge> mailboxes = new List<MailboxToJudge>();
            List<ServerCandidate> toCount = new List<ServerCandidate>();
            foreach (ComStoreDetail store in listing)
            {
                MailboxFacts facts = new MailboxFacts
                {
                    Opened = store.OpenFailure == null,
                    IsExchange = store.ExchangeStoreType.HasValue ? store.ExchangeStoreType.Value != StoreTypes.NotExchange : (bool?)null,
                    IsShared = store.ExchangeStoreType == StoreTypes.DelegateMailbox,
                    IsPublicFolders = IsPublicFolders(store),
                    IsCached = store.IsCachedExchange,
                    IsServerCopy = connection.IsServerCopy(store.StoreId),
                };
                MailboxToJudge mailbox = new MailboxToJudge
                {
                    Name = store.DisplayName, StoreId = StoreIdOf(store), StoreEntryId = store.StoreId, ProfilePosition = store.ProfilePosition,
                };
                mailboxes.Add(mailbox);
                if (!facts.Opened || facts.IsPublicFolders)
                {
                    mailbox.FoldersNotReadBecause = facts.Opened ? null : StoreOpenFailures.Describe(store.OpenFailure);
                    mailbox.Obstacles = ObstaclesOf(mailbox, facts);
                    continue;
                }

                if (facts.IsExchange == false || facts.IsCached == true || facts.IsShared)
                {
                    FindInIndex(mailbox, store, open, map, counts, timeLeftMs());
                }

                ReadFacts(store, mailbox, facts, MatchOf(store, map), map, connection, periods, history, windowsSearch);
                if (scope.ObstaclesFirst)
                {
                    // As if it held mail and every folder had been read: what still stands against it needs no count.
                    facts.HoldsMail = true;
                    mailbox.Obstacles = ObstaclesOf(mailbox, facts);
                    facts.HoldsMail = false;
                    if (mailbox.Obstacles.Count > 0)
                    {
                        continue;
                    }
                }

                toCount.Add(new ServerCandidate(store, mailbox, facts));
            }

            IReadOnlyDictionary<string, ComFolderCounts> tables = ReadFolderTables(
                toCount.Where(c => c.Mailbox.IndexStore != null && (folder == null || c.Mailbox.FiledAs != null || ListedTwice(c.Store, open))).Select(c => c.Store).ToList(),
                open, timeLeftMs());
            foreach (ServerCandidate one in toCount)
            {
                if (timeLeftMs() <= 0 && !tables.ContainsKey(one.Store.StoreId))
                {
                    one.Facts.FoldersAllRead = false;
                    one.Mailbox.FoldersNotReadBecause = CountingTimeUsedUp;
                }
                else
                {
                    ReadFolderCounts(one.Store, ListedTwice(one.Store, open), one.Mailbox, one.Facts, counts, scope, folder, tables, timeLeftMs);
                }

                ReadFacts(one.Store, one.Mailbox, one.Facts, MatchOf(one.Store, map), map, connection, periods, history, windowsSearch);
                one.Mailbox.Obstacles = ObstaclesOf(one.Mailbox, one.Facts);
            }

            AskServers(toCount, timeLeftMs);
            return mailboxes;
        }

        /// <summary>
        /// The folders of whole mailboxes with their numbers, by the mailbox's id, from one table per mailbox: Outlook is not asked folder
        /// by folder. One that is missing here gave no table, and Outlook is asked, which says why when it cannot either. What Outlook says is
        /// on this PC goes first: a mailbox whose server has to be asked after all, and does not answer, keeps no other waiting. Of a mailbox the
        /// profile lists twice only the entry that Outlook keeps on this PC is asked for, and its table counts only when it was read from there.
        /// </summary>
        /// <param name="open">Every mailbox Outlook has open, those of <paramref name="stores"/> among them.</param>
        private IReadOnlyDictionary<string, ComFolderCounts> ReadFolderTables(
            IReadOnlyList<ComStoreDetail> stores, IReadOnlyList<ComStoreDetail> open, int? timeLeftMs)
        {
            Dictionary<string, ComFolderCounts> tables = new Dictionary<string, ComFolderCounts>(StringComparer.OrdinalIgnoreCase);
            List<ComStoreDetail> asked = stores
                .Where(s => s.IsCachedExchange == true || !ListedTwice(s, open))
                .OrderBy(s => s.IsCachedExchange != true && s.ExchangeStoreType != StoreTypes.NotExchange)
                .ToList();
            int limit = Math.Min(MapiQuestions.TimeLimitMs, timeLeftMs ?? int.MaxValue);
            if (asked.Count == 0 || limit <= 0)
            {
                return tables;
            }

            try
            {
                IReadOnlyList<ComFolderCounts?> read = AskToCount(
                    s => s.CountMailboxes(
                        asked.Select(a => new ComMailboxToCount(
                            a.StoreId, a.RootFolderEntryId, onlyTheCopyHere: ListedTwice(a, open), isShared: a.ExchangeStoreType == StoreTypes.DelegateMailbox)).ToList(),
                        FolderWalkAbsoluteCap, limit),
                    timeLeftMs.HasValue ? limit : null);
                for (int i = 0; i < asked.Count; i++)
                {
                    if (read[i] is ComFolderCounts table)
                    {
                        tables[asked[i].StoreId] = table;
                    }
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                Debug.WriteLine("MailService.ReadFolderTables: " + ex.Message);
            }

            return tables;
        }

        /// <summary>Whether the profile has this mailbox in two entries (<see cref="StoreTwins"/>), of which its id does not say which one opens.</summary>
        private static bool ListedTwice(ComStoreDetail store, IReadOnlyList<ComStoreDetail> open)
        {
            return open.Count(other => string.Equals(other.StoreId, store.StoreId, StringComparison.OrdinalIgnoreCase)) > 1;
        }

        /// <summary>
        /// One whole mailbox by itself: its table, or what Outlook says folder by folder where it gives none or is read from its server.
        /// </summary>
        private ComFolderCounts CountWhole(ComStoreDetail store, bool inTheIndex)
        {
            IReadOnlyList<ComStoreDetail> open = _gateway.Run(s => GetStoreDetails(s));
            return store.IsOnThisPc(inTheIndex) && ReadFolderTables(new[] { store }, open, null).TryGetValue(store.StoreId, out ComFolderCounts? table)
                ? table
                : _gateway.Run(s => s.CountFolders(
                    store.StoreId, store.ProfilePosition, null, includeSubfolders: true, FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0));
        }

        /// <summary>
        /// What is known of a mailbox without counting its folders. It is asked again after the count, which can show that the
        /// index holds nothing of the mailbox's mail after all.
        /// </summary>
        private static void ReadFacts(
            ComStoreDetail store,
            MailboxToJudge mailbox,
            MailboxFacts facts,
            StoreIndexMatch? match,
            StoreIndexMap? map,
            ComConnectionModes connection,
            MailboxOfflinePeriods? periods,
            OfflinePeriodHistory? history,
            WindowsSearchCalls windowsSearch)
        {
            mailbox.NotEstablished = null;
            facts.InTheIndex = mailbox.IndexStore != null;

            // A shared mailbox that two accounts opened stands below each of them, and counting it at one of the two says
            // nothing about the other.
            facts.SharesItsIndexStore = mailbox.NotToldApart || (!facts.IsShared && match != null && map!.CannotTell(match));
            facts.IndexedAtAnotherPlace = !facts.IsShared && !facts.InTheIndex && match != null
                && map!.Unclaimed.Any(root => StoreIndexMatcher.NamesAgree(match.Store, root));

            // Outlook says "not cached" also of a shared mailbox that is cached and indexed.
            facts.IsCached = facts.IsShared && (facts.InTheIndex || facts.SharesItsIndexStore) ? true : store.IsCachedExchange;
            if (facts.IsExchange != false && facts.IsCached != true)
            {
                return;
            }

            facts.InWindowsSearchScope ??= TakenIn(mailbox, match, windowsSearch);
            if (facts.IsExchange != false)
            {
                mailbox.NotEstablished = MailboxReadiness.DownloadNotEstablished;
                ComAccountConnection? account = connection.AccountOf(store.StoreId);
                facts.ConnectionMode = account?.Mode ?? connection.ProfileMode;
                mailbox.NoAccountOfItsOwn = account == null;
                if (periods != null)
                {
                    // Which account opened a shared mailbox is not known, so it follows them all: those that use Exchange,
                    // because no other has such a period or opens such a mailbox.
                    ReadPeriods(
                        mailbox, facts, store.FilePath, account == null,
                        account != null ? new[] { account.SmtpAddress } : connection.Accounts.Where(a => a.UsesExchange).Select(a => a.SmtpAddress).ToArray(),
                        periods, history!);
                }
            }
        }

        /// <summary>
        /// Whether Outlook keeps all of a mailbox on this PC, by the periods of the accounts it follows, and what is still to come of
        /// it when one of those was shorter not long ago or its data file is new. A history that does not read makes it unknown.
        /// </summary>
        private static void ReadPeriods(
            MailboxToJudge mailbox, MailboxFacts facts, string? dataFile, bool shared, IReadOnlyList<string?> follows, MailboxOfflinePeriods periods,
            OfflinePeriodHistory history)
        {
            mailbox.PeriodByPolicy = periods.SetByPolicy;
            bool? keepsAll = shared ? periods.SharedMailboxKeepsAllMail(follows) : periods.KeepsAllMail(follows[0]);
            OfflinePeriodPhase phase = OfflinePeriodPhase.Settled;
            void Look(string? name, bool? whole)
            {
                OfflinePeriodPhase one = whole == null ? OfflinePeriodPhase.Settled : history.Look(name!, whole.Value);
                phase = one > phase ? one : phase;
            }

            try
            {
                if (shared)
                {
                    Look(OfflinePeriodHistory.SharedMailboxes, keepsAll);
                }

                foreach (string? address in shared && periods.SharedKeptWhole ? Array.Empty<string?>() : follows)
                {
                    Look(address, periods.KeepsAllMail(address));
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                Debug.WriteLine("MailService.ReadPeriods: " + ex.Message);
                keepsAll = null;
            }

            facts.WaitsForRestart = keepsAll == true && phase == OfflinePeriodPhase.WaitsForRestart;
            facts.KeepsAllMail = facts.WaitsForRestart ? false : keepsAll;
            mailbox.StillComing = facts.KeepsAllMail == true && (phase == OfflinePeriodPhase.StillComing || history.IsNew(dataFile))
                ? SearchRefusalTexts.OlderMailStillComing(mailbox.Name)
                : null;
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
            ComFolderDetail? folder, IReadOnlyDictionary<string, ComFolderCounts> tables, Func<int?> timeLeftMs)
        {
            // The top of a mailbox is the mailbox: it has no folder path of its own.
            string above = folder == null || folder.IsStoreRoot ? string.Empty : FolderScopeResolver.JoinNames(folder.PathSegments);
            mailbox.AskedFor = above.Length == 0 ? null : (above, FolderScopeResolver.JoinNames(folder!.PathSegments.Select(MapiUrlSegment.Encode).ToList()));
            mailbox.WholeMailbox = above.Length == 0 && (folder == null || scope.IncludeSubfolders);
            ComFolderCounts Read(bool whole, bool untilMail)
            {
                int? left = timeLeftMs() is int ms ? Math.Max(1, ms) : null;
                return AskToCount(
                    s => s.CountFolders(
                        store.StoreId, store.ProfilePosition, whole ? null : folder!.EntryId, whole || scope.IncludeSubfolders, FolderWalkAbsoluteCap, untilMail,
                        left ?? 0),
                    left);
            }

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

            string PathOf(string? path, bool fromTheTop) => fromTheTop || above.Length == 0 ? path ?? string.Empty
                : string.IsNullOrEmpty(path) ? above : above + "/" + path;
            OutlookFolderCount Place(ComFolderCount f, bool fromTheTop) => new OutlookFolderCount(
                PathOf(f.Path, fromTheTop), f.Name, f.EntryId, f.Items,
                isMailFolder: f.IsMailFolder, isSyncIssues: f.IsSyncIssues,
                isOutbox: f.IsOutbox || (f.Path.Length == 0 && folder?.RefusedAsTarget == SpecialFolderGuards.TargetIsOutbox));
            static bool HoldsMail(IEnumerable<OutlookFolderCount> folders) => folders.Any(f => f.IsMailFolder && !f.IsOutbox && f.Items != 0);
            try
            {
                ComFolderCounts? read = null;
                bool readWhole = mailbox.WholeMailbox;
                bool? wholeHoldsMail = null;
                if (mailbox.IndexStore != null)
                {
                    bool whole = mailbox.WholeMailbox || mailbox.FiledAs != null || listedTwice;
                    read = whole && tables.TryGetValue(store.StoreId, out ComFolderCounts? table) ? table : Read(whole, untilMail: false);
                    readWhole = whole;
                    List<OutlookFolderCount> all = read.Folders.Select(f => Place(f, whole)).ToList();
                    if (mailbox.WholeMailbox)
                    {
                        var ofTheUser = new HashSet<string>(
                            all.Where(f => !f.IsSyncIssues && f.Items != 0).Select(mailbox.IndexPathOf), StringComparer.OrdinalIgnoreCase);
                        mailbox.SyncIssues = all.Where(f => f.IsSyncIssues && !ofTheUser.Contains(mailbox.IndexPathOf(f))).ToList();
                        all.RemoveAll(mailbox.SyncIssues.Contains);
                    }

                    wholeHoldsMail = whole ? HoldsMail(all.Where(f => !f.IsSyncIssues)) : (bool?)null;
                    mailbox.Folders = !whole || mailbox.WholeMailbox ? all
                        : folder!.IsStoreRoot ? Array.Empty<OutlookFolderCount>() // The top of the mailbox without its folders: no mail stands there.
                        : FiledWith(mailbox, all, folder, scope.IncludeSubfolders);

                    // Of a shared mailbox Outlook can keep the calendar here and read the mail from the server. The index then
                    // holds the one and not the other, and that is no mail Windows Search failed to read.
                    IReadOnlyDictionary<string, long> held = counts.Of(mailbox.IndexStore);
                    mailbox.HeldInAll = held.Values.Sum();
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
                    readWhole = mailbox.WholeMailbox;
                    read = LookForMail(readWhole);
                    facts.HoldsMail = read.MailFound;
                    mailbox.SyncIssues = read.Folders.Where(f => mailbox.WholeMailbox && f.IsSyncIssues).Select(f => Place(f, fromTheTop: true)).ToList();
                }

                mailbox.FoldersNotReadBecause = NotReadBecause(
                    read, read.NotRead.Select(n => new ComNotRead(null, PathOf(n.FolderPath, readWhole), n.Reason)).ToList(), mailbox, counts);
                facts.FoldersAllRead = mailbox.FoldersNotReadBecause == null;
                facts.FoldersStayUnread = !facts.FoldersAllRead && !read.TimeUsedUp;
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
                facts.FoldersStayUnread = !SearchRefusalTexts.IsOutlookAway(ex);
                mailbox.FoldersNotReadBecause = ComObjects.DescribeFailure(ex) + ": " + ex.Message;
            }
        }

        /// <summary>Why a mailbox's folders cannot be compared; null when each was read and has its number.</summary>
        private static string? NotReadBecause(
            ComFolderCounts read, IReadOnlyList<ComNotRead> notRead, MailboxToJudge mailbox, IndexFolderCounts counts)
        {
            if (read.MailFound)
            {
                return null;
            }

            if (!read.AllRead)
            {
                return read.TimeUsedUp ? CountingTimeUsedUp
                    : notRead.Count > 0 ? ComNotRead.Join(notRead)
                    : "it has more than " + FolderWalkAbsoluteCap.ToString("N0", CultureInfo.InvariantCulture) + " folders, and only so many are read";
            }

            OutlookFolderCount? uncounted = mailbox.Folders.FirstOrDefault(f => f.IsMailFolder && !f.IsOutbox && f.Items == null);
            if (uncounted != null)
            {
                return "Outlook does not say how many mails its folder '" + uncounted.Path + "' holds";
            }

            return mailbox.IndexStore != null && counts.IsCut(mailbox.IndexStore)
                ? "the index has more than " + FolderWalkAbsoluteCap.ToString("N0", CultureInfo.InvariantCulture) + " folders of it, and only so many are read"
                : null;
        }

        /// <summary>
        /// Of all folders of a mailbox, each before those in it, the one that was asked for, with or without what is below it, and every
        /// other folder the index files under the path of one of these. It is found by its id, and what is below it by where that stands:
        /// two folders can have one path, because a name can hold a <c>/</c>.
        /// </summary>
        private static List<OutlookFolderCount> FiledWith(
            MailboxToJudge mailbox, IReadOnlyList<OutlookFolderCount> all, ComFolderDetail folder, bool includeSubfolders)
        {
            var askedFor = new Dictionary<string, bool>(StringComparer.Ordinal);
            foreach (OutlookFolderCount one in all)
            {
                one.IsAskedFor = OutlookIds.OneFolder.Equals(one.EntryId, folder.EntryId)
                    || (includeSubfolders && one.Above != null && askedFor.TryGetValue(one.Above, out bool above) && above);
                askedFor[one.Path] = one.IsAskedFor;
            }

            var filed = new HashSet<string>(all.Where(f => f.IsAskedFor).Select(mailbox.IndexPathOf), StringComparer.OrdinalIgnoreCase);
            mailbox.PathsOfTheOthers = new HashSet<string>(all.Where(f => !f.IsAskedFor).Select(mailbox.IndexPathOf), StringComparer.OrdinalIgnoreCase);
            return filed.Count > 0
                ? all.Where(f => filed.Contains(mailbox.IndexPathOf(f))).ToList()
                : throw new InvalidOperationException("Outlook does not list the folder '" + FolderScopeResolver.JoinNames(folder.PathSegments) + "'");
        }

        /// <summary>
        /// Whether Windows Search is told to take a mailbox in, asked about its place in the index. Told to leave it
        /// out, it drops what it had of it within seconds. So of a mailbox the index holds nothing of, every place it
        /// can have is asked about, after all of this user's mail.
        /// </summary>
        private static bool? TakenIn(MailboxToJudge mailbox, StoreIndexMatch? match, WindowsSearchCalls windowsSearch)
        {
            if (mailbox.IndexStore != null)
            {
                return windowsSearch.Indexes((mailbox.FiledAs != null ? DelegateScope(mailbox.IndexStore, mailbox.FiledAs) : mailbox.IndexStore.StorePrefix) + "/");
            }

            string root = IndexSearchService.CurrentUserMapiRoot();
            bool? all = windowsSearch.Indexes(root);
            return all == true && match != null && match.Store.PlacesBelow(root).Any(place => windowsSearch.Indexes(place + "/") == false) ? false : all;
        }

        /// <summary>The whole answer when the service does not run (<see cref="NotRunning"/>).</summary>
        private static SearchCheckView DescribeNotRunning(SearchJudgement judged)
        {
            return new SearchCheckView
            {
                Verdict = NameOf(SearchVerdict.Stopped),
                Message = "The Windows Search service does not run, so the index takes in no mail. It has to be started before searches can find new mail.",
                WindowsSearch = DescribeWindowsSearch(judged.Reading, judged.Windows, judged.Standstill),
                ElapsedMs = judged.ElapsedMs,
            };
        }

        private static SearchCheckView DescribeSearchCheck(SearchJudgement judged)
        {
            IReadOnlyList<MailboxVerdict> verdicts = judged.Mailboxes;
            WindowsSearchCondition windows = judged.Windows;
            SearchVerdict worst = verdicts.Count == 0 ? SearchVerdict.CannotJudge : verdicts.Max(v => v.Verdict);
            return new SearchCheckView
            {
                Verdict = NameOf(worst),
                Message = verdicts.Count == 0
                    ? "No mailbox is open in Outlook that searches cover."
                    : SearchRefusalTexts.Join(
                        MessageFor(worst, verdicts, judged.Reading, windows), NotOnThisPc(verdicts),
                        SearchRefusalTexts.PublicFoldersNotCovered(judged.PublicFolders, "counted")),
                WindowsSearch = DescribeWindowsSearch(judged.Reading, windows, judged.Standstill),
                Mailboxes = verdicts.Select(v => DescribeMailbox(v, windows)).ToList(),
                ElapsedMs = judged.ElapsedMs,
            };
        }

        /// <summary>Whatever the numbers say, they are those of the mail that is here.</summary>
        private static string? NotOnThisPc(IReadOnlyList<MailboxVerdict> verdicts)
        {
            return SearchRefusalTexts.NotOnThisPc(verdicts.Select(v => v.Mailbox), "counted");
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
                    : verdict.Mailbox.Obstacles.Select(o => MailboxReadiness.Describe(o, verdict.Mailbox.Name, verdict.Mailbox.BecauseOf(o))).ToList(),
                NotEstablished = verdict.Mailbox.Gaps.Count > 0
                    ? MailboxReadiness.Describe(verdict.Mailbox.Gaps[0], verdict.Mailbox.Name, verdict.Mailbox.BecauseOf(verdict.Mailbox.Gaps[0]))
                    : verdict.Mailbox.NotEstablished,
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
                            : f.FolderEntryIds.Select(FolderIdOf).ToList(),
                        Verdict = NameOf(f.Verdict),
                        InOutlook = f.InOutlook,
                        InIndex = f.InIndex,
                    }).ToList(),
            };
        }

        /// <summary>
        /// The check's outcome in a sentence or two. It says what was compared and what was not; what a search does with it is
        /// the search's own to say (<see cref="SearchRefusalTexts"/>).
        /// </summary>
        private static string MessageFor(
            SearchVerdict worst, IReadOnlyList<MailboxVerdict> verdicts, WindowsSearchReading reading, WindowsSearchCondition windows)
        {
            string NamesOf(Func<MailboxVerdict, bool> which) => string.Join(", ", verdicts.Where(which).Select(v => "'" + v.Mailbox.Name + "'"));
            string names = NamesOf(v => v.Verdict == worst);
            long missingMails = verdicts.Where(v => v.Verdict == worst).Sum(v => v.Missing);
            string missing = missingMails.ToString(CultureInfo.InvariantCulture);
            string knownMissing = missingMails == 0
                ? string.Empty
                : " " + missing + " mail(s) are not in the index, in " + NamesOf(v => v.Verdict == worst && v.Missing > 0) + ".";
            switch (worst)
            {
                case SearchVerdict.Complete:
                    long gone = verdicts.Sum(v => v.Leftover);
                    long LacksOf(MailboxVerdict v) => v.SetAside.Sum(f => Math.Max(0, (f.InOutlook ?? 0) - f.InIndex));
                    long setAside = verdicts.Sum(LacksOf);
                    string notEstablished = NamesOf(v => v.Mailbox.NotEstablished != null && v.Mailbox.Gaps.Count == 0);
                    return "Every folder that holds mail in Outlook on this PC holds as many in the index. That counts mails, not the words in them."
                        + (gone == 0
                            ? string.Empty
                            : " The index also holds " + gone.ToString(CultureInfo.InvariantCulture) + (gone == 1 ? " entry" : " entries") + " of folders that are empty or gone in Outlook.")
                        + (setAside == 0
                            ? string.Empty
                            : " Not counted: " + setAside.ToString(CultureInfo.InvariantCulture) + " mail(s) in the folder '" + NotSearchableFolder.Name + "' of "
                                + NamesOf(v => LacksOf(v) > 0) + " that the index does not have.")
                        + (notEstablished.Length == 0
                            ? string.Empty
                            : " Not checked: whether Outlook has everything of " + notEstablished + " from the server.");
                case SearchVerdict.MoreInIndex:
                    return "The index holds entries of mail that is no longer in Outlook, in " + names + ". Such an entry can hide that a mail is missing.";
                case SearchVerdict.UnreadableMails:
                    return "Windows Search is done and " + missing + " mail(s) are not in the index, in " + names
                        + ". A search there has Windows Search read them again, and says what can be done when that does not help.";
                case SearchVerdict.Behind when windows == WindowsSearchCondition.Done:
                    return "Outlook and the index do not hold the same mails in " + names + ", and " + missing + " mail(s) are not in the index. "
                        + "Windows Search is idle, but it hears of a change in Outlook only after a while. A search there waits for that by itself.";
                case SearchVerdict.Behind:
                    return "Windows Search is still working on " + names + ": " + missing + " mail(s) are not in the index yet, and "
                        + reading.Waiting.ToString(CultureInfo.InvariantCulture) + " item(s) wait"
                        + (reading.PausedBecause == null ? "." : ". It is paused because " + reading.PausedBecause + ", and goes on by itself.");
                case SearchVerdict.NoAnswer:
                    return "Windows Search did not say what it is doing (" + reading.Error + "), so whether the index still takes in mail is not known."
                        + knownMissing + " A busy PC is late too.";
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
