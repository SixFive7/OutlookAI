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
    // the Windows index hold per folder. It only reports; no search asks it yet. What it decides is in
    // OutlookAI.Core.SearchCheck, which asks nothing; what it asks is here.
    public sealed partial class MailService
    {
        /// <summary>
        /// Rows of a folder's table per call to Outlook. An answer must fit the 64 MB one message to the Outlook helper
        /// may carry, and a row takes at most about 2,000 bytes there: 255 characters of subject at 6 bytes each when
        /// they are escaped, and some 400 for the rest. That is 33,000 rows, rounded down.
        /// </summary>
        internal const int FolderRowsPerCall = 30_000;

        private readonly WindowsSearchWatch _searchWatch = new WindowsSearchWatch();

        /// <summary>Windows Search, which a test replaces.</summary>
        internal IWindowsSearch WindowsSearch { get; set; } = new LiveWindowsSearch();

        /// <summary>The offline periods of the profile's accounts, which a test replaces.</summary>
        internal Func<MailboxOfflinePeriods?> ReadOfflinePeriods { get; set; } = MailboxOfflinePeriods.TryRead;

        /// <summary>
        /// Compares every mailbox Outlook has open with the index. Never throws for what it could not read: that is the
        /// verdict cannotJudge, with why. Every call to Outlook has health's own time limit, and the mailboxes that are
        /// not reached within <see cref="HealthPerStoreIndexBudgetMs"/> are said to be so.
        /// </summary>
        public SearchCheckView CheckSearch()
        {
            Stopwatch clock = Stopwatch.StartNew();
            WindowsSearchReading before = ReadWindowsSearch();
            string step = "Outlook's list of mailboxes";
            try
            {
                IReadOnlyList<ComStoreDetail> listing = _gateway.Run(GetStoreListing, HealthProbeBudgetMs);
                step = "the index's list of mailboxes";
                StoreIndexMap? map = TryGetStoreIndexMap(HealthIndexTimeoutSeconds, HealthProbeBudgetMs);
                IReadOnlyList<StoreScopeInfo> indexStores = IndexStoresOf(map);
                step = "the index's count per folder";
                IndexFolderCounts counts = IndexFolderCounts.Read(
                    _index.Value, IndexSearchService.CurrentUserMapiRoot(), indexStores, FolderWalkAbsoluteCap, HealthIndexTimeoutSeconds);
                step = "Outlook's count per folder";
                List<MailboxToJudge> mailboxes = DescribeMailboxes(listing, map, indexStores, counts, clock);

                // Windows is looked at on both sides of the counting: a difference is only final when it was done
                // before the first count, still is after the last, and the index stood still in between. An idle
                // status and an empty queue alone came too early on the indexed guest (runbook section 2.4).
                WindowsSearchReading after = ReadWindowsSearch();
                WindowsSearchCondition first = _searchWatch.Observe(before, counts.Total, MonotonicClock.UtcNow, out _);
                WindowsSearchCondition last = _searchWatch.Observe(after, counts.Total, MonotonicClock.UtcNow, out TimeSpan standstill);
                WindowsSearchCondition windows = last == WindowsSearchCondition.Done && (first != WindowsSearchCondition.Done || before.ItemsInIndex != after.ItemsInIndex)
                    ? WindowsSearchCondition.Working
                    : last;
                return DescribeSearchCheck(SearchCompleteness.Judge(mailboxes, counts, windows), after, windows, standstill, clock.ElapsedMilliseconds);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return new SearchCheckView
                {
                    Verdict = NameOf(SearchVerdict.CannotJudge),
                    Message = "Whether searches find every mail could not be checked: " + step + " did not come (" + ComObjects.DescribeFailure(ex)
                        + ": " + ex.Message + ").",
                    Failure = ex,
                    WindowsSearch = DescribeWindowsSearch(before, WindowsSearchWatch.ConditionOf(before, TimeSpan.Zero), TimeSpan.Zero),
                    ElapsedMs = clock.ElapsedMilliseconds,
                };
            }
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
            StoreIndexMap map = TryGetStoreIndexMap(SearchIndexTimeoutSeconds)
                ?? throw new InvalidOperationException("The index's list of mailboxes could not be read.");
            IReadOnlyList<StoreScopeInfo> indexStores = IndexStoresOf(map);
            IndexFolderCounts counts = IndexFolderCounts.Read(
                _index.Value, IndexSearchService.CurrentUserMapiRoot(), indexStores, FolderWalkAbsoluteCap, SearchIndexTimeoutSeconds);
            ComStoreDetail store = stores.FirstOrDefault(d => string.Equals(d.StoreId, folder.StoreEntryId, StringComparison.OrdinalIgnoreCase))
                ?? throw new InvalidOperationException("Outlook lists no mailbox for this folder.");
            MailboxToJudge mailbox = new MailboxToJudge { Name = store.DisplayName, StoreId = StoreIdOf(store), IsShared = store.ExchangeStoreType == 1 };
            mailbox.IndexStore = FindIndexStore(store, map, indexStores, counts)
                ?? throw new InvalidOperationException("'" + store.DisplayName + "' is not in the index, so all of its mail is missing there.");

            // Every Outlook folder the index files under the same path is read, or a namesake's mail would look like a leftover.
            string joined = FolderScopeResolver.JoinNames(folder.PathSegments);
            string indexPath = mailbox.IndexPathOf(new OutlookFolderCount(joined, folder.Name, folder.EntryId, folder.ItemCount));
            List<string> together = _gateway.Run(s => s.ListFolders(store.StoreId, FolderWalkAbsoluteCap)).Folders
                .Where(f => f.EntryId != null && string.Equals(
                    mailbox.IndexPathOf(new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.ItemCount)), indexPath, StringComparison.OrdinalIgnoreCase))
                .Select(f => f.EntryId!)
                .ToList();
            if (together.Count == 0)
            {
                together.Add(folder.EntryId);
            }

            List<ComFolderRow> mails = new List<ComFolderRow>();
            foreach (string id in together)
            {
                int read = 0;
                ComFolderRows page;
                do
                {
                    int skip = read;
                    page = _gateway.Run(s => s.ReadFolderRows(id, store.StoreId, skip, FolderRowsPerCall));
                    mails.AddRange(page.Rows);
                    read += page.Rows.Count;
                }
                while (page.More);
            }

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
        /// The index store a mailbox's mail is filed under: its own, or for a shared mailbox the one account that holds
        /// folders below the mailbox's name. Null when there is none, or more than one.
        /// </summary>
        private StoreScopeInfo? FindIndexStore(
            ComStoreDetail store, StoreIndexMap? map, IReadOnlyList<StoreScopeInfo> indexStores, IndexFolderCounts counts)
        {
            StoreIndexMatch? match = map?.Stores.FirstOrDefault(m =>
                string.Equals(m.Store.StoreEntryId, store.StoreId, StringComparison.OrdinalIgnoreCase));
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
            StoreIndexMap? map,
            IReadOnlyList<StoreScopeInfo> indexStores,
            IndexFolderCounts counts,
            Stopwatch clock)
        {
            int[] keptEntryOf = StoreTwins.KeptEntryOf(listing);
            bool anyExchange = listing.Any(d => d.OpenFailure == null && d.ExchangeStoreType != 3);
            ComConnectionModes? connection = anyExchange ? _gateway.Run(s => s.ReadConnectionModes(), HealthProbeBudgetMs) : null;
            MailboxOfflinePeriods? periods = anyExchange ? ReadOfflinePeriods() : null;
            List<MailboxToJudge> mailboxes = new List<MailboxToJudge>();
            for (int i = 0; i < listing.Count; i++)
            {
                ComStoreDetail store = listing[i];
                if (keptEntryOf[i] >= 0)
                {
                    // A second view of a mailbox that is judged through its own entry (decision 207 (b)).
                    continue;
                }

                MailboxFacts facts = new MailboxFacts
                {
                    Opened = store.OpenFailure == null,
                    IsExchange = store.ExchangeStoreType.HasValue ? store.ExchangeStoreType.Value != 3 : (bool?)null,
                    IsCached = store.IsCachedExchange,
                };
                MailboxToJudge mailbox = new MailboxToJudge { Name = store.DisplayName, StoreId = StoreIdOf(store), IsShared = store.ExchangeStoreType == 1 };
                mailboxes.Add(mailbox);
                if (facts.Opened && (facts.IsExchange == false || facts.IsCached == true))
                {
                    mailbox.IndexStore = FindIndexStore(store, map, indexStores, counts);
                    facts.InTheIndex = mailbox.IndexStore != null;
                    facts.SharesItsIndexStore = map?.Unmatchable.Any(m =>
                        string.Equals(m.Store.StoreEntryId, store.StoreId, StringComparison.OrdinalIgnoreCase)) == true;
                    facts.InWindowsSearchScope = WithinIndexTime(() => WindowsSearch.Indexes(ScopeUrlOf(mailbox)), null);
                    if (facts.IsExchange != false)
                    {
                        mailbox.NotEstablished = MailboxReadiness.DownloadNotEstablished;
                        ComAccountConnection? account = connection?.Accounts.FirstOrDefault(a =>
                            string.Equals(a.DeliveryStoreEntryId, store.StoreId, StringComparison.OrdinalIgnoreCase));
                        facts.ConnectionMode = account?.Mode ?? connection?.ProfileMode;
                        facts.KeepsAllMail = account != null
                            ? periods?.KeepsAllMail(account.SmtpAddress)
                            : periods?.SharedMailboxKeepsAllMail(connection?.Accounts.Select(a => a.SmtpAddress) ?? Array.Empty<string?>());
                    }

                    ReadFolderCounts(store, mailbox, facts, clock);
                }

                mailbox.Obstacles = MailboxReadiness.ObstaclesOf(facts);
            }

            return mailboxes;
        }

        /// <summary>
        /// Counts a mailbox's folders as Outlook has them, by the folder list's own walk (PR_CONTENT_COUNT): no item is
        /// opened. A walk that fails or stops short, or that health's time does not allow, leaves the mailbox unjudged.
        /// </summary>
        private void ReadFolderCounts(ComStoreDetail store, MailboxToJudge mailbox, MailboxFacts facts, Stopwatch clock)
        {
            if (clock.ElapsedMilliseconds > HealthPerStoreIndexBudgetMs)
            {
                facts.FoldersAllRead = false;
                return;
            }

            try
            {
                ComFolderTree tree = _gateway.Run(s => s.ListFolders(store.StoreId, FolderWalkAbsoluteCap), HealthProbeBudgetMs);
                mailbox.Folders = tree.Folders.Select(f => new OutlookFolderCount(f.Path, f.Name, f.EntryId, f.ItemCount)).ToList();
                facts.HoldsItems = mailbox.Folders.Any(f => f.Items != 0);
                facts.FoldersAllRead = !tree.WalkCapReached && !tree.DepthLimitReached;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                facts.FoldersAllRead = false;
            }
        }

        /// <summary>The address Windows Search is asked about: the mailbox's own place in the index, or all of this user's mail.</summary>
        private static string ScopeUrlOf(MailboxToJudge mailbox)
        {
            if (mailbox.IndexStore == null)
            {
                return IndexSearchService.CurrentUserMapiRoot();
            }

            return (mailbox.IsShared ? DelegateScope(mailbox.IndexStore, mailbox.Name) : mailbox.IndexStore.StorePrefix) + "/";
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
                Message = verdicts.Count == 0 ? "Outlook has no mailbox open to check." : MessageFor(worst, verdicts, reading, windows),
                WindowsSearch = DescribeWindowsSearch(reading, windows, standstill),
                Mailboxes = verdicts.Select(DescribeMailbox).ToList(),
                ElapsedMs = elapsedMs,
            };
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

        private static MailboxCheckView DescribeMailbox(MailboxVerdict verdict)
        {
            List<FolderVerdict> differing = verdict.Folders.Where(f => f.Verdict != SearchVerdict.Complete).ToList();
            bool judged = verdict.Verdict != SearchVerdict.CannotJudge;

            // While Windows works or stands still every folder can differ, and none of that is about the folder.
            bool named = differing.Any(f => f.Verdict != SearchVerdict.Behind && f.Verdict != SearchVerdict.Stopped);
            return new MailboxCheckView
            {
                Store = verdict.Mailbox.Name,
                StoreId = verdict.Mailbox.StoreId,
                Verdict = NameOf(verdict.Verdict),
                Obstacles = verdict.Mailbox.Obstacles.Count == 0
                    ? null
                    : verdict.Mailbox.Obstacles.Select(o => MailboxReadiness.Describe(o, verdict.Mailbox.Name)).ToList(),
                NotEstablished = verdict.Mailbox.NotEstablished,
                FoldersCompared = verdict.Folders.Count,
                InOutlook = verdict.InOutlook,
                InIndex = verdict.InIndex,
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
                    return "Every folder holds as many mails in the index as in Outlook, so searches can find every mail.";
                case SearchVerdict.MoreInIndex:
                    return "The index holds entries of mail that is no longer in Outlook, in " + names + ". Such an entry can hide that a mail is missing.";
                case SearchVerdict.UnreadableMails:
                    return "Windows Search is done and " + missing + " mail(s) are not in the index, in " + names
                        + ": it cannot read them, or they arrived a moment ago. Searches do not find them.";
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
