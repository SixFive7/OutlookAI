// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    /// <summary>The mailboxes: the lists of them that are kept, and which place in the index belongs to which.</summary>
    public sealed partial class MailService
    {
        /// <summary>
        /// Why outlook_health did not get Outlook's list of mailboxes: that Outlook did not answer in time, or what
        /// else went wrong.
        /// </summary>
        public static string DescribeStoreProbeFailure(Exception ex, int budgetMs)
        {
            if (ex is Com.OutlookBusyException busy)
            {
                return "Outlook's stores were not read: " + busy.Message + " Nothing is wrong: a call that needs Outlook "
                    + "waits for its turn, search too.";
            }

            switch (SortStoreListFailure(ex, out string cause))
            {
                case StoreListFailure.NoAnswer:
                    return "Outlook is running but did not answer within "
                        + (budgetMs / 1000).ToString(CultureInfo.InvariantCulture)
                        + "s when asked for its stores (" + cause + "). It may be busy, showing a dialog, or not "
                        + "responding. A search is refused until it answers.";
                case StoreListFailure.NotAttached:
                    return "Outlook is running but OutlookAI could not attach to it to read its store list (" + cause
                        + "). A search is refused until that works.";
                default:
                    return "Outlook is running but OutlookAI could not read its store list: " + cause
                        + ". A search is refused until that works.";
            }
        }

        /// <summary>The stores of <paramref name="listing"/> that would not open, for outlook_health.</summary>
        internal static IReadOnlyList<StoreNotOpenedView>? DescribeStoresNotOpened(
            IReadOnlyList<ComStoreDetail> listing, IReadOnlyList<ComAccountInfo>? accounts)
        {
            IReadOnlyList<ComStoreDetail> unopened = StoreOpenFailures.Unopened(listing);
            if (unopened.Count == 0)
            {
                return null;
            }

            string? account = StoreOpenFailures.AccountOfUnopenedStore(listing, accounts);
            return unopened.Select(s => new StoreNotOpenedView
            {
                Position = s.ProfilePosition,
                Store = s.DisplayName,
                Failure = s.OpenFailure!,
                Reason = StoreOpenFailures.Describe(s.OpenFailure),
                MailboxOfAccount = account,
            }).ToList();
        }

        /// <summary>The profile's accounts within <paramref name="budgetMs"/>, or null when Outlook would not say.</summary>
        private IReadOnlyList<ComAccountInfo>? TryGetAccounts(int budgetMs)
        {
            try
            {
                return _gateway.Run(s => s.GetAccounts(), budgetMs);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>What is known of the index as a whole.</summary>
        public enum IndexCurrency
        {
            /// <summary>It holds mail, and how old the newest is.</summary>
            Measured = 0,

            /// <summary>It answers and holds no mail at all, so it can serve no search.</summary>
            NoMailAtAll = 1,

            /// <summary>It did not answer, so nothing is known.</summary>
            Unavailable = 2,
        }

        /// <summary>
        /// What is known of the index as a whole. An index without mail and one that did not answer both give no newest
        /// mail, and have to be told apart: only the first one answers.
        /// </summary>
        public static IndexCurrency ClassifyIndexCurrency(string provider, DateTime? newestIndexedUtc)
        {
            if (provider == null || provider.StartsWith("unavailable", StringComparison.Ordinal))
            {
                return IndexCurrency.Unavailable;
            }

            return newestIndexedUtc.HasValue ? IndexCurrency.Measured : IndexCurrency.NoMailAtAll;
        }

        /// <summary>
        /// The mailboxes of Outlook that the index holds nothing of. <paramref name="probe"/> says of one whether the
        /// index holds it, with null for not known; only a plain no counts.
        /// <para>
        /// That a mailbox is not in <paramref name="indexKnownStores"/> says nothing. That list comes from a sample
        /// that misses small mailboxes, and a shared mailbox is filed under its owner.
        /// </para>
        /// </summary>
        public static IReadOnlyList<string> StoresMissingFromIndex(
            IReadOnlyList<string>? comStoreNames,
            IReadOnlyCollection<string>? indexKnownStores,
            Func<string, bool?> probe)
        {
            if (probe == null)
            {
                throw new ArgumentNullException(nameof(probe));
            }

            if (comStoreNames == null || comStoreNames.Count == 0)
            {
                return Array.Empty<string>();
            }

            HashSet<string> known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string store in indexKnownStores ?? Array.Empty<string>())
            {
                known.Add(store);
            }

            List<string> missing = new List<string>();
            foreach (string store in comStoreNames)
            {
                if (store == null || known.Contains(store) || missing.Contains(store, StringComparer.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (probe(store) == false)
                {
                    missing.Add(store);
                }
            }

            return missing;
        }

        /// <summary>
        /// Adds a row for each mailbox that Outlook has and the index holds nothing of, and a problem that names them.
        /// This is for a report without a store map (<see cref="AddPerStoreFromMap"/> is for one with). A plain no is
        /// then known in one case only: the index lists no mailbox of this user at all. Nothing is said when the list
        /// did not read.
        /// <para>
        /// Left out when the rows are not complete (<paramref name="perStoreComplete"/>) or Outlook gave no list,
        /// because mailboxes would then be called missing that are not.
        /// </para>
        /// </summary>
        private void AddStoresMissingFromIndex(
            List<StoreStaleness> perStore,
            IReadOnlyList<string>? comStoreNames,
            bool perStoreComplete,
            System.Diagnostics.Stopwatch indexClock,
            List<string> problems)
        {
            if (!perStoreComplete || comStoreNames == null || comStoreNames.Count == 0)
            {
                return;
            }

            List<string> indexed = new List<string>(perStore.Count);
            foreach (StoreStaleness row in perStore)
            {
                indexed.Add(row.Store);
            }

            bool? any = NoStoreIndexMapBecause() == null ? false : (bool?)null;
            IReadOnlyList<string> missing = StoresMissingFromIndex(comStoreNames, indexed, _ => any);

            foreach (string store in missing)
            {
                perStore.Add(new StoreStaleness { Store = store, InLocalIndex = false });
            }

            if (missing.Count > 0)
            {
                problems.Add(DescribeStoresMissingFromIndex(missing));
            }
        }

        /// <summary>outlook_health's problem for stores the index holds nothing for.</summary>
        private static string DescribeStoresMissingFromIndex(IReadOnlyList<string> missing)
        {
            return "Outlook has " + missing.Count.ToString(CultureInfo.InvariantCulture)
                + " store(s) the local index holds nothing for (" + string.Join(", ", missing)
                + "). A search that covers one is refused while it holds mail. To have it indexed, tick Microsoft Outlook in "
                + "Windows' Indexing Options and leave Outlook running until index.perStore shows it as inLocalIndex. When it does not come in, this helps. "
                + SearchRefusalTexts.RestartFirst + " "
                + "Until then show_search_results, which searches with Outlook itself, still finds its mail.";
        }

        /// <summary>The problem for mailboxes that the index cannot tell from another one.</summary>
        internal static string DescribeUnmatchableStores(IReadOnlyList<string> stores)
        {
            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            return "The local index cannot tell " + stores.Count.ToString(CultureInfo.InvariantCulture)
                + " store(s) of this profile apart from another store (" + string.Join(", ", stores)
                + "): each shares both the name and the hash of an index store with another, so the index cannot "
                + "say whose mail it holds, and a search that covers one is refused while it holds mail. Rename one store of each "
                + "pair in Outlook (File > Account Settings > Data Files > Settings) so the index files it apart.";
        }

        /// <summary>
        /// The index stores of <paramref name="copies"/>, one <c>name($hash)</c> each, capped at
        /// <see cref="SweptFolderListCap"/>, or null when there are none.
        /// </summary>
        internal static IReadOnlyList<string>? CopySegments(IReadOnlyList<StoreIndexCopies> copies)
        {
            List<string> segments = (copies ?? Array.Empty<StoreIndexCopies>())
                .SelectMany(c => c.Copies)
                .Select(r => r.StoreSegment)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            return segments.Count == 0 ? null : segments.Take(SweptFolderListCap).ToList();
        }

        /// <summary>
        /// What outlook_health says of the places in the index that carry the name of a mailbox which is tied to
        /// another place (<see cref="StoreIndexCopies"/>).
        /// </summary>
        internal static string DescribeStoreCopiesLeftOut(IReadOnlyList<StoreIndexCopies> copies)
        {
            if (copies == null)
            {
                throw new ArgumentNullException(nameof(copies));
            }

            string each = string.Join("; ", copies.Select(c =>
                "'" + c.Store.Store.DisplayName + "' is searched through " + c.Live.StoreSegment
                + ", and " + string.Join(", ", c.Copies.Select(r => r.StoreSegment)) + " left out"));
            return "Searches leave out index stores that carry the name of a store of this profile and not its hash - " + each
                + ". Windows Search keeps such an old copy after an Outlook data file is moved or made anew, and another Outlook "
                + "profile's store of the same name looks the same. A rebuild of the index removes an old copy: " + SearchRefusalTexts.RebuildSteps;
        }

        /// <summary>
        /// The rows of outlook_health with a store map: one for each mailbox of the profile, by the name Outlook gives
        /// it, with how it was tied to the index (<see cref="StoreStaleness.MatchedBy"/>) and whether its place holds
        /// anything. A place can be there and hold nothing, and then the mailbox counts as not in the index. One that
        /// the index cannot tell from another is neither in nor out, and a problem names it.
        /// <para>
        /// After <see cref="HealthPerStoreIndexBudgetMs"/> the rest is left out, and then no mailbox is called missing.
        /// </para>
        /// </summary>
        private void AddPerStoreFromMap(
            StoreIndexMap map,
            IndexSearchService index,
            List<StoreStaleness> perStore,
            System.Diagnostics.Stopwatch indexClock,
            List<string> advice,
            List<string> problems)
        {
            var unmatchable = new List<string>();
            var secondViewRows = new List<(StoreStaleness Row, string? Kept)>();
            bool complete = true;
            foreach (StoreIndexMatch match in map.Stores)
            {
                if (indexClock.ElapsedMilliseconds > HealthPerStoreIndexBudgetMs)
                {
                    complete = false;
                    advice.Add("The newest indexed mail is not given for every store, because the index was slow to answer. The figure "
                        + "for all stores together is right.");
                    break;
                }

                StoreStaleness row = DescribeStoreMatch(match);
                perStore.Add(row);
                if (match.Kind == StoreIndexMatchKind.SecondView)
                {
                    // Not looked up and never missing: its mail is in the index under the mailbox itself, whose row
                    // says so.
                    secondViewRows.Add((row, match.Store.SecondViewOf));
                    continue;
                }

                // The other places of its name, which belong to no mailbox here.
                row.StoreCopies = CopySegments(map.Copies.Where(c => ReferenceEquals(c.Store, match)).ToList());
                if (match.Root != null)
                {
                    row.NewestIndexedUtc = index.GetStaleness(match.Root.StorePrefix, commandTimeoutSeconds: HealthIndexTimeoutSeconds)
                        .NewestIndexedReceivedUtc;
                }

                row.InLocalIndex = row.NewestIndexedUtc.HasValue
                    ? true
                    : IsInIndex(match, map, LastKnownStoreListing() ?? Array.Empty<ComStoreDetail>(), HealthIndexTimeoutSeconds);
                if (match.Kind == StoreIndexMatchKind.Ambiguous)
                {
                    unmatchable.Add(match.Store.DisplayName);
                }
            }

            if (unmatchable.Count > 0)
            {
                problems.Add(DescribeUnmatchableStores(unmatchable));
            }

            // A second view has what the row of the mailbox says.
            foreach ((StoreStaleness viewRow, string? kept) in secondViewRows)
            {
                viewRow.InLocalIndex = perStore.FirstOrDefault(r => r.MatchedBy != "secondView"
                    && string.Equals(r.Store, kept, StringComparison.Ordinal))?.InLocalIndex;
            }

            List<StoreIndexMatch> secondViews = map.Stores.Where(m => m.Kind == StoreIndexMatchKind.SecondView).ToList();
            if (secondViews.Count > 0)
            {
                advice.Add(string.Join(" ", secondViews.Select(m =>
                    "'" + m.Store.DisplayName + "' is " + DescribeSecondView(m.Store.SecondViewOf) + ".")));
            }

            // Of all mailboxes, also of those the time was not enough for.
            if (map.Copies.Count > 0)
            {
                advice.Add(DescribeStoreCopiesLeftOut(map.Copies));
            }

            if (complete)
            {
                List<string> missing = perStore
                    .Where(r => r.InLocalIndex == false && r.MatchedBy != "secondView")
                    .Select(r => r.Store)
                    .ToList();
                if (missing.Count > 0)
                {
                    problems.Add(DescribeStoresMissingFromIndex(missing));
                }
            }
        }

        /// <summary>
        /// Whether the index holds anything of a mailbox: at the place it is tied to, or below an account that opened
        /// it where it is a shared one. Null when the index cannot tell its mail from that of another mailbox.
        /// </summary>
        private bool? IsInIndex(StoreIndexMatch mailbox, StoreIndexMap map, IReadOnlyList<ComStoreDetail> open, int timeoutSeconds)
        {
            if (map.CannotTell(mailbox))
            {
                return null;
            }

            if (mailbox.Root != null)
            {
                return _index.ScopeHasAnyItem(mailbox.Root.StorePrefix, timeoutSeconds);
            }

            List<IReadOnlyList<string>?> places = PlacesOfShared(mailbox, map, open, timeoutSeconds);
            return places.Any(p => p?.Count > 0) ? true : places.Contains(null) ? (bool?)null : false;
        }

        /// <summary><see cref="SharedPlacesOf"/> for each name the index can have for a shared mailbox.</summary>
        private List<IReadOnlyList<string>?> PlacesOfShared(StoreIndexMatch mailbox, StoreIndexMap map, IReadOnlyList<ComStoreDetail> open, int timeoutSeconds)
        {
            return mailbox.Store.SharedNames.Select(name => SharedPlacesOf(mailbox, name, map, open, timeoutSeconds)).ToList();
        }

        /// <summary>
        /// Where the index has a shared mailbox: under its name, below each account of this profile that opened it. A
        /// place that belongs to no mailbox here is of another profile or an old copy, and is left out. Where another
        /// open mailbox has the same name, both are counted as the check of a search does; null when the numbers do not
        /// say whose it is.
        /// </summary>
        private IReadOnlyList<string>? SharedPlacesOf(
            StoreIndexMatch mailbox, string sharedName, StoreIndexMap map, IReadOnlyList<ComStoreDetail> open, int timeoutSeconds)
        {
            if (MailboxesCalled(sharedName, map).Count > 1)
            {
                return AccountsHolding(mailbox, sharedName, open, map, CountIndex(IndexStoresOf(map), timeoutSeconds), timeoutSeconds * 1000, out _)
                    ?.Select(account => DelegateScope(account, sharedName)).ToList();
            }

            return map.Tied
                .Select(account => DelegateScope(account, sharedName))
                .Where(scope => _index.ScopeHasAnyItem(scope, timeoutSeconds))
                .ToList();
        }

        /// <summary>
        /// What a row of outlook_health says about how a mailbox was tied to the index, and why it was not. The index
        /// is not asked.
        /// </summary>
        public static StoreStaleness DescribeStoreMatch(StoreIndexMatch match)
        {
            if (match == null)
            {
                throw new ArgumentNullException(nameof(match));
            }

            string matchedBy;
            switch (match.Kind)
            {
                case StoreIndexMatchKind.NameAndHash:
                    matchedBy = "nameAndHash";
                    break;
                case StoreIndexMatchKind.Ambiguous:
                    matchedBy = "ambiguous";
                    break;
                case StoreIndexMatchKind.Delegate:
                    matchedBy = "delegateFolder";
                    break;
                case StoreIndexMatchKind.SecondView:
                    matchedBy = "secondView";
                    break;
                default:
                    matchedBy = "none";
                    break;
            }

            return new StoreStaleness
            {
                StoreId = match.Store.StoreId,
                Store = match.Store.DisplayName,
                MatchedBy = matchedBy,
                MatchedInput = match.Input.HasValue ? DescribeMatchInput(match.Input.Value) : null,
                IndexStore = match.Kind == StoreIndexMatchKind.Ambiguous
                    ? string.Join(", ", match.Contested.Select(r => r.StoreSegment))
                    : match.Root?.StoreSegment,
                MatchNote = match.Kind == StoreIndexMatchKind.SecondView ? DescribeSecondView(match.Store.SecondViewOf) : match.Note,
            };
        }

        /// <summary>
        /// What outlook_health says of a second view of a mailbox. It is no fault: the mail is in the index under the
        /// mailbox itself, and searches cover it once.
        /// </summary>
        internal static string DescribeSecondView(string? keptEntry)
        {
            return "a second view of an indexed mailbox: the same mailbox is the store '" + keptEntry + "', which holds its "
                + "mail in the index, and list_folders, find_folder, every ID and every search cover it once, through that store";
        }

        /// <summary>The word for a <see cref="StoreHashInput"/> (<see cref="StoreStaleness.MatchedInput"/>).</summary>
        internal static string DescribeMatchInput(StoreHashInput input)
        {
            switch (input)
            {
                case StoreHashInput.ProfileMappingSignature:
                    return "profileMappingSignature";
                case StoreHashInput.MappingSignature:
                    return "mappingSignature";
                case StoreHashInput.EntryIdAndPath:
                    return "entryIdAndPath";
                default:
                    return "entryId";
            }
        }

        /// <summary>
        /// Adds to the mailboxes that the index was seen to have those that Outlook has, because the sample misses
        /// small quiet ones. Only for outlook_health: Outlook is asked for a short time, and it stops when the time for
        /// the index is used up.
        /// </summary>
        private void EnsureCatalogCoverageFromCom(System.Diagnostics.Stopwatch indexClock)
        {
            IReadOnlyList<ComStoreDetail> stores = _gateway.Run(GetStoreDetails, HealthProbeBudgetMs);
            foreach (ComStoreDetail store in stores)
            {
                if (indexClock.ElapsedMilliseconds > HealthPerStoreIndexBudgetMs)
                {
                    return;
                }

                if (store.DisplayName.IndexOf('@') < 0)
                {
                    continue;
                }

                bool known = GetCatalog(HealthIndexTimeoutSeconds).Any(s =>
                    string.Equals(s.StoreDisplayName, store.DisplayName, StringComparison.OrdinalIgnoreCase));
                if (known)
                {
                    continue;
                }

                StoreScopeInfo? targeted = _index.TryDiscoverStoreScopeByAddress(
                    store.DisplayName, HealthIndexTimeoutSeconds);
                if (targeted != null)
                {
                    InvalidateCatalog(targeted);
                }
            }
        }

        /// <summary>
        /// Where the index has a delegate mailbox: below the place of its owner, then the store type <c>/1/</c>, then
        /// its name as the index writes a name (<see cref="MapiUrlSegment.Encode"/>).
        /// </summary>
        internal static string DelegateScope(StoreScopeInfo owner, string delegateDisplayName)
        {
            return owner.StorePrefix + "/1/" + MapiUrlSegment.Encode(delegateDisplayName);
        }

        /// <summary>
        /// The mailboxes that a search, the index and outlook_health have to cover: all but the second views of a
        /// mailbox (<see cref="StoreTwins"/>), so each one once.
        /// </summary>
        internal static IReadOnlyList<ComStoreDetail> WithoutSecondViews(IReadOnlyList<ComStoreDetail> stores)
        {
            int[] keptEntryOf = StoreTwins.KeptEntryOf(stores);
            return stores.Where((d, i) => keptEntryOf[i] < 0).ToList();
        }

        /// <summary>
        /// The folder paths of one mailbox from Outlook, kept for <see cref="FolderPathCacheTtl"/>. Null when Outlook
        /// gave none; the caller then searches the whole mailbox.
        /// <para>
        /// Whether the walk stopped early comes and is kept with them: a search in a delegate folder goes by the names
        /// in this list, and a short list would leave mail out without a word.
        /// </para>
        /// </summary>
        private ComFolderPathList? TryGetFolderPaths(string store, string? storeEntryId)
        {
            FolderPathLists lists = _folderPaths;
            if (lists.Of(store, storeEntryId) is { } kept)
            {
                return kept;
            }

            try
            {
                ComFolderPathList paths = _gateway.Run(s => s.ListFolderPaths(store, storeEntryId, FolderWalkAbsoluteCap));
                lists.Keep(store, storeEntryId, paths);
                return paths.Segments.Count == 0 ? null : paths;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>
        /// The mailboxes that the index was seen to have, asked for once in this process.
        /// <paramref name="commandTimeoutSeconds"/> is for the call that asks; each caller gives its own, because the
        /// usual 30 s is longer than outlook_health may take in all.
        /// </summary>
        private IReadOnlyList<StoreScopeInfo> GetCatalog(int? commandTimeoutSeconds)
        {
            lock (_catalogLock)
            {
                if (_catalog != null)
                {
                    return _catalog;
                }
            }

            IReadOnlyList<StoreScopeInfo> discovered = _index.DiscoverStoreScopes(StoreDiscoverySampleSize, commandTimeoutSeconds);
            lock (_catalogLock)
            {
                return _catalog ??= discovered;
            }
        }

        /// <summary>
        /// Each mailbox of the profile with its own place in the index (<see cref="StoreIndexMatcher"/>: by name and
        /// hash, never by a guess). It is the one way a mailbox is found in the index. Null when there is no map
        /// (<see cref="NoStoreIndexMapBecause"/>).
        /// <para>
        /// It is made from Outlook's list of mailboxes, the last one when Outlook does not answer now, and a new
        /// listing of the index. It is kept for <see cref="StoreDetailsCacheTtl"/>. After a failure it is not tried
        /// again for <see cref="StoreIndexMapRetryInterval"/>, so that an Outlook that hangs costs one try a minute,
        /// unless <paramref name="retryNow"/> is set by a caller that can decide nothing without it.
        /// <paramref name="comBudgetMs"/> is how long Outlook is waited for, when the caller has little time.
        /// </para>
        /// </summary>
        private StoreIndexMap? TryGetStoreIndexMap(int? commandTimeoutSeconds, int? comBudgetMs = null, bool retryNow = false)
        {
            DateTime askedUtc;
            int forgotten;
            lock (_catalogLock)
            {
                askedUtc = MonotonicClock.UtcNow;
                forgotten = _listsForgotten;
                if (_storeIndexMapForgotten == forgotten)
                {
                    if (_storeIndexMap != null && askedUtc - _storeIndexMapAskedUtc <= StoreDetailsCacheTtl)
                    {
                        return _storeIndexMap;
                    }

                    if (!retryNow && askedUtc - _storeIndexMapFailedUtc < StoreIndexMapRetryInterval)
                    {
                        return null;
                    }
                }
            }

            StoreIndexMap? map = BuildStoreIndexMap(commandTimeoutSeconds, comBudgetMs, out string? noMapBecause);
            lock (_catalogLock)
            {
                // Two callers can build one at the same time: the one that began last is kept.
                if (askedUtc >= _storeIndexMapAskedUtc)
                {
                    _storeIndexMap = map;
                    _noStoreIndexMapBecause = noMapBecause;
                    _storeIndexMapAskedUtc = askedUtc;
                    _storeIndexMapForgotten = forgotten;
                    if (map == null)
                    {
                        _storeIndexMapFailedUtc = MonotonicClock.UtcNow;
                    }
                }
            }

            return map;
        }

        private StoreIndexMap? BuildStoreIndexMap(int? commandTimeoutSeconds, int? comBudgetMs, out string? noMapBecause)
        {
            noMapBecause = null;
            IReadOnlyList<ComStoreDetail>? stores;
            try
            {
                stores = comBudgetMs.HasValue
                    ? _gateway.Run(GetStoreDetails, comBudgetMs.Value)
                    : _gateway.Run(s => GetStoreDetails(s));
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // Outlook did not answer. Its last list is still right: the id and the name of a mailbox do not change
                // while it is open.
                stores = LastKnownStoreDetails();
                if (stores == null)
                {
                    noMapBecause = "Outlook gave no list of its mailboxes";
                    return null;
                }
            }

            string? profile = null;
            if (stores.Any(d => d.ExchangeProfileSectionHex != null))
            {
                try
                {
                    profile = comBudgetMs.HasValue
                        ? _gateway.Run(s => s.GetProfileName(), comBudgetMs.Value)
                        : _gateway.Run(s => s.GetProfileName());
                    lock (_catalogLock)
                    {
                        _lastProfileName = profile;
                    }
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    lock (_catalogLock)
                    {
                        profile = _lastProfileName;
                    }
                }

                // Without it the hash of an Exchange mailbox is not known, and the map would say for minutes that a
                // mailbox is missing which the index has.
                if (string.IsNullOrEmpty(profile))
                {
                    noMapBecause = "Outlook did not say which profile it runs with, and where the index files an Exchange mailbox cannot be told without it";
                    return null;
                }
            }

            IReadOnlyList<StoreScopeInfo> roots;
            try
            {
                roots = _index.ListStoreRoots(IndexSearchService.CurrentUserMapiRoot(), commandTimeoutSeconds);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                noMapBecause = "the index did not give its list of mailboxes";
                return null;
            }

            // Outlook never gave the index anything, so it holds no mailbox of this user.
            if (roots.Count == 0)
            {
                return null;
            }

            // A second view of a mailbox is matched as one, and takes no place of its own.
            int[] keptEntryOf = StoreTwins.KeptEntryOf(stores);
            return StoreIndexMatcher.Match(
                stores.Select((d, i) => ToIndexIdentity(
                    d, profile, keptEntryOf[i] >= 0 ? stores[keptEntryOf[i]].DisplayName : null, SharedNamesOf(d, stores))).ToList(),
                roots);
        }

        /// <summary>
        /// The mailboxes of Outlook's last list that opened, whatever its age, or null when Outlook has not answered
        /// since this server started.
        /// </summary>
        private IReadOnlyList<ComStoreDetail>? LastKnownStoreDetails()
        {
            lock (_catalogLock)
            {
                return _storeList?.Opened;
            }
        }

        /// <summary>
        /// Outlook's last list, with the mailboxes that did not open (<see cref="GetStoreListing"/>), or null when
        /// Outlook has not answered since this server started.
        /// </summary>
        private IReadOnlyList<ComStoreDetail>? LastKnownStoreListing()
        {
            lock (_catalogLock)
            {
                return _storeList?.All;
            }
        }

        /// <summary>
        /// What the hash of a mailbox in the index can be made of, as Microsoft documents it
        /// (<see cref="StoreHash.Candidates"/>): its StoreID for every store, and for an Exchange store, or one whose
        /// kind would not read, also its mapping signature - from the store object, and from the profile section
        /// Outlook keeps the account's copy in - and its offline-store path.
        /// </summary>
        internal static StoreIndexIdentity ToIndexIdentity(
            ComStoreDetail detail, string? profileName, string? secondViewOf = null, IReadOnlyList<string>? sharedNames = null)
        {
            bool exchange = detail.ExchangeStoreType != StoreTypes.NotExchange;
            string? profileSignature = exchange && detail.ExchangeProfileSectionHex != null
                ? OutlookProfileSections.TryReadMappingSignatureHex(profileName, detail.ExchangeProfileSectionHex)
                : null;
            return new StoreIndexIdentity(
                detail.DisplayName,
                detail.ExchangeStoreType,
                StoreHash.Candidates(
                    detail.StoreId,
                    exchange,
                    publicStore: detail.ExchangeStoreType == StoreTypes.PublicFolders,
                    detail.MappingSignatureHex,
                    profileSignature,
                    exchange ? detail.FilePath : null),
                detail.NameUnreadable,
                detail.FilePath,
                detail.OwnName,
                detail.StoreId,
                StoreIdOf(detail),
                secondViewOf,
                sharedNames);
        }

        /// <summary>
        /// The names a mailbox has in the index below an account that opened it: its own when it is shared, and for an
        /// account that the profile also lists as a shared mailbox the name it has there.
        /// </summary>
        internal static IReadOnlyList<string> SharedNamesOf(ComStoreDetail store, IReadOnlyList<ComStoreDetail> stores)
        {
            return (store.ExchangeStoreType == StoreTypes.DelegateMailbox ? new[] { store.DisplayName } : Array.Empty<string>())
                .Concat(stores
                    .Where(other => !ReferenceEquals(other, store) && other.ExchangeStoreType == StoreTypes.DelegateMailbox && StoreTwins.SameMailbox(store, other))
                    .Select(other => other.DisplayName))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        /// <summary>Why there is no store map although the index may hold mailboxes; null when it holds none of this user.</summary>
        private string? NoStoreIndexMapBecause()
        {
            lock (_catalogLock)
            {
                return _noStoreIndexMapBecause;
            }
        }

        /// <summary>
        /// The places in the index whose newest mail says from when on a search in all mailboxes reads each one from
        /// Outlook, with the entry id of the mailbox: its own place, or those of a shared one below the accounts that opened
        /// it. A mailbox without a place, and a shared one that cannot be told from another of its name, is not in it and
        /// keeps the widest window.
        /// </summary>
        private IEnumerable<(string StoreEntryId, IReadOnlyList<string> Places)> StoreFrontierScopes(StoreIndexMap? map)
        {
            // The shared ones last: where asking for one of their places fails, the others have their window.
            foreach (StoreIndexMatch mailbox in (map?.Stores ?? Array.Empty<StoreIndexMatch>())
                .Where(m => !string.IsNullOrEmpty(m.Store.StoreEntryId)).OrderBy(m => m.Root == null))
            {
                if (mailbox.Root != null)
                {
                    yield return (mailbox.Store.StoreEntryId!, new[] { mailbox.Root.StorePrefix });
                }
                else if (mailbox.Kind == StoreIndexMatchKind.Delegate
                    && PlacesOfShared(mailbox, map!, LastKnownStoreListing() ?? Array.Empty<ComStoreDetail>(), SearchIndexTimeoutSeconds) is { } places
                    && !places.Contains(null))
                {
                    yield return (mailbox.Store.StoreEntryId!, places.SelectMany(p => p!).ToList());
                }
            }
        }

        /// <summary>
        /// Gives each hit the name and the ids that Outlook has for its mailbox. The index can have another name for
        /// it: one that is set in the profile only, or one with <c>% * ?</c> in it. Under that name the hit would not
        /// open, and the same mail read from Outlook would count as another one. Without a map the hits keep the names
        /// of the index.
        /// <para>
        /// A hit in a shared mailbox (store type 1) keeps its name, which is the first folder in its address;
        /// <paramref name="searched"/> says whose mail it is.
        /// </para>
        /// </summary>
        private void UseOutlookStoreNames(IReadOnlyList<IndexHit> hits, IReadOnlyList<MailboxStanding>? searched)
        {
            if (hits.Count == 0)
            {
                return;
            }

            StoreIndexMap? map = TryGetStoreIndexMap(SearchIndexTimeoutSeconds);
            if (map == null)
            {
                return;
            }

            foreach (IndexHit hit in hits)
            {
                if (hit.StoreType == 1)
                {
                    MailboxToJudge? shared = SharedMailboxOf(hit, searched);
                    hit.StoreEntryId = shared?.StoreEntryId;
                    hit.StoreId = shared?.StoreId;
                }
                else if (map.StoreForPrefix(hit.StorePrefix) is StoreIndexIdentity store)
                {
                    hit.StoreDisplayName = store.DisplayName;
                    hit.StoreEntryId = store.StoreEntryId;
                    hit.StoreId = store.StoreId;
                }
            }
        }

        /// <summary>
        /// The one mailbox a shared mailbox's hit is of: the one that was compared with Outlook at that very place. Null when two of one
        /// name were.
        /// </summary>
        private static MailboxToJudge? SharedMailboxOf(IndexHit hit, IReadOnlyList<MailboxStanding>? searched)
        {
            List<MailboxToJudge> there = (searched ?? Array.Empty<MailboxStanding>())
                .Where(m => m.Compared.Mailbox.FiledAs != null
                    && string.Equals(m.Compared.Mailbox.FiledAs, hit.FolderSegments.FirstOrDefault(), StringComparison.OrdinalIgnoreCase)
                    && string.Equals(m.Compared.Mailbox.IndexStore?.StorePrefix, hit.StorePrefix, StringComparison.OrdinalIgnoreCase))
                .Select(m => m.Compared.Mailbox)
                .GroupBy(m => m.StoreEntryId, StringComparer.OrdinalIgnoreCase)
                .Select(entries => entries.First())
                .ToList();
            return there.Count == 1 ? there[0] : null;
        }

        /// <summary>
        /// How long a store map that could not be made is not tried again, so that an Outlook that hangs or a busy
        /// index costs one try a minute and not one for each call.
        /// </summary>
        private static readonly TimeSpan StoreIndexMapRetryInterval = TimeSpan.FromSeconds(60);

        /// <summary>
        /// How many items are looked at to find the mailboxes in the index. 2000 took 552 ms; in a smaller sample a
        /// busy mailbox hides the others.
        /// </summary>
        private const int StoreDiscoverySampleSize = 2000;

        private void InvalidateCatalog(StoreScopeInfo addition)
        {
            lock (_catalogLock)
            {
                if (_catalog == null)
                {
                    return;
                }

                List<StoreScopeInfo> updated = _catalog.ToList();
                if (!updated.Any(s => string.Equals(s.StorePrefix, addition.StorePrefix, StringComparison.OrdinalIgnoreCase)))
                {
                    updated.Add(addition);
                }

                _catalog = updated;
            }
        }

        /// <summary>
        /// The mailboxes of the profile that opened, kept for <see cref="StoreDetailsCacheTtl"/>. One that did not open
        /// has no id to search or open anything with (<see cref="GetStoreListing"/>).
        /// </summary>
        private IReadOnlyList<ComStoreDetail> GetStoreDetails(IOutlookSession session)
        {
            return ReadStoreList(session).Opened;
        }

        /// <summary>
        /// Every mailbox of the profile in its order, with those that did not open and what Outlook said of them. From
        /// the same list as <see cref="GetStoreDetails(IOutlookSession)"/>.
        /// </summary>
        private IReadOnlyList<ComStoreDetail> GetStoreListing(IOutlookSession session)
        {
            return ReadStoreList(session).All;
        }

        /// <summary>
        /// Has the next reader ask Outlook for its mailboxes and the index for its places again, for a search and for a
        /// repair that looks for itself. The last lists stay known for when neither answers. Asking again takes 2 to 3
        /// ms for each mailbox, and as long for the index.
        /// </summary>
        private void ForgetMailboxLists()
        {
            lock (_catalogLock)
            {
                _listsForgotten++;
            }
        }

        /// <summary>
        /// Outlook has gone, and the next one can run with another profile: what it said of its mailboxes and folders
        /// is asked again.
        /// </summary>
        private void ForgetOutlook()
        {
            _contactPages.Forget();
            _folderPages.Forget();
            _folderPaths = new FolderPathLists(FolderPathCacheTtl);
            ForgetMailboxLists();
        }

        /// <summary>One answer of Outlook to which mailboxes it has.</summary>
        private sealed class StoreList
        {
            internal StoreList(IReadOnlyList<ComStoreDetail> all, DateTime askedUtc, int forgotten)
            {
                All = all;
                Opened = StoreOpenFailures.Opened(all);
                AskedUtc = askedUtc;
                Forgotten = forgotten;
            }

            /// <summary>Every mailbox, one that would not open included.</summary>
            internal IReadOnlyList<ComStoreDetail> All { get; }

            internal IReadOnlyList<ComStoreDetail> Opened { get; }

            /// <summary>When it was asked for, by the <see cref="MonotonicClock"/>.</summary>
            internal DateTime AskedUtc { get; }

            /// <summary>The <see cref="_listsForgotten"/> it was asked for under.</summary>
            internal int Forgotten { get; }

            internal TimeSpan KeptFor => All.Count != Opened.Count ? StoreListingWithUnopenedCacheTtl : StoreDetailsCacheTtl;
        }

        /// <summary>
        /// How long a caller waits for a list that another one is reading before it asks itself. A list takes 2 to 3 ms
        /// for each mailbox, so one that is not there by now waits for other work, or Outlook does not answer. A test
        /// sets its own.
        /// </summary>
        internal int StoreListWaitMs { get; set; } = 1_000;

        /// <summary>
        /// Outlook's list of mailboxes: the kept one while it is neither old nor forgotten, or Outlook is asked. The lock is not
        /// held while it is, because an Outlook that hangs gives the list minutes later or never.
        /// <para>
        /// A caller that comes while another reads the list waits <see cref="StoreListWaitMs"/> for it, so that searches of one
        /// moment ask once. Past that it asks itself: the gateway gives it a turn and ends its wait at the caller's own limit,
        /// which nothing here knows.
        /// </para>
        /// </summary>
        private StoreList ReadStoreList(IOutlookSession session)
        {
            Stopwatch waiting = Stopwatch.StartNew();
            System.Threading.Tasks.TaskCompletionSource<bool> reading;
            DateTime askedUtc;
            int forgotten;
            int? wanted = null;
            while (true)
            {
                System.Threading.Tasks.Task other;
                int patience = StoreListWaitMs - (int)waiting.ElapsedMilliseconds;
                lock (_catalogLock)
                {
                    askedUtc = MonotonicClock.UtcNow;
                    forgotten = _listsForgotten;

                    // What others forget while this one waits is theirs to ask for again.
                    wanted ??= forgotten;
                    if (_storeList != null && _storeList.Forgotten >= wanted && askedUtc - _storeList.AskedUtc <= _storeList.KeptFor)
                    {
                        return _storeList;
                    }

                    if (_storeListUnderWay == null || patience <= 0)
                    {
                        reading = new System.Threading.Tasks.TaskCompletionSource<bool>();
                        _storeListUnderWay = reading.Task;
                        break;
                    }

                    other = _storeListUnderWay;
                }

                _ = other.Wait(patience);
            }

            try
            {
                StoreList list = new StoreList(session.GetStoreDetails(), askedUtc, forgotten);
                lock (_catalogLock)
                {
                    if (_storeList == null || askedUtc >= _storeList.AskedUtc)
                    {
                        _storeList = list;
                    }
                }

                return list;
            }
            finally
            {
                lock (_catalogLock)
                {
                    if (_storeListUnderWay == reading.Task)
                    {
                        _storeListUnderWay = null;
                    }
                }

                reading.SetResult(true);
            }
        }
    }
}
