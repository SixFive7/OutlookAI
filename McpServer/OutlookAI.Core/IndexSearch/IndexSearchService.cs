// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;

using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>What one search of the index gave: the hits, and how they came.</summary>
    public sealed class IndexSearchResult
    {
        internal IndexSearchResult(
            IReadOnlyList<IndexHit> hits,
            long elapsedMilliseconds,
            string sql,
            IndexProviderKind provider,
            int rowsScanned,
            int rowsDropped,
            bool candidatesExhausted)
        {
            Hits = hits;
            ElapsedMilliseconds = elapsedMilliseconds;
            Sql = sql;
            Provider = provider;
            RowsScanned = rowsScanned;
            RowsDropped = rowsDropped;
            CandidatesExhausted = candidatesExhausted;
        }

        /// <summary>The result of a search for which the index was not asked: empty, and with an empty <see cref="Sql"/>.</summary>
        internal static IndexSearchResult NotQueried()
        {
            return new IndexSearchResult(
                Array.Empty<IndexHit>(),
                elapsedMilliseconds: 0,
                sql: string.Empty,
                provider: IndexProviderKind.OleDb,
                rowsScanned: 0,
                rowsDropped: 0,
                candidatesExhausted: false);
        }

        /// <summary>
        /// The hits in the order asked for, those without a value to sort by last (<see cref="IndexOrderGuard.RankableFirst"/>).
        /// </summary>
        public IReadOnlyList<IndexHit> Hits { get; }

        /// <summary>How long all statements of this search took, those that asked for more rows included.</summary>
        public long ElapsedMilliseconds { get; }

        /// <summary>The statement that answered, for diagnosis and tests; one that was run again by <see cref="IndexOrderGuard"/> is not given.</summary>
        public string Sql { get; }

        public IndexProviderKind Provider { get; }

        /// <summary>How many rows the statement gave, with those of a second one (<see cref="IndexOrderGuard"/>).</summary>
        public int RowsScanned { get; }

        /// <summary>
        /// How many of those rows were not let through: what is not in Outlook, a row the <see cref="KindFilter"/> does not ask for, and what the
        /// caller does not take (<see cref="IndexQuery.Admits"/>).
        /// </summary>
        public int RowsDropped { get; }

        /// <summary>
        /// True when there may be more hits than these: the statement was full and too few of its rows were let through, or the second statement
        /// (<see cref="IndexOrderGuard"/>) failed.
        /// </summary>
        public bool CandidatesExhausted { get; }
    }

    /// <summary>How far the index has come: the newest mail it holds. It takes in new mail only while Outlook runs.</summary>
    public sealed class IndexStalenessReport
    {
        internal IndexStalenessReport(DateTime? newestIndexedReceivedUtc, DateTime clockUtc)
        {
            NewestIndexedReceivedUtc = newestIndexedReceivedUtc;
            ClockUtc = clockUtc;
        }

        /// <summary>The report for a place that has no address in the index, so that there is nothing to ask.</summary>
        internal static IndexStalenessReport NoRows()
        {
            return new IndexStalenessReport(null, DateTime.UtcNow);
        }

        /// <summary>When the newest mail in it arrived, UTC; null when it holds none.</summary>
        public DateTime? NewestIndexedReceivedUtc { get; }

        /// <summary>When the index was asked, UTC.</summary>
        public DateTime ClockUtc { get; }

        /// <summary>How old the newest mail was then.</summary>
        public TimeSpan? Age => NewestIndexedReceivedUtc.HasValue ? ClockUtc - NewestIndexedReceivedUtc.Value : (TimeSpan?)null;
    }

    /// <summary>A store in the index.</summary>
    public sealed class StoreScopeInfo
    {
        internal StoreScopeInfo(string storePrefix, string storeDisplayName, int sampleCount, bool hasDelegateSubtree)
        {
            StorePrefix = storePrefix;
            StoreDisplayName = storeDisplayName;
            SampleCount = sampleCount;
            HasDelegateSubtree = hasDelegateSubtree;
            if (MapiItemUrl.TryParse(storePrefix, out MapiItemUrl? parsed) && parsed != null)
            {
                StoreSegment = parsed.StoreSegment;
                if (OutlookAI.Core.Mapi.StoreHash.TryParseUrlHash(parsed.StoreUrlHash, out uint hash))
                {
                    StoreHash = hash;
                }
            }
            else
            {
                StoreSegment = storeDisplayName;
            }
        }

        /// <summary>
        /// The store whose root is at <paramref name="storePrefix"/>, <c>mapi16://{SID}/name($hash)</c>; null when that is not the address of a
        /// root. The index is not asked.
        /// </summary>
        public static StoreScopeInfo? FromStorePrefix(string? storePrefix)
        {
            if (!MapiItemUrl.TryParse(storePrefix, out MapiItemUrl? parsed) || parsed == null
                || parsed.StoreType != null || parsed.FolderSegments.Count != 0 || parsed.EncodedItemSegment != null)
            {
                return null;
            }

            return new StoreScopeInfo(parsed.StorePrefix, parsed.StoreDisplayName, 0, false);
        }

        /// <summary>The address of the whole store, to search in: <c>mapi16://{SID}/store($hash)</c>.</summary>
        public string StorePrefix { get; }

        /// <summary>
        /// The store's own name, which need not be <c>Store.DisplayName</c>, decoded from the address
        /// (<see cref="OutlookAI.Core.Mapi.MapiUrlSegment"/>).
        /// </summary>
        public string StoreDisplayName { get; }

        /// <summary>The store's part of the address as the index spells it: <c>&lt;name&gt;($hash)</c>.</summary>
        public string StoreSegment { get; }

        /// <summary>
        /// The hash in the address, by which <see cref="StoreIndexMatcher"/> ties a store of Outlook's to it; null when it has none.
        /// </summary>
        public uint? StoreHash { get; }

        /// <summary>How many of the sampled addresses were in this store.</summary>
        public int SampleCount { get; }

        /// <summary>Whether shared mailboxes stand below it, under <c>&lt;prefix&gt;/1</c>.</summary>
        public bool HasDelegateSubtree { get; }
    }

    /// <summary>
    /// Asks the Windows index: searches, counts, and what stores and folders it holds. It keeps nothing between two calls, so calls can run
    /// side by side, and it needs no Outlook.
    /// </summary>
    public sealed class IndexSearchService
    {
        private readonly IIndexClient _client;
        private readonly Func<int> _wordLanguage;

        /// <summary>
        /// A service over <paramref name="client"/>. <paramref name="wordLanguage"/> says in which language words are asked,
        /// <see cref="SearchLanguage.OfThisPc"/> when it is null.
        /// </summary>
        public IndexSearchService(IIndexClient client, Func<int>? wordLanguage = null)
        {
            _client = client ?? throw new ArgumentNullException(nameof(client));
            _wordLanguage = wordLanguage ?? SearchLanguage.OfThisPc;
        }

        public IndexProviderKind Provider => _client.Provider;

        /// <summary>
        /// The same service as the server's, with the index asked for one row at once; <paramref name="providerReport"/>
        /// says by which way it answered.
        /// </summary>
        public static IndexSearchService CreateDefault(out string providerReport)
        {
            return new IndexSearchService(IndexClientFactory.CreateAuto(out providerReport));
        }

        /// <summary>
        /// Runs one search (<see cref="WsSqlBuilder.Build(IndexQuery)"/>). <paramref name="commandTimeoutSeconds"/> is the limit of each statement,
        /// <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/> when it is null.
        /// </summary>
        public IndexSearchResult Search(IndexQuery query, int? commandTimeoutSeconds = null)
        {
            if (query == null)
            {
                throw new ArgumentNullException(nameof(query));
            }

            query.WordLanguage = query.WordLanguage ?? _wordLanguage();

            // Rows are left out after they come back (IndexRowFilter), so the statement asks for more than are wanted.
            int sqlTop = IndexRowFilter.ComputeSqlTop(query.Top, query.Scope != null, WsSqlBuilder.MaxTop);
            IndexSearchResult result = Search(query, sqlTop, commandTimeoutSeconds, out bool wider);

            // A full statement with too few hits says nothing about the rows behind it, so more are asked for.
            while (wider && sqlTop < WsSqlBuilder.MaxTop)
            {
                sqlTop = Math.Min(sqlTop * WiderBy, WsSqlBuilder.MaxTop);
                long before = result.ElapsedMilliseconds;
                result = Search(query, sqlTop, commandTimeoutSeconds, out wider, before);
            }

            return result;
        }

        /// <summary>
        /// Leaves the list of folders out of a query that holds more conditions than Windows takes with it, so that the whole of
        /// its <see cref="IndexQuery.Scope"/> is asked: for a caller that drops what stands in another folder itself. Throws, as
        /// <see cref="Search(IndexQuery, int?)"/> would, where there are too many without it as well. It asks the index nothing, so
        /// a caller that has much to do before it searches knows it at once.
        /// </summary>
        public void MakeItFit(IndexQuery query)
        {
            if (!Fits(query))
            {
                query.FolderPathsAnyOf = null;
                WsSqlBuilder.Build(query);
            }
        }

        /// <summary>Whether Windows takes this query in one statement.</summary>
        public bool Fits(IndexQuery query)
        {
            if (query == null)
            {
                throw new ArgumentNullException(nameof(query));
            }

            query.WordLanguage = query.WordLanguage ?? _wordLanguage();
            return WsSqlBuilder.Fits(query);
        }

        /// <summary>
        /// Runs a statement. One that Windows Search refuses as an invalid argument can come back as an <see cref="ArgumentException"/>, which
        /// here stands for a mistake in what somebody asked for. It gets the form of every other refusal, with its number and its words.
        /// </summary>
        private IReadOnlyList<IReadOnlyDictionary<string, object?>> Ask(string sql, int maxRows, int? commandTimeoutSeconds)
        {
            try
            {
                return _client.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
            }
            catch (ArgumentException refused)
            {
                throw new COMException(refused.Message, refused.HResult);
            }
        }

        /// <summary>How much more a statement asks for when the first left too few rows.</summary>
        private const int WiderBy = 8;

        /// <summary><paramref name="wider"/> is true when a statement that asks for more rows could give more hits.</summary>
        private IndexSearchResult Search(IndexQuery query, int sqlTop, int? commandTimeoutSeconds, out bool wider, long elapsedBefore = 0)
        {
            string sql = WsSqlBuilder.Build(query, sqlTop);
            Stopwatch stopwatch = Stopwatch.StartNew();
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = Ask(sql, sqlTop, commandTimeoutSeconds);

            // Every row is looked at, not only the first Top: which of them come first is decided below.
            List<IndexHit> mapped = MapRows(rows);
            List<IndexHit> admitted = Admit(mapped, query);
            IReadOnlyList<IndexHit> candidates = admitted;
            int scanned = mapped.Count;
            int dropped = scanned - admitted.Count;
            bool statementFilledTop = rows.Count >= sqlTop;
            bool refetchFilledTop = false;
            bool refetchFailed = false;

            if (IndexOrderGuard.NeedsOrderKeyRefetch(
                rows.Count, sqlTop, IndexOrderGuard.AnyRowMissingOrderKey(mapped)))
            {
                // Rows without a date to sort by are in a full statement, so others may be missing from it: they
                // are asked for by themselves, and added.
                try
                {
                    IReadOnlyList<IReadOnlyDictionary<string, object?>> refetchRows =
                        Ask(WsSqlBuilder.Build(query, sqlTop, true), sqlTop, commandTimeoutSeconds);
                    List<IndexHit> refetchMapped = MapRows(refetchRows);
                    List<IndexHit> refetchAdmitted = Admit(refetchMapped, query);
                    scanned += refetchMapped.Count;
                    dropped += refetchMapped.Count - refetchAdmitted.Count;
                    candidates = IndexOrderGuard.Merge(admitted, refetchAdmitted);
                    refetchFilledTop = refetchRows.Count >= sqlTop;
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // What was found is given all the same, and marked as perhaps not everything.
                    refetchFailed = true;
                }
            }

            candidates = AttachmentRows.OneEach(candidates);

            // Sorted before the cut: in the order the rows came, some without a date could push out mail.
            IReadOnlyList<IndexHit> ordered = IndexOrderGuard.RankableFirst(candidates);
            stopwatch.Stop();

            List<IndexHit> hits = new List<IndexHit>(Math.Min(ordered.Count, query.Top));
            for (int i = 0; i < ordered.Count && hits.Count < query.Top; i++)
            {
                hits.Add(ordered[i]);
            }

            wider = hits.Count < query.Top && (statementFilledTop || refetchFilledTop);
            bool exhausted = refetchFailed || wider;
            return new IndexSearchResult(
                hits, elapsedBefore + stopwatch.ElapsedMilliseconds, sql, _client.Provider, scanned, dropped, exhausted);
        }

        private static List<IndexHit> MapRows(IReadOnlyList<IReadOnlyDictionary<string, object?>> rows)
        {
            List<IndexHit> mapped = new List<IndexHit>(rows.Count);
            foreach (IReadOnlyDictionary<string, object?> row in rows)
            {
                mapped.Add(IndexRowMapper.Map(row));
            }

            return mapped;
        }

        private static List<IndexHit> Admit(IReadOnlyList<IndexHit> mapped, IndexQuery query)
        {
            return mapped.Where(hit => IndexRowFilter.Keep(hit, query.Kinds) && (query.Admits == null || query.Admits(hit))).ToList();
        }

        /// <summary>When the newest mail in the index arrived, up to now, in one store or folder when <paramref name="scope"/> is given.</summary>
        public IndexStalenessReport GetStaleness(string? scope = null, int? commandTimeoutSeconds = null)
        {
            DateTime now = DateTime.UtcNow;
            string sql = WsSqlBuilder.BuildNewestReceivedProbe(scope, now);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = Ask(sql, 1, commandTimeoutSeconds);

            object? newest = null;
            if (rows.Count > 0)
            {
                rows[0].TryGetValue("System.Message.DateReceived", out newest);
            }

            return new IndexStalenessReport(IndexRowMapper.AsUtcDateTime(newest), now);
        }

        /// <summary>Whether the index holds anything under <paramref name="scope"/>.</summary>
        public bool ScopeHasAnyItem(string scope, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildScopeExistenceProbe(scope);
            return Ask(sql, 1, commandTimeoutSeconds).Count > 0;
        }

        /// <summary>
        /// Whether the index holds anything at all in a folder that is searched: it tells a folder without a hit from an address nothing
        /// stands at.
        /// </summary>
        public bool FolderScopeHasAnyItem(string? scope, IReadOnlyList<string>? folderPaths, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildFolderScopeExistenceProbe(scope, folderPaths);
            return Ask(sql, 1, commandTimeoutSeconds).Count > 0;
        }

        /// <summary>
        /// The store of one account, by its address: a sample of addresses (<see cref="DiscoverStoreScopes"/>) is filled by the big stores and
        /// misses a small one. It asks for mail to and from the account and takes the store that is called by that address. As that sample, it is
        /// for the live tests and the corpus tool.
        /// </summary>
        public StoreScopeInfo? TryDiscoverStoreScopeByAddress(string smtpAddress, int? commandTimeoutSeconds = null)
        {
            if (string.IsNullOrWhiteSpace(smtpAddress))
            {
                throw new ArgumentException("Address must not be blank.", nameof(smtpAddress));
            }

            // As one phrase: its parts apart would fill the fifty rows with other people's mail.
            SearchWords? address = SearchWords.Parse("\"" + smtpAddress.Replace("\"", " ") + "\"", nameof(smtpAddress));
            IndexQuery[] probes =
            {
                new IndexQuery { Kinds = KindFilter.MailKindOnly, Recipient = address, Top = 50 },
                new IndexQuery { Kinds = KindFilter.MailKindOnly, Sender = address, Top = 50 },
            };

            foreach (IndexQuery probe in probes)
            {
                foreach (IndexHit hit in Search(probe, commandTimeoutSeconds).Hits)
                {
                    if (hit.StorePrefix == null
                        || !string.Equals(hit.StoreDisplayName, smtpAddress, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    bool hasDelegates = false;
                    try
                    {
                        string delegateProbe = WsSqlBuilder.BuildScopeExistenceProbe(hit.StorePrefix + "/1");
                        hasDelegates = Ask(delegateProbe, 1, commandTimeoutSeconds).Count > 0;
                    }
                    catch (Exception ex) when (ex is not OutOfMemoryException)
                    {
                        // Whether there are any is not known then, which counts as none.
                    }

                    return new StoreScopeInfo(hit.StorePrefix, hit.StoreDisplayName!, 1, hasDelegates);
                }
            }

            return null;
        }

        /// <summary>
        /// The most store roots <see cref="ListStoreRoots"/> reads. The index has one for every store of every Outlook profile of the user, so no
        /// real one comes near this.
        /// </summary>
        public const int MaxStoreRoots = 500;

        /// <summary>
        /// The number of items per folder under <paramref name="scope"/>, by whole folder path, in one statement
        /// (<see cref="WsSqlBuilder.BuildFolderCounts"/>). <paramref name="cut"/> is true when the index holds more than
        /// <paramref name="maxFolders"/> folders, and the counts are then not all there. Items that arrived at
        /// <paramref name="arrivedBeforeUtc"/> or later are left out when it is given.
        /// </summary>
        public IReadOnlyList<IndexFolderCount> CountItemsPerFolder(
            string scope, int maxFolders, out bool cut, int? commandTimeoutSeconds = null, DateTime? arrivedBeforeUtc = null)
        {
            if (maxFolders < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(maxFolders));
            }

            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows =
                Ask(WsSqlBuilder.BuildFolderCounts(scope, arrivedBeforeUtc), maxFolders + 1, commandTimeoutSeconds);
            cut = rows.Count > maxFolders;
            List<IndexFolderCount> counts = new List<IndexFolderCount>(rows.Count);
            foreach (IReadOnlyDictionary<string, object?> row in rows)
            {
                row.TryGetValue("System.ItemFolderPathDisplay", out object? path);
                if (!row.TryGetValue(WsSqlBuilder.FolderCountColumn, out object? total) || total == null)
                {
                    throw new InvalidOperationException("Windows Search answered the count per folder without a count.");
                }

                counts.Add(new IndexFolderCount(path as string, Convert.ToInt64(total, CultureInfo.InvariantCulture)));
            }

            return counts;
        }

        /// <summary>
        /// Every item the index holds of one folder, or those of <paramref name="arrived"/>
        /// (<see cref="WsSqlBuilder.BuildFolderRows"/>), attachments left out.
        /// </summary>
        public IReadOnlyList<IndexFolderRow> ReadFolderRows(
            string scope, string folderPath, int? commandTimeoutSeconds = null, Arrivals? arrived = null)
        {
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows =
                Ask(WsSqlBuilder.BuildFolderRows(scope, folderPath, arrived), int.MaxValue, commandTimeoutSeconds);
            List<IndexFolderRow> found = new List<IndexFolderRow>(rows.Count);
            foreach (IReadOnlyDictionary<string, object?> row in rows)
            {
                row.TryGetValue("System.Subject", out object? subject);
                row.TryGetValue("System.Size", out object? size);
                row.TryGetValue("System.ItemUrl", out object? url);
                row.TryGetValue("System.Message.DateReceived", out object? received);
                row.TryGetValue("System.DateModified", out object? changed);
                found.Add(new IndexFolderRow(
                    subject as string,
                    size == null ? (long?)null : Convert.ToInt64(size, CultureInfo.InvariantCulture),
                    IndexRowMapper.AsUtcDateTime(received),
                    IndexRowMapper.AsUtcDateTime(changed),
                    url as string));
            }

            return found;
        }

        /// <summary>
        /// The address everything of the current Windows user's Outlook stands under in the index, <c>mapi16://{SID}/</c>: every store of every
        /// profile. That is its form for Outlook 2016 and later.
        /// </summary>
        public static string CurrentUserMapiRoot()
        {
            return "mapi16://{" + AddIn.WindowsUser.Sid() + "}/";
        }

        /// <summary>
        /// Every store root the index holds under <paramref name="userRoot"/> (<see cref="CurrentUserMapiRoot"/>), by one statement
        /// (<see cref="WsSqlBuilder.BuildStoreRootListing"/>): the stores of every Outlook profile of this user, also those without a mail.
        /// <para>
        /// A root says nothing about content. After the index was made anew, or a store got another name, the root can be there and nothing below
        /// it; <see cref="ScopeHasAnyItem"/> tells.
        /// </para>
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> ListStoreRoots(string userRoot, int? commandTimeoutSeconds = null)
        {
            if (string.IsNullOrWhiteSpace(userRoot))
            {
                throw new ArgumentException("The user's MAPI root must not be blank.", nameof(userRoot));
            }

            string sql = WsSqlBuilder.BuildStoreRootListing(userRoot);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = Ask(sql, MaxStoreRoots, commandTimeoutSeconds);

            var roots = new List<StoreScopeInfo>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (IReadOnlyDictionary<string, object?> row in rows)
            {
                if (!row.TryGetValue("System.ItemUrl", out object? value) || value is not string url
                    || !TryReadStoreRoot(url, userRoot, out MapiItemUrl? parsed) || parsed == null
                    || !seen.Add(parsed.StorePrefix))
                {
                    continue;
                }

                roots.Add(new StoreScopeInfo(parsed.StorePrefix, parsed.StoreDisplayName, 0, false));
            }

            return roots;
        }

        /// <summary>
        /// The store roots of this user's index whose items have <paramref name="providerUidHex"/> in their ids: the 16 bytes at 4 to 19 of every
        /// entry id, which are one store's own. They are read from a sample of each root's rows. A root whose sample holds no item is not among
        /// them. A copy of a .pst file has the same bytes as the file it was copied from, and the index holds the stores of every profile, so
        /// there can be two: the caller refuses then.
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> FindStoreRootsByProviderUid(string providerUidHex, int? commandTimeoutSeconds = null)
        {
            if (string.IsNullOrWhiteSpace(providerUidHex))
            {
                throw new ArgumentException("A provider UID is required.", nameof(providerUidHex));
            }

            List<StoreScopeInfo> matches = new List<StoreScopeInfo>();
            foreach (StoreScopeInfo root in ListStoreRoots(CurrentUserMapiRoot(), commandTimeoutSeconds))
            {
                string sql = WsSqlBuilder.BuildScopeUrlSample(root.StorePrefix.TrimEnd('/') + "/", StoreUidSampleRows);
                foreach (IReadOnlyDictionary<string, object?> row in Ask(sql, StoreUidSampleRows, commandTimeoutSeconds))
                {
                    if (row.TryGetValue("System.ItemUrl", out object? value) && value is string url
                        && MapiItemUrl.TryParse(url, out MapiItemUrl? parsed) && parsed != null
                        && parsed.TryDecodeEntryId(out DecodedEntryId? decoded) && decoded != null)
                    {
                        if (string.Equals(decoded.StoreUidHex, providerUidHex, StringComparison.OrdinalIgnoreCase))
                        {
                            matches.Add(root);
                        }

                        break;
                    }
                }
            }

            return matches;
        }

        /// <summary>
        /// The addresses of the rows under <paramref name="storeScope"/> whose <c>System.ProviderItemID</c> is <paramref name="providerItemId"/>.
        /// For the node id of a folder in a .pst file that is the folder's own row, and its address is where the folder is searched.
        /// </summary>
        public IReadOnlyList<string> FindRowUrlsByProviderItemId(string storeScope, string providerItemId, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildProviderItemIdLookup(storeScope.TrimEnd('/') + "/", providerItemId, ProviderItemIdRows);
            List<string> urls = new List<string>();
            foreach (IReadOnlyDictionary<string, object?> row in Ask(sql, ProviderItemIdRows, commandTimeoutSeconds))
            {
                if (row.TryGetValue("System.ItemUrl", out object? value) && value is string url && url.Length > 0)
                {
                    urls.Add(url);
                }
            }

            return urls;
        }

        /// <summary>The index's entry of the item with this address (<see cref="IndexHit.ItemUrl"/>); null when it has none.</summary>
        public IndexHit? FindItem(string storeScope, string itemUrl, int? commandTimeoutSeconds = null)
        {
            // The index compares text as words, without regard to case, and the id in an address is written in letters: only the exact one counts.
            return MapRows(Ask(WsSqlBuilder.BuildItemLookup(storeScope.TrimEnd('/') + "/", itemUrl), int.MaxValue, commandTimeoutSeconds))
                .FirstOrDefault(hit => string.Equals(hit.ItemUrl, itemUrl, StringComparison.Ordinal));
        }

        /// <summary>How many rows of a store root are read for its store id: enough to get past the rows of folders, which come first.</summary>
        private const int StoreUidSampleRows = 200;

        /// <summary>How many rows are asked for by a provider item id: one is the answer, and more than one is refused.</summary>
        private const int ProviderItemIdRows = 5;

        /// <summary>
        /// Whether <paramref name="url"/> is a store root directly under <paramref name="userRoot"/>: one part and nothing below it. A <c>/</c> in
        /// a store's name is no problem, because the index writes it as <c>%2F</c>.
        /// </summary>
        internal static bool TryReadStoreRoot(string url, string userRoot, out MapiItemUrl? parsed)
        {
            parsed = null;
            string root = userRoot.TrimEnd('/') + "/";
            if (url == null || !url.StartsWith(root, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string rest = url.Substring(root.Length).TrimEnd('/');
            if (rest.Length == 0 || rest.IndexOf('/') >= 0)
            {
                return false;
            }

            return MapiItemUrl.TryParse(root + rest, out parsed) && parsed != null;
        }

        /// <summary>
        /// The stores in a sample of the index's mails, and for each whether shared mailboxes stand below it. Big stores fill the sample, so a
        /// small one can be missing (<see cref="TryDiscoverStoreScopeByAddress"/>). The live tests and the corpus tool use it; the server goes by
        /// <see cref="ListStoreRoots"/>. <paramref name="commandTimeoutSeconds"/> is the limit of each statement.
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> DiscoverStoreScopes(int sampleSize = 2000, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildStoreDiscoverySample(sampleSize);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = Ask(sql, sampleSize, commandTimeoutSeconds);

            Dictionary<string, (string DisplayName, int Count)> byPrefix =
                new Dictionary<string, (string, int)>(StringComparer.OrdinalIgnoreCase);
            foreach (IReadOnlyDictionary<string, object?> row in rows)
            {
                if (!row.TryGetValue("System.ItemUrl", out object? value) || value is not string url)
                {
                    continue;
                }

                if (!MapiItemUrl.TryParse(url, out MapiItemUrl? parsed) || parsed == null)
                {
                    continue;
                }

                if (byPrefix.TryGetValue(parsed.StorePrefix, out (string DisplayName, int Count) existing))
                {
                    byPrefix[parsed.StorePrefix] = (existing.DisplayName, existing.Count + 1);
                }
                else
                {
                    byPrefix[parsed.StorePrefix] = (parsed.StoreDisplayName, 1);
                }
            }

            List<StoreScopeInfo> result = new List<StoreScopeInfo>(byPrefix.Count);
            foreach (KeyValuePair<string, (string DisplayName, int Count)> entry in byPrefix.OrderByDescending(e => e.Value.Count))
            {
                bool hasDelegates = false;
                try
                {
                    string probe = WsSqlBuilder.BuildScopeExistenceProbe(entry.Key + "/1");
                    hasDelegates = Ask(probe, 1, commandTimeoutSeconds).Count > 0;
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // Whether there are any is not known then, which counts as none.
                }

                result.Add(new StoreScopeInfo(entry.Key, entry.Value.DisplayName, entry.Value.Count, hasDelegates));
            }

            return result;
        }
    }
}
