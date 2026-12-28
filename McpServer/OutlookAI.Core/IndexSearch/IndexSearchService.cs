using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>Result of one index search: compact hits plus timing/provenance.</summary>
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

        /// <summary>
        /// The result of a query that was never SENT, for a caller that must skip the index
        /// tier rather than run it wrong - today only a store the profile has and the index
        /// cannot address (<see cref="OutlookAI.Core.Services.FolderScopeKind.StoreNotIndexed"/>).
        /// <para>
        /// Every counter is zero because nothing happened, which is the honest reading:
        /// <see cref="RowsScanned"/> 0 with <see cref="Sql"/> empty says no statement ran,
        /// where a fabricated non-empty statement would read as one that ran and matched
        /// nothing. <see cref="Provider"/> has no "none" member and nothing on this path
        /// reads it; the empty statement beside it is what tells a diagnostic reader which
        /// case this is.
        /// </para>
        /// </summary>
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
        /// Mapped hits, newest first, with rows the ordering cannot rank last
        /// (<see cref="IndexOrderGuard.RankableFirst"/>) rather than wherever the provider's
        /// NULL collation put them.
        /// </summary>
        public IReadOnlyList<IndexHit> Hits { get; }

        /// <summary>
        /// Wall-clock cost of the query, and of a wider one where the first left too few rows, including connection open and row drain, and of the
        /// displacement refetch when one ran (<see cref="IndexOrderGuard"/>).
        /// </summary>
        public long ElapsedMilliseconds { get; }

        /// <summary>
        /// The WS-SQL statement that ANSWERED the search (diagnostics/tests). A displacement
        /// refetch, when one runs, is this statement plus
        /// <see cref="WsSqlBuilder.BuildOrderKeyPresence"/>; it is a recovery query rather
        /// than the search, so it is not reported here.
        /// </summary>
        public string Sql { get; }

        /// <summary>Provider that served the query.</summary>
        public IndexProviderKind Provider { get; }

        /// <summary>
        /// Rows the statement returned before <see cref="IndexRowFilter"/> ran, plus the
        /// refetch's rows when one ran.
        /// </summary>
        public int RowsScanned { get; }

        /// <summary>
        /// Rows the statement offered and <see cref="IndexRowFilter"/> refused: rows outside
        /// the mapi namespace (only reachable without a SCOPE), and rows of the wrong SHAPE
        /// for the requested <see cref="KindFilter"/> - an attachment row under
        /// <see cref="KindFilter.MessagesOnly"/>, a message row under
        /// <see cref="KindFilter.AttachmentsOnly"/> - plus the rows of an index store the query
        /// excludes (<see cref="IndexQuery.ExcludedStorePrefixes"/>, Q113).
        /// <para>
        /// It no longer counts message rows dropped for their item class, because no search
        /// drops any (gap B3). Since 2026-08-18 it reaches the payload as <c>index.rowsDropped</c> instead
        /// of dying here.
        /// </para>
        /// <para>
        /// Counted over every row both statements returned. It used to stop at the first
        /// <c>Top</c> admitted rows, so it under-reported the refusals by exactly the tail
        /// nobody looked at.
        /// </para>
        /// </summary>
        public int RowsDropped { get; }

        /// <summary>
        /// True when this tier could not establish that the list holds every match it should:
        /// either the over-fetched candidate list ran out before enough rows were admitted,
        /// or the displacement refetch (<see cref="IndexOrderGuard"/>) failed, which leaves
        /// the rows the ordering may have hidden unrecovered. Both mean "possibly short of
        /// matches" and both are reported rather than silent (no-silent-caps discipline, D42).
        /// </summary>
        public bool CandidatesExhausted { get; }
    }

    /// <summary>
    /// Staleness self-report (v3.MD R7/D19): the index only advances while classic Outlook
    /// runs, so the newest indexed DateReceived versus the clock is surfaced to callers -
    /// stale results are served, never silently.
    /// </summary>
    public sealed class IndexStalenessReport
    {
        internal IndexStalenessReport(DateTime? newestIndexedReceivedUtc, DateTime clockUtc)
        {
            NewestIndexedReceivedUtc = newestIndexedReceivedUtc;
            ClockUtc = clockUtc;
        }

        /// <summary>
        /// The report for a scope the index provably holds no mail for, WITHOUT probing -
        /// used where probing is impossible rather than merely expensive: a store the
        /// profile has and the index cannot address has no scope to probe, and the only
        /// probe available (the profile-wide one) would answer about OTHER stores. Same
        /// shape as a probe that ran and found nothing, because that is the same fact.
        /// </summary>
        internal static IndexStalenessReport NoRows()
        {
            return new IndexStalenessReport(null, DateTime.UtcNow);
        }

        /// <summary>Newest System.Message.DateReceived in the (scoped) index, UTC; null if no rows.</summary>
        public DateTime? NewestIndexedReceivedUtc { get; }

        /// <summary>UTC clock at probe time.</summary>
        public DateTime ClockUtc { get; }

        /// <summary>Age of the newest indexed mail relative to the probe clock.</summary>
        public TimeSpan? Age => NewestIndexedReceivedUtc.HasValue ? ClockUtc - NewestIndexedReceivedUtc.Value : (TimeSpan?)null;
    }

    /// <summary>A store subtree discovered in the index.</summary>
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
        /// The scope of the store root at <paramref name="storePrefix"/> -
        /// <c>mapi16://{SID}/name($hash)</c> - or null when it is not one. For callers holding a
        /// root URL from elsewhere (a test, a listing of their own); nothing is queried.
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

        /// <summary>Whole-store SCOPE prefix (mapi16://{SID}/store($hash)).</summary>
        public string StorePrefix { get; }

        /// <summary>
        /// Store display name parsed from the prefix - the store's OWN name, which need not be
        /// <c>Store.DisplayName</c> - with the URL's percent-escapes decoded
        /// (<see cref="OutlookAI.Core.Mapi.MapiUrlSegment"/>); <see cref="StoreSegment"/> keeps the
        /// index's spelling.
        /// </summary>
        public string StoreDisplayName { get; }

        /// <summary>The prefix's store segment as the index spells it: <c>&lt;name&gt;($hash)</c>.</summary>
        public string StoreSegment { get; }

        /// <summary>
        /// The segment's <c>($hash)</c> as a number - what <see cref="StoreIndexMatcher"/> ties a
        /// store by - or null when the segment carries none.
        /// </summary>
        public uint? StoreHash { get; }

        /// <summary>How many sampled item URLs fell under this prefix.</summary>
        public int SampleCount { get; }

        /// <summary>True when SCOPE='&lt;prefix&gt;/1' returned rows (delegate-store subtree, v3.MD section 5).</summary>
        public bool HasDelegateSubtree { get; }
    }

    /// <summary>
    /// The Phase-1 index search core (v3.MD section 0.6): WS-SQL over the SystemIndex with
    /// compact hit mapping, store-scope discovery and the staleness probe. Stateless and
    /// parallel-safe; works with Outlook closed (results go stale, never wrong).
    /// </summary>
    public sealed class IndexSearchService
    {
        private readonly IIndexClient _client;
        private readonly IIndexClient _countingClient;
        private readonly Func<int> _wordLanguage;

        /// <summary>
        /// Creates a service over an explicit client (tests inject fakes here). <paramref name="countingClient"/> runs
        /// the statement that counts per folder, and is the same client when it is null.
        /// <paramref name="wordLanguage"/> says in which language words are asked, <see cref="SearchLanguage.OfThisPc"/>
        /// when it is null.
        /// </summary>
        public IndexSearchService(IIndexClient client, IIndexClient? countingClient = null, Func<int>? wordLanguage = null)
        {
            _client = client ?? throw new ArgumentNullException(nameof(client));
            _countingClient = countingClient ?? client;
            _wordLanguage = wordLanguage ?? SearchLanguage.OfThisPc;
        }

        /// <summary>Provider that serves this service's queries.</summary>
        public IndexProviderKind Provider => _client.Provider;

        /// <summary>
        /// Creates a service on the auto-selected provider (OleDb primary, ADODB COM
        /// fallback); <paramref name="providerReport"/> records the choice. The count per folder always
        /// goes through ADODB, the one of the two that can read it (<see cref="AdodbIndexClient"/>).
        /// </summary>
        public static IndexSearchService CreateDefault(out string providerReport)
        {
            return new IndexSearchService(IndexClientFactory.CreateAuto(out providerReport), new AdodbIndexClient());
        }

        /// <summary>
        /// Runs one search; see <see cref="WsSqlBuilder.Build"/> for the emitted shape.
        /// <paramref name="commandTimeoutSeconds"/> defaults to
        /// <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/>; callers with a
        /// tool-level budget above them pass their own, so one saturated-indexer query
        /// cannot consume a budget that was meant for the whole call.
        /// </summary>
        public IndexSearchResult Search(IndexQuery query, int? commandTimeoutSeconds = null)
        {
            if (query == null)
            {
                throw new ArgumentNullException(nameof(query));
            }

            query.WordLanguage = query.WordLanguage ?? _wordLanguage();

            // The Kind predicate no longer fences the statement (attachment rows carry the
            // attachment's kind - v3.MD block (q)), so admission happens in code and the
            // statement over-fetches candidates to keep "TOP n" meaning n ADMITTED rows.
            int sqlTop = IndexRowFilter.ComputeSqlTop(query.Top, query.Scope != null, WsSqlBuilder.MaxTop);
            IndexSearchResult result = Search(query, sqlTop, commandTimeoutSeconds, out bool wider);

            // A full statement with too few admitted rows says nothing about the rows behind it, so it is asked for more:
            // a caller is told of matches it did not get, or gets them.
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

        /// <summary>How much more a statement asks for when the first left too few rows.</summary>
        private const int WiderBy = 8;

        /// <summary><paramref name="wider"/> is true when a statement that asks for more rows could give more hits.</summary>
        private IndexSearchResult Search(IndexQuery query, int sqlTop, int? commandTimeoutSeconds, out bool wider, long elapsedBefore = 0)
        {
            string sql = WsSqlBuilder.Build(query, sqlTop);
            Stopwatch stopwatch = Stopwatch.StartNew();
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = _client.ExecuteRows(sql, sqlTop, commandTimeoutSeconds);

            // EVERY returned row is mapped and judged, not just the first Top of them: the
            // trim below happens after the ordering guard has run, and a row it never looked
            // at cannot be ranked. This is also what makes RowsScanned mean what it says.
            List<IndexHit> mapped = MapRows(rows);
            HashSet<string>? excluded = query.ExcludedStorePrefixes == null || query.ExcludedStorePrefixes.Count == 0
                ? null
                : new HashSet<string>(query.ExcludedStorePrefixes, StringComparer.OrdinalIgnoreCase);
            List<IndexHit> admitted = Admit(mapped, query, excluded);
            IReadOnlyList<IndexHit> candidates = admitted;
            int scanned = mapped.Count;
            int dropped = scanned - admitted.Count;
            bool statementFilledTop = rows.Count >= sqlTop;
            bool refetchFilledTop = false;
            bool refetchFailed = false;

            if (IndexOrderGuard.NeedsOrderKeyRefetch(
                rows.Count, sqlTop, IndexOrderGuard.AnyRowMissingOrderKey(mapped, query.OrderBy)))
            {
                // Rows the ORDER BY cannot rank took slots in a statement that was cut off,
                // so rows it CAN rank may never have left the provider (IndexOrderGuard says
                // why this is the exact condition). Ask again for the rankable ones only and
                // union the two answers, which can add rows and can never remove any.
                try
                {
                    IReadOnlyList<IReadOnlyDictionary<string, object?>> refetchRows =
                        _client.ExecuteRows(WsSqlBuilder.Build(query, sqlTop, true), sqlTop, commandTimeoutSeconds);
                    List<IndexHit> refetchMapped = MapRows(refetchRows);
                    List<IndexHit> refetchAdmitted = Admit(refetchMapped, query, excluded);
                    scanned += refetchMapped.Count;
                    dropped += refetchMapped.Count - refetchAdmitted.Count;
                    candidates = IndexOrderGuard.Merge(admitted, refetchAdmitted);
                    refetchFilledTop = refetchRows.Count >= sqlTop;
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // The recovery query failed, so this answer is the un-recovered one -
                    // today's rows, possibly short of mail the ordering hid. Reported through
                    // CandidatesExhausted rather than thrown: the caller still gets the rows
                    // the search found, and a search that dies outright because a SECOND
                    // statement was rejected would be a worse answer than a flagged one.
                    refetchFailed = true;
                }
            }

            // Unrankable rows go last HERE, before the trim, because the trim is the second
            // place they could displace mail: taking the provider's first Top admitted rows
            // keeps them even when the dated rows are already in hand.
            IReadOnlyList<IndexHit> ordered = IndexOrderGuard.RankableFirst(candidates, query.OrderBy);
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

        private static List<IndexHit> Admit(IReadOnlyList<IndexHit> mapped, IndexQuery query, HashSet<string>? excludedStorePrefixes)
        {
            List<IndexHit> admitted = new List<IndexHit>(mapped.Count);
            for (int i = 0; i < mapped.Count; i++)
            {
                // A row of an index store the query excludes (IndexQuery.ExcludedStorePrefixes)
                // is dropped like a row of the wrong shape: counted, never returned.
                bool excluded = excludedStorePrefixes != null
                    && mapped[i].StorePrefix != null
                    && excludedStorePrefixes.Contains(mapped[i].StorePrefix!);
                if (!excluded && IndexRowFilter.Keep(mapped[i], query.Kinds) && (query.Admits == null || query.Admits(mapped[i])))
                {
                    admitted.Add(mapped[i]);
                }
            }

            return admitted;
        }

        /// <summary>
        /// Probes the newest indexed DateReceived (optionally scoped to one store/folder)
        /// against the current clock.
        /// </summary>
        public IndexStalenessReport GetStaleness(string? scope = null, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildNewestReceivedProbe(scope);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = _client.ExecuteRows(sql, 1, commandTimeoutSeconds);

            DateTime? newest = null;
            if (rows.Count > 0 && rows[0].TryGetValue("System.Message.DateReceived", out object? value)
                && value is DateTime dt)
            {
                newest = dt.Kind == DateTimeKind.Unspecified ? DateTime.SpecifyKind(dt, DateTimeKind.Utc) : dt.ToUniversalTime();
            }

            return new IndexStalenessReport(newest, DateTime.UtcNow);
        }

        /// <summary>True when at least one indexed item exists under <paramref name="scope"/>.</summary>
        public bool ScopeHasAnyItem(string scope, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildScopeExistenceProbe(scope);
            return _client.ExecuteRows(sql, 1, commandTimeoutSeconds).Count > 0;
        }

        /// <summary>
        /// True when the index holds at least one row for a folder scope (scope plus
        /// optional folder-path equalities), ignoring every search filter. It tells "this
        /// folder holds no match" apart from "nothing stands at this address in the index".
        /// </summary>
        public bool FolderScopeHasAnyItem(string? scope, IReadOnlyList<string>? folderPaths, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildFolderScopeExistenceProbe(scope, folderPaths);
            return _client.ExecuteRows(sql, 1, commandTimeoutSeconds).Count > 0;
        }

        /// <summary>
        /// Targeted store-scope discovery for one account: unordered URL samples are
        /// dominated by the big stores (a 30k sample missed the tiny idle store on this
        /// machine), and SCOPE demands the exact store segment including the ($hash)
        /// suffix, so small stores are found by querying mail addressed to / sent by the
        /// account (per-column CONTAINS, index-backed, ~60 ms) and taking the store
        /// prefix of hits whose store display name equals the address.
        /// <para>
        /// The sender probe matches display NAME as well as address since B1, which only
        /// ever offers this loop MORE candidate rows. It cannot widen the answer: the store
        /// prefix is taken from a hit whose store display name EQUALS the address, and that
        /// test is unchanged.
        /// </para>
        /// </summary>
        public StoreScopeInfo? TryDiscoverStoreScopeByAddress(string smtpAddress, int? commandTimeoutSeconds = null)
        {
            if (string.IsNullOrWhiteSpace(smtpAddress))
            {
                throw new ArgumentException("Address must not be blank.", nameof(smtpAddress));
            }

            // The address as one phrase: its parts apart would fill the fifty rows with other people's mail.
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
                        hasDelegates = _client.ExecuteRows(delegateProbe, 1, commandTimeoutSeconds).Count > 0;
                    }
                    catch (Exception ex) when (ex is not OutOfMemoryException)
                    {
                        // Best-effort delegate probe.
                    }

                    return new StoreScopeInfo(hit.StorePrefix, hit.StoreDisplayName!, 1, hasDelegates);
                }
            }

            return null;
        }

        /// <summary>
        /// The most store roots <see cref="ListStoreRoots"/> reads. One Windows user's index holds
        /// one root per store of every Outlook profile they have; a few hundred is far past any
        /// real profile, and a bound keeps a malformed index from being drained whole.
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
                _countingClient.ExecuteRows(WsSqlBuilder.BuildFolderCounts(scope, arrivedBeforeUtc), maxFolders + 1, commandTimeoutSeconds);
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
        /// Every item the index holds of one folder, or of those from <paramref name="receivedFromUtc"/> on
        /// (<see cref="WsSqlBuilder.BuildFolderRows"/>), attachments left out.
        /// </summary>
        public IReadOnlyList<IndexFolderRow> ReadFolderRows(
            string scope, string folderPath, int? commandTimeoutSeconds = null, DateTime? receivedFromUtc = null)
        {
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows =
                _client.ExecuteRows(WsSqlBuilder.BuildFolderRows(scope, folderPath, receivedFromUtc), int.MaxValue, commandTimeoutSeconds);
            List<IndexFolderRow> found = new List<IndexFolderRow>(rows.Count);
            foreach (IReadOnlyDictionary<string, object?> row in rows)
            {
                row.TryGetValue("System.Subject", out object? subject);
                row.TryGetValue("System.Size", out object? size);
                row.TryGetValue("System.ItemUrl", out object? url);
                found.Add(new IndexFolderRow(
                    subject as string,
                    size == null ? (long?)null : Convert.ToInt64(size, CultureInfo.InvariantCulture),
                    UtcOf(row, "System.Message.DateReceived"),
                    UtcOf(row, "System.DateModified"),
                    url as string));
            }

            return found;
        }

        /// <summary>A date column of a row, which Windows Search hands over in UTC without saying so; null when it is empty.</summary>
        private static DateTime? UtcOf(IReadOnlyDictionary<string, object?> row, string column)
        {
            return row.TryGetValue(column, out object? value) && value is DateTime moment ? DateTime.SpecifyKind(moment, DateTimeKind.Utc) : (DateTime?)null;
        }

        /// <summary>
        /// The current Windows user's MAPI root in the index, <c>mapi16://{SID}/</c>: Outlook
        /// pushes every store of every profile of this user under it (Office 16.0, i.e. Outlook
        /// 2016 through Microsoft 365). The SID is the process's own user - the index trims every
        /// query to the caller's rows anyway.
        /// </summary>
        public static string CurrentUserMapiRoot()
        {
            using System.Security.Principal.WindowsIdentity identity = System.Security.Principal.WindowsIdentity.GetCurrent();
            return "mapi16://{" + identity.User!.Value + "}/";
        }

        /// <summary>
        /// Every store root the index holds under <paramref name="userRoot"/>
        /// (<see cref="CurrentUserMapiRoot"/>), one per store, read by ONE shallow
        /// <c>DIRECTORY</c> traversal (<see cref="WsSqlBuilder.BuildStoreRootListing"/>): stores
        /// of every Outlook profile of this user, stores without a single mail item, and stores
        /// a sample of mail rows would never reach. Rows that are not a store root - anything
        /// with a path below the store segment - are ignored, as is a second row for one root.
        /// <para>
        /// A ROOT IS NOT CONTENT. After a catalog reset or a store rename the root can be back
        /// while nothing below it is (measured, Docs/live-tier-on-the-vm.md section 8 item 24),
        /// so whether a store holds anything is a separate question
        /// (<see cref="ScopeHasAnyItem"/>), which never matches the root row itself.
        /// </para>
        /// <para>
        /// No delegate probe per root, unlike <see cref="DiscoverStoreScopes"/>: the store map
        /// this feeds never asks it, and a delegate is resolved under its owner as before.
        /// </para>
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> ListStoreRoots(string userRoot, int? commandTimeoutSeconds = null)
        {
            if (string.IsNullOrWhiteSpace(userRoot))
            {
                throw new ArgumentException("The user's MAPI root must not be blank.", nameof(userRoot));
            }

            string sql = WsSqlBuilder.BuildStoreRootListing(userRoot);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = _client.ExecuteRows(sql, MaxStoreRoots, commandTimeoutSeconds);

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
        /// Whether <paramref name="url"/> is a store ROOT directly under
        /// <paramref name="userRoot"/>: one non-empty segment, nothing below it. A store's own
        /// name never holds a <c>/</c> - the index spells it <c>%2F</c> - so the first one ends
        /// the store segment.
        /// </summary>
        /// <summary>
        /// The store roots of this user's index whose items carry <paramref name="providerUidHex"/> - the
        /// provider UID at bytes 4..19 of every entry id in a store (a PST's record key) - read off the
        /// item ids in a sample of each root's row URLs (Q132 (i), measured on the indexed guest: Q115,
        /// runbook section 8 item 31). Index only: no Outlook. A root whose sample holds no item id says
        /// nothing and is not matched. The index is one per Windows user and holds every profile's stores,
        /// so a byte copy of a PST that was never attached beside its original can carry the same UID:
        /// the caller refuses more than one match rather than picking between them.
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
                foreach (IReadOnlyDictionary<string, object?> row in _client.ExecuteRows(sql, StoreUidSampleRows, commandTimeoutSeconds))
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
        /// The URLs of the rows under <paramref name="storeScope"/> whose <c>System.ProviderItemID</c> is
        /// <paramref name="providerItemId"/>: for a PST folder's node id, the folder's OWN row, whose URL is
        /// the folder's names path - the index scope of the folder (Q132 (i)). Index only.
        /// </summary>
        public IReadOnlyList<string> FindRowUrlsByProviderItemId(string storeScope, string providerItemId, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildProviderItemIdLookup(storeScope.TrimEnd('/') + "/", providerItemId, ProviderItemIdRows);
            List<string> urls = new List<string>();
            foreach (IReadOnlyDictionary<string, object?> row in _client.ExecuteRows(sql, ProviderItemIdRows, commandTimeoutSeconds))
            {
                if (row.TryGetValue("System.ItemUrl", out object? value) && value is string url && url.Length > 0)
                {
                    urls.Add(url);
                }
            }

            return urls;
        }

        /// <summary>Rows sampled per store root to read its store UID: enough to pass the folder rows a root lists first.</summary>
        private const int StoreUidSampleRows = 200;

        /// <summary>Rows asked for by one provider-item-id lookup: one is the answer, more is a refusal.</summary>
        private const int ProviderItemIdRows = 5;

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
        /// Discovers store scopes by sampling email item URLs and grouping their store
        /// prefixes (WS-SQL has no DISTINCT). For each discovered store, probes
        /// SCOPE='&lt;prefix&gt;/1' to detect delegate subtrees. A busy store can dominate
        /// small samples - use <see cref="TryDiscoverStoreScopeByAddress"/> for stores the
        /// sample misses (the 2000-row pull measured 552 ms in the section-5 probes).
        /// <para>
        /// <paramref name="commandTimeoutSeconds"/> reaches BOTH statements - the sample and
        /// the per-store delegate probe. It was declared and then passed to neither, so
        /// outlook_health's 8 s per-store index budget silently escaped to the 30 s default
        /// on every one of them; on a delegate-heavy profile with a saturated indexer the
        /// tool whose whole promise is answering fast could spend minutes here.
        /// </para>
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> DiscoverStoreScopes(int sampleSize = 2000, int? commandTimeoutSeconds = null)
        {
            string sql = WsSqlBuilder.BuildStoreDiscoverySample(sampleSize);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = _client.ExecuteRows(sql, sampleSize, commandTimeoutSeconds);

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
                    hasDelegates = _client.ExecuteRows(probe, 1, commandTimeoutSeconds).Count > 0;
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // Delegate probe is best-effort; a failing scope probe means "none seen".
                }

                result.Add(new StoreScopeInfo(entry.Key, entry.Value.DisplayName, entry.Value.Count, hasDelegates));
            }

            return result;
        }
    }
}
