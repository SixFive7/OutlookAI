// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.IndexSearch;

using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Where Windows Search puts rows without a received date in a search that is ordered by it, and that such rows never
/// push dated mail out of an answer.
/// <para>
/// A search takes the first rows by <c>System.Message.DateReceived DESC</c>, and contacts and other items without that
/// date are among the rows. If Windows sorts them first, they can fill those rows and the mail behind them is missing.
/// <c>IndexOrderGuard</c> then asks a second time, for dated rows alone. Where Windows puts them decides whether a
/// search costs one question or two.
/// </para>
/// <para>
/// Read-only: statements to the index, no COM and no item opened. The output shows counts, positions and times only.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase1)]
[Trait("Category", "Live")]
public sealed class LiveOrderKeyCollationTests
{
    private const int ProbeTop = 500;

    private readonly LivePhase1Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveOrderKeyCollationTests(LivePhase1Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// The stores in the search index, as the settings list them; an empty list is refused
    /// (<see cref="LiveTestSettings.RequireIndexedStores"/>).
    /// </summary>
    private List<string> Indexed => _fixture.Settings.RequireIndexedStores().ToList();

    /// <summary>
    /// Prints for each store where the rows without a date came in the product's own statement. It asserts nothing
    /// about the answer, because each place is allowed: <c>Docs/magic-numbers.md</c> holds what was measured, beside
    /// the guard.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    public void NullCollation_UnderDateReceivedDescending_IsMeasured()
    {
        IIndexClient client = IndexClientFactory.CreateAuto(out string report);
        _output.WriteLine(report);
        var measured = new List<string>();

        foreach (string storeName in Indexed)
        {
            StoreScopeInfo scope = _fixture.GetScope(storeName);
            IndexQuery query = new()
            {
                Scope = scope.StorePrefix,
                Kinds = KindFilter.MessagesAndAttachments,
                Top = ProbeTop,
            };

            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows =
                client.ExecuteRows(WsSqlBuilder.Build(query, ProbeTop), ProbeTop);

            int undated = 0;
            int firstUndated = -1;
            int lastDated = -1;
            for (int i = 0; i < rows.Count; i++)
            {
                bool hasDate = IndexRowMapper.Map(rows[i]).DateReceivedUtc.HasValue;
                if (hasDate)
                {
                    lastDated = i;
                }
                else
                {
                    undated++;
                    if (firstUndated < 0)
                    {
                        firstUndated = i;
                    }
                }
            }

            string verdict = undated == 0
                ? "no-undated-rows-in-sample"
                : firstUndated > lastDated ? "NULLS LAST (guard rarely fires)"
                : firstUndated == 0 && lastDated < 0 ? "NULLS FIRST (guard fires on every truncated search)"
                : "INTERLEAVED or NULLS FIRST (guard fires)";

            _output.WriteLine(
                $"store={storeName} rows={rows.Count} undated={undated} firstUndated={firstUndated} "
                + $"lastDated={lastDated} verdict={verdict}");
            if (undated > 0 && lastDated >= 0)
            {
                measured.Add(storeName);
            }
        }

        // A store without undated rows, or with nothing else, shows nothing about their place, and the test has to say
        // so. In the generated mailboxes the contacts are the undated rows: the one kind that the index leaves without
        // a received date.
        LivePopulationCoverage.Require(
            _fixture.Settings,
            measured,
            "an indexed store whose sampled rows include both dated rows and rows with no System.Message.DateReceived",
            "the NULL-collation measurement",
            UndatedRemedy,
            _output.WriteLine);
    }

    /// <summary>What these tests print when there was no undated row to measure with.</summary>
    private const string UndatedRemedy =
        "On the INDEXED test guest the hub and bystander populations carry appointments, contacts and tasks - four and "
        + "fourteen of each - since 2026-10-03 (D62 (b), built with --all-kinds; before that, twelve and forty-two undated "
        + "contacts with --undated-contacts): a contact saved into a PST is the one kind the index gives no "
        + "System.Message.DateReceived, so the contacts are the undated rows here, and the appointments and tasks are "
        + "dated by the plan, older than every mail item. None found means the populations were built without either "
        + "option, or the index dated the contacts after all - rebuild them with --all-kinds, and read corpus-indexed's "
        + "'with no received date' count (Docs/live-tier-on-the-vm.md section 3b). A store needs at least twelve such rows "
        + "before a widened search can be sized so they out-number its over-fetch (T2/OrderKeyContest).";

    /// <summary>
    /// The first <see cref="ProbeTop"/> rows of <paramref name="scope"/> by the product's own statement, and how many
    /// of them have no received date.
    /// </summary>
    private static (IReadOnlyList<IndexHit> Sample, int Undated) SampleUndatedRows(IIndexClient client, string scope)
    {
        IndexQuery query = new()
        {
            Scope = scope,
            Kinds = KindFilter.MessagesAndAttachments,
            Top = ProbeTop,
        };

        var sample = new List<IndexHit>();
        int undated = 0;
        foreach (IReadOnlyDictionary<string, object?> row in client.ExecuteRows(WsSqlBuilder.Build(query, ProbeTop), ProbeTop))
        {
            IndexHit hit = IndexRowMapper.Map(row);
            sample.Add(hit);
            if (!hit.DateReceivedUtc.HasValue)
            {
                undated++;
            }
        }

        return (sample, undated);
    }

    /// <summary>How many of the first rows of <paramref name="scope"/> have no received date.</summary>
    private static int CountUndatedRows(IIndexClient client, string scope) => SampleUndatedRows(client, scope).Undated;

    /// <summary>
    /// The guard's second question, which asks for a received date later than the year 1601, is accepted by Windows
    /// Search and gives only dated rows. If it were refused, a search would come back short in exactly the cases that
    /// the guard is for. T1 can only hold the text of the statement.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void OrderKeyFloorPredicate_IsAccepted_AndAdmitsOnlyDatedRows()
    {
        IIndexClient client = IndexClientFactory.CreateAuto(out _);
        var excludedSomething = new List<string>();

        foreach (string storeName in Indexed)
        {
            StoreScopeInfo scope = _fixture.GetScope(storeName);

            // The undated rows that the same statement gives without the date condition. With none of them, the zero
            // below would say something about the store and nothing about the condition.
            int withoutFloor = CountUndatedRows(client, scope.StorePrefix);
            if (withoutFloor > 0)
            {
                excludedSomething.Add(storeName);
            }
            IndexQuery query = new()
            {
                Scope = scope.StorePrefix,
                Kinds = KindFilter.MessagesAndAttachments,
                Top = ProbeTop,
            };

            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows =
                client.ExecuteRows(WsSqlBuilder.Build(query, ProbeTop, true), ProbeTop);

            int undated = 0;
            foreach (IReadOnlyDictionary<string, object?> row in rows)
            {
                if (!IndexRowMapper.Map(row).DateReceivedUtc.HasValue)
                {
                    undated++;
                }
            }

            _output.WriteLine($"store={storeName} rows={rows.Count} undated={undated} undatedWithoutTheFloor={withoutFloor}");
            Assert.True(rows.Count > 0, $"store {storeName}: the floor predicate returned no rows at all");
            Assert.Equal(0, undated);
        }

        LivePopulationCoverage.Require(
            _fixture.Settings,
            excludedSomething,
            "an indexed store whose unfloored statement returns rows with no System.Message.DateReceived",
            "the proof that the order-key floor predicate excludes undated rows",
            UndatedRemedy,
            _output.WriteLine);
    }

    /// <summary>
    /// The statements about one folder (<see cref="Arrivals"/>) and the count per folder
    /// (<see cref="WsSqlBuilder.BuildFolderCounts"/>) ask with IS NULL for what has no received date. In every folder
    /// small enough to be read whole, that gives exactly the entries whose date the whole list leaves empty, alone and
    /// beside the dated ones of a period.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    public void WhatHasNoReceivedDate_IsWhatIsNullGives_FolderByFolder()
    {
        const long ReadWhole = 5_000;
        IndexSearchService index = new(IndexClientFactory.CreateAuto(out _));
        List<string> measured = new();
        foreach (string storeName in Indexed)
        {
            string scope = _fixture.GetScope(storeName).StorePrefix;
            Dictionary<string, long> Count(DateTime? before) => index.CountItemsPerFolder(scope, WsSqlBuilder.MaxTop, out _, arrivedBeforeUtc: before)
                .Where(f => f.FolderPath != null).ToDictionary(f => f.FolderPath!, f => f.Items);
            Dictionary<string, long> all = Count(null);
            Dictionary<string, long> without = Count(WsSqlBuilder.OrderKeyFloorUtc);
            int dated = 0;
            int undated = 0;
            foreach (string folder in all.Where(f => f.Value <= ReadWhole).Select(f => f.Key))
            {
                IReadOnlyList<IndexFolderRow> whole = index.ReadFolderRows(scope, folder);
                List<IndexFolderRow> none = whole.Where(e => e.ReceivedUtc == null).ToList();
                (DateTime, DateTime)[] oneSecond = whole.Where(e => e.ReceivedUtc != null).Take(1)
                    .Select(e => new DateTime(e.ReceivedUtc!.Value.Ticks / TimeSpan.TicksPerSecond * TimeSpan.TicksPerSecond, DateTimeKind.Utc))
                    .Select(second => (second, second.AddSeconds(1))).ToArray();
                Arrivals alone = Arrivals.In(Array.Empty<(DateTime, DateTime)>(), undated: true);
                Arrivals beside = Arrivals.In(oneSecond, undated: true);
                IEnumerable<string?> Urls(IEnumerable<IndexFolderRow> entries) => entries.Select(e => e.ItemUrl).OrderBy(url => url, StringComparer.Ordinal);

                // Compared first and then asserted: Assert would print an item's address.
                Assert.True(Urls(none).SequenceEqual(Urls(index.ReadFolderRows(scope, folder, arrived: alone))), "a folder's entries without a date differ");
                Assert.True(
                    Urls(whole.Where(e => beside.Cover(e.ReceivedUtc))).SequenceEqual(Urls(index.ReadFolderRows(scope, folder, arrived: beside))),
                    "a folder's entries without a date and those of one second differ");
                Assert.Equal(none.Count, without.GetValueOrDefault(folder));
                dated += whole.Count - none.Count;
                undated += none.Count;
            }

            _output.WriteLine($"store {Indexed.IndexOf(storeName) + 1}: {all.Count} folders with {all.Values.Sum()} entries, {without.Values.Sum()} without a date by the count; "
                + $"in the folders read whole {undated} without a date and {dated} with one, by IS NULL the same");
            if (undated > 0 && dated > 0)
            {
                measured.Add(storeName);
            }
        }

        LivePopulationCoverage.Require(
            _fixture.Settings,
            measured,
            "an indexed store with entries without a System.Message.DateReceived beside dated ones",
            "the proof that IS NULL gives the entries without a received date",
            UndatedRemedy,
            _output.WriteLine);
    }

    /// <summary>
    /// A search for every kind of item never gives fewer rows, or fewer dated rows, than the same search for mail
    /// alone.
    /// <para>
    /// The test makes sure that the guard has something to do. In a store with enough undated rows
    /// (<see cref="OrderKeyContest.Size"/>) the search is sized so that these outnumber the spare rows that the
    /// statement fetches. If Windows sorts them first, the statement alone cannot hold <c>Top</c> dated rows, and only
    /// the guard's second question makes the answer whole. The test runs that statement itself too, compares it with
    /// what the store's own order predicts, and prints whether the guard was needed. Every other store is compared at
    /// <c>Top 25</c>.
    /// </para>
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    public void WidenedSearch_NeverReturnsFewerRowsThanTheOldMailKindShape()
    {
        const int UncontestedTop = 25;
        IIndexClient client = IndexClientFactory.CreateAuto(out _);
        var contested = new List<string>();

        foreach (string storeName in Indexed)
        {
            StoreScopeInfo scope = _fixture.GetScope(storeName);
            (IReadOnlyList<IndexHit> sample, int undatedRows) = SampleUndatedRows(client, scope.StorePrefix);
            OrderKeyContest? contest = OrderKeyContest.Size(undatedRows);
            int top = contest?.Top ?? UncontestedTop;
            int sqlTop = IndexRowFilter.ComputeSqlTop(top, true, WsSqlBuilder.MaxTop);
            _output.WriteLine(contest == null
                ? $"store={storeName} undatedInSample={undatedRows}: fewer than {OrderKeyContest.MinimumUndatedRows} undated rows, "
                    + $"so no search here can be sized to make them out-number its over-fetch - compared at Top {UncontestedTop}, not contested"
                : $"store={storeName} {contest.Describe()}");

            IndexQuery widenedQuery = new()
            {
                Scope = scope.StorePrefix,
                Kinds = KindFilter.MessagesOnly,
                Top = top,
            };
            IndexSearchResult widened = _fixture.Service.Search(widenedQuery);
            IndexSearchResult mailKindOnly = _fixture.Service.Search(new IndexQuery
            {
                Scope = scope.StorePrefix,
                Kinds = KindFilter.MailKindOnly,
                Top = top,
            });

            // The statement that the search starts with, run without the guard: how many dated rows it has of its own.
            // The prediction counts the same rows at the head of the wider sample. They can differ when Windows places
            // undated rows differently in two statements, and then it would be chance whether the guard decided the
            // answer, so that fails. They can also differ because the index still takes in what an earlier test wrote,
            // so both are read again up to two times first.
            IReadOnlyList<IndexHit> statement = Array.Empty<IndexHit>();
            int statementDated = 0;
            int predictedDated = 0;
            for (int attempt = 1; attempt <= 3; attempt++)
            {
                if (attempt > 1)
                {
                    _output.WriteLine($"store={storeName} attempt {attempt}: the statement and the sample disagreed - reading both again");
                    sample = SampleUndatedRows(client, scope.StorePrefix).Sample;
                }

                statement = client.ExecuteRows(WsSqlBuilder.Build(widenedQuery, sqlTop), sqlTop).Select(IndexRowMapper.Map).ToList();
                statementDated = OrderKeyContest.AdmittedDatedRows(statement, KindFilter.MessagesOnly);
                predictedDated = OrderKeyContest.AdmittedDatedRows(sample, KindFilter.MessagesOnly, sqlTop);
                if (statementDated == predictedDated)
                {
                    break;
                }
            }

            bool guardDecided = OrderKeyContest.StatementAloneFallsShort(statement.Count, sqlTop, statementDated, top);

            int widenedDated = widened.Hits.Count(h => h.DateReceivedUtc.HasValue);
            int mailKindDated = mailKindOnly.Hits.Count(h => h.DateReceivedUtc.HasValue);
            _output.WriteLine(
                $"store={storeName} top={top} sqlTop={sqlTop} statementRows={statement.Count} statementDated={statementDated} "
                + $"predictedDated={predictedDated} widened={widened.Hits.Count} (dated {widenedDated}) "
                + $"mailKindOnly={mailKindOnly.Hits.Count} (dated {mailKindDated}) widenedScanned={widened.RowsScanned} "
                + $"widenedMs={widened.ElapsedMilliseconds} mailKindMs={mailKindOnly.ElapsedMilliseconds} guard="
                + (guardDecided
                    ? "LOAD-BEARING (the statement alone held fewer dated rows than Top; the refetch made the answer whole)"
                    : "not needed (the undated rows sorted after the cut, or the store holds too few to reach it)"));

            // The sample has to reach as far as the statement does. One that is shorter than what was asked holds every
            // row there is.
            if (sample.Count < ProbeTop || sample.Count >= sqlTop)
            {
                Assert.True(
                    statementDated == predictedDated,
                    $"store {storeName}: the unguarded TOP {sqlTop} statement held {statementDated} dated row(s), but the head of "
                    + $"the TOP {ProbeTop} sample of the same statement holds {predictedDated} - the provider placed the rows with "
                    + "no received date differently in two statements of one shape, so whether the guard decided this answer "
                    + "would be luck");
            }

            if (guardDecided)
            {
                Assert.True(
                    widened.RowsScanned > statement.Count,
                    $"store {storeName}: the statement alone fell short of Top {top}, yet the search scanned only "
                    + $"{widened.RowsScanned} row(s) - the order-key refetch did not run");
            }

            Assert.True(
                widened.Hits.Count >= mailKindOnly.Hits.Count,
                $"store {storeName}: widening COST rows ({widened.Hits.Count} < {mailKindOnly.Hits.Count})");

            // The count above cannot see this, because an appointment is a hit too: a page of appointments counts as
            // much as a page of mail.
            Assert.True(
                widenedDated >= mailKindDated,
                $"store {storeName}: widening COST DATED rows ({widenedDated} < {mailKindDated}) - rows with no "
                + "received date took slots dated mail should have had");

            if (contest != null)
            {
                contested.Add(storeName);
            }
        }

        LivePopulationCoverage.Require(
            _fixture.Settings,
            contested,
            $"an indexed store holding at least {OrderKeyContest.MinimumUndatedRows} rows with no System.Message.DateReceived - "
                + "enough that a widened search can be sized so they out-number its over-fetch",
            "the proof that undated rows cannot displace dated mail from a widened search",
            UndatedRemedy,
            _output.WriteLine);
    }
}
