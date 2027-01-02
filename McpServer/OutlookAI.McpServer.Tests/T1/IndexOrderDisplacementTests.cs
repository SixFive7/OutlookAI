// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.IndexSearch;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Rows without a date never push mail out of an answer. A search asks for <c>SELECT TOP n ... ORDER BY
/// System.Message.DateReceived DESC</c>, and its rows include appointments and contacts, which have no date of arrival.
/// Windows documents no place for a missing value. Put first, such rows could fill the n, and the mail behind them would be
/// missing without a sign. So the stand-in index below is driven both ways.
/// <para>A meeting request or a bounce has a date and competes with mail by it, because it counts as mail.</para>
/// </summary>
public sealed class IndexOrderDisplacementTests
{
    private const string StoreScope = "mapi16://{SID}/alice@example.com($ab12)";

    private const string MessageUrlPrefix = StoreScope + "/0/Inbox/item-";

    /// <summary>Top 5 under a scope over-fetches to 5 * 2 + 10 (IndexRowFilter.ComputeSqlTop).</summary>
    private const int SqlTopForTop5 = 20;

    private static readonly DateTime Noon = new(2026, 08, 18, 12, 00, 00, DateTimeKind.Utc);

    // ------------------------------------------------------------------ the decisions by themselves

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void OrderKeyPresence_IsAComparison_BecauseWsSqlHasNoNullTest()
    {
        // WS-SQL has no other way to ask for a missing value: a row without one fails any comparison. The date is the first one a
        // FILETIME can hold, so no row that has a date is left out.
        Assert.Equal(
            "System.Message.DateReceived >= '1601-01-01 00:00:00'",
            WsSqlBuilder.BuildOrderKeyPresence(IndexOrder.DateReceivedDescending));
        Assert.Equal("System.Size >= 0", WsSqlBuilder.BuildOrderKeyPresence(IndexOrder.SizeDescending));
        Assert.Equal(new DateTime(1601, 01, 01, 00, 00, 00, DateTimeKind.Utc), WsSqlBuilder.OrderKeyFloorUtc);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ThePresencePredicate_IsNeverOnTheStatementThatAnswersTheSearch()
    {
        IndexQuery query = new() { Scope = StoreScope, Kinds = KindFilter.MessagesOnly, Top = 5 };

        string search = WsSqlBuilder.Build(query, SqlTopForTop5);
        string refetch = WsSqlBuilder.Build(query, SqlTopForTop5, true);

        // It narrows the answer, so only the second statement has it. In the search itself it would leave out every row without a
        // date.
        Assert.DoesNotContain("1601-01-01", search, StringComparison.Ordinal);
        Assert.Contains(WsSqlBuilder.BuildOrderKeyPresence(IndexOrder.DateReceivedDescending), refetch, StringComparison.Ordinal);
        Assert.Equal(search.Replace(
            " ORDER BY",
            " AND " + WsSqlBuilder.BuildOrderKeyPresence(IndexOrder.DateReceivedDescending) + " ORDER BY",
            StringComparison.Ordinal),
            refetch);
    }

    [Fact]
    public void HasOrderKey_ReadsTheColumnTheOrderingActuallyRanksBy()
    {
        IndexHit dated = Row("a", Noon, 100);
        IndexHit undated = Row("b", null, 100);
        IndexHit sizeless = Row("c", Noon, null);

        Assert.True(IndexOrderGuard.HasOrderKey(dated, IndexOrder.DateReceivedDescending));
        Assert.False(IndexOrderGuard.HasOrderKey(undated, IndexOrder.DateReceivedDescending));

        // Sorted by size another column counts, so a row can have its place in one order and not in the other.
        Assert.True(IndexOrderGuard.HasOrderKey(undated, IndexOrder.SizeDescending));
        Assert.False(IndexOrderGuard.HasOrderKey(sizeless, IndexOrder.SizeDescending));
    }

    [Theory]
    // The statement was full and has a row without a date: only then can others be hidden behind it.
    [InlineData(20, 20, true, true)]
    // Not full: every matching row is there.
    [InlineData(19, 20, true, false)]
    // Full, but without such a row: none came above the cut, so none took a place and no second statement is needed.
    [InlineData(20, 20, false, false)]
    [InlineData(0, 20, false, false)]
    public void NeedsOrderKeyRefetch_IsTruncationAndDisplacementTogether(
        int rowsReturned, int sqlTop, bool anyMissing, bool expected)
    {
        Assert.Equal(expected, IndexOrderGuard.NeedsOrderKeyRefetch(rowsReturned, sqlTop, anyMissing));
    }

    [Fact]
    public void RankableFirst_PutsUnrankableRowsLast_AndKeepsProviderOrderOnTies()
    {
        IndexHit newest = Row("newest", Noon, 10);
        IndexHit tieA = Row("tie-a", Noon.AddHours(-1), 10);
        IndexHit tieB = Row("tie-b", Noon.AddHours(-1), 10);
        IndexHit undatedFirst = Row("undated-1", null, 10);
        IndexHit undatedSecond = Row("undated-2", null, 10);

        IReadOnlyList<IndexHit> ordered = IndexOrderGuard.RankableFirst(
            new[] { undatedFirst, tieA, undatedSecond, newest, tieB }, IndexOrder.DateReceivedDescending);

        Assert.Equal(
            new[] { "newest", "tie-a", "tie-b", "undated-1", "undated-2" },
            ordered.Select(Name).ToArray());
    }

    [Fact]
    public void RankableFirst_RanksBySizeWhenThatIsTheOrdering()
    {
        IndexHit big = Row("big", null, 900);
        IndexHit small = Row("small", Noon, 10);
        IndexHit sizeless = Row("sizeless", Noon, null);

        Assert.Equal(
            new[] { "big", "small", "sizeless" },
            IndexOrderGuard.RankableFirst(new[] { sizeless, small, big }, IndexOrder.SizeDescending).Select(Name).ToArray());
    }

    [Fact]
    public void Merge_IsAUnion_SoARefetchCanOnlyEverAdd()
    {
        IndexHit shared = Row("shared", Noon, 10);
        IndexHit onlyPrimary = Row("primary", Noon, 10);
        IndexHit onlyRefetch = Row("refetch", Noon, 10);

        IReadOnlyList<IndexHit> merged = IndexOrderGuard.Merge(
            new[] { onlyPrimary, shared }, new[] { shared, onlyRefetch });

        Assert.Equal(new[] { "primary", "shared", "refetch" }, merged.Select(Name).ToArray());
    }

    // ------------------------------------------------------- the promise, end to end

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void NullsFirstProvider_CannotHideMailBehindUndatedRows()
    {
        // Rows without a date fill the whole TOP, and every mail is behind the cut.
        List<IReadOnlyDictionary<string, object?>> appointments = Rows(SqlTopForTop5, "appt", i => null);
        List<IReadOnlyDictionary<string, object?>> mail = Rows(6, "mail", i => Noon.AddMinutes(-i));

        ScriptedIndexClient client = new(sql => IsRefetch(sql) ? mail : appointments);
        IndexSearchResult result = new IndexSearchService(client).Search(Top5Query());

        Assert.Equal(2, client.Statements.Count);
        Assert.Equal(new[] { "mail-0", "mail-1", "mail-2", "mail-3", "mail-4" }, result.Hits.Select(Name).ToArray());
        Assert.False(result.CandidatesExhausted);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void NullsLastProvider_PaysForNoSecondStatement()
    {
        // No row without a date came back, so none took a place and a second statement would only cost time.
        List<IReadOnlyDictionary<string, object?>> mail = Rows(SqlTopForTop5, "mail", i => Noon.AddMinutes(-i));

        ScriptedIndexClient client = new(sql => mail);
        IndexSearchResult result = new IndexSearchService(client).Search(Top5Query());

        Assert.Single(client.Statements);
        Assert.Equal(new[] { "mail-0", "mail-1", "mail-2", "mail-3", "mail-4" }, result.Hits.Select(Name).ToArray());
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void RowsAlreadyInHand_AreNotThrownAwayByTheTrim()
    {
        // The statement was not full, so the mail is there already. Taking the first rows in the index's order would still drop it.
        List<IReadOnlyDictionary<string, object?>> mixed = new();
        mixed.AddRange(Rows(5, "appt", i => null));
        mixed.AddRange(Rows(3, "mail", i => Noon.AddMinutes(-i)));

        ScriptedIndexClient client = new(sql => mixed);
        IndexSearchResult result = new IndexSearchService(client).Search(Top5Query());

        Assert.Single(client.Statements);
        Assert.Equal(
            new[] { "mail-0", "mail-1", "mail-2", "appt-0", "appt-1" },
            result.Hits.Select(Name).ToArray());
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AFailedRefetch_StillAnswers_ButSaysTheListMayBeShort()
    {
        // When the second statement fails, the search still answers with what it has, and does not call that complete.
        List<IReadOnlyDictionary<string, object?>> appointments = Rows(SqlTopForTop5, "appt", i => null);

        ScriptedIndexClient client = new(sql => IsRefetch(sql)
            ? throw new InvalidOperationException("provider rejected the predicate")
            : appointments);
        IndexSearchResult result = new IndexSearchService(client).Search(Top5Query());

        Assert.Equal(2, client.Statements.Count);
        Assert.Equal(5, result.Hits.Count);
        Assert.True(result.CandidatesExhausted);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void CountersCoverEveryRowBothStatementsReturned()
    {
        // rowsScanned and rowsDropped are in the answer, so they count the rows of both statements, also those behind the cut.
        List<IReadOnlyDictionary<string, object?>> appointments = Rows(SqlTopForTop5, "appt", i => null);
        List<IReadOnlyDictionary<string, object?>> mail = Rows(6, "mail", i => Noon.AddMinutes(-i));

        ScriptedIndexClient client = new(sql => IsRefetch(sql) ? mail : appointments);
        IndexSearchResult result = new IndexSearchService(client).Search(Top5Query());

        Assert.Equal(SqlTopForTop5 + 6, result.RowsScanned);
        Assert.Equal(0, result.RowsDropped);
    }

    // ------------------------------------------------------------------------- fixtures

    private static IndexQuery Top5Query()
    {
        return new IndexQuery { Scope = StoreScope, Kinds = KindFilter.MessagesOnly, Top = 5 };
    }

    private static bool IsRefetch(string sql)
    {
        return sql.Contains(
            WsSqlBuilder.BuildOrderKeyPresence(IndexOrder.DateReceivedDescending), StringComparison.Ordinal);
    }

    private static string Name(IndexHit hit)
    {
        return hit.ItemUrl.Substring(MessageUrlPrefix.Length);
    }

    private static IndexHit Row(string name, DateTime? received, long? size)
    {
        return IndexRowMapper.Map(RowDictionary(name, received, size));
    }

    private static List<IReadOnlyDictionary<string, object?>> Rows(
        int count, string namePrefix, Func<int, DateTime?> receivedAt)
    {
        List<IReadOnlyDictionary<string, object?>> rows = new(count);
        for (int i = 0; i < count; i++)
        {
            rows.Add(RowDictionary(namePrefix + "-" + i.ToString(System.Globalization.CultureInfo.InvariantCulture), receivedAt(i), 1000));
        }

        return rows;
    }

    private static IReadOnlyDictionary<string, object?> RowDictionary(string name, DateTime? received, long? size)
    {
        Dictionary<string, object?> row = new(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = MessageUrlPrefix + name,
            ["System.Kind"] = received.HasValue ? new[] { "email" } : new[] { "calendar" },
        };

        if (received.HasValue)
        {
            row["System.Message.DateReceived"] = received.Value;
        }

        if (size.HasValue)
        {
            row["System.Size"] = size.Value;
        }

        return row;
    }

    /// <summary>
    /// An index whose order of rows the test decides, so that both orders can be tried. It keeps every statement, because whether
    /// a second one ran is half of what is tested.
    /// </summary>
    private sealed class ScriptedIndexClient : IIndexClient
    {
        private readonly Func<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>> _answer;

        public ScriptedIndexClient(Func<string, IReadOnlyList<IReadOnlyDictionary<string, object?>>> answer)
        {
            _answer = answer;
        }

        public List<string> Statements { get; } = new();

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(
            string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Statements.Add(sql);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = _answer(sql);

            // The real clients stop at maxRows, so a longer list never reaches the service.
            return rows.Count <= maxRows ? rows : rows.Take(maxRows).ToList();
        }
    }
}
