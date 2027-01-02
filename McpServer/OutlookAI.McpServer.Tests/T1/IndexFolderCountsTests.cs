// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The index's side of the check a search makes: one statement counts every folder, and each count goes to the index store it
/// belongs to. A folder's path names the store but does not carry its hash.
/// </summary>
public sealed class IndexFolderCountsTests
{
    private const string User = "mapi16://{S-1-5-21-1-2-3-1000}/";

    private static StoreScopeInfo Store(string name, string hash) => StoreScopeInfo.FromStorePrefix(User + name + "($" + hash + ")")!;

    private static IndexFolderCount Count(string? path, long items) => new(path, items);

    private static readonly IReadOnlyDictionary<string, IReadOnlyList<IndexFolderCount>> NoneApart =
        new Dictionary<string, IReadOnlyList<IndexFolderCount>>();

    /// <summary>Answers a count statement by the scope it carries.</summary>
    private sealed class CountingClient : IIndexClient
    {
        private readonly Dictionary<string, (string? Path, long Items)[]> _byScope;

        internal CountingClient(Dictionary<string, (string?, long)[]> byScope) => _byScope = byScope;

        internal List<string> Statements { get; } = new();

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Statements.Add(sql);
            string scope = IndexRows.ScopeOf(sql)!;
            return _byScope[scope].Take(maxRows)
                .Select(row => (IReadOnlyDictionary<string, object?>)new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                {
                    // The provider spells the grouping column in capitals and hands the count over as a 32-bit number.
                    ["SYSTEM.ITEMFOLDERPATHDISPLAY"] = row.Path,
                    ["Total"] = (int)row.Items,
                })
                .ToList();
        }
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheStatement_CountsMessagesPerFolder_WithTheGroupingColumnInTheSelect()
    {
        Assert.Equal(
            "GROUP ON System.ItemFolderPathDisplay AGGREGATE COUNT() AS 'Total' OVER (SELECT System.ItemFolderPathDisplay, System.ItemUrl "
            + "FROM SystemIndex WHERE SCOPE='" + User + "' AND System.Message.MessageClass IS NOT NULL)",
            WsSqlBuilder.BuildFolderCounts(User));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheFolderStatement_AsksForOneFolderByItsWholePath_AndDoublesAQuote()
    {
        string sql = WsSqlBuilder.BuildFolderRows(User + "a($1)", "/a/O'Brien");
        Assert.Contains("System.ItemFolderPathDisplay='/a/O''Brien'", sql, StringComparison.Ordinal);
        Assert.Contains("System.Message.MessageClass IS NOT NULL", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("TOP", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("DateReceived >=", sql, StringComparison.Ordinal);
        Assert.EndsWith(
            " IS NOT NULL AND System.Message.DateReceived >= '2026-07-01 12:00:00'",
            WsSqlBuilder.BuildFolderRows(User + "a($1)", "/a/Inbox", Arrivals.Since(new DateTime(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc))), StringComparison.Ordinal);
    }

    /// <summary><paramref name="count"/> periods of a second, each a minute after the one before it.</summary>
    private static Arrivals Seconds(int count, bool undated)
    {
        DateTime noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);
        return Arrivals.In(Enumerable.Range(0, count).Select(i => (noon.AddMinutes(i), noon.AddMinutes(i).AddSeconds(1))).ToList(), undated);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheFolderStatement_AsksForTheMailOfSomeTimes_AndForWhatHasNone()
    {
        Assert.EndsWith(
            " IS NOT NULL AND ((System.Message.DateReceived >= '2026-07-01 12:00:00' AND System.Message.DateReceived < '2026-07-01 12:00:01')"
            + " OR (System.Message.DateReceived >= '2026-07-01 12:01:00' AND System.Message.DateReceived < '2026-07-01 12:01:01') OR System.Message.DateReceived IS NULL)",
            WsSqlBuilder.BuildFolderRows(User + "a($1)", "/a/Inbox", Seconds(2, undated: true)), StringComparison.Ordinal);
        Assert.EndsWith(
            " IS NOT NULL AND System.Message.DateReceived IS NULL", WsSqlBuilder.BuildFolderRows(User + "a($1)", "/a/Inbox", Seconds(0, undated: true)), StringComparison.Ordinal);
    }

    /// <summary>Windows pairs conditions that stand beside each other from the left, and fails when they lie too deep in one another.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void MoreTimesThanOneStatementTakes_AreJoinedWhereTheyAreNearest()
    {
        string sql = WsSqlBuilder.BuildFolderRows(User + "a($1)", "/a/Inbox", Seconds(1_000, undated: true));
        int periods = sql.Split(" OR (").Length;
        Assert.Equal((WsSqlBuilder.MostPeriods, WsSqlBuilder.MaxDepth), (periods, periods + 3));

        DateTime noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);
        List<(DateTime, DateTime)> hours = Enumerable.Range(0, WsSqlBuilder.MostPeriods).Select(i => (noon.AddHours(i), noon.AddHours(i).AddSeconds(1))).ToList();
        hours.Insert(1, (noon.AddSeconds(9), noon.AddSeconds(10)));
        Arrivals joined = Arrivals.In(hours, undated: false);
        Assert.Equal((WsSqlBuilder.MostPeriods, noon, noon.AddSeconds(10)), (joined.Periods.Count, joined.Periods[0].FromUtc, joined.Periods[0].BeforeUtc));
        Assert.Equal((true, true, false, false), (joined.Cover(noon), joined.Cover(noon.AddSeconds(5)), joined.Cover(noon.AddSeconds(10)), joined.Cover(null)));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void OneStatementServesEveryStore_WhenEachHasItsOwnName()
    {
        StoreScopeInfo alice = Store("alice@example.com", "1a"), archive = Store("Archive", "2b");
        CountingClient client = new(new()
        {
            [User] = new (string?, long)[]
            {
                ("/alice@example.com/Inbox", 7), ("/alice@example.com/Inbox/Sub", 2), ("/Archive/Inbox", 5), ("/alice@example.com", 1),
            },
        });

        IndexFolderCounts counts = IndexFolderCounts.Read(new IndexSearchService(client), User, new[] { alice, archive }, maxFolders: 10);

        Assert.Single(client.Statements);
        Assert.Equal(7, counts.Of(alice)["Inbox"]);
        Assert.Equal(2, counts.Of(alice)["inbox/sub"]);
        Assert.Equal(1, counts.Of(alice)[string.Empty]);
        Assert.Equal(5, counts.Of(archive)["Inbox"]);
        Assert.Equal((15L, 0L, false, false), (counts.Total, counts.Unplaced, counts.IsCut(alice), counts.IsCut(archive)));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TwoIndexStoresOfOneName_AreCountedApart_ByTheScopeThatCarriesTheirHash()
    {
        // The old copy of a data file that was made anew, beside the live one: the same folder paths under both.
        StoreScopeInfo live = Store("alice@example.com", "1a"), copy = Store("alice@example.com", "9b"), other = Store("Archive", "2b");
        CountingClient client = new(new()
        {
            [User] = new (string?, long)[] { ("/alice@example.com/Inbox", 12), ("/Archive/Inbox", 5) },
            [live.StorePrefix] = new (string?, long)[] { ("/alice@example.com/Inbox", 7) },
            [copy.StorePrefix] = new (string?, long)[] { ("/alice@example.com/Inbox", 5) },
        });

        IndexFolderCounts counts = IndexFolderCounts.Read(new IndexSearchService(client), User, new[] { live, copy, other }, maxFolders: 10);

        Assert.Equal(3, client.Statements.Count);
        Assert.Equal(7, counts.Of(live)["Inbox"]);
        Assert.Equal(5, counts.Of(copy)["Inbox"]);
        Assert.Equal(5, counts.Of(other)["Inbox"]);
        Assert.Equal(17, counts.Total);
    }

    [Fact]
    public void AStoreNameIsMatchedWhole_AndTheLongerOneFirst()
    {
        StoreScopeInfo a = Store("a", "1"), ab = Store("a%2Fb", "2");
        IndexFolderCounts counts = IndexFolderCounts.Place(
            new[] { Count("/a/b/Inbox", 3), Count("/a/Inbox", 4), Count("/ab/Inbox", 5), Count(null, 6) }, new[] { a, ab }, NoneApart);

        Assert.Equal(3, counts.Of(ab)["Inbox"]);
        Assert.Equal(new[] { "Inbox" }, counts.Of(a).Keys);
        Assert.Equal(4, counts.Of(a)["Inbox"]);

        // Another store's folder and a row without a path belong to no store that was asked for, and are counted as such.
        Assert.Equal(11, counts.Unplaced);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void WithMoreFoldersThanOneStatementReads_EachStoreIsCountedByItself_AndTheOneThatStillHasMoreIsSaid()
    {
        StoreScopeInfo a = Store("a", "1"), b = Store("b", "2");
        (string?, long)[] ofA = { ("/a/1", 1), ("/a/2", 1), ("/a/3", 1) }, ofB = { ("/b/1", 4) };
        CountingClient client = new(new() { [User] = ofA.Concat(ofB).ToArray(), [a.StorePrefix] = ofA, [b.StorePrefix] = ofB });
        (bool A, bool B, int Statements) Read(int maxFolders)
        {
            int before = client.Statements.Count;
            IndexFolderCounts counts = IndexFolderCounts.Read(new IndexSearchService(client), User, new[] { a, b }, maxFolders);
            Assert.Equal(4, counts.Of(b)["1"]);
            return (counts.IsCut(a), counts.IsCut(b), client.Statements.Count - before);
        }

        Assert.Equal((true, false, 3), Read(2));
        Assert.Equal((false, false, 3), Read(3));
        Assert.Equal((false, false, 1), Read(4));
    }

    [Fact]
    public void ASharedMailbox_IsFoundUnderTheAccountThatHoldsItsFolders()
    {
        StoreScopeInfo alice = Store("alice@example.com", "1a"), bob = Store("bob@example.com", "2b");
        IndexFolderCounts counts = IndexFolderCounts.Place(
            new[] { Count("/alice@example.com/Inbox", 1), Count("/bob@example.com/Sales/Inbox", 4), Count("/alice@example.com/Sales team/Inbox", 2) },
            new[] { alice, bob }, NoneApart);

        Assert.Equal(new[] { bob.StorePrefix }, counts.StoresHolding("Sales"));
        Assert.Empty(counts.StoresHolding("Support"));
    }

    /// <summary>
    /// System.Data.OleDb cannot read an answer in groups, and every search asks for one. The client itself chooses who reads it,
    /// so a client that is put around it, as the live tests do, gets the right one too.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheCountPerFolder_NeverGoesThroughOleDb_AlsoWithAClientAroundIt()
    {
        CountingClient counting = new(new() { [User] = new (string?, long)[] { ("/a/Inbox", 3) } });
        CountingClient oleDb = new(new() { [User + "a($1)"] = Array.Empty<(string?, long)>() });
        IndexSearchService index = new(new TimedIndexClient(() => new WorkingIndexClient(oleDb, counting)));

        Assert.Equal(3, Assert.Single(index.CountItemsPerFolder(User, 10, out _)).Items);
        Assert.Empty(index.ReadFolderRows(User + "a($1)", "/a/Inbox"));
        Assert.Equal(3, Assert.Single(index.CountItemsPerFolder(User, 10, out _)).Items);

        Assert.All(counting.Statements, sql => Assert.StartsWith("GROUP ON", sql, StringComparison.Ordinal));
        Assert.StartsWith("SELECT", Assert.Single(oleDb.Statements), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void OnlyTheCountPerFolder_AnswersInGroups()
    {
        string store = User + "a($1)";
        DateTime now = new(2026, 12, 1, 0, 0, 0, DateTimeKind.Utc);
        string[] others =
        {
            WsSqlBuilder.Build(new IndexQuery { Scope = store }), WsSqlBuilder.BuildNewestReceivedProbe(store, now), WsSqlBuilder.BuildStoreDiscoverySample(10),
            WsSqlBuilder.BuildStoreRootListing(User), WsSqlBuilder.BuildScopeUrlSample(store, 10), WsSqlBuilder.BuildItemLookup(store, store + "/0/a"),
            WsSqlBuilder.BuildFolderRows(store, "/a/Inbox"), WsSqlBuilder.BuildScopeExistenceProbe(store),
        };

        Assert.True(WsSqlBuilder.AnswersInGroups(WsSqlBuilder.BuildFolderCounts(User)));
        Assert.True(WsSqlBuilder.AnswersInGroups(WsSqlBuilder.BuildFolderCounts(User, now)));
        Assert.All(others, sql => Assert.False(WsSqlBuilder.AnswersInGroups(sql), sql));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnAnswerWithoutACount_IsRefused()
    {
        StubIndexClient client = new(Array.Empty<string>(), new DateTime(2026, 12, 1, 0, 0, 0, DateTimeKind.Utc))
        {
            SearchRows = IndexRows.One("System.ItemFolderPathDisplay", "/a/Inbox"),
        };
        Assert.Throws<InvalidOperationException>(() => new IndexSearchService(client).CountItemsPerFolder(User, 10, out _));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AFoldersRows_ComeOverInUtc_WhateverZoneThePcIsIn()
    {
        DateTime received = new(2026, 7, 1, 12, 30, 15, DateTimeKind.Unspecified);
        StubIndexClient client = new(Array.Empty<string>(), received)
        {
            SearchRows = new[]
            {
                (IReadOnlyDictionary<string, object?>)new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                {
                    ["SYSTEM.SUBJECT"] = "Offer", ["SYSTEM.SIZE"] = 2048m, ["SYSTEM.MESSAGE.DATERECEIVED"] = received, ["SYSTEM.DATEMODIFIED"] = null,
                },
            },
        };

        IndexFolderRow row = Assert.Single(new IndexSearchService(client).ReadFolderRows(User + "a($1)", "/a/Inbox"));
        Assert.Equal(("Offer", 2048L), (row.Subject, row.Size));
        Assert.Equal(DateTime.SpecifyKind(received, DateTimeKind.Utc), row.ReceivedUtc);
        Assert.Equal(DateTimeKind.Utc, row.ReceivedUtc!.Value.Kind);
        Assert.Null(row.ModifiedUtc);
    }
}
