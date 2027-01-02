// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds how the live tests find an indexed store's scope (<see cref="LiveIndexScopes"/>): in a sample of 2,000 rows,
/// then by mail addressed to a store that is named after an address, then in the index's list of store roots. The sample
/// has no order, so even the largest store can be missing from it; the list finds a store that no sample reaches and no
/// address names.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class LiveIndexScopesTests
{
    private const string UserRoot = "mapi16://{S-1-5-21-1-2-3-1000}/";
    private const string CorpusA = UserRoot + "Corpus A($996dc7a9)";
    private const string OtherProfilesStore = UserRoot + "Outlook Data File($23a27f0d)";
    private const string Hub = UserRoot + "tier@vm.invalid($93f42b43)";

    [Fact]
    public void AStoreTheSampleHolds_IsTakenFromTheSample_WithoutTheListing()
    {
        var client = new IndexStandIn(
            sample: new[] { Item(CorpusA), Item(CorpusA), Item(Hub) },
            roots: new[] { CorpusA, Hub },
            withContent: new[] { CorpusA, Hub });

        StoreScopeInfo? scope = LiveIndexScopes.Find(new IndexSearchService(client), "Corpus A", userRoot: UserRoot);

        Assert.Equal(CorpusA, scope?.StorePrefix);
        Assert.DoesNotContain(client.Statements, s => s.Contains("DIRECTORY=", StringComparison.Ordinal));
    }

    [Fact]
    public void AStoreNoAddressNamesAndTheSampleMissed_IsFoundByTheRootListing()
    {
        // Every row of the sample is of another profile's store or of the hub.
        var client = new IndexStandIn(
            sample: new[] { Item(OtherProfilesStore), Item(OtherProfilesStore), Item(OtherProfilesStore), Item(Hub) },
            roots: new[] { OtherProfilesStore, Hub, CorpusA },
            withContent: new[] { OtherProfilesStore, Hub, CorpusA });

        StoreScopeInfo? scope = LiveIndexScopes.Find(new IndexSearchService(client), "corpus a", userRoot: UserRoot);

        Assert.NotNull(scope);
        Assert.Equal(CorpusA, scope!.StorePrefix);
        Assert.Equal("Corpus A", scope.StoreDisplayName);
    }

    [Fact]
    public void AnAddressNamedStore_IsAskedByAddressBeforeTheListing()
    {
        string bystander = UserRoot + "bystander@vm.invalid($0badf00d)";
        var client = new IndexStandIn(
            sample: new[] { Item(OtherProfilesStore) },
            roots: new[] { OtherProfilesStore, bystander },
            withContent: new[] { OtherProfilesStore, bystander });

        StoreScopeInfo? scope = LiveIndexScopes.Find(new IndexSearchService(client), "bystander@vm.invalid", userRoot: UserRoot);

        Assert.Equal(bystander, scope?.StorePrefix);
        int byAddress = client.Statements.FindIndex(s => s.Contains("bystander@vm.invalid", StringComparison.OrdinalIgnoreCase)
            && !s.Contains("DIRECTORY=", StringComparison.Ordinal) && !s.Contains("SCOPE=", StringComparison.Ordinal));
        int listing = client.Statements.FindIndex(s => s.Contains("DIRECTORY=", StringComparison.Ordinal));
        Assert.True(byAddress >= 0, "the address was never asked");
        Assert.True(listing > byAddress, "the listing was read before the address was asked");
    }

    [Fact]
    public void TwoRootsOfOneName_AreNeverGuessedBetween()
    {
        var client = new IndexStandIn(
            sample: new[] { Item(Hub) },
            roots: new[] { Hub, OtherProfilesStore, UserRoot + "Outlook Data File($11111111)" },
            withContent: new[] { Hub, OtherProfilesStore, UserRoot + "Outlook Data File($11111111)" });

        Assert.Null(LiveIndexScopes.Find(new IndexSearchService(client), "Outlook Data File", userRoot: UserRoot));
    }

    [Fact]
    public void ARootWithNothingIndexedBelowIt_DoesNotCount()
    {
        // After a reset of the index or a rename of the store, the root can be back before anything below it.
        var client = new IndexStandIn(
            sample: new[] { Item(Hub) },
            roots: new[] { Hub, CorpusA },
            withContent: new[] { Hub });

        Assert.Null(LiveIndexScopes.Find(new IndexSearchService(client), "Corpus A", userRoot: UserRoot));
    }

    [Fact]
    public void AStoreTheIndexDoesNotHold_IsNull()
    {
        var client = new IndexStandIn(
            sample: new[] { Item(Hub) },
            roots: new[] { Hub },
            withContent: new[] { Hub });

        Assert.Null(LiveIndexScopes.Find(new IndexSearchService(client), "Corpus A", userRoot: UserRoot));
    }

    private static string Item(string storePrefix) => storePrefix + "/0/Inbox/가각";

    /// <summary>
    /// Answers the sample, the root listing and the SCOPE probes. Every other statement, such as the search by address,
    /// finds nothing.
    /// </summary>
    private sealed class IndexStandIn : IIndexClient
    {
        private readonly string[] _sample;
        private readonly string[] _roots;
        private readonly HashSet<string> _withContent;

        public IndexStandIn(string[] sample, string[] roots, string[] withContent)
        {
            _sample = sample;
            _roots = roots;
            _withContent = new HashSet<string>(withContent, StringComparer.OrdinalIgnoreCase);
        }

        public List<string> Statements { get; } = new();

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Statements.Add(sql);
            if (sql.Contains("DIRECTORY=", StringComparison.Ordinal))
            {
                return IndexRows.Urls(_roots);
            }

            if (sql.Contains("System.Kind='email'", StringComparison.Ordinal) && !sql.Contains("CONTAINS", StringComparison.OrdinalIgnoreCase))
            {
                return IndexRows.Urls(_sample);
            }

            const string scopeMarker = "WHERE SCOPE='";
            int at = sql.IndexOf(scopeMarker, StringComparison.Ordinal);
            if (sql.StartsWith("SELECT TOP 1 ", StringComparison.Ordinal) && at >= 0)
            {
                string scope = sql.Substring(at + scopeMarker.Length).TrimEnd('\'');
                return _withContent.Contains(scope) ? IndexRows.Urls(Item(scope)) : IndexRows.Urls();
            }

            return IndexRows.Urls();
        }
    }
}
