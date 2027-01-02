// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Concurrent;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the tests that read the index and Outlook directly: one index service, the index scopes of the
/// stores, one Outlook session (it may start Outlook and never stops it), one walk of the whole hub, and the StoreIDs
/// learned from hits that were opened and checked.
/// </summary>
public sealed class LivePhase1Fixture : IDisposable
{
    private readonly ComGateway _outlook;
    private readonly Lazy<IReadOnlyList<ComStoreInfo>> _comStores;
    private readonly Lazy<IReadOnlyList<ComWalkedItem>> _testHubWalk;

    public LivePhase1Fixture()
    {
        Settings = LiveTestSettings.Load();

        // No live test runs without the count tripwire's baseline. It is taken once per process, and EnsureBaseline
        // also checks the corpus, the mail sink and the Outbox; a fixture that checked those itself would leave them
        // unchecked in every run that does not use it.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = IndexSearchService.CreateDefault(out string providerReport);
        ProviderReport = providerReport;

        // An unordered sample of the index can hold no row at all of a small store, or of a large one. LiveIndexScopes
        // then looks by address and in the index's own list of stores. Only for the indexed stores: a watched store
        // that the settings do not call indexed has nothing here to be found.
        List<StoreScopeInfo> scopes = Service.DiscoverStoreScopes(LiveIndexScopes.SampleSize).ToList();
        IReadOnlyList<StoreScopeInfo> sample = scopes.ToList();
        foreach (string expected in Settings.IndexedStores)
        {
            if (scopes.Any(s => string.Equals(s.StoreDisplayName, expected, StringComparison.OrdinalIgnoreCase)))
            {
                continue;
            }

            StoreScopeInfo? targeted = LiveIndexScopes.Find(Service, expected, sample);
            if (targeted != null)
            {
                scopes.Add(targeted);
            }
        }

        StoreScopes = scopes;

        _outlook = new ComGateway();
        _comStores = new Lazy<IReadOnlyList<ComStoreInfo>>(
            () => Session.GetStores(),
            LazyThreadSafetyMode.ExecutionAndPublication);
        _testHubWalk = new Lazy<IReadOnlyList<ComWalkedItem>>(
            () => Session.WalkStoreMailItems(Settings.TestHubStoreDisplayName),
            LazyThreadSafetyMode.ExecutionAndPublication);
    }

    /// <summary>
    /// The index scope on which every time limit of the index tests is measured: that of the largest indexed store
    /// (<see cref="LiveLatencyTarget"/>). On the hub, which holds a few dozen items on a guest, no query could fail a
    /// limit of two seconds.
    /// </summary>
    public StoreScopeInfo LargestIndexedScope => GetScope(LiveLatencyTarget.Measure(Settings).Largest);

    public LiveTestSettings Settings { get; }

    public IndexSearchService Service { get; }

    public string ProviderReport { get; }

    public IReadOnlyList<StoreScopeInfo> StoreScopes { get; }

    /// <summary>Store UID in hex to StoreID, learned from hits that were opened and checked.</summary>
    public ConcurrentDictionary<string, string> UidToStoreId { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>A COM session of the tests' own; connected anew once Outlook went away.</summary>
    public OutlookComSession Session => _outlook.GetOrConnect();

    public IReadOnlyList<ComStoreInfo> ComStores => _comStores.Value;

    /// <summary>Every item of the hub, walked over COM: what the index's answers are checked against.</summary>
    public IReadOnlyList<ComWalkedItem> TestHubWalk => _testHubWalk.Value;

    public StoreScopeInfo GetScope(string storeDisplayName)
    {
        return StoreScopes.FirstOrDefault(s =>
                string.Equals(s.StoreDisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidOperationException(
                $"Store '{storeDisplayName}' not found among {StoreScopes.Count} discovered index scopes "
                + $"({string.Join(", ", StoreScopes.Select(s => s.StoreDisplayName))}) - not in the 2000-row sample, "
                + "not by mail addressed to it, and not as the one root of that name with anything indexed below it.");
    }

    public string GetComStoreId(string storeDisplayName)
    {
        return ComStores.FirstOrDefault(s =>
                string.Equals(s.DisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase))?.StoreId
            ?? throw new InvalidOperationException(
                $"Store '{storeDisplayName}' not found among {ComStores.Count} COM stores.");
    }

    public void Dispose()
    {
        try
        {
            DisposeCore();
        }
        finally
        {
            // Outside the teardown, so that a failing teardown cannot skip the tripwire. Whether the run is verified
            // here depends on the filter, which LiveTierRunPlan knows.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.Phase1);
        }
    }

    private void DisposeCore()
    {
        // Lets go of the COM references only: Outlook keeps running.
        _outlook.Dispose();
    }
}

[CollectionDefinition(LiveCollections.Phase1)]
public sealed class LivePhase1Collection : ICollectionFixture<LivePhase1Fixture>
{
}
