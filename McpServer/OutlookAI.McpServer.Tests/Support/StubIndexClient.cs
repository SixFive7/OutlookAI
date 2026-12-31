// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The Windows Search index as the product questions it around its tools, for a profile whose indexed stores have the given URL
/// prefixes: store discovery samples one mail item in each, the probe for the newest mail answers with <see cref="Frontier"/>,
/// the reachability probe finds one item, and any other statement returns <see cref="SearchRows"/>, up to its row limit. The two
/// probes answer only for a scope the index holds: a store's root, a folder beneath it, or no scope at all while it holds a
/// store. The one copy for the suites that need an index and no search (Q154); a search is asked over a
/// <see cref="SearchWorld"/>, whose numbers come out.
/// <para>
/// <c>everyScope: true</c> answers both probes whatever they name, for a suite whose one store holds everything it asks about.
/// One that answers a statement its own way overrides <see cref="ExecuteRows"/> and hands the rest back to this one.
/// </para>
/// </summary>
internal class StubIndexClient : IIndexClient
{
    private const string DiscoveryTail = " System.ItemUrl FROM SystemIndex WHERE System.Kind='email'";

    private readonly IReadOnlyList<string> _knownPrefixes;

    private readonly bool _everyScope;

    internal StubIndexClient(IReadOnlyList<string> knownPrefixes, DateTime frontier, bool everyScope = false)
    {
        _knownPrefixes = knownPrefixes;
        Frontier = frontier;
        _everyScope = everyScope;
    }

    /// <summary>What the freshness probe reports as the newest item the index holds.</summary>
    internal DateTime Frontier { get; set; }

    /// <summary>What any other statement returns, cut to its row limit.</summary>
    internal IReadOnlyList<IReadOnlyDictionary<string, object?>> SearchRows { get; init; } = IndexRows.None;

    public IndexProviderKind Provider => IndexProviderKind.OleDb;

    public virtual IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(
        string sql, int maxRows, int? commandTimeoutSeconds = null)
    {
        // Store discovery: one sampled mail item per indexed store. Checked first.
        if (sql.EndsWith(DiscoveryTail, StringComparison.Ordinal))
        {
            return _knownPrefixes.Select(p => IndexRows.Row("System.ItemUrl", p + "/0/Inbox/sampled-item")).ToList();
        }

        // The newest DateReceived in a scope.
        if (sql.Contains("System.Message.DateReceived FROM SystemIndex", StringComparison.Ordinal))
        {
            return Known(sql) ? IndexRows.One("System.Message.DateReceived", Frontier) : IndexRows.None;
        }

        // Whether a scope holds any item: one in the first store's Inbox.
        if (sql.StartsWith("SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE", StringComparison.Ordinal))
        {
            return Known(sql) ? IndexRows.One("System.ItemUrl", _knownPrefixes[0] + "/0/Inbox/probed-item") : IndexRows.None;
        }

        return SearchRows.Count <= maxRows ? SearchRows : SearchRows.Take(maxRows).ToList();
    }

    private bool Known(string sql)
    {
        if (_everyScope)
        {
            return true;
        }

        string? scope = IndexRows.ScopeOf(sql);
        return scope == null
            ? _knownPrefixes.Count > 0
            : _knownPrefixes.Any(p => string.Equals(scope, p, StringComparison.OrdinalIgnoreCase) || scope.StartsWith(p + "/0/", StringComparison.OrdinalIgnoreCase));
    }
}
