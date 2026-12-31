// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2, read-only, cached Exchange only: that a cached Exchange mailbox stands in the index under a name and a hash the
/// product knows (Q113 (b)), read the one way the product itself reports it - <c>outlook_health</c>'s
/// <c>index.perStore</c> rows (<c>McpServer/README.md</c>, load-bearing fact 16). No PST guest can show it.
/// <para>
/// The hash was measured here from 2026-10-03 on: the profile's <c>PR_MAPPING_SIGNATURE</c>. The name was the one Outlook shows
/// (runs of 2026-12-16 and 2026-12-28). Since then the product ties such a mailbox by the two together or not at all, so the
/// hub's row has to say so. Two things were not measured, and the lines this test prints do: whether that name is
/// always its top folder's too, and whether the index holds a shared mailbox's mail where the product looks for it.
/// </para>
/// <para>Content-free (S4): one line per store of the profile, with its kind and yes or no, and no name.</para>
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveExchangeStoreHashTests
{
    /// <summary>The wire spellings of the cached-Exchange inputs (<see cref="MailService.DescribeMatchInput"/>).</summary>
    private static readonly string[] ExchangeInputs = { "profileMappingSignature", "mappingSignature", "entryIdAndPath" };

    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveExchangeStoreHashTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void OutlookHealth_TiesTheCachedExchangeMailboxToItsPlaceInTheIndex_ByItsNameAndItsHash()
    {
        // Outlook running and attached first: the per-store rows come from the store map only then.
        _ = _fixture.Service.ListAccounts();
        HealthOutcome report = _fixture.Service.Health();

        Assert.True(report.Outlook.Running && report.Outlook.ComConnected == true, "outlook_health did not see a running, attached Outlook");
        Assert.NotNull(report.Index.PerStore);

        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: false, onOutlookGone: null, lifetimePin: false);
        IReadOnlyList<ComStoreDetail> stores = session.GetStoreDetails();
        foreach (StoreStaleness each in report.Index.PerStore!)
        {
            ComStoreDetail? store = stores.FirstOrDefault(s => each.StoreId != null && MailService.StoreIdOf(s) == each.StoreId);
            string? name = each.MatchedBy == "nameAndHash" ? NameOf(each.IndexStore) : null;
            _output.WriteLine("exchangeStoreType=" + (store?.ExchangeStoreType?.ToString(CultureInfo.InvariantCulture) ?? "(not read)")
                + " matchedBy=" + (each.MatchedBy ?? "(null)")
                + " matchedInput=" + (each.MatchedInput ?? "(none)")
                + " inLocalIndex=" + YesOrNo(each.InLocalIndex)
                + " hasNote=" + YesOrNo(each.MatchNote != null)
                + " indexNameIsTheNameShown=" + YesOrNo(name == null ? null : Same(name, each.Store))
                + " indexNameIsTheTopFoldersName=" + YesOrNo(name == null || store?.OwnName == null ? null : Same(name, store.OwnName))
                + " topFoldersNameIsTheNameShown=" + YesOrNo(store?.OwnName == null ? null : Same(store.OwnName, each.Store)));
        }

        _output.WriteLine("storesNotInProfile=" + (report.Index.StoresNotInProfile?.Count ?? 0).ToString(CultureInfo.InvariantCulture));

        string hub = _fixture.Settings.TestHubStoreDisplayName;
        StoreStaleness? row = report.Index.PerStore!.FirstOrDefault(r => Same(r.Store, hub));
        Assert.True(row != null, "outlook_health has no per-store row for the hub");
        Assert.True(row!.InLocalIndex == true, "the hub is not in the local index");
        Assert.True(row.MatchedBy == "nameAndHash", "the cached Exchange store was tied by '" + row.MatchedBy + "', not by its name and its hash");
        Assert.True(ExchangeInputs.Contains(row.MatchedInput),
            "the hub's tie names input '" + row.MatchedInput + "', which is not one of the Exchange inputs");
    }

    private static string? NameOf(string? indexStore)
    {
        StoreScopeInfo? place = indexStore == null ? null : StoreScopeInfo.FromStorePrefix("mapi16://{S-1-5-21-1-2-3-1000}/" + indexStore);
        return place == null ? null : StoreIndexMatcher.IndexName(place);
    }

    private static bool Same(string a, string b) => string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);

    private static string YesOrNo(bool? value) => value == null ? "(not read)" : value.Value ? "yes" : "no";
}
