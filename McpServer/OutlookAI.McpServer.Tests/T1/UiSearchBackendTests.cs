// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// D35 (soak fix 5): the DisableServerAssistedSearch coupling made self-documenting.
/// Pins the effective-state mapping (a policy decides before the user's own, absent/0 =
/// server-assisted - Outlook's default), the never-throw registry read, and the
/// deliberately strong show_search_results advice wording: it must convey BOTH the
/// divergence (UI results server-capped/ranked vs the agent's local search) AND the
/// recommendation to re-enable the Search tuning group.
/// </summary>
public sealed class UiSearchBackendTests
{
    /// <summary>
    /// The first of cloud policy, group policy and the user's own that holds a value decides; absent everywhere is Outlook's
    /// default, the search on the server. A cloud policy used to be read by the add-in alone, so the report said "local" while
    /// OutlookAI Settings said the organization had turned local search off.
    /// </summary>
    [Theory]
    [InlineData(null, null, null, "server-assisted")]
    [InlineData(null, null, 1, "local")]
    [InlineData(null, null, 0, "server-assisted")]
    [InlineData(null, null, 2, "local")]
    [InlineData(null, 1, 0, "local")]
    [InlineData(null, 1, null, "local")]
    [InlineData(null, 0, 1, "server-assisted")]
    [InlineData(null, 0, null, "server-assisted")]
    [InlineData(null, 2, 0, "local")]
    [InlineData(1, null, null, "local")]
    [InlineData(1, 0, 0, "local")]
    [InlineData(0, 1, 1, "server-assisted")]
    [InlineData(0, null, 1, "server-assisted")]
    public void TheStrongestKeyThatHoldsAValueDecides(int? cloud, int? group, int? user, string expected)
    {
        OfficeSettingKeys keys = HealthReporting.OutlookSearchKeys;
        var store = new FakeTuningStore();
        foreach ((string key, int? value) in new[] { (keys.CloudPolicy, cloud), (keys.GroupPolicy, group), (keys.User, user) })
        {
            if (value.HasValue)
            {
                store.Set(key, HealthReporting.DisableServerAssistedSearchValueName, value.Value);
            }
        }

        Assert.Equal(expected, HealthReporting.ReadUiSearchBackend(store.ReadDword));
    }

    [Fact]
    public void BackendNames_ArePinned()
    {
        // The two wire values of health's tuning.uiSearchBackend (T3 asserts them over
        // stdio; this pins the constants the mapping emits).
        Assert.Equal("local", HealthReporting.UiSearchBackendLocal);
        Assert.Equal("server-assisted", HealthReporting.UiSearchBackendServerAssisted);
    }

    [Fact]
    public void ReadUiSearchBackendFromRegistry_NeverThrows_AndReturnsAKnownBackend()
    {
        // Machine-state agnostic (CI runners have neither hive -> server-assisted; this
        // machine has the tuning applied -> local). The contract here: no exception and
        // one of the two pinned values.
        string backend = HealthReporting.ReadUiSearchBackendFromRegistry();

        Assert.True(
            backend is "local" or "server-assisted",
            $"unexpected backend '{backend}'");
    }

    [Fact]
    public void ReadTuningStateFromRegistry_AlwaysStampsUiSearchBackend()
    {
        // The health tuning block must carry the effective backend even when the add-in
        // never initialized tuning on the machine (Managed=false on CI runners).
        TuningHealthView view = HealthReporting.ReadTuningStateFromRegistry();

        Assert.NotNull(view.UiSearchBackend);
        Assert.True(view.UiSearchBackend is "local" or "server-assisted");
    }

    [Fact]
    public void ServerAssistedAdvice_ConveysDivergenceAndRecommendation()
    {
        string advice = MailService.ServerAssistedUiSearchAdvice;

        // Divergence: the user-visible list is not the agent's list.
        Assert.Contains("server-assisted", advice, StringComparison.Ordinal);
        Assert.Contains("may diverge from what search finds", advice, StringComparison.Ordinal);
        Assert.Contains("the mail server cuts it short", advice, StringComparison.Ordinal);

        // Recommendation: strong wording plus the concrete fix location.
        Assert.Contains("RECOMMENDED", advice, StringComparison.Ordinal);
        Assert.Contains("Search tuning group", advice, StringComparison.Ordinal);
        Assert.Contains("OutlookAI Settings", advice, StringComparison.Ordinal);
    }
}
