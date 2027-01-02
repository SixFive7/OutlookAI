// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Whether Outlook's own search goes by the index on this PC or by the mail server: how that is read from the registry,
/// and the advice that <c>show_search_results</c> gives when it is the server. Then the list in Outlook can differ from
/// what the AI found.
/// </summary>
public sealed class UiSearchBackendTests
{
    /// <summary>
    /// The first of cloud policy, group policy and the person's own setting that has a value decides. Without any it is
    /// Outlook's default, the search on the server.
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
        var store = new FakeRegistry();
        foreach ((string key, int? value) in new[] { (keys.CloudPolicy, cloud), (keys.GroupPolicy, group), (keys.User, user) })
        {
            if (value.HasValue)
            {
                store.Set(key, AddInServerContract.DisableServerAssistedSearchValueName, value.Value);
            }
        }

        Assert.Equal(expected, HealthReporting.ReadUiSearchBackend(store.TryReadNumber));
    }

    [Fact]
    public void BackendNames_ArePinned()
    {
        // The two values of tuning.uiSearchBackend in the health report.
        Assert.Equal("local", HealthReporting.UiSearchBackendLocal);
        Assert.Equal("server-assisted", HealthReporting.UiSearchBackendServerAssisted);
    }

    [Fact]
    public void ReadUiSearchBackendFromRegistry_NeverThrows_AndReturnsAKnownBackend()
    {
        // Which of the two it is depends on the PC that runs the test.
        string backend = HealthReporting.ReadUiSearchBackendFromRegistry();

        Assert.True(
            backend is "local" or "server-assisted",
            $"unexpected backend '{backend}'");
    }

    [Fact]
    public void ReadTuningStateFromRegistry_AlwaysStampsUiSearchBackend()
    {
        // It is there also where the add-in never ran.
        TuningHealthView view = HealthReporting.ReadTuningStateFromRegistry();

        Assert.NotNull(view.UiSearchBackend);
        Assert.True(view.UiSearchBackend is "local" or "server-assisted");
    }

    [Fact]
    public void ServerAssistedAdvice_ConveysDivergenceAndRecommendation()
    {
        string advice = MailService.ServerAssistedUiSearchAdvice;

        // The list a person sees is not the one the AI has.
        Assert.Contains("server-assisted", advice, StringComparison.Ordinal);
        Assert.Contains("may diverge from what search finds", advice, StringComparison.Ordinal);
        Assert.Contains("the mail server cuts it short", advice, StringComparison.Ordinal);

        // What helps, and where.
        Assert.Contains("RECOMMENDED", advice, StringComparison.Ordinal);
        Assert.Contains("Search tuning group", advice, StringComparison.Ordinal);
        Assert.Contains("OutlookAI Settings", advice, StringComparison.Ordinal);
    }
}
