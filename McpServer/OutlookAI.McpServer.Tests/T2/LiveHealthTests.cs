// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// outlook_health on a healthy machine says so, in every block: classic Outlook 16 running and connected, every store of
/// the profile reachable, the index read through its provider and Windows Search automatic with its indexer running, the
/// audit log writable, and the add-in's settings in place. Counts, flags and version strings only, and nothing of any
/// mail.
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveHealthTests
{
    private readonly LiveSearchAndReadFixture _fixture;

    public LiveHealthTests(LiveSearchAndReadFixture fixture)
    {
        _fixture = fixture;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "AddInRegistry")]
    public void Health_OnThisMachine_ReportsOkWithFullDetail()
    {
        // Connected first, so that Outlook is up whichever test the fixture runs first.
        _ = _fixture.Service.ListAccounts();

        HealthOutcome report = _fixture.Service.Health();

        // Outlook: running, a 16.x build, no installer at work, connected.
        Assert.True(report.Outlook.Running);
        Assert.NotNull(report.Outlook.Version);
        Assert.StartsWith("16.", report.Outlook.Version, StringComparison.Ordinal);
        Assert.False(report.Outlook.InstallerMutexHeld);
        Assert.True(report.Outlook.ComConnected);
        Assert.NotNull(report.Outlook.StoresReachable);
        Assert.True(report.Outlook.StoresReachable >= _fixture.Settings.ExpectedStoreDisplayNames.Count,
            $"expected at least {_fixture.Settings.ExpectedStoreDisplayNames.Count} stores, health saw {report.Outlook.StoresReachable}");
        Assert.NotNull(report.Outlook.Stores);
        foreach (string expected in _fixture.Settings.ExpectedStoreDisplayNames)
        {
            Assert.Contains(expected, report.Outlook.Stores!, StringComparer.OrdinalIgnoreCase);
        }

        // The index: read through a provider, with an age, and Windows Search automatic with its indexer running.
        Assert.DoesNotContain("unavailable", report.Index.Provider, StringComparison.OrdinalIgnoreCase);
        Assert.NotNull(report.Index.NewestIndexedUtc);
        Assert.NotNull(report.Index.AgeMinutes);
        Assert.Equal("automatic", report.Index.WSearchStartMode);
        Assert.True(report.Index.IndexerProcessRunning);

        // The audit log: writable, at its own path.
        Assert.True(report.Audit.Writable);
        Assert.EndsWith("audit.log", report.Audit.Path, StringComparison.OrdinalIgnoreCase);
        Assert.Null(report.Audit.Error);

        // The add-in has written its settings on this machine.
        Assert.True(report.Tuning.Managed);
        Assert.True(report.Tuning.Enabled);
        Assert.NotNull(report.Tuning.LastReconcileUtc);

        // The verdict over all of it.
        Assert.True(report.Status == "ok",
            "expected status=ok, got '" + report.Status + "' with problems: "
            + string.Join(" | ", report.Problems ?? Array.Empty<string>()));
        Assert.Null(report.Problems);
    }
}
