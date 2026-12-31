// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the tests that break Windows Search and watch OutlookAI repair it (<see cref="LiveSearchRepairTests"/>), and of
/// the one that changes how much mail an account keeps (<see cref="LiveOlderMailTests"/>): the settings, the count tripwire's baseline, the marker every mail of theirs carries, and the gate that keeps them out of any run
/// that did not select them alone. At its end it deletes what is left of the run's mails and hands the collection to the tripwire.
/// </summary>
public sealed class LiveSearchRepairFixture : IDisposable
{
    /// <summary>The line a test writes when the gate holds it back.</summary>
    public const string NotRunLine =
        "NOT RUN: the repairs of a search are shown only in a run that selects them alone - they stop, freeze and restart Windows Search - with "
        + "Invoke-LiveTierOnGuest.ps1 -Kind Indexed -SearchRepairs -FilterSuffix '&FullyQualifiedName~LiveSearchRepairTests'.";

    private readonly bool _shouldRun;

    public LiveSearchRepairFixture()
    {
        Settings = LiveTestSettings.Load();
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        RunMarker = LiveRunMarker.ForFixture("s4repair");
        _shouldRun = LiveTierRunPlan.SelectsOnly(LiveTierRunPlan.Current, LiveCollections.SearchRepairs);
    }

    public LiveTestSettings Settings { get; }

    /// <summary>Every mail of these tests carries it beside the tag.</summary>
    public string RunMarker { get; }

    /// <summary>
    /// Whether to run. Selected alone, a test runs, and fails when the guest was not prepared; in any other run it writes
    /// <paramref name="notRun"/> and returns.
    /// </summary>
    public bool Begin(ITestOutputHelper output, string notRun = NotRunLine)
    {
        if (!_shouldRun)
        {
            output.WriteLine(notRun);
        }

        return _shouldRun;
    }

    /// <summary>Deletes what the run made in the hub: its test folders, then every mail with the tag and the marker, to a stable zero.</summary>
    public void CleanUpHub()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Settings.TestHubStoreDisplayName);
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
            Settings.TestHubStoreDisplayName, RunMarker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
    }

    public void Dispose()
    {
        try
        {
            if (_shouldRun)
            {
                CleanUpHub();
            }
        }
        finally
        {
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.SearchRepairs);
        }
    }
}

[CollectionDefinition(LiveCollections.SearchRepairs)]
public sealed class LiveSearchRepairCollection : ICollectionFixture<LiveSearchRepairFixture>
{
}
