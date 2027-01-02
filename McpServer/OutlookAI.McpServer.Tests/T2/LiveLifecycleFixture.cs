// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the live tests of Outlook's lifecycle share: that OutlookAI works in an Outlook without a window, and that it
/// connects again after Outlook ended. The last of those quits an Outlook that has no window, with
/// <c>Application.Quit</c> and only after the safety counts; it never kills one. Mails are made in the test mailbox
/// only, carry this run's marker and are deleted when the fixture is disposed.
/// </summary>
public sealed class LiveLifecycleFixture : IDisposable
{
    public LiveLifecycleFixture()
    {
        Settings = LiveTestSettings.Load();

        // No count of every store, no live tests. Cheap after the first fixture: the process counts once.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        IndexTimes = new TimedIndexClient();
        Service = LiveMailServices.CreateDefault(IndexTimes);
        RunMarker = LiveRunMarker.ForFixture("lc");
    }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    /// <summary>What <see cref="Service"/> asked Windows Search and how long each question took.</summary>
    internal TimedIndexClient IndexTimes { get; }

    /// <summary>This run's marker. An item is deleted only when it carries the tag and this marker.</summary>
    public string RunMarker { get; }

    public string Hub => Settings.TestHubStoreDisplayName;

    public void Dispose()
    {
        try
        {
            // Deletes only items with the tag and this run's marker, in the test mailbox only. It looks again until
            // nothing has been found for a while, because a draft just saved can show up seconds after a single pass.
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                Hub, RunMarker, window: TimeSpan.FromSeconds(60), stableFor: TimeSpan.FromSeconds(10));
        }
        catch (Exception)
        {
            // The tests clean up after themselves too, and a failed test must not be hidden behind this.
        }

        try
        {
            Service.Dispose();
        }
        finally
        {
            // This collection runs last in a run of all live tests, and there every watched store is counted again: a
            // loss outside the test mailbox fails the run. Which collection is the last one of a filtered run is up to
            // LiveTierRunPlan. It stands outside the try above, so that no catch can swallow it.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.Lifecycle);
        }
    }
}

[CollectionDefinition(LiveCollections.Lifecycle)]
public sealed class LiveLifecycleCollection : ICollectionFixture<LiveLifecycleFixture>
{
}
