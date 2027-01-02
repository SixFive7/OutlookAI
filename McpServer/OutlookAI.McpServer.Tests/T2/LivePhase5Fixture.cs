// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the live tests of the send tool: the MailService under test, a COM session of the tests' own (it
/// looks for what arrived and changes this run's drafts), and the run's marker. Every send goes from the hub to the hub
/// and to nobody else. At the end the run's tagged items in the hub are deleted once more.
/// </summary>
public sealed class LivePhase5Fixture : IDisposable
{
    private readonly ComGateway _outlook;

    public LivePhase5Fixture()
    {
        Settings = LiveTestSettings.Load();

        // No live test runs without the count tripwire's baseline. It is taken once per process.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = LiveMailServices.CreateDefault();
        RunMarker = LiveRunMarker.ForFixture("send");
        _outlook = new ComGateway();
    }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    /// <summary>
    /// This run's own marker. The subject of every item a test makes carries the tag and this; both are needed to
    /// delete one.
    /// </summary>
    public string RunMarker { get; }

    /// <summary>The tests' own COM session; connected anew once Outlook went away.</summary>
    public OutlookComSession VerifySession => _outlook.GetOrConnect();

    public string TaggedSubject(string label)
    {
        return LiveOutlookTestMailer.TaggedSubject(RunMarker, label);
    }

    public string GetStoreId(string storeDisplayName) => LiveIds.StoreIdOf(VerifySession, storeDisplayName);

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
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.Phase5);
        }
    }

    private void DisposeCore()
    {
        try
        {
            // What a test of this run may have left in the hub: by tag and marker, both.
            LiveOutlookTestMailer.DeleteTaggedArtifacts(Settings.TestHubStoreDisplayName, RunMarker);
        }
        catch (Exception)
        {
            // Each test deletes and checks its own; the end of the run sweeps again and fails on what is left.
        }

        // Lets go of the COM references only: Outlook keeps running.
        _outlook.Dispose();

        Service.Dispose();
    }
}

[CollectionDefinition(LiveCollections.Phase5)]
public sealed class LivePhase5Collection : ICollectionFixture<LivePhase5Fixture>
{
}
