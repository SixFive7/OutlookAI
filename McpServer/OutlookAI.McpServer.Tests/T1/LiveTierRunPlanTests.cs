// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds the rule that decides after which collection a live run is verified: the last guarded one that the run has.
/// <para>
/// The tripwire counts the mail of every store before the first live test. If the comparison belonged to one fixed
/// collection, a filtered run without that collection would never make it, and would report green with mail lost.
/// </para>
/// <para>
/// Pure, with the run's list of collections handed in, so no live test has to run.
/// </para>
/// </summary>
public sealed class LiveTierRunPlanTests
{
    [Fact]
    public void TheLastGuardedCollectionInTheRun_IsWhereVerificationBelongs()
    {
        string[] ordered = { LiveCollections.SearchAndRead, LiveCollections.ShowInOutlook, LiveCollections.Lifecycle };

        Assert.Equal(GuardedCollectionPosition.NotLast, LiveTierRunPlan.PositionIn(ordered, LiveCollections.SearchAndRead));
        Assert.Equal(GuardedCollectionPosition.NotLast, LiveTierRunPlan.PositionIn(ordered, LiveCollections.ShowInOutlook));
        Assert.Equal(GuardedCollectionPosition.Last, LiveTierRunPlan.PositionIn(ordered, LiveCollections.Lifecycle));
    }

    [Fact]
    public void AFilteredRunOfOneCollection_VerifiesInThatCollection()
    {
        // A filter on one class gives a run of one collection, and that run has to be verified too.
        string[] ordered = { LiveCollections.ShowInOutlook };

        Assert.Equal(GuardedCollectionPosition.Last, LiveTierRunPlan.PositionIn(ordered, LiveCollections.ShowInOutlook));
    }

    [Fact]
    public void UnguardedCollectionsAfterTheLastGuardedOne_DoNotDelayVerification()
    {
        // Collections without live tests may come after a live one. They tell the tripwire nothing when they end, so
        // waiting for them would be waiting forever.
        string[] ordered = { LiveCollections.ShowInOutlook, "Test collection for Something.Unrelated" };

        Assert.Equal(GuardedCollectionPosition.Last, LiveTierRunPlan.PositionIn(ordered, LiveCollections.ShowInOutlook));
    }

    [Fact]
    public void NoPublishedPlan_IsUnknownRatherThanAssumedLast()
    {
        // Not known means: verify now and stay armed. That costs a census for each collection; a run that is never
        // verified costs more.
        Assert.Equal(GuardedCollectionPosition.Unknown, LiveTierRunPlan.PositionIn(null, LiveCollections.Index));
        Assert.Equal(
            GuardedCollectionPosition.Unknown,
            LiveTierRunPlan.PositionIn(Array.Empty<string>(), LiveCollections.Index));
    }

    [Fact]
    public void ACollectionMissingFromThePlan_IsUnknownRatherThanLast()
    {
        string[] ordered = { LiveCollections.SearchAndRead, LiveCollections.Lifecycle };

        Assert.Equal(GuardedCollectionPosition.Unknown, LiveTierRunPlan.PositionIn(ordered, LiveCollections.Drafts));
    }

    [Fact]
    public void PublishThenAsk_AnswersFromTheProcessWidePlan()
    {
        try
        {
            LiveTierRunPlan.Publish(new[] { LiveCollections.Index, LiveCollections.Sends });

            Assert.Equal(GuardedCollectionPosition.NotLast, LiveTierRunPlan.PositionOf(LiveCollections.Index));
            Assert.Equal(GuardedCollectionPosition.Last, LiveTierRunPlan.PositionOf(LiveCollections.Sends));
        }
        finally
        {
            LiveTierRunPlan.ResetForTests();
        }
    }

    [Fact]
    public void EveryRegisteredCollectionName_IsRecognisedAsGuarded()
    {
        Assert.All(LiveCollections.All, name => Assert.True(LiveCollections.IsGuarded(name), name));
        Assert.False(LiveCollections.IsGuarded("Test collection for OutlookAI.McpServer.Tests.T3.Something"));
        Assert.False(LiveCollections.IsGuarded(null));
    }
}
