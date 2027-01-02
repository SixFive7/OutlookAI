// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.TestAccountRun;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Tagged items a store held before the run: left alone in a read-only store, and known or refused in the hub, each by what its
/// own text says.
/// </summary>
public sealed class ArtifactSweepPreExistingTests
{
    private const string Bystander = "real-mailbox@example.invalid";

    private static ArtifactSweepPlan Plan() => ArtifactSweepPolicy.Assess(
        new[] { Hub, Bystander }, new StoreWriteAllowlist(Hub, null, null, new[] { Bystander }));

    private static readonly Dictionary<string, int> OneBefore = new(StringComparer.OrdinalIgnoreCase) { [Bystander] = 1 };

    [Fact]
    public void ATaggedItemABystanderHeldBeforeTheRun_IsReportedAndLeftAlone()
    {
        List<string> lines = new();
        ArtifactSweepPolicy.Run(Plan(), store => store == Bystander ? 1 : 0, _ => Assert.Fail("nothing to purge"), lines.Add, OneBefore);
        string line = lines.Single(l => l.StartsWith("sweep[" + Bystander + "]", StringComparison.Ordinal));
        Assert.Contains("taggedArtifacts=0", line, StringComparison.Ordinal);
        Assert.Contains("preExisting=1", line, StringComparison.Ordinal);
    }

    [Fact]
    public void OneMoreThanBefore_IsAnArrival_AndFails()
    {
        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), store => store == Bystander ? 2 : 0, _ => { }, _ => { }, OneBefore));
        Assert.Contains(ArtifactSweepPolicy.Residue + ": store '" + Bystander + "' holds 1 ", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void OneFewerThanBefore_LeftAStoreNothingMayDeleteFrom_AndFails()
    {
        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), _ => 0, _ => { }, _ => { }, OneBefore));
        Assert.Contains("are gone", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHubIgnoresABaseline_ItMustEndAtZero()
    {
        Dictionary<string, int> hubBefore = new(StringComparer.OrdinalIgnoreCase) { [Hub] = 3 };
        Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), store => store == Hub ? 3 : 0, _ => { }, _ => { }, hubBefore));
    }

    [Fact]
    public void AnItemOfThisRun_InThePlaceOfOneThatWent_FailsABystander()
    {
        // The store holds as many tagged items as before, and one of them is this run's.
        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(() => ArtifactSweepPolicy.Run(
            Plan(), store => store == Bystander ? 1 : 0, _ => Assert.Fail("nothing may be purged there"), _ => { }, OneBefore, store => store == Bystander ? 1 : 0));

        Assert.Contains(ArtifactSweepPolicy.Residue + ": store '" + Bystander + "' holds 1 ", refused.Message, StringComparison.Ordinal);
    }

    private const string Current = "oair20261008153000";
    private const string Earlier = "oair20261007100000";

    private static HubLeftovers Leftovers(int testFolders, params string?[] texts) =>
        HubLeftovers.From(texts, Current, new[] { Earlier, "oair20261006100000" }, testFolders);

    [Fact]
    public void TheHubsLeftovers_OfRecordedRunsAreLeftForTheSweep_AndAnUnrecordedOneRefuses()
    {
        string left = LiveOutlookTestMailer.SubjectTag + " p4" + Earlier + " seed";

        HubLeftovers recorded = Leftovers(1, left, left);
        Assert.Equal(0, recorded.OfNoRecordedRun);
        Assert.Null(recorded.Refusal(Hub));
        Assert.Contains("2 of " + Earlier, recorded.Describe(Hub), StringComparison.Ordinal);

        HubLeftovers unrecorded = Leftovers(0, left, left, LiveOutlookTestMailer.SubjectTag + " of a run nobody recorded");
        Assert.Equal(1, unrecorded.OfNoRecordedRun);
        Assert.Contains(HubLeftovers.Unrecorded, unrecorded.Refusal(Hub)!, StringComparison.Ordinal);

        Assert.Contains("no tagged item, no test folder", Leftovers(0).Describe(Hub), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(LiveOutlookTestMailer.SubjectTag + " " + Earlier + " oair20261006100000")]
    [InlineData(LiveOutlookTestMailer.SubjectTag + " " + Current + " " + Earlier)]
    public void AnItemWithTwoRecordedMarkers_DoesNotMakeUpForOneThatHasNone(string twoMarkers)
    {
        HubLeftovers both = Leftovers(0, twoMarkers, LiveOutlookTestMailer.SubjectTag + " a mail about the tests");

        Assert.Equal(1, both.OfNoRecordedRun);
        Assert.Contains(HubLeftovers.Unrecorded, both.Refusal(Hub)!, StringComparison.Ordinal);
    }

    [Fact]
    public void AnItemWhoseSubjectDidNotRead_IsOfNoRecordedRun()
    {
        Assert.NotNull(Leftovers(0, (string?)null).Refusal(Hub));
    }
}
