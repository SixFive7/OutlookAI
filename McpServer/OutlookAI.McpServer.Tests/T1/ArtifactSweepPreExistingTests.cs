// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.TestAccountRun;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Tagged items a store held before the run: left alone in a read-only store, and known or refused in the hub.</summary>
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
    public void TheHubsLeftovers_OfRecordedRunsAreLeftForTheSweep_AndAnUnrecordedOneRefuses()
    {
        const string Current = "oair20261008153000";
        Dictionary<string, int> byMarker = new(StringComparer.Ordinal) { [Current] = 0, ["oair20261007100000"] = 2 };

        HubLeftovers recorded = HubLeftovers.From(2, byMarker, testFolders: 1, Current);
        Assert.Equal(0, recorded.OfNoRecordedRun);
        Assert.Null(recorded.Refusal(Hub));
        Assert.Contains("2 of oair20261007100000", recorded.Describe(Hub), StringComparison.Ordinal);

        HubLeftovers unrecorded = HubLeftovers.From(3, byMarker, testFolders: 0, Current);
        Assert.Equal(1, unrecorded.OfNoRecordedRun);
        Assert.Contains(HubLeftovers.Unrecorded, unrecorded.Refusal(Hub)!, StringComparison.Ordinal);

        Assert.Contains("no tagged item, no test folder", HubLeftovers.From(0, byMarker, 0, Current).Describe(Hub), StringComparison.Ordinal);
    }
}
