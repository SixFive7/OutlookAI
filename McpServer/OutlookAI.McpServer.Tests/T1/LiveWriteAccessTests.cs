// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds <see cref="LiveWriteAccess"/>, the one decision that every gate on writing asks: on which machine profiles a
/// live test may write, and what the tests' MCP client may send in a process. Pure, so every branch runs here without
/// Outlook and without a settings file.
/// </summary>
public sealed class LiveWriteAccessTests
{
    [Fact]
    public void OnlyAPortableMachine_AndTheExchangeVmsTestAccount_MayWrite()
    {
        Assert.False(LiveWriteAccess.RefusesEveryWrite(LiveMachineProfile.Portable));
        Assert.False(LiveWriteAccess.RefusesEveryWrite(LiveMachineProfile.ExchangeTestAccount));
        Assert.True(LiveWriteAccess.RefusesEveryWrite(LiveMachineProfile.Production));
        Assert.True(LiveWriteAccess.RefusesEveryWrite(LiveMachineProfile.ExchangeGuest));
    }

    [Fact]
    public void AnyProfileNobodyHasThoughtAbout_IsReadOnly()
    {
        // "machineProfile": 7 parses, because the enum is a number underneath, and so would a value added later. Nobody
        // has decided that such a machine may write.
        foreach (int value in new[] { -1, 4, 7, int.MaxValue })
        {
            Assert.True(LiveWriteAccess.RefusesEveryWrite((LiveMachineProfile)value), "profile value " + value);
        }

        Assert.Contains("the undefined value 7", LiveWriteAccess.ReadOnlyReason((LiveMachineProfile)7), StringComparison.Ordinal);
    }

    [Fact]
    public void TheReason_NamesTheRule_TheProfile_AndWhereWritingTestsRunInstead()
    {
        string reason = LiveWriteAccess.ReadOnlyReason(LiveMachineProfile.Production);

        Assert.StartsWith(LiveWriteAccess.ReadOnlyMachine, reason, StringComparison.Ordinal);
        Assert.Contains("'Production'", reason, StringComparison.Ordinal);
        Assert.Contains("read-only for live tests ALWAYS", reason, StringComparison.Ordinal);
        Assert.Contains("test mailbox included", reason, StringComparison.Ordinal);
        Assert.Contains("test guest", reason, StringComparison.Ordinal);
        Assert.Contains("Testbed/README.md section 4d", reason, StringComparison.Ordinal);
    }

    [Fact]
    public void TheSettings_AskTheDecision_RatherThanKeepingTheirOwnCopy()
    {
        Assert.True(new LiveTestSettings().RefusesEveryWrite);
        Assert.False(new LiveTestSettings { MachineProfile = LiveMachineProfile.Portable }.RefusesEveryWrite);

        // And the run says so at the top of its log.
        Assert.Contains("writes=NONE (read-only machine)", new LiveTestSettings().Describe(), StringComparison.Ordinal);
        Assert.Contains(
            "writes=hub allowlist",
            new LiveTestSettings { MachineProfile = LiveMachineProfile.Portable }.Describe(),
            StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the MCP client's posture

    [Theory]
    [InlineData(LiveRunOptIn.Verdict.Missing)]
    [InlineData(LiveRunOptIn.Verdict.OtherMachine)]
    [InlineData(LiveRunOptIn.Verdict.Persisted)]
    public void WithoutTheOptIn_NoLiveRunIsHappening_AndNoSettingsFileIsRead(LiveRunOptIn.Verdict verdict)
    {
        StdioWritePosture posture = LiveWriteAccess.StdioPostureFor(
            verdict, () => throw new InvalidOperationException("a run that did not opt in read the settings file"));

        Assert.Equal(StdioWritePosture.NotALiveRun, posture);
    }

    [Fact]
    public void AnOptedInRun_OnTheWorkstation_IsReadOnly()
    {
        Assert.Equal(
            StdioWritePosture.ReadOnly,
            LiveWriteAccess.StdioPostureFor(LiveRunOptIn.Verdict.Open, () => new LiveTestSettings()));
    }

    [Fact]
    public void AnOptedInRun_OnATestGuest_MayWrite()
    {
        Assert.Equal(
            StdioWritePosture.Writable,
            LiveWriteAccess.StdioPostureFor(
                LiveRunOptIn.Verdict.Open, () => new LiveTestSettings { MachineProfile = LiveMachineProfile.Portable }));
    }

    [Fact]
    public void AnOptedInRun_WhoseSettingsCannotBeRead_IsReadOnly()
    {
        // What could not be established must not be the answer that writes.
        Assert.Equal(
            StdioWritePosture.ReadOnly,
            LiveWriteAccess.StdioPostureFor(
                LiveRunOptIn.Verdict.Open, () => throw new InvalidOperationException("settings not found")));
    }

    [Fact]
    public void TheZeroPosture_IsTheReadOnlyOne()
    {
        // default(StdioWritePosture) is what a field holds that nobody set.
        Assert.Equal(StdioWritePosture.ReadOnly, default(StdioWritePosture));
    }
}
