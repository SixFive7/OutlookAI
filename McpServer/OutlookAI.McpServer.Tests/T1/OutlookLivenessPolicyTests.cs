// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a request does about Outlook's state as Windows sees it. Windows says in microseconds whether Outlook answers its
/// messages; a COM call finds out only at its deadline, 30 to 120 seconds later. It is also what lets a request that starts
/// Outlook answer at once with when to come back.
/// </summary>
public sealed class OutlookLivenessPolicyTests
{
    private const bool MayStartOutlook = true;
    private const bool MayNotStartOutlook = false;

    [Fact]
    public void Responsive_Proceeds()
    {
        Assert.Equal(
            LivenessVerdict.Proceed,
            ComHostPolicy.DecideLiveness(OutlookLivenessState.Responsive, long.MaxValue, MayStartOutlook));
    }

    [Fact]
    public void Hung_IsRefusedWithoutTryingCom()
    {
        // No COM call and no child process for an Outlook that cannot answer.
        Assert.Equal(
            LivenessVerdict.Hung,
            ComHostPolicy.DecideLiveness(OutlookLivenessState.Hung, long.MaxValue, MayStartOutlook));
    }

    [Fact]
    public void Hung_IsRefusedEvenWhenStartingIsAllowed_AndWhenItIsNot()
    {
        // Whether OutlookAI may start Outlook makes no difference: a second one beside it helps nobody.
        Assert.Equal(
            LivenessVerdict.Hung,
            ComHostPolicy.DecideLiveness(OutlookLivenessState.Hung, 0, MayNotStartOutlook));
    }

    [Fact]
    public void Starting_AsksTheCallerToComeBack()
    {
        Assert.Equal(
            LivenessVerdict.Starting,
            ComHostPolicy.DecideLiveness(OutlookLivenessState.Starting, long.MaxValue, MayStartOutlook));
    }

    [Fact]
    public void NotRunning_MayStartWhenTheCooldownHasPassed()
    {
        Assert.Equal(
            LivenessVerdict.MayStart,
            ComHostPolicy.DecideLiveness(
                OutlookLivenessState.NotRunning, ComHostPolicy.AutostartCooldownMilliseconds, MayStartOutlook));
    }

    [Fact]
    public void NotRunning_StartIsSuppressedInsideTheCooldown()
    {
        // An Outlook that is started while the one before it is still ending can hang.
        Assert.Equal(
            LivenessVerdict.StartSuppressed,
            ComHostPolicy.DecideLiveness(
                OutlookLivenessState.NotRunning, ComHostPolicy.AutostartCooldownMilliseconds - 1, MayStartOutlook));
    }

    [Fact]
    public void NotRunning_IsNeverStartedWhenStartingIsForbidden()
    {
        Assert.Equal(
            LivenessVerdict.StartSuppressed,
            ComHostPolicy.DecideLiveness(OutlookLivenessState.NotRunning, long.MaxValue, MayNotStartOutlook));
    }

    [Fact]
    public void AutostartCooldown_IsLongEnoughToOutlastAnExitingOutlook()
    {
        // Shorter, and the one before may still be ending; longer, and an Outlook the user closed takes too long to come back.
        Assert.True(ComHostPolicy.AutostartCooldownMilliseconds >= 10_000);
        Assert.True(ComHostPolicy.AutostartCooldownMilliseconds <= 60_000);
    }

    // -------------------------------------------------------------- retry guidance

    [Fact]
    public void Starting_CarriesUsableRetryGuidance()
    {
        int seconds = ComHostPolicy.RetryAfterSecondsFor(LivenessVerdict.Starting, 0);

        // Long enough for a retry to have a chance, and short enough for an agent to wait for it.
        Assert.InRange(seconds, 5, 60);
    }

    [Fact]
    public void StartSuppressed_CountsDownWithTheCooldown()
    {
        int early = ComHostPolicy.RetryAfterSecondsFor(LivenessVerdict.StartSuppressed, 0);
        int late = ComHostPolicy.RetryAfterSecondsFor(
            LivenessVerdict.StartSuppressed, ComHostPolicy.AutostartCooldownMilliseconds / 2);

        Assert.True(late < early, $"guidance must shrink as the wait elapses; {early}s -> {late}s");
        Assert.True(late >= 1, "never advise retrying in zero seconds - that invites a hot loop");
    }

    [Fact]
    public void StartSuppressed_NeverAdvisesZeroEvenAtTheBoundary()
    {
        int atBoundary = ComHostPolicy.RetryAfterSecondsFor(
            LivenessVerdict.StartSuppressed, ComHostPolicy.AutostartCooldownMilliseconds);

        Assert.True(atBoundary >= 1);
    }

    [Fact]
    public void Hung_AdvisesWaitingRatherThanHammering()
    {
        Assert.Equal(
            ComHostPolicy.UnresponsiveRetryAfterSeconds,
            ComHostPolicy.RetryAfterSecondsFor(LivenessVerdict.Hung, 0));
        Assert.True(ComHostPolicy.UnresponsiveRetryAfterSeconds >= 10);
    }

    [Fact]
    public void Proceed_CarriesNoRetryGuidance()
    {
        Assert.Equal(0, ComHostPolicy.RetryAfterSecondsFor(LivenessVerdict.Proceed, 0));
    }

    // -------------------------------------------------------------- the probe itself

    [Fact]
    public void Probe_IsTotalAndFastRegardlessOfMachineState()
    {
        // On the build VM there is no Outlook; on another machine it can be running, starting or stuck. The look has to answer
        // everywhere and never block: every request that needs Outlook takes it first.
        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        OutlookLivenessState state = OutlookLiveness.Probe(out string detail);
        clock.Stop();

        Assert.Contains(state, new[]
        {
            OutlookLivenessState.NotRunning,
            OutlookLivenessState.Starting,
            OutlookLivenessState.Responsive,
            OutlookLivenessState.Hung,
        });
        Assert.False(string.IsNullOrWhiteSpace(detail), "the probe must always explain what it saw");
        Assert.True(clock.Elapsed < System.TimeSpan.FromSeconds(5), $"probe took {clock.ElapsedMilliseconds} ms");
    }

    [Fact]
    public void Describe_CoversEveryState()
    {
        foreach (OutlookLivenessState state in System.Enum.GetValues<OutlookLivenessState>())
        {
            string described = OutlookLiveness.Describe(state);
            Assert.False(string.IsNullOrWhiteSpace(described));
            Assert.NotEqual("unknown", described);
        }
    }
}
