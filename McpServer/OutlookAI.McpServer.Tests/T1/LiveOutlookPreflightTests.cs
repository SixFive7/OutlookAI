// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds the health check before the live tests: when Outlook does not respond, they refuse at once.
/// <para>
/// Without it the fixtures hang in their first call to Outlook, which no time limit can end. A run that somebody then
/// breaks off skips the clean-up and leaves test mails in the mailbox.
/// </para>
/// <para>
/// The probe and the clock are handed in, so no case needs an Outlook that hangs or waits in real time. The two cases
/// that go through the real entry point set <c>OUTLOOKAI_COMHOST_LIVENESS</c>, which tells a process what to believe
/// about Outlook.
/// </para>
/// </summary>
public sealed class LiveOutlookPreflightTests
{
    /// <summary>A probe that follows a fixed script, and remembers how often it was asked and what was waited.</summary>
    private sealed class ScriptedProbe
    {
        private readonly OutlookLivenessState[] _script;

        public ScriptedProbe(params OutlookLivenessState[] script)
        {
            _script = script;
        }

        public int Calls { get; private set; }

        public List<int> Waits { get; } = new();

        public int TotalWaitMilliseconds => Waits.Sum();

        public (OutlookLivenessState State, string Detail) Next()
        {
            // The last entry repeats, so one entry is enough for an Outlook that hangs forever.
            OutlookLivenessState state = _script[Math.Min(Calls, _script.Length - 1)];
            Calls++;
            return (state, "scripted:" + state);
        }

        public void Record(int milliseconds)
        {
            Waits.Add(milliseconds);
        }
    }

    // ---------------------------------------------------------------- the decision

    [Fact]
    public void Responsive_Proceeds()
    {
        Assert.Equal(LivePreflightVerdict.Proceed, LiveOutlookPreflight.Decide(OutlookLivenessState.Responsive));
    }

    [Fact]
    public void Hung_Refuses()
    {
        Assert.Equal(LivePreflightVerdict.Refuse, LiveOutlookPreflight.Decide(OutlookLivenessState.Hung));
    }

    [Fact]
    public void Starting_Settles_RatherThanRefusing()
    {
        Assert.Equal(LivePreflightVerdict.Settle, LiveOutlookPreflight.Decide(OutlookLivenessState.Starting));
    }

    [Fact]
    public void NotRunning_Proceeds_BecauseTheFixturesAreAllowedToStartOutlook()
    {
        // The fixtures may start Outlook themselves (allowStartingOutlook), so a missing Outlook is no reason to refuse.
        Assert.Equal(LivePreflightVerdict.Proceed, LiveOutlookPreflight.Decide(OutlookLivenessState.NotRunning));
    }

    [Fact]
    public void Decide_IsTotal()
    {
        foreach (OutlookLivenessState state in Enum.GetValues<OutlookLivenessState>())
        {
            Assert.Contains(
                LiveOutlookPreflight.Decide(state),
                new[] { LivePreflightVerdict.Proceed, LivePreflightVerdict.Settle, LivePreflightVerdict.Refuse });
        }
    }

    // ---------------------------------------------------------------- the gate

    [Fact]
    public void HealthyOutlook_CostsOneProbeAndNoWaiting()
    {
        // The check runs before every live collection, so with a healthy Outlook it has to cost nothing.
        ScriptedProbe probe = new(OutlookLivenessState.Responsive);

        LiveOutlookPreflight.Require(probe.Next, probe.Record);

        Assert.Equal(1, probe.Calls);
        Assert.Empty(probe.Waits);
    }

    [Fact]
    public void WedgedOutlook_RefusesTheTier()
    {
        ScriptedProbe probe = new(OutlookLivenessState.Hung);

        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
            () => LiveOutlookPreflight.Require(probe.Next, probe.Record));

        // Two looks and one short pause between them.
        Assert.Equal(2, probe.Calls);
        Assert.Equal(new[] { LiveOutlookPreflight.ConfirmationDelayMilliseconds }, probe.Waits);
        Assert.Contains("REFUSING to run the live tier", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheRefusalSaysWhatIsWrong_WhyItMatters_AndWhatToDo()
    {
        // Whoever asked for a live run learns from this message alone why no test ran.
        string message = LiveOutlookPreflight.RefusalMessage("2 of 2 UI windows hung");

        Assert.Contains("REFUSING to run the live tier", message, StringComparison.Ordinal);
        Assert.Contains("2 of 2 UI windows hung", message, StringComparison.Ordinal);
        Assert.Contains("not responding", message, StringComparison.OrdinalIgnoreCase);

        // The consequence, so that nobody takes the check for a flaky one and runs it again.
        Assert.Contains("sweep", message, StringComparison.OrdinalIgnoreCase);

        // The remedy, and the way around the check.
        Assert.Contains("Task Manager", message, StringComparison.Ordinal);
        Assert.Contains(LiveOutlookPreflight.LivenessOverrideVariable, message, StringComparison.Ordinal);

        // No em dash in a text that a person reads. Written as a code point, so that this file does not hold one.
        Assert.DoesNotContain((char)0x2014, message);
    }

    [Fact]
    public void AHungReadingThatClearsOnTheSecondLook_DoesNotRefuse()
    {
        // One long operation on Outlook's UI thread looks like a hang for a moment. A refusal for that would make the
        // check untrustworthy.
        ScriptedProbe probe = new(OutlookLivenessState.Hung, OutlookLivenessState.Responsive);

        LiveOutlookPreflight.Require(probe.Next, probe.Record);

        Assert.Equal(2, probe.Calls);
    }

    [Fact]
    public void AStartingOutlookIsWaitedFor_ThenProceeds()
    {
        ScriptedProbe probe = new(
            OutlookLivenessState.Starting,
            OutlookLivenessState.Starting,
            OutlookLivenessState.Responsive);

        LiveOutlookPreflight.Require(probe.Next, probe.Record);

        Assert.Equal(3, probe.Calls);
        Assert.Equal(2 * LiveOutlookPreflight.SettlePollMilliseconds, probe.TotalWaitMilliseconds);
    }

    [Fact]
    public void AStartingOutlookThatWedges_IsCaughtWhenItSettles()
    {
        // It looks like an ordinary start and then hangs. The wait for the start must not turn that into a go.
        ScriptedProbe probe = new(OutlookLivenessState.Starting, OutlookLivenessState.Hung);

        _ = Assert.Throws<InvalidOperationException>(
            () => LiveOutlookPreflight.Require(probe.Next, probe.Record));
    }

    [Fact]
    public void AnOutlookThatNeverFinishesStarting_ProceedsRatherThanRefusing_AndDoesNotSpin()
    {
        // A slow start is no hang, so it is not refused. But the wait for it has to end.
        ScriptedProbe probe = new(OutlookLivenessState.Starting);

        LiveOutlookPreflight.Require(probe.Next, probe.Record);

        Assert.Equal(LiveOutlookPreflight.SettleBudgetMilliseconds, probe.TotalWaitMilliseconds);
        Assert.Equal(
            (LiveOutlookPreflight.SettleBudgetMilliseconds / LiveOutlookPreflight.SettlePollMilliseconds) + 1,
            probe.Calls);
    }

    [Fact]
    public void WithTheSettleWindowAlreadySpent_AStartingOutlookIsNotWaitedForAgain()
    {
        // Every live collection asks this check. Only the first may spend the time a starting Outlook gets, or the check
        // itself would hold a run up for minutes.
        ScriptedProbe probe = new(OutlookLivenessState.Starting);

        LiveOutlookPreflight.Require(probe.Next, probe.Record, settleBudgetMilliseconds: 0);

        Assert.Equal(1, probe.Calls);
        Assert.Empty(probe.Waits);
    }

    [Fact]
    public void WithTheSettleWindowAlreadySpent_AWedgeIsStillRefused()
    {
        // Outlook can hang between two collections, so the look itself, which is free, is taken every time.
        ScriptedProbe probe = new(OutlookLivenessState.Hung);

        _ = Assert.Throws<InvalidOperationException>(
            () => LiveOutlookPreflight.Require(probe.Next, probe.Record, settleBudgetMilliseconds: 0));
    }

    [Fact]
    public void TheBudgetsAreProportionate()
    {
        // Long enough for a real cold start, short enough that nobody takes the check itself for a hang.
        Assert.InRange(LiveOutlookPreflight.SettleBudgetMilliseconds, 10_000, 120_000);
        Assert.InRange(LiveOutlookPreflight.SettlePollMilliseconds, 100, 5_000);

        // The pause before the second look.
        Assert.InRange(LiveOutlookPreflight.ConfirmationDelayMilliseconds, 500, 10_000);
    }

    // ---------------------------------------------------------------- the override seam

    [Fact]
    public void ForcingHung_RefusesThroughTheRealProbe()
    {
        // The real entry point with the real probe and the real clock, whatever this machine's own Outlook is doing.
        string? saved = Environment.GetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable);
        try
        {
            Environment.SetEnvironmentVariable(
                LiveOutlookPreflight.LivenessOverrideVariable, OutlookLivenessState.Hung.ToString());

            InvalidOperationException ex = Assert.Throws<InvalidOperationException>(LiveOutlookPreflight.Require);
            Assert.Contains("REFUSING to run the live tier", ex.Message, StringComparison.Ordinal);
            Assert.Contains(LiveOutlookPreflight.LivenessOverrideVariable, ex.Message, StringComparison.Ordinal);
        }
        finally
        {
            Environment.SetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable, saved);
        }
    }

    [Fact]
    public void ForcingResponsive_LetsTheTierRunWhateverTheMachineLooksLike()
    {
        // The refusal tells people to set exactly this, so it has to work where the real probe would refuse.
        string? saved = Environment.GetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable);
        try
        {
            Environment.SetEnvironmentVariable(
                LiveOutlookPreflight.LivenessOverrideVariable, OutlookLivenessState.Responsive.ToString());

            LiveOutlookPreflight.Require();
        }
        finally
        {
            Environment.SetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable, saved);
        }
    }

    [Theory]
    [InlineData("Hung", OutlookLivenessState.Hung)]
    [InlineData("hung", OutlookLivenessState.Hung)]
    [InlineData("RESPONSIVE", OutlookLivenessState.Responsive)]
    public void TheOverrideIsCaseInsensitive(string raw, OutlookLivenessState expected)
    {
        Assert.True(LiveOutlookPreflight.TryReadOverride(raw, out OutlookLivenessState state));
        Assert.Equal(expected, state);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("banana")]
    [InlineData("99")]
    public void AnUnrecognisedOverrideIsIgnored_RatherThanBecomingAState(string? raw)
    {
        // Enum.TryParse takes any number. Without the check that the value is defined, "99" would become a state that
        // does not exist.
        Assert.False(LiveOutlookPreflight.TryReadOverride(raw, out _));
    }
}
