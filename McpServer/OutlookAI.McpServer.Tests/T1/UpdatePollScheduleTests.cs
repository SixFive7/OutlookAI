// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When the add-in looks for an update: how long it waits before the first check, and how the time between two checks
/// grows while they fail. Without that growth a PC that is offline would ask GitHub 144 times a day. A wrong number
/// here shows nowhere on a PC where the checks succeed.
/// </summary>
public sealed class UpdatePollScheduleTests
{
    /// <summary>
    /// The first check does not run while Outlook starts, and it does not wait for minutes either, because every user
    /// waits for it.
    /// </summary>
    [Fact]
    public void FirstCheckIsDelayedByAboutHalfAMinute()
    {
        Assert.True(UpdatePollSchedule.SettleDelay > TimeSpan.Zero,
            "a zero due time is the defect: the check then runs inside Outlook's own startup.");
        Assert.Equal(TimeSpan.FromSeconds(30), UpdatePollSchedule.SettleDelay);
        Assert.True(UpdatePollSchedule.SettleDelay < UpdatePollSchedule.BaseInterval,
            "the settle delay is a pause before the first check, not a second poll interval.");
    }

    /// <summary>What the tooltip, the README and <c>PollIntervalDescription</c> say.</summary>
    [Fact]
    public void SuccessPollsAtTheBaseInterval()
    {
        Assert.Equal(TimeSpan.FromMinutes(10), UpdatePollSchedule.BaseInterval);
        Assert.Equal(UpdatePollSchedule.BaseInterval, UpdatePollSchedule.DelayAfter(0));
        Assert.False(UpdatePollSchedule.IsBackingOff(0));
    }

    /// <summary>
    /// A change of Wi-Fi, a VPN that reconnects or one error of GitHub's must not make an update come later.
    /// </summary>
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void FailuresBelowTheThresholdDoNotSlowThePollDown(int failures)
    {
        Assert.Equal(UpdatePollSchedule.BaseInterval, UpdatePollSchedule.DelayAfter(failures));
        Assert.False(UpdatePollSchedule.IsBackingOff(failures));
    }

    /// <summary>
    /// The minutes are written out and not computed from the constants, because a test that computes them as the code
    /// does cannot fail. In all a PC that cannot reach GitHub waits 10, 10, 20, 40 and 80 minutes, and two hours each
    /// time after that.
    /// </summary>
    [Theory]
    [InlineData(3, 20)]
    [InlineData(4, 40)]
    [InlineData(5, 80)]
    [InlineData(6, 120)]
    [InlineData(7, 120)]
    [InlineData(50, 120)]
    public void BackoffDoublesThenStopsAtTheCeiling(int failures, int expectedMinutes)
    {
        Assert.Equal(TimeSpan.FromMinutes(expectedMinutes), UpdatePollSchedule.DelayAfter(failures));
        Assert.True(UpdatePollSchedule.IsBackingOff(failures));
    }

    /// <summary>The third failure in a row, asked from both sides.</summary>
    [Fact]
    public void BackoffStartsAtTheThirdConsecutiveFailure()
    {
        Assert.Equal(3, UpdatePollSchedule.FailuresBeforeBackoff);
        Assert.Equal(UpdatePollSchedule.BaseInterval,
            UpdatePollSchedule.DelayAfter(UpdatePollSchedule.FailuresBeforeBackoff - 1));
        Assert.True(UpdatePollSchedule.DelayAfter(UpdatePollSchedule.FailuresBeforeBackoff)
            > UpdatePollSchedule.BaseInterval);
    }

    /// <summary>
    /// One more failure never makes the wait shorter, and it never goes over two hours, which is how long a PC that is
    /// back can go without noticing.
    /// </summary>
    [Fact]
    public void TheCurveIsMonotonicAndBounded()
    {
        var previous = TimeSpan.Zero;
        for (int failures = 0; failures <= 200; failures++)
        {
            var delay = UpdatePollSchedule.DelayAfter(failures);
            Assert.True(delay >= previous, $"delay went backwards at {failures} failures.");
            Assert.True(delay <= UpdatePollSchedule.MaxInterval,
                $"delay exceeded the ceiling at {failures} failures.");
            previous = delay;
        }

        Assert.Equal(TimeSpan.FromHours(2), UpdatePollSchedule.MaxInterval);
        Assert.Equal(UpdatePollSchedule.MaxInterval, UpdatePollSchedule.DelayAfter(int.MaxValue));
    }

    /// <summary>
    /// The result sets a timer. Zero would mean at once, a check after a check without end, and <c>Timer.Change</c>
    /// throws for a negative time.
    /// </summary>
    [Fact]
    public void ANegativeCountFallsBackToTheBaseInterval()
    {
        Assert.Equal(UpdatePollSchedule.BaseInterval, UpdatePollSchedule.DelayAfter(-1));
        Assert.Equal(UpdatePollSchedule.BaseInterval, UpdatePollSchedule.DelayAfter(int.MinValue));
    }

    /// <summary>
    /// How many checks a day a PC makes that is always offline. Only the order of magnitude: the steps are held above.
    /// </summary>
    [Fact]
    public void AnOfflineMachineStopsHammeringTheServer()
    {
        var elapsed = UpdatePollSchedule.SettleDelay;
        int checks = 0;
        while (elapsed < TimeSpan.FromHours(24))
        {
            checks++;
            elapsed += UpdatePollSchedule.DelayAfter(checks);
        }

        Assert.InRange(checks, 5, 20);
    }
}
