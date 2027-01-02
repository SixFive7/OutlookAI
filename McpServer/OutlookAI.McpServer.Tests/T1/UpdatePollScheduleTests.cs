// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How long the updater waits before its first check and between two. A curve that is one doubling too flat still looks like one,
/// and no PC that is online shows it, so the numbers are written out here.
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
        Assert.Equal(TimeSpan.FromSeconds(30), UpdatePollSchedule.SettleDelay);
    }

    /// <summary>
    /// The tooltip of the version line and the README say "every hour". GitHub answers 60 requests an hour for all the PCs of an office
    /// together, so ten PCs that asked every ten minutes took them all.
    /// </summary>
    [Fact]
    public void AfterACheckThatSucceededTheNextComesInAnHour()
    {
        Assert.Equal(TimeSpan.FromHours(1), UpdatePollSchedule.DelayAfter(0));
        Assert.Equal("hour", UpdatePollSchedule.BaseIntervalText);
        Assert.Contains("looks for a new version every hour while Outlook is open", File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "README.md")), StringComparison.Ordinal);
    }

    /// <summary>
    /// The minutes are written out and not computed from the constants, because a test that computes them as the code does cannot fail.
    /// The first two are short: a change of Wi-Fi, a VPN that reconnects or one error of GitHub's must not make an update come later.
    /// </summary>
    [Theory]
    [InlineData(1, 10)]
    [InlineData(2, 10)]
    [InlineData(3, 20)]
    [InlineData(4, 40)]
    [InlineData(5, 80)]
    [InlineData(6, 120)]
    [InlineData(7, 120)]
    [InlineData(50, 120)]
    public void AfterFailuresTheTimeDoubles_AndStopsAtTwoHours(int failures, int expectedMinutes)
    {
        Assert.Equal(TimeSpan.FromMinutes(expectedMinutes), UpdatePollSchedule.DelayAfter(failures));
    }

    /// <summary>
    /// A check that began before the network came back can fail for want of it after that. Its failure does not put off the one that the
    /// network's return asked for.
    /// </summary>
    [Fact]
    public void AfterTheNetworkCameBackTheNextCheckComesSoon_AlsoWhenTheOneThatRanFails()
    {
        foreach (int failures in new[] { 0, 1, 50 })
            Assert.Equal(UpdatePollSchedule.SettleDelay, UpdatePollSchedule.DelayAfter(failures, networkCameBack: true));

        const string Service = "Services/UpdateService";
        Assert.Contains("DelayAfter(Volatile.Read(ref _consecutiveFailures), Volatile.Read(ref _networkCameBack) != 0)", SourceText.MemberOf(Service, "Reschedule"), StringComparison.Ordinal);
        Assert.Matches(@"(?s)_networkCameBack, 1\);.*Reschedule\(\);", SourceText.MemberOf(Service, "OnNetworkAvailabilityChanged"));
        // Only the check that begins after it takes it away.
        Assert.Matches(@"(?s)if \(!TryClaimCheck\(\)\).*return Task\.CompletedTask;\s*\}\s*Interlocked\.Exchange\(ref _networkCameBack, 0\);\s*return Task\.Run\(", SourceText.MemberOf(Service, "RunCheckAsync"));
        Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(SourceText.OfType(Service), @"Exchange\(ref _networkCameBack").Count);
    }

    /// <summary>GitHub can refuse to answer, which is no update that failed. The pane and OutlookAI Settings say it in the same words.</summary>
    [Fact]
    public void AnErrorIsTheCheckS_AndNotAnUpdates()
    {
        Assert.Contains("ErrorLead = \"The last check for an update did not go through: \";", SourceText.OfType("Services/UpdateService"), StringComparison.Ordinal);
        foreach (string window in new[] { "TaskPane/AITaskPane", "TaskPane/SettingsDialog" })
            Assert.Contains("UpdateService.ErrorLead + error", SourceText.OfType(window), StringComparison.Ordinal);
    }

    /// <summary>
    /// One more failure never makes the wait shorter, and it never goes over two hours, which is how long a PC that is
    /// back can go without noticing.
    /// </summary>
    [Fact]
    public void TheCurveIsMonotonicAndBounded()
    {
        var previous = TimeSpan.Zero;
        for (int failures = 1; failures <= 200; failures++)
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
}
