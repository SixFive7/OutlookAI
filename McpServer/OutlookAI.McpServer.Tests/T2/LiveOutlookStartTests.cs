// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A connection to a real Outlook waits until Outlook has settled before it opens a mailbox, takes the start lock, and
/// leaves the start record and the start log behind. The test prints what the wait costs.
/// <para>
/// It cannot show the deadlock that the wait is there for, because the test machines lack what is needed for that: the
/// Teams Meeting add-in together with an Exchange store. What a cold start costs is printed by
/// <see cref="LiveDisconnectRecoveryTests"/>, the test that stops and starts Outlook.
/// </para>
/// <para>
/// The test itself only reads. It does not carry <c>Writes=Nothing</c>, because that trait speaks for the fixture too,
/// and the fixture deletes the run's test mails when it ends (<c>T1/ReadOnlyLiveTestTests</c>).
/// </para>
/// </summary>
[Collection(LiveCollections.Lifecycle)]
[Trait("Category", "Live")]
public sealed class LiveOutlookStartTests
{
    private readonly LiveLifecycleFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveOutlookStartTests(LiveLifecycleFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AConnection_WaitsForOutlookToSettle_AndLeavesTheRecordAndTheLogBehind()
    {
        // The fixture's own session starts Outlook when it does not run.
        Assert.True(_fixture.Service.ListAccounts().Accounts.Count > 0, "the fixture's session reached no account");
        OutlookConnectTrace? fixtureConnect = OutlookComSession.LastConnectTrace;
        _output.WriteLine("the fixture's connection: " + (fixtureConnect?.Describe() ?? "none in this process yet"));

        OutlookStartObservation before = OutlookStartObserver.Observe();
        _output.WriteLine("Outlook before: " + before.Describe() + "; add-in stamp: " + (before.AddIn.Source ?? "none")
            + (before.AddIn.StampUtc is DateTime stamped && before.ProcessStartUtc is DateTime started
                ? string.Format(CultureInfo.InvariantCulture, " ({0:0.0} s after Outlook started)", (stamped - started).TotalSeconds)
                : string.Empty));

        // A connection of its own: the start lock, the settle check, the attach.
        Stopwatch clock = Stopwatch.StartNew();
        string profile;
        using (ComGateway gateway = new(allowStartingOutlook: false))
        {
            profile = gateway.Run(session => session.GetProfileName());
        }

        clock.Stop();
        Assert.False(string.IsNullOrEmpty(profile));
        OutlookConnectTrace? trace = OutlookComSession.LastConnectTrace;
        Assert.NotNull(trace);
        _output.WriteLine(string.Format(CultureInfo.InvariantCulture, "this connection: {0} ({1} ms to the profile's name)", trace!.Describe(), clock.ElapsedMilliseconds));

        Assert.False(trace.StartedOutlook, "a connection to a running Outlook claims to have started it");
        Assert.Equal(before.Windows.ProcessId, trace.OutlookProcessId);
        Assert.Contains(trace.SettleOutcome, new[] { OutlookStartPolicy.SettledCode, OutlookStartPolicy.SettledByAgeCode });

        // An Outlook that has run for longer than the starting limit counts as settled by its age alone, and that costs
        // one look. A younger one has had to meet every condition, its age among them.
        if (trace.SettleOutcome == OutlookStartPolicy.SettledCode)
        {
            Assert.True(trace.AgeAtSettleMilliseconds >= OutlookStartPolicy.MinimumAgeMilliseconds,
                "a young Outlook was connected to before it was " + OutlookStartPolicy.MinimumAgeMilliseconds + " ms old");
        }
        else
        {
            Assert.True(trace.AgeAtSettleMilliseconds >= OutlookStartPolicy.StartingLimitMilliseconds,
                "an Outlook was settled by its age before it was " + OutlookStartPolicy.StartingLimitMilliseconds + " ms old");
            if (before.AgeMilliseconds >= OutlookStartPolicy.StartingLimitMilliseconds)
            {
                Assert.True(trace.SettleWaitMilliseconds < 1_000, "an Outlook settled by its age still cost " + trace.SettleWaitMilliseconds + " ms");
            }
        }

        // The record names this connection as finished, on this Outlook.
        OutlookConnectRecord? record = OutlookStartRecord.ReadConnect();
        Assert.NotNull(record);
        Assert.Equal(OutlookStartSteps.Connected, record!.Step);
        Assert.Equal(trace.OutlookProcessId, record.OutlookProcessId);
        Assert.Equal(ComHostIdentity.HostProcessId, record.HostProcessId);

        // The log has this process's lines, in the test run's own folder, and holds no text of a person: no address and
        // no name in quotes.
        Assert.True(AuditLog.IsRedirected, "not redirected - the start log lines below would be the real ones");
        string host = " host=" + ComHostIdentity.HostProcessId.ToString(CultureInfo.InvariantCulture) + " ";
        List<string> mine = File.ReadAllLines(OutlookStartLog.EffectivePath).Where(l => l.Contains(host, StringComparison.Ordinal)).ToList();
        foreach (string line in mine)
        {
            _output.WriteLine("start log: " + line);
            Assert.DoesNotContain("@", line, StringComparison.Ordinal);
            Assert.DoesNotContain("'", line, StringComparison.Ordinal);
        }

        Assert.Contains(mine, l => l.Contains(" connect.end ", StringComparison.Ordinal) && l.Contains("outcome=connected", StringComparison.Ordinal));
        Assert.Contains(mine, l => l.Contains(" settle.end ", StringComparison.Ordinal));

        // outlook_health shows the same of the start as every tool's own look.
        HealthOutcome health = _fixture.Service.Health();
        OutlookStartHealthView? start = health.Outlook.Start;
        Assert.NotNull(start);
        _output.WriteLine(string.Format(
            CultureInfo.InvariantCulture,
            "health: state={0} pid={1} startedBy={2} hasWindow={3} everShowedWindow={4} step={5} addInStarted={6}",
            start!.State, start.ProcessId, start.StartedBy, start.HasWindow, start.EverShowedWindow, start.StartStep, start.AddInStarted));
        Assert.Equal("ready", start.State);
        Assert.Equal(before.Windows.ProcessId, start.ProcessId);
        Assert.Null(start.NotRespondingSinceUtc);
        Assert.Equal(OutlookStartLog.EffectivePath, start.LogPath);

        // Who started this Outlook is one answer in both blocks: the one note of the start record.
        bool? sessionsSay = health.Outlook.Sessions?.StartedByOutlookAI;
        _output.WriteLine("who started it: start.startedBy=" + start.StartedBy + ", sessions.startedByOutlookAI=" + (sessionsSay?.ToString() ?? "null"));
        Assert.Equal(start.StartedBy == "outlookai", sessionsSay == true);
    }
}
