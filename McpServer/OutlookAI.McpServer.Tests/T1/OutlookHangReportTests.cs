// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.ComHost.Protocol;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What OutlookAI tells an agent, and through it the user, about an Outlook that is not responding or never finished starting.
/// <para>
/// The user can neither see nor close an Outlook that was started with no window, and Windows hands it every new start of
/// Outlook. OutlookAI never ends Outlook: it says what is stuck and why, which process it is, how to end it, and what ending
/// it can cost.
/// </para>
/// </summary>
public sealed class OutlookHangReportTests
{
    private static readonly DateTime Now = new(2026, 11, 15, 16, 2, 0, DateTimeKind.Utc);
    private static readonly DateTime Started = new(2026, 11, 15, 15, 27, 39, DateTimeKind.Utc);

    private static OutlookHangFacts Facts(
        OutlookStuckKind kind = OutlookStuckKind.Hung,
        bool hasWindow = false,
        bool everShowedWindow = false,
        int? startedBy = 68964,
        DateTime? notRespondingSince = null,
        OutlookConnectRecord? connect = null,
        bool connectInProgress = false,
        string reason = "Windows reports every Outlook window as not responding")
    {
        return new OutlookHangFacts
        {
            Kind = kind,
            Reason = reason,
            ProcessId = 76888,
            ProcessStartUtc = Started,
            HasWindow = hasWindow,
            EverShowedWindow = everShowedWindow,
            StartedByServerProcessId = startedBy,
            NotRespondingSinceUtc = notRespondingSince,
            Connect = connect,
            ConnectInProgress = connectInProgress,
            NowUtc = Now,
            LogPath = @"C:\Users\<user>\AppData\Local\OutlookAI\outlook-start.log",
        };
    }

    // ------------------------------------------------------------------ an Outlook with no window

    [Fact]
    public void AWindowlessHang_SaysTheUserCannotSeeOrCloseIt_AndHowToEndIt()
    {
        string report = OutlookHangReport.Describe(Facts(notRespondingSince: Started.AddSeconds(5)));

        Assert.Contains("running without a window and has stopped responding", report, StringComparison.Ordinal);
        Assert.Contains("cannot see or close it", report, StringComparison.Ordinal);
        Assert.Contains("starting Outlook does nothing until it is ended", report, StringComparison.Ordinal);
        Assert.Contains("Task Manager (Ctrl+Shift+Esc)", report, StringComparison.Ordinal);
        Assert.Contains("OUTLOOK.EXE with PID 76888", report, StringComparison.Ordinal);
        Assert.Contains("End task", report, StringComparison.Ordinal);
    }

    [Fact]
    public void AWindowlessHang_NeverPromisesThatItClearsOrThatRestartingIsEnough()
    {
        // Neither is true of an Outlook with no window: nobody can restart it from its window, and it does not clear by itself.
        string report = OutlookHangReport.Describe(Facts());

        Assert.DoesNotContain("by itself", report, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("restarting Outlook", report, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("restarting it", report, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("may recover", report, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void EveryReportOnAProcess_CarriesTheRisksOfEndingIt_AndThatOutlookAINeverDoes()
    {
        foreach (OutlookStuckKind kind in new[]
            { OutlookStuckKind.Hung, OutlookStuckKind.NoWindows, OutlookStuckKind.ConnectStuck, OutlookStuckKind.NotClosed })
        {
            foreach (bool hasWindow in new[] { false, true })
            {
                string report = OutlookHangReport.Describe(Facts(kind, hasWindow: hasWindow, everShowedWindow: hasWindow));
                Assert.Contains(OutlookHangReport.EndingRisks, report, StringComparison.Ordinal);
                Assert.Contains("OutlookAI never ends Outlook itself.", report, StringComparison.Ordinal);
                Assert.Contains("PID 76888", report, StringComparison.Ordinal);
                Assert.Contains("outlook-start.log", report, StringComparison.Ordinal);
            }
        }
    }

    [Fact]
    public void TheRisks_NameWhatEndingOutlookCanCost()
    {
        // What is lost: unsaved compose windows, mail still in the Outbox, a data file being written.
        Assert.Contains("compose window", OutlookHangReport.EndingRisks, StringComparison.Ordinal);
        Assert.Contains("Outbox", OutlookHangReport.EndingRisks, StringComparison.Ordinal);
        Assert.Contains(".ost or .pst", OutlookHangReport.EndingRisks, StringComparison.Ordinal);
        Assert.Contains("safe mode", OutlookHangReport.EndingRisks, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ an Outlook with a window

    [Fact]
    public void AHangWithAWindow_MayBeOnlyBusy_AndTheUserCanCloseIt()
    {
        string report = OutlookHangReport.Describe(Facts(hasWindow: true, everShowedWindow: true));

        Assert.StartsWith("Outlook has stopped responding:", report, StringComparison.Ordinal);
        Assert.Contains("It may recover if it is only busy.", report, StringComparison.Ordinal);
        Assert.Contains("close it when Windows offers to", report, StringComparison.Ordinal);
        Assert.DoesNotContain("without a window", report, StringComparison.Ordinal);
        Assert.DoesNotContain("by itself", report, StringComparison.OrdinalIgnoreCase);
    }

    // ------------------------------------------------------------------ the other kinds of stuck

    [Fact]
    public void AStartThatNeverFinished_SaysSo_AndIsTreatedAsWindowless()
    {
        string report = OutlookHangReport.Describe(Facts(
            OutlookStuckKind.NoWindows, reason: "Outlook started 130 s ago and has still not created its windows"));

        Assert.StartsWith("Outlook has not finished starting: Outlook started 130 s ago", report, StringComparison.Ordinal);
        Assert.Contains("never shown a window", report, StringComparison.Ordinal);
        Assert.Contains("Task Manager", report, StringComparison.Ordinal);
    }

    [Fact]
    public void AnOutlookThatWasClosedAndDidNotEnd_IsNamedWithItsProcess_AndNothingIsSaidOfAStart()
    {
        // No word of Windows here: this one has no window for Windows to judge.
        string report = OutlookHangReport.Describe(Facts(
            OutlookStuckKind.NotClosed, notRespondingSince: Now, reason: "it closed its windows at least 120 s ago and its process still runs"));

        Assert.StartsWith("Outlook was closed and has not ended: it closed its windows at least 120 s ago", report, StringComparison.Ordinal);
        Assert.Contains("OUTLOOK.EXE with PID 76888", report, StringComparison.Ordinal);
        Assert.Contains("starting Outlook does nothing until it is ended", report, StringComparison.Ordinal);
        Assert.DoesNotContain("never shown a window", report, StringComparison.Ordinal);
        Assert.DoesNotContain("Windows has reported", report, StringComparison.Ordinal);
        Assert.DoesNotContain("starting: ", report, StringComparison.Ordinal);
    }

    [Fact]
    public void AConnectionStuckInAStep_NamesItsServerAndStep_AndThatADialogMayBeWaiting()
    {
        OutlookConnectRecord connect = new(76888, Started, true, 68964, 4242, OutlookStartSteps.Logon, Started.AddSeconds(21), Started);
        string report = OutlookHangReport.Describe(Facts(
            OutlookStuckKind.ConnectStuck,
            connect: connect,
            connectInProgress: true,
            reason: "an OutlookAI connection has been waiting on Outlook in one start-up step for 2000 s"));

        Assert.StartsWith("Outlook is not answering OutlookAI:", report, StringComparison.Ordinal);
        Assert.Contains("server process 68964 has been waiting in start-up step 'logon' since 2026-11-15 15:28:00 UTC", report, StringComparison.Ordinal);
        Assert.Contains("dialog", report, StringComparison.Ordinal);
        Assert.Contains(OutlookNextSteps.NotAsAdministrator, report, StringComparison.Ordinal);
    }

    [Fact]
    public void AConnectionStuckWithNoOutlookRunning_SendsNobodyToTaskManager()
    {
        // It waits for Windows to start an Outlook that never appeared: there is no process to end, and the server ends the
        // connection at its own time limit.
        OutlookHangFacts facts = new()
        {
            Kind = OutlookStuckKind.ConnectStuck,
            Reason = "an OutlookAI connection has been trying to start Outlook for 130 s and no OUTLOOK.EXE is running",
            ProcessId = null,
            ProcessStartUtc = null,
            HasWindow = false,
            EverShowedWindow = false,
            StartedByServerProcessId = null,
            NotRespondingSinceUtc = null,
            Connect = null,
            ConnectInProgress = true,
            NowUtc = Now,
            LogPath = "log",
        };

        string report = OutlookHangReport.Describe(facts);

        Assert.Contains("nothing to end", report, StringComparison.Ordinal);
        Assert.DoesNotContain("Task Manager", report, StringComparison.Ordinal);
        Assert.DoesNotContain("PID", report, StringComparison.Ordinal);
        Assert.DoesNotContain("administrator", report, StringComparison.Ordinal);
    }

    [Fact]
    public void AConnectionThatDiedInAStep_IsReportedAsStopped_NotAsWaiting()
    {
        OutlookConnectRecord connect = new(76888, Started, true, 68964, 4242, OutlookStartSteps.QuitSink, Started.AddSeconds(22), Started);
        string report = OutlookHangReport.Describe(Facts(connect: connect, connectInProgress: false));

        Assert.Contains("stopped in start-up step 'quit-sink' at 2026-11-15 15:28:01 UTC without finishing", report, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ who started it, and since when

    [Fact]
    public void WhoStartedIt_AndSinceWhenItIsStuck_AreInTheReport_InUtcAndAsAges()
    {
        string report = OutlookHangReport.Describe(Facts(notRespondingSince: Started.AddSeconds(5)));

        Assert.Contains("started 34 min ago (2026-11-15 15:27:39 UTC), by OutlookAI for its server process 68964", report, StringComparison.Ordinal);
        Assert.Contains("not responding since 2026-11-15 15:27:44 UTC, 34 min ago", report, StringComparison.Ordinal);
    }

    [Fact]
    public void AnOutlookOutlookAIDidNotStart_IsNotClaimed()
    {
        string report = OutlookHangReport.Describe(Facts(startedBy: null));
        Assert.DoesNotContain("by OutlookAI", report, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(5, "5 s")]
    [InlineData(119, "119 s")]
    [InlineData(120, "2 min")]
    [InlineData(7199, "119 min")]
    [InlineData(7200, "2 h")]
    public void Ages_AreWrittenTheWayAPersonReadsThem(int seconds, string expected)
    {
        Assert.Equal(expected, OutlookHangReport.Ago(TimeSpan.FromSeconds(seconds)));
    }

    // ------------------------------------------------------------------ the facts, from a look and the record's notes

    [Fact]
    public void TheRecordsNotes_CountOnlyForTheOutlookTheyAreAbout()
    {
        OutlookStartObservation look = Look(OutlookLivenessState.Hung, hasWindow: false);
        OutlookStartVerdict verdict = OutlookStartPolicy.Decide(look.ToFacts());

        OutlookHangFacts mine = OutlookHangReport.FactsFor(
            verdict,
            look,
            new OutlookProcessNote(76888, Started, Started.AddSeconds(1), 68964),
            new OutlookProcessNote(76888, Started, Started.AddSeconds(5), null),
            new OutlookProcessNote(76888, Started, Started.AddSeconds(9), null),
            "log");
        Assert.Equal(68964, mine.StartedByServerProcessId);
        Assert.Equal(Started.AddSeconds(5), mine.NotRespondingSinceUtc);
        Assert.True(mine.EverShowedWindow);

        // The same notes about the Outlook before it, under a reused process id.
        OutlookHangFacts stale = OutlookHangReport.FactsFor(
            verdict,
            look,
            new OutlookProcessNote(76888, Started.AddHours(-2), Started, 1),
            new OutlookProcessNote(76888, Started.AddHours(-2), Started, null),
            new OutlookProcessNote(60368, Started, Started, null),
            "log");
        Assert.Null(stale.StartedByServerProcessId);
        Assert.Null(stale.NotRespondingSinceUtc);
        Assert.False(stale.EverShowedWindow);
    }

    [Fact]
    public void HealthsStartBlock_ComesFromTheLook()
    {
        OutlookStartObservation look = Look(OutlookLivenessState.Hung, hasWindow: false);
        OutlookStartVerdict verdict = OutlookStartPolicy.Decide(look.ToFacts());

        OutlookStartHealthView view = MailService.DescribeStart(look, verdict, OutlookStartRecord.ReadNote(OutlookStartRecord.StartedValueName));

        Assert.Equal("not-responding", view.State);
        Assert.Equal(76888, view.ProcessId);
        Assert.Equal(Started, view.StartedUtc);
        Assert.False(view.HasWindow);
        Assert.True(view.AddInStarted);
        Assert.EndsWith(OutlookStartLog.FileName, view.LogPath, StringComparison.Ordinal);
        Assert.Contains(view.StartedBy, new[] { "outlookai", "unknown" });
    }

    [Fact]
    public void HealthsTwoBlocks_GiveOneAnswer_ToWhoStartedOutlook()
    {
        // The start block and the sessions block read the same note of the start record through one rule, so they cannot
        // disagree.
        OutlookStartObservation look = Look(OutlookLivenessState.Responsive, hasWindow: false);
        OutlookStartVerdict verdict = OutlookStartPolicy.Decide(look.ToFacts());
        ProcessStamp running = new(76888, Started.Ticks);
        OutlookProcessNote?[] notes =
        {
            new OutlookProcessNote(76888, Started, Started.AddSeconds(2), 68964, 70112),
            new OutlookProcessNote(76888, Started.AddHours(-2), Started, 68964, 70112),
            new OutlookProcessNote(60368, Started, Started, 68964, 70112),
            null,
        };
        foreach (OutlookProcessNote? note in notes)
        {
            OutlookStartHealthView start = MailService.DescribeStart(look, verdict, note);
            OutlookSessionsHealthView sessions = HealthReporting.DescribeOutlookSessions(null, running, false, s => true, null, note, out _)!;

            Assert.Equal(start.StartedBy == "outlookai", sessions.StartedByOutlookAI == true);
            Assert.Equal(start.StartedBy == "unknown", sessions.StartedByOutlookAI == null);
        }

        Assert.Equal("outlookai", MailService.DescribeStart(look, verdict, notes[0]).StartedBy);
        Assert.Equal(68964, MailService.DescribeStart(look, verdict, notes[0]).StartedByServerProcessId);
    }

    // ------------------------------------------------------------------ what reaches the agent

    [Fact]
    public void TheAgent_IsToldToTellTheUser_AndToLeaveTheDecisionToThem()
    {
        // The agent reports it, so that the user can decide; it never ends Outlook on its own initiative.
        Assert.Contains("TELL THE USER", OutlookNotRespondingException.AgentAdvice, StringComparison.Ordinal);
        Assert.Contains("only if the user asks you to", OutlookNotRespondingException.AgentAdvice, StringComparison.Ordinal);
        Assert.Contains("never ends", OutlookNotRespondingException.AgentAdvice, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TheToolGuard_ReturnsTheReport_AsOutlookUnresponsive_AndPromisesNoTime()
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(
            CancellationToken.None, () => throw new OutlookNotRespondingException("the report", 30, 76888));

        Assert.True(result.IsError);
        string text = Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;
        using JsonDocument payload = JsonDocument.Parse(text);
        JsonElement error = payload.RootElement.GetProperty("error");
        Assert.Equal("OutlookUnresponsive", error.GetProperty("type").GetString());
        Assert.Equal("the report", error.GetProperty("message").GetString());
        Assert.Equal(OutlookNotRespondingException.AgentAdvice, error.GetProperty("advice").GetString());
        Assert.Equal(MutationOutcome.Unchanged, error.GetProperty("outcome").GetString());
        Assert.False(error.TryGetProperty("retryAfterSeconds", out _));
    }

    [Fact]
    public void TheReport_CrossesTheComHostsPipe_AsItself()
    {
        Exception rebuilt = ComHostErrorMapper.ToException(new ComHostError
        {
            Type = nameof(OutlookNotRespondingException),
            Message = "the report",
        });

        OutlookNotRespondingException report = Assert.IsType<OutlookNotRespondingException>(rebuilt);
        Assert.Equal("the report", report.Message);
        Assert.Equal(OutlookStartPolicy.NotRespondingRetryAfterSeconds, report.RetryAfterSeconds);

        // A TimeoutException, so a search goes on without its check of new mail, as after every deadline.
        Assert.IsAssignableFrom<TimeoutException>(rebuilt);
    }

    private static OutlookStartObservation Look(OutlookLivenessState liveness, bool hasWindow)
    {
        OutlookLivenessSnapshot windows = new(liveness, "2 of 2 UI windows hung", 76888, 4321, IntPtr.Zero, hasWindow);
        AddInStartupStamp stamp = AddInStartupStamp.Evaluate(
            76888, Started, 3, 76888, Started.AddSeconds(1).ToString("o", System.Globalization.CultureInfo.InvariantCulture), null);
        return new OutlookStartObservation(Now, windows, Started, stamp, false, false, null);
    }
}
