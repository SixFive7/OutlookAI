// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// When Outlook goes away, OutlookAI has to let go of it by itself, and soon. The watcher of Outlook's process releases
/// every COM reference without a call, outlook_health says what it finds and not what it knew, and the next call starts
/// Outlook again without a window.
/// <para>
/// Outlook is ended as a person ends it: one window is opened, by the product's own goto_folder, and closed with WM_CLOSE.
/// Outlook then ends in a second or two, also with programs attached to it. With <c>Application.Quit()</c> while a program
/// is attached it does not: it stays until the last one has let go, and its Quit event does not come. So that is not tried
/// here, because it would hang the run. It is also why a session has to let go before anybody calls Quit.
/// </para>
/// <para>
/// What protects a person. Outlook is never killed. Windows that were open already are closed only when nobody used the PC
/// for three minutes, no inspector is open and every Outbox is empty. Inspectors and Outboxes are counted first, whether or
/// not a window is open, because the test ends Outlook either way. An Outbox that is not known to be empty fails the test on
/// every machine (<see cref="OutboxRefusal"/>). Every other reason to stop is written as a <c>SKIP (user protection):</c>
/// line where a person may be at the keyboard, and fails the test on a machine that nobody uses
/// (<see cref="LivePopulationCoverage.StandAsideForAUser"/>).
/// </para>
/// <para>
/// Every wait has a limit, because a run that hangs and is ended by hand skips the sweep and leaves tagged items in a real
/// mailbox. The gateway in this process cannot limit a COM call, so the blocking steps go through ScenarioClock.Step and the
/// conditions through ScenarioClock.WaitUntil. A failure then names the step, its limit and what was seen when it ran out.
/// </para>
/// </summary>
[Collection(LiveCollections.Lifecycle)]
[Trait("Category", "Live")]
public sealed class LiveDisconnectRecoveryTests
{
    /// <summary>What did not run when the test stops for a person.</summary>
    internal const string Scenario = "the disconnect-recovery scenario";

    /// <summary>What recent input means on a machine that nobody uses during a run.</summary>
    internal const string RecentInputOnAnUnattendedMachine = LiveOutlookRestart.RecentInputOnAnUnattendedMachine;

    /// <summary>What an open inspector means on such a machine.</summary>
    internal const string OpenInspectorOnAnUnattendedMachine = LiveOutlookRestart.OpenInspectorOnAnUnattendedMachine;

    /// <summary>What a window that comes while Outlook starts again means on such a machine.</summary>
    internal const string WindowDuringRestartOnAnUnattendedMachine =
        "On a test guest nothing but this test starts Outlook at this point, and it starts it headless, so a window "
        + "appearing then was opened by something else - a guest script, or a test that broke the rule that no "
        + "tool outside the show-me set may open one.";

    /// <summary>What a second window beside this test's own means on such a machine.</summary>
    internal const string ExtraWindowOnAnUnattendedMachine =
        "On a test guest the only Outlook window at this point should be the one this test opened, so the others were "
        + "left open or opened mid-scenario by something else; find what, before re-running.";

    /// <summary>What the installer's mutex means on such a machine.</summary>
    internal const string InstallerMutexOnAnUnattendedMachine =
        "No installer runs on a test guest during a live run, so a held OutlookAISetup mutex is an add-in install or "
        + "update started mid-run, or one that never released it. Let it finish, or restart the guest, and re-run.";

    private readonly LiveLifecycleFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDisconnectRecoveryTests(LiveLifecycleFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void OutlookExit_ReleasesHeldRefsInBackground_HealthProbes_GatewayReattaches()
    {
        MailService service = _fixture.Service;

        // Two sessions that each hold references to Outlook.
        using ComGateway independentGateway = new();

        string lastHealth = "not probed yet";
        ScenarioClock clock = new ScenarioClock(
            _output,
            () => "OUTLOOK.EXE processes=" + Process.GetProcessesByName("OUTLOOK").Length
                + ", visible Outlook windows=" + WindowProbe.VisibleOutlookWindows().Count
                + ", on screen of any class: " + string.Join(" / ", Q149Native.DescribeVisibleOutlookWindows())
                + ", independent gateway IsConnected=" + independentGateway.IsConnected
                + ", last health reading: " + lastHealth);

        _ = clock.Step("first service call (list_accounts)", service.ListAccounts);

        // Asked while Outlook answers, because the search further on runs without an Outlook that could give it.
        string hubStoreId = LiveIds.StoreId(service, _fixture.Hub);
        int stores = clock.Step(
            "count stores through the independent gateway",
            () => independentGateway.Run(s => ((OutlookComSession)s).GetStores().Count));
        Assert.True(stores > 0);

        // Wiring pin: the Quit-sink advise must keep succeeding (defense-in-depth; the
        // process-exit watcher is the empirically load-bearing signal).
        Assert.True(independentGateway.Run(s => ((OutlookComSession)s).QuitSinkActive),
            "Application Quit sink failed to advise on the pumped STA");

        _ = _fixture.IndexTimes.TakeReport();
        HealthOutcome before = clock.Step("health with a live session", service.Health);
        _output.WriteLine("health with a live session: " + _fixture.IndexTimes.TakeReport());
        lastHealth = Describe(before);
        Assert.True(before.Outlook.Running);
        Assert.True(before.Outlook.ComConnected, "probed comConnected must be true with a live session");

        // Both counts come first, whatever windows are open, because every way on from here ends Outlook.
        IReadOnlyList<ComInspectorInfo> inspectors = clock.Step(
            "count open Inspector windows",
            () => independentGateway.Run(s => ((OutlookComSession)s).GetOpenInspectors()));
        if (inspectors.Count > 0)
        {
            LivePopulationCoverage.StandAsideForAUser(
                _fixture.Settings,
                $"{inspectors.Count} Inspector window(s) are open (possibly an unsent compose)",
                Scenario,
                OpenInspectorOnAnUnattendedMachine,
                _output.WriteLine);
            return;
        }

        int outboxItems = clock.Step(
            "count Outbox items",
            () => independentGateway.Run(s => ((OutlookComSession)s).CountOutboxItems()));
        string? outboxRefusal = OutboxRefusal(outboxItems);
        if (outboxRefusal != null)
        {
            // A failure on every machine; OutboxRefusal says why.
            _output.WriteLine(outboxRefusal);
            Assert.Fail(outboxRefusal);
        }

        IReadOnlyList<IntPtr> baselineWindows = WindowProbe.VisibleOutlookWindows();

        // The windows that are open are mostly the Explorer that the tests of goto_folder leave. They may be closed only
        // when, beside the two counts above, no person used the PC just now.
        if (baselineWindows.Count > 0)
        {
            double idleSeconds = WindowProbe.PersonIdleSeconds();
            if (idleSeconds < 180)
            {
                LivePopulationCoverage.StandAsideForAUser(
                    _fixture.Settings,
                    $"Outlook windows are open and the user was active {idleSeconds:F0} s ago",
                    Scenario,
                    RecentInputOnAnUnattendedMachine,
                    _output.WriteLine);
                return;
            }

            _output.WriteLine($"closing {baselineWindows.Count} parked Explorer window(s) gracefully (idle {idleSeconds:F0} s, no inspectors, outbox empty)");
            foreach (IntPtr hwnd in baselineWindows)
            {
                WindowProbe.PostClose(hwnd);
            }

            // An invisible Explorer, which a draft makes so that Outlook stays up without a window, would keep Outlook
            // running after its windows close. No test of this collection writes a draft, but another session can have left
            // one. So the windows get time to go, and hidden Explorers are closed after that.
            _ = clock.TryWaitUntil(
                "the pre-existing Outlook windows have closed",
                () => WindowProbe.VisibleOutlookWindows().Count == 0,
                TimeSpan.FromSeconds(60));

            // Office LTSC 2024 ends 1 to 7 s after its last visible window has gone. A call of the gateway in that time
            // connects anew and so starts another Outlook, unseen, for whose end the wait below would then wait. So Outlook
            // first gets the time to end by itself.
            if (clock.TryWaitUntil(
                "Outlook to end by itself, now that its last window has gone",
                () => Process.GetProcessesByName("OUTLOOK").Length == 0,
                TimeSpan.FromSeconds(20)))
            {
                _output.WriteLine($"Outlook ended by itself (gone signal: {independentGateway.LastSessionGoneSignal ?? "none recorded"})");
            }
            else
            {
                int closed = clock.Step(
                    "release the lifetime pin on the pre-existing instance",
                    () => LiveOutlookRestart.CloseHiddenExplorers(_output.WriteLine));
                _output.WriteLine(closed.ToString(System.Globalization.CultureInfo.InvariantCulture) + " hidden Explorer(s) closed; Outlook shows: "
                    + string.Join(" / ", Q149Native.DescribeVisibleOutlookWindows()));
            }

            clock.WaitUntil(
                "the pre-existing Outlook has exited after its parked windows were closed gracefully "
                + "(no Inspector was open and every Outbox was empty)",
                () => Process.GetProcessesByName("OUTLOOK").Length == 0,
                TimeSpan.FromSeconds(120));
            _output.WriteLine("windowed Outlook exited after graceful close; re-autostarting headless for the scenario");

            // Outlook for the scenario itself, without a window.
            _ = clock.Step(
                "re-autostart Outlook headless for the scenario",
                () => independentGateway.Run(s => ((OutlookComSession)s).GetStores().Count));
            AssertTheColdStartSettled("the re-autostart for the scenario");
            baselineWindows = WindowProbe.VisibleOutlookWindows();
            if (baselineWindows.Count != 0)
            {
                LivePopulationCoverage.StandAsideForAUser(
                    _fixture.Settings,
                    $"{baselineWindows.Count} Outlook window(s) appeared while Outlook re-autostarted headless",
                    Scenario,
                    WindowDuringRestartOnAnUnattendedMachine,
                    _output.WriteLine);
                return;
            }
        }

        // For the log only: whether the session holds the invisible Explorer. Here it holds none, because only a draft makes
        // one.
        _output.WriteLine("lifetime pin before promotion: " + DescribePin(independentGateway) + "; " + DescribeOutlookProcesses());

        // For the message of a failure below: whether this session started Outlook itself.
        bool promoterStartedOutlook = independentGateway.Run(s => ((OutlookComSession)s).StartedOutlook);

        // One window of the test's own, opened as goto_folder opens one.
        ComExplorerState? explorerState = clock.Step(
            "promote Outlook with one Explorer window (goto hub)",
            () => independentGateway.Run(s =>
            {
                string hubStoreEntryId = s.GetStoreDetails()
                    .Single(d => string.Equals(d.DisplayName, _fixture.Hub, StringComparison.OrdinalIgnoreCase)).StoreId;
                ComExplorerState? state = s.TryGotoFolder(null, hubStoreEntryId, out string? error);
                Assert.True(state != null, "TryGotoFolder failed: " + (error ?? "unknown"));
                return state;
            }));
        _output.WriteLine($"promoted: explorer on '{explorerState!.CurrentFolderPath}'");
        _output.WriteLine("lifetime pin after promotion: " + DescribePin(independentGateway) + "; " + DescribeOutlookProcesses());

        IntPtr ourWindow = IntPtr.Zero;
        IReadOnlyList<IntPtr> baseline = baselineWindows;
        clock.WaitUntil(
            "the Explorer window we just promoted to become visible",
            () =>
            {
                ourWindow = WindowProbe.VisibleOutlookWindows().FirstOrDefault(h => !baseline.Contains(h));
                return ourWindow != IntPtr.Zero;
            },
            TimeSpan.FromSeconds(15));

        // For the log only: how many Explorers Outlook has with the window open. One is the window itself; a second one
        // would be the invisible Explorer. Read before the close only, because a read after it could start Outlook, whose
        // end this test watches. Folder names only.
        _output.WriteLine("explorers once the promoted window is up: " + LiveOutlookTestMailer.DescribeExplorers());
        _output.WriteLine("lifetime pin right before WM_CLOSE: " + DescribePin(independentGateway));
        int? explorersBeforeClose = LiveOutlookTestMailer.CountExplorers();

        IReadOnlyList<IntPtr> beforeClose = WindowProbe.VisibleOutlookWindows();
        if (beforeClose.Count != 1)
        {
            // This test opened it, so it does not leave it behind when it stops.
            WindowProbe.PostClose(ourWindow);
            LivePopulationCoverage.StandAsideForAUser(
                _fixture.Settings,
                $"{beforeClose.Count} Outlook windows were visible where only the one this test opened should be (ours has been closed)",
                Scenario,
                ExtraWindowOnAnUnattendedMachine,
                _output.WriteLine);
            return;
        }

        // Closed as a person closes it: this window and no other.
        IReadOnlyList<int> closingOutlook = LiveOutlookRestart.OutlookProcessIds();
        _output.WriteLine("posting WM_CLOSE to our window");
        WindowProbe.PostClose(ourWindow);

        // (0) No session has an invisible Explorer, so this window is Outlook's only one. Closing it is closing Outlook, and
        // the next call starts it again without a window.
        clock.WaitUntil(
            "the Explorer window we posted WM_CLOSE to has gone",
            () => WindowProbe.VisibleOutlookWindows().Count == 0,
            TimeSpan.FromSeconds(30));

        // Outlook says that it quits, by its event or by the end of its process, before it is gone from the list of
        // processes. Taken for one that stays, it would get the call that closes hidden Explorers, which finds it gone and
        // starts another Outlook. So first its word, then its end.
        bool quits = clock.TryWaitUntil(
            "Outlook to say that it quits, now that its last window is closed",
            () => !independentGateway.IsConnected,
            TimeSpan.FromSeconds(15)); // measured ~1-2 s
        if (quits)
        {
            clock.WaitUntil(
                "the OUTLOOK.EXE that said it quits to have ended",
                () => !LiveOutlookRestart.OutlookProcessIds().Any(closingOutlook.Contains),
                TimeSpan.FromSeconds(120));
        }

        bool survived = Process.GetProcessesByName("OUTLOOK").Length > 0;
        if (survived)
        {
            // Something keeps this Outlook up: the invisible Explorer of a draft, or that of another program. The hidden
            // ones are closed, because without that Outlook does not end.
            _output.WriteLine(
                "Outlook survived losing its last window and is headless again "
                + $"(session IsConnected={independentGateway.IsConnected}; "
                + $"Explorers before the close: {explorersBeforeClose?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "unreadable"})");
            int closedExplorers = clock.Step(
                "close the hidden Explorers so Outlook can exit",
                () => independentGateway.Run(s => ((OutlookComSession)s).TryCloseInvisibleExplorers()));
            _output.WriteLine($"closed {closedExplorers} invisible Explorer(s)");
        }
        else
        {
            // The close of its only window ended Outlook. Office LTSC 2024 raises Quit when a person closes the last visible
            // window, so the session has to know it from that event; an end of the process without it would be a crash. The
            // window has to have been the only Explorer, because a second one would be an invisible one that somebody made
            // at connect.
            string? gone = independentGateway.LastSessionGoneSignal;
            Assert.True(
                explorersBeforeClose == 1 && gone == OutlookComSession.GoneByQuitEvent,
                "Outlook's exit at its last window's close was not the user's quit of an unpinned Outlook "
                + $"(promoting session started Outlook={promoterStartedOutlook}, Explorers before the close="
                + (explorersBeforeClose?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "unreadable")
                + $", what ended the session={gone ?? "nothing"})");
            _output.WriteLine(
                "no session had made a pin, the window this test opened was Outlook's only one, and its close "
                + "ended Outlook through the quit event; the reattach below must bring it back headless");
        }

        // (1) The second gateway gets no calls, so only the watcher of Outlook's process can have ended its session.
        clock.WaitUntil(
            "the independent gateway released its held COM refs by itself (the watcher of Outlook's process)",
            () => !independentGateway.IsConnected,
            TimeSpan.FromSeconds(45));
        _output.WriteLine("independent gateway released its session (background watcher)");

        // (2) Outlook ends completely; that takes 1 to 2 s, and the limit is wide.
        clock.WaitUntil(
            "OUTLOOK.EXE has exited after losing its last window and its pin",
            () => Process.GetProcessesByName("OUTLOOK").Length == 0,
            TimeSpan.FromSeconds(120));
        _output.WriteLine("OUTLOOK.EXE exited cleanly");

        // (3) outlook_health never calls a session connected whose Outlook is gone, and then says nothing of a window.
        HealthOutcome after = clock.Step("health with Outlook stopped", service.Health);
        _output.WriteLine("health with Outlook stopped: " + _fixture.IndexTimes.TakeReport());
        lastHealth = Describe(after);
        Assert.False(after.Outlook.Running);
        Assert.False(after.Outlook.ComConnected, "comConnected calls a session connected whose Outlook is gone");
        Assert.Null(after.Outlook.Headless);

        // (3b) While Outlook is stopped and OutlookAI's setup runs, which holds the mutex that the test takes here, a search
        // is refused, says that OutlookAI is being updated, and does not start Outlook. The index alone cannot answer it,
        // because only Outlook can say how many mails the index should hold.
        using (var installerMutex = new System.Threading.Mutex(initiallyOwned: true, "OutlookAISetup", out bool createdNew))
        {
            try
            {
                if (!createdNew)
                {
                    // Only this step is left out; the test goes on with (4).
                    LivePopulationCoverage.StandAsideForAUser(
                        _fixture.Settings,
                        "a real OutlookAISetup mutex is already held (an add-in install or update is running)",
                        "the refused-search check (3b), which has to hold that mutex itself",
                        InstallerMutexOnAnUnattendedMachine,
                        _output.WriteLine);
                }
                else
                {
                    SearchRefusedException refused = clock.Step(
                        "search while the installer mutex is held",
                        () => Assert.Throws<SearchRefusedException>(() => service.Search(new SearchRequest
                        {
                            Query = "oaimcpDegradationProbe" + _fixture.RunMarker,
                            StoreId = hubStoreId,
                            Top = 5,
                            SnippetChars = 0,
                        })));

                    _output.WriteLine("search while the installer mutex is held: " + _fixture.IndexTimes.TakeReport());
                    Assert.Equal("outlookDoesNotAnswer", refused.Refusal.Reason);
                    Assert.Contains(OutlookComSession.BeingUpdatedMessage.TrimEnd('.'), refused.Message, StringComparison.Ordinal);
                    Assert.Empty(Process.GetProcessesByName("OUTLOOK"));
                    _output.WriteLine("proven: the search is refused with the reason, and Outlook is not started");
                }
            }
            finally
            {
                if (createdNew)
                {
                    installerMutex.ReleaseMutex();
                }
            }
        }

        // (4) The next call that needs Outlook starts it again, without a window. This is the step most likely to hang:
        // creating Outlook.Application starts OUTLOOK.EXE and has no time limit of its own.
        AccountsOutcome reattached = clock.Step("reattach: list_accounts must re-autostart Outlook", service.ListAccounts);
        Assert.True(reattached.Accounts.Count > 0);
        AssertTheColdStartSettled("the reattach");
        HealthOutcome healed = clock.Step("health after the reattach", service.Health);
        lastHealth = Describe(healed);
        Assert.True(healed.Outlook.Running);
        Assert.True(healed.Outlook.ComConnected);
        Assert.True(healed.Outlook.Headless == true, "Outlook has to start again without a window");
        AssertBothBlocksNameThisProcessAsTheStarter(healed, "the reattach");
        _output.WriteLine($"gateway reattached: Outlook re-autostarted headless ({clock.Spent})");
    }

    /// <summary>
    /// The start of Outlook that a step just made has to have waited until Outlook was 20 s old. On a test guest
    /// (<see cref="LiveMachineProfile.Portable"/>) Outlook also has to have come to rest within the time for a start,
    /// because no add-in keeps it busy there; a wait that ended otherwise is a fault. On the Exchange machine Outlook
    /// synchronizes real mailboxes as it starts, and may use all of that time.
    /// </summary>
    private void AssertTheColdStartSettled(string which)
    {
        OutlookConnectTrace? trace = OutlookComSession.LastConnectTrace;
        _output.WriteLine("cold start (" + which + "): " + (trace?.Describe() ?? "no connection trace in this process"));
        Assert.True(trace is { StartedOutlook: true }, which + ": the last connection in this process did not start Outlook");
        if (_fixture.Settings.MachineProfile == LiveMachineProfile.Portable)
        {
            Assert.Equal(OutlookStartPolicy.SettledCode, trace!.SettleOutcome);
        }

        Assert.True(
            trace!.AgeAtSettleMilliseconds >= OutlookStartPolicy.MinimumAgeMilliseconds,
            which + ": the settle wait ended before Outlook was " + OutlookStartPolicy.MinimumAgeMilliseconds + " ms old");
    }

    /// <summary>
    /// After this process started Outlook, both parts of outlook_health name OutlookAI as the one that did, and the list of
    /// sessions says it of this process. Here the server and the process that connects are one, so a row found by the
    /// server's id would pass too; T1 tests it with two.
    /// </summary>
    private void AssertBothBlocksNameThisProcessAsTheStarter(HealthOutcome health, string which)
    {
        OutlookStartHealthView? start = health.Outlook.Start;
        OutlookSessionsHealthView? sessions = health.Outlook.Sessions;
        int self = Environment.ProcessId;
        string rows = sessions == null
            ? "none"
            : string.Join(", ", sessions.Attached.Select(r => r.Pid.ToString(System.Globalization.CultureInfo.InvariantCulture) + (r.StartedOutlook ? " (started it)" : string.Empty)));
        _output.WriteLine($"who started Outlook ({which}): start.startedBy={start?.StartedBy ?? "none"}, "
            + $"sessions.startedByOutlookAI={sessions?.StartedByOutlookAI?.ToString() ?? "null"}, sessions attached: {rows}; this process {self}");
        Assert.Equal("outlookai", start?.StartedBy);
        Assert.True(sessions?.StartedByOutlookAI == true, which + ": the sessions block does not name OutlookAI as the starter");
        Assert.Contains(sessions!.Attached, r => r.Pid == self && r.StartedOutlook);
    }

    /// <summary>One answer of outlook_health, short enough for a failure's message.</summary>
    private static string Describe(HealthOutcome health)
    {
        return $"running={health.Outlook.Running} comConnected={health.Outlook.ComConnected} "
            + $"headless={health.Outlook.Headless?.ToString() ?? "null"}";
    }

    /// <summary>Every OUTLOOK.EXE by id and start time, for the log: another Outlook between two steps shows as another id.</summary>
    private static string DescribeOutlookProcesses()
    {
        Process[] processes = Process.GetProcessesByName("OUTLOOK");
        try
        {
            return "OUTLOOK.EXE " + (processes.Length == 0
                ? "none"
                : string.Join(", ", processes.Select(p =>
                {
                    string started;
                    try
                    {
                        started = p.StartTime.ToString("HH:mm:ss.fff", System.Globalization.CultureInfo.InvariantCulture);
                    }
                    catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception)
                    {
                        started = "?";
                    }

                    return "pid " + p.Id.ToString(System.Globalization.CultureInfo.InvariantCulture) + " started " + started;
                })));
        }
        finally
        {
            foreach (Process p in processes)
            {
                p.Dispose();
            }
        }
    }

    /// <summary>What the session says of its invisible Explorer, for the log only.</summary>
    private static string DescribePin(ComGateway gateway)
    {
        try
        {
            return gateway.Run(s =>
            {
                OutlookComSession session = (OutlookComSession)s;
                return "pinned=" + session.ComposeSurfacePinned + " error=" + (session.ComposeSurfacePinError ?? "-")
                    + " pinReference=" + session.DescribeLifetimePin()
                    + " startedOutlook=" + session.StartedOutlook;
            });
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return "unreadable (" + ex.GetType().Name + ")";
        }
    }

    /// <summary>
    /// Why Outlook may not be ended with these items in the Outboxes, or null when they are known to be empty:
    /// <see cref="LiveOutlookRestart.OutboxRefusal"/>, which says why that fails on every machine.
    /// </summary>
    internal static string? OutboxRefusal(int outboxItems)
    {
        return LiveOutlookRestart.OutboxRefusal(outboxItems, "disconnect recovery");
    }

    /// <summary>
    /// The clock of the scenario, its limits, and what it says when one runs out.
    /// <para>
    /// A step gets the longer of two times: what the live tests give a mail to arrive
    /// (<see cref="LiveInboxArrival.DeadlineSeconds"/>), and one and a half times what the product gives one call to Outlook
    /// (<c>ComOperationBudgets.OperationDeadlineMs</c>). Every step here is such a call, and with less time the test would
    /// give up on one that the product still waits for.
    /// </para>
    /// <para>
    /// The scenario gets five steps. Its own waits can take nine minutes together, and beside them it ends and starts
    /// Outlook up to twice and asks it a few times.
    /// </para>
    /// <para>
    /// A step that runs out of time leaves its thread behind, inside a COM call that nothing in this process can end. The
    /// other choice is a run that hangs, and a sweep that never runs.
    /// </para>
    /// </summary>
    private sealed class ScenarioClock
    {
        private static readonly TimeSpan StepBudget = TimeSpan.FromSeconds(Math.Max(
            LiveInboxArrival.DeadlineSeconds,
            (int)(ComOperationBudgets.OperationDeadlineMs * 1.5 / 1000)));

        private static readonly TimeSpan ScenarioBudget = TimeSpan.FromSeconds(5 * StepBudget.TotalSeconds);

        private readonly Stopwatch _clock = Stopwatch.StartNew();
        private readonly ITestOutputHelper _output;
        private readonly Func<string> _observe;

        internal ScenarioClock(ITestOutputHelper output, Func<string> observe)
        {
            _output = output;
            _observe = observe;
        }

        /// <summary>The time spent, for the log.</summary>
        internal string Spent => $"{_clock.Elapsed.TotalSeconds:F0} s of the {ScenarioBudget.TotalSeconds:F0} s budget";

        private TimeSpan Remaining
        {
            get
            {
                TimeSpan left = ScenarioBudget - _clock.Elapsed;
                return left > TimeSpan.Zero ? left : TimeSpan.Zero;
            }
        }

        /// <summary>
        /// Runs one blocking call within a limit, and fails with its name when it does not come back. It runs on a pool
        /// thread, as the server's own calls do; the COM work goes to the session's own STA thread either way.
        /// </summary>
        internal T Step<T>(string what, Func<T> body)
        {
            TimeSpan budget = StepBudget < Remaining ? StepBudget : Remaining;
            _output.WriteLine($"[{_clock.Elapsed.TotalSeconds,5:F0}s] {what} (up to {budget.TotalSeconds:F0} s)");
            if (budget <= TimeSpan.Zero)
            {
                throw new TimeoutException(Expired(what, TimeSpan.Zero, "could not even be started - the scenario budget was already spent"));
            }

            Stopwatch step = Stopwatch.StartNew();
            Task<T> work = Task.Run(body);
            Task finished = Task.WhenAny(work, Task.Delay(budget)).GetAwaiter().GetResult();
            if (!ReferenceEquals(finished, work))
            {
                throw new TimeoutException(Expired(what, step.Elapsed, $"never returned (bound {budget.TotalSeconds:F0} s)"));
            }

            // Not Task.Wait, which would hide the message of a failed assertion in an AggregateException.
            return work.GetAwaiter().GetResult();
        }

        /// <summary>Polls until <paramref name="probe"/> is true, or fails naming the condition.</summary>
        internal void WaitUntil(string condition, Func<bool> probe, TimeSpan timeout)
        {
            if (!Poll(condition, probe, timeout, out TimeSpan budget, out TimeSpan waited))
            {
                throw new TimeoutException(
                    Expired(condition, waited, $"was still not true after {budget.TotalSeconds:F0} s"));
            }
        }

        /// <summary>The same wait for a condition that the test goes on without: it says whether it came true.</summary>
        internal bool TryWaitUntil(string condition, Func<bool> probe, TimeSpan timeout)
        {
            return Poll(condition, probe, timeout, out _, out _);
        }

        /// <summary>
        /// The wait itself. It gives back the limit that it used, because the time that remains has shrunk by what the wait
        /// took. A probe may read only Windows or a field of this process and never call COM, so that it cannot hang.
        /// </summary>
        private bool Poll(string condition, Func<bool> probe, TimeSpan timeout, out TimeSpan budget, out TimeSpan waited)
        {
            budget = timeout < Remaining ? timeout : Remaining;
            _output.WriteLine($"[{_clock.Elapsed.TotalSeconds,5:F0}s] waiting until {condition} (up to {budget.TotalSeconds:F0} s)");

            Stopwatch poll = Stopwatch.StartNew();
            while (poll.Elapsed < budget)
            {
                if (probe())
                {
                    waited = poll.Elapsed;
                    return true;
                }

                Thread.Sleep(500);
            }

            bool last = probe();
            waited = poll.Elapsed;
            return last;
        }

        /// <summary>What a failure says: what did not come, the time spent, and what was seen at that moment.</summary>
        private string Expired(string what, TimeSpan spent, string why)
        {
            string message =
                $"live disconnect scenario stalled waiting for: {what}. It {why}; "
                + $"{spent.TotalSeconds:F0} s spent here, {_clock.Elapsed.TotalSeconds:F0} s of the "
                + $"{ScenarioBudget.TotalSeconds:F0} s scenario budget. Observed: {_observe()}.";
            _output.WriteLine(message);
            return message;
        }
    }
}
