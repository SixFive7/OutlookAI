// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The one way for a live test to end Outlook and start it again.
/// <para>
/// Outlook is never killed: a stop that does not end it fails. Before anything that can end it, two counts are made,
/// whatever is on the screen. An open mail window stops it, because an unsent mail in it would be lost
/// (<see cref="LivePopulationCoverage.StandAsideForAUser"/>), and so does an Outbox that is not known to be empty
/// (<see cref="OutboxRefusal"/>). Then each of these steps is tried only when the one before did not end Outlook:
/// </para>
/// <list type="number">
/// <item>Close its visible windows with WM_CLOSE, as a user does, and only when nobody has touched the keyboard or the
/// mouse for <see cref="IdleSecondsBeforeClosing"/> seconds.</item>
/// <item>Close its Explorers once none is visible. A hidden Explorer keeps Outlook running after its last window is
/// closed.</item>
/// <item>For an Outlook without a window that a client still holds, such as a <c>MailService</c> of a test: show one
/// Explorer on the test mailbox and close it like the first. Closing the last window ends Outlook while clients hold
/// it, and <c>Application.Quit()</c> waits until they let go (both seen with Office LTSC 2024).</item>
/// <item><c>Application.Quit()</c> from a client that holds nothing but the Application object and lets go of it at
/// once.</item>
/// </list>
/// <para>
/// A start opens Outlook as <c>Testbed/guest/Start-OutlookUnelevated.ps1</c> does: on the default profile, with its
/// window and without administrator rights. It is done when the window shows and Outlook answers.
/// </para>
/// </summary>
public static class LiveOutlookRestart
{
    /// <summary>How long the last step of a stop may take before the stop fails.</summary>
    internal static readonly TimeSpan StopBudget = TimeSpan.FromSeconds(120);

    /// <summary>How long one step may take to end Outlook before the next one is tried.</summary>
    internal static readonly TimeSpan RungBudget = TimeSpan.FromSeconds(30);

    /// <summary>The pause after Outlook has gone, so that no start meets one that is still ending.</summary>
    internal const int SettleAfterExitMs = 5000;

    /// <summary>How long one COM step of a stop may take before it fails and names the step.</summary>
    internal static readonly TimeSpan StepBudget = TimeSpan.FromMinutes(3);

    /// <summary>How long a start waits for Outlook's window unless the caller gives a time of its own.</summary>
    internal static readonly TimeSpan DefaultWindowBudget = TimeSpan.FromMinutes(3);

    /// <summary>RPC_S_SERVER_UNAVAILABLE as an HRESULT: Outlook is gone or going.</summary>
    private const int RpcServerUnavailable = unchecked((int)0x800706BA);

    /// <summary>RPC_E_DISCONNECTED: the object has lost its Outlook.</summary>
    private const int RpcDisconnected = unchecked((int)0x80010108);

    /// <summary>
    /// Seconds without keyboard or mouse input before a window may be closed or shown. With less, somebody may be at
    /// the machine, and it is their Outlook.
    /// </summary>
    internal const double IdleSecondsBeforeClosing = 180;

    /// <summary>What it means on a test machine when a stop finds recent input.</summary>
    internal const string RecentInputOnAnUnattendedMachine =
        "The input that the suite sends itself is left out, so on a test guest recent keyboard or mouse input means a person, "
        + "or a console session left connected, was using the guest during the run - which the live tier assumes never "
        + "happens. Disconnect from the guest's console and re-run.";

    /// <summary>What it means on a test machine when a stop finds an open mail window.</summary>
    internal const string OpenInspectorOnAnUnattendedMachine =
        "Nobody composes mail on a test guest, so an open Inspector is one an earlier test or step left open - and "
        + "making Outlook exit would throw away whatever it holds. Find what opened it before re-running.";

    /// <summary>
    /// Runs <paramref name="work"/> on its own thread and gives up after <paramref name="budget"/>, naming
    /// <paramref name="what"/>. A step that fails throws its own failure. <c>Task.Wait</c> would wrap it in an
    /// <see cref="AggregateException"/>, and then no catch around a step would recognize it.
    /// </summary>
    internal static T Bounded<T>(string what, TimeSpan budget, Func<T> work)
    {
        Task<T> task = Task.Run(work);
        if (!ReferenceEquals(Task.WhenAny(task, Task.Delay(budget)).GetAwaiter().GetResult(), task))
        {
            throw new TimeoutException(what + " did not finish within " + budget.TotalSeconds.ToString("0", CultureInfo.InvariantCulture)
                + " s - Outlook is probably wedged; nothing was killed.");
        }

        return task.GetAwaiter().GetResult();
    }

    /// <summary>The OUTLOOK.EXE processes now running.</summary>
    internal static int OutlookProcessCount()
    {
        return OutlookProcessIds().Count;
    }

    /// <summary>
    /// The ids of the OUTLOOK.EXE processes in this Windows session, lowest first: the product's own rule for which
    /// Outlook is this user's (<see cref="OutlookProcesses"/>).
    /// </summary>
    internal static IReadOnlyList<int> OutlookProcessIds()
    {
        Process[] processes = OutlookProcesses.InThisSession();
        List<int> ids = new(processes.Length);
        foreach (Process p in processes)
        {
            ids.Add(p.Id);
            p.Dispose();
        }

        ids.Sort();
        return ids;
    }

    /// <summary>Waits until no OUTLOOK.EXE runs; true when that happened within <paramref name="timeout"/>.</summary>
    internal static bool WaitForNoOutlook(TimeSpan timeout)
    {
        LiveWaitBudget wait = LiveWaitBudget.Of(timeout);
        while (wait.HasTimeLeft)
        {
            if (OutlookProcessCount() == 0)
            {
                return true;
            }

            Thread.Sleep(200);
        }

        return OutlookProcessCount() == 0;
    }

    /// <summary>
    /// After a window was closed as a person closes it: true when none shows any more and Outlook ended with the last
    /// one. Office LTSC 2024 ends an Outlook that way though OutlookAI holds it. It then pauses, so that the next call
    /// starts a new Outlook and does not meet the one that is going. False at once while a window of Outlook still
    /// shows.
    /// </summary>
    internal static bool EndedWithItsLastWindow()
    {
        bool ended = WindowProbe.VisibleOutlookWindows().Count == 0 && WaitForNoOutlook(TimeSpan.FromSeconds(30));
        if (ended)
        {
            Thread.Sleep(SettleAfterExitMs);
        }

        return ended;
    }

    /// <summary>
    /// Ends Outlook in the steps of the class, or fails and says why it could not. True once no OUTLOOK.EXE runs. False
    /// only when it stood aside for a person at the keyboard, and then nothing was closed; that happens on a Production
    /// profile alone, and every other profile fails there (<see cref="LivePopulationCoverage.StandAsideForAUser"/>).
    /// </summary>
    /// <param name="settings">The run's settings: the machine's profile, and the test mailbox that the third step
    /// shows.</param>
    /// <param name="scenario">What ends Outlook, as a stop names what did not run.</param>
    /// <param name="log">Where each step is reported.</param>
    internal static bool Stop(LiveTestSettings settings, string scenario, Action<string> log)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentException.ThrowIfNullOrWhiteSpace(scenario);
        ArgumentNullException.ThrowIfNull(log);

        // One that is ending by itself gets a moment, so that nothing below connects to it or starts a new Outlook on
        // top of it. After it ended there is the same pause as after any step: a start less than a second after an exit
        // was once followed by a crash of Outlook.
        bool wasRunning = OutlookProcessCount() > 0;
        if (WaitForNoOutlook(TimeSpan.FromSeconds(5)))
        {
            if (wasRunning)
            {
                log("stop: OUTLOOK.EXE ended by itself");
                Thread.Sleep(SettleAfterExitMs);
            }

            return true;
        }

        // The two counts first, whatever is on the screen, because every step below ends Outlook. When Outlook ended by
        // itself meanwhile, the count fails: it found none, or the one it found went while the connection waited for it
        // to settle. Then there is nothing left to protect.
        int inspectors;
        int outbox;
        try
        {
            (inspectors, outbox) = ReadSafetyCounts();
        }
        catch (InvalidOperationException ex)
        {
            if (!WaitForNoOutlook(RungBudget))
            {
                throw;
            }

            log("stop: Outlook ended by itself while its safety counts were read (" + ex.Message + ")");
            Thread.Sleep(SettleAfterExitMs);
            return true;
        }

        log("stop: safety counts read - " + inspectors.ToString(CultureInfo.InvariantCulture) + " Inspector(s), "
            + outbox.ToString(CultureInfo.InvariantCulture) + " item(s) in the Outboxes");
        if (inspectors != 0)
        {
            LivePopulationCoverage.StandAsideForAUser(
                settings,
                inspectors.ToString(CultureInfo.InvariantCulture) + " Inspector window(s) are open (possibly an unsent compose)",
                scenario,
                OpenInspectorOnAnUnattendedMachine,
                log);
            return false;
        }

        string? outboxRefusal = OutboxRefusal(outbox, scenario);
        if (outboxRefusal != null)
        {
            throw new InvalidOperationException(outboxRefusal);
        }

        // 1. Its visible windows, closed as a user closes them.
        IReadOnlyList<IntPtr> visible = WindowProbe.VisibleOutlookWindows();
        if (visible.Count > 0)
        {
            if (!NobodyAtTheKeyboard(settings, "Outlook windows are open", scenario, log))
            {
                return false;
            }

            log("stop: WM_CLOSE to " + visible.Count.ToString(CultureInfo.InvariantCulture) + " visible window(s)");
            foreach (IntPtr window in visible)
            {
                WindowProbe.PostClose(window);
            }

            if (Ended(RungBudget, "WM_CLOSE to its " + visible.Count.ToString(CultureInfo.InvariantCulture) + " visible window(s)", log))
            {
                return true;
            }
        }

        if (WindowProbe.VisibleOutlookWindows().Count == 0)
        {
            // 2. Its hidden Explorers, once nothing is on the screen.
            log("stop: closing hidden Explorers");
            int closed = CloseHiddenExplorers(log);
            if (closed > 0 && Ended(RungBudget, "its " + closed.ToString(CultureInfo.InvariantCulture) + " hidden Explorer(s) were closed", log))
            {
                return true;
            }

            // 3. No window, and a client still holds it: show one Explorer and close that.
            if (OutlookProcessCount() > 0)
            {
                if (!NobodyAtTheKeyboard(settings, "Outlook is to show a window so that it can be closed", scenario, log))
                {
                    return false;
                }

                if (ShowOneExplorer(settings, scenario, log) is IntPtr shown)
                {
                    log("stop: WM_CLOSE to the one Explorer shown on the hub");
                    WindowProbe.PostClose(shown);
                    if (Ended(RungBudget, "WM_CLOSE to the one Explorer shown on the hub", log))
                    {
                        return true;
                    }
                }
            }
        }

        // 4. Quit from a client that holds nothing else.
        log("stop: Application.Quit() from a client holding nothing else");
        QuitFromAnEmptyClient();
        if (!Ended(StopBudget, "Application.Quit()", log))
        {
            throw new InvalidOperationException(
                scenario + ": Outlook did not end after WM_CLOSE to its windows, closing its Explorers, closing one Explorer "
                + "shown for it and Application.Quit() - it was NOT killed, and nothing that needs it ended can go on. It shows: "
                + string.Join(" / ", Q149Native.DescribeVisibleOutlookWindows()));
        }

        return true;
    }

    /// <summary>
    /// Starts Outlook as a user does, on the default profile and with its main window, and waits until that window
    /// shows and Outlook answers. Refuses while an OUTLOOK.EXE still runs: a second start would only hand its window to
    /// that one.
    /// </summary>
    /// <param name="scenario">What starts Outlook, for the failure messages.</param>
    /// <param name="log">Where the start is reported.</param>
    /// <param name="windowBudget">How long the window may take; <see cref="DefaultWindowBudget"/> when null.</param>
    /// <param name="coldStart">Told when OUTLOOK.EXE was started, when its window showed and when it first
    /// answered.</param>
    internal static void StartWindowed(string scenario, Action<string> log, TimeSpan? windowBudget = null, Q180ColdStartWatch? coldStart = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(scenario);
        ArgumentNullException.ThrowIfNull(log);
        if (OutlookProcessCount() > 0)
        {
            throw new InvalidOperationException(scenario + ": OUTLOOK.EXE still runs, so it is not started again - stop it first (LiveOutlookRestart.Stop).");
        }

        // Through the shell. A child that the test host creates itself inherits its handles, the output pipe of the
        // test run among them, and an Outlook that is left running then keeps that pipe open after the last test: the
        // run never ends until its time limit. And in Outlook's own folder. A start that names no folder runs in the
        // test host's current folder, which is under the guest's src, and Windows renames no folder that is some
        // process's current one: the next run could not put its files in place.
        string exe = OutlookExePath(scenario);
        ProcessStartInfo start = new(exe) { UseShellExecute = true, WorkingDirectory = StartFolder(exe) };
        string? profile = DefaultProfileName();
        if (!string.IsNullOrWhiteSpace(profile))
        {
            // The profile is named, so that Outlook does not ask for one.
            start.Arguments = "/profile " + QuotedArgument(profile!);
        }

        coldStart?.Milestone("startRequested");
        using (Process? started = Process.Start(start))
        {
            log("start: OUTLOOK.EXE started with its window (pid " + (started?.Id.ToString(CultureInfo.InvariantCulture) ?? "?") + ")");
        }

        TimeSpan budget = windowBudget ?? DefaultWindowBudget;
        LiveWaitBudget wait = LiveWaitBudget.Of(budget);
        while (wait.HasTimeLeft && WindowProbe.VisibleOutlookWindows().Count == 0)
        {
            Thread.Sleep(coldStart == null ? 500 : 100);
        }

        string waited = budget.TotalSeconds % 60 == 0
            ? (budget.TotalSeconds / 60).ToString("0", CultureInfo.InvariantCulture) + " minutes"
            : budget.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s";
        if (WindowProbe.VisibleOutlookWindows().Count == 0)
        {
            coldStart?.Hang("no window within " + waited);
            throw new InvalidOperationException(scenario + ": OUTLOOK.EXE started but showed no window within " + waited + ".");
        }

        coldStart?.Milestone("windowShown");
        log("start: Outlook's window is up after " + wait.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s");

        // The window shows before the mailboxes are open. Reading the counts proves that Outlook answers.
        _ = ReadSafetyCounts();
        coldStart?.Ready();

        // From here on a crash of this Outlook is noticed. After the last measured moment of the start, so that it
        // costs that measurement nothing.
        LiveOutlookCrashWatch.Observe();
        Thread.Sleep(3000);
    }

    /// <summary>
    /// Leaves Outlook running with its window: as it is when it shows one, or else ended and started again, because an
    /// Outlook that got a window later is not the same as one that was started with it. False when the stop stood aside
    /// for a person at the keyboard; then nothing was ended.
    /// </summary>
    internal static bool EnsureWindowed(
        LiveTestSettings settings, string scenario, Action<string> log, TimeSpan? windowBudget = null, Q180ColdStartWatch? coldStart = null)
    {
        if (OutlookProcessCount() > 0 && WindowProbe.VisibleOutlookWindows().Count > 0)
        {
            coldStart?.Milestone("alreadyWindowed");
            return true;
        }

        if (!Stop(settings, scenario, log))
        {
            return false;
        }

        StartWindowed(scenario, log, windowBudget, coldStart);
        return true;
    }

    /// <summary>
    /// Outlook running without a window, started by the product's own first call when none runs, as an agent's first
    /// question starts it. Call it after <see cref="Stop"/>. Fails when Outlook shows a window.
    /// </summary>
    internal static void StartWithNoWindow(MailService service, string step, Action<string> log)
    {
        ArgumentNullException.ThrowIfNull(service);
        ArgumentNullException.ThrowIfNull(log);
        bool wasRunning = OutlookProcessCount() > 0;
        Assert.True(service.ListAccounts().Accounts.Count > 0, "the product reached no account");
        IReadOnlyList<IntPtr> visible = WindowProbe.VisibleOutlookWindows();
        log(step + ": " + (wasRunning ? "it was running" : "OutlookAI started it") + ", " + visible.Count.ToString(CultureInfo.InvariantCulture) + " window(s) shown");
        Assert.True(visible.Count == 0, step + ": Outlook shows a window, so nothing here is about an Outlook with none");
    }

    /// <summary>
    /// Ends Outlook (<see cref="Stop"/>) and starts a new one with its window (<see cref="StartWindowed"/>), as a
    /// person's restart does. Null when the stop stood aside for a person at the keyboard; then nothing was ended.
    /// </summary>
    internal static OutlookRestart? Restart(LiveTestSettings settings, string scenario, Action<string> log, TimeSpan? windowBudget = null)
    {
        IReadOnlyList<int> before = OutlookProcessIds();
        if (!Stop(settings, scenario, log))
        {
            return null;
        }

        StartWindowed(scenario, log, windowBudget);
        OutlookRestart restart = new(before, OutlookProcessIds());
        log("restart: " + restart.Describe());
        return restart;
    }

    /// <summary>How many mail windows are open and how many items all Outboxes hold, read through a short session that
    /// makes no hidden Explorer.</summary>
    internal static (int Inspectors, int Outbox) ReadSafetyCounts()
    {
        return Bounded("the safety counts", StepBudget, () =>
        {
            using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: false, onOutlookGone: null, lifetimePin: false);
            return (session.GetOpenInspectors().Count, session.CountOutboxItems());
        });
    }

    /// <summary>
    /// Why Outlook may not be ended when its Outboxes are not known to be empty, or null when they are.
    /// <para>
    /// This fails on every machine profile; it is never a skip or a <c>PROVED NOTHING:</c>. A machine can lack mail of
    /// some kind, but every machine can have an empty Outbox. On a test machine only a test puts mail there, so what
    /// stands in it was left behind, and a skip would hide that in every run. A count that could not be read (-1)
    /// counts as unsafe.
    /// </para>
    /// <para>
    /// It gives a count and never a subject: on a working profile the Outbox holds somebody's own unsent mail.
    /// </para>
    /// </summary>
    /// <param name="outboxItems">Items in every Outbox of the profile, or -1 when they could not be counted.</param>
    /// <param name="provedNothingAbout">What was not tested because of it, such as "disconnect recovery".</param>
    internal static string? OutboxRefusal(int outboxItems, string provedNothingAbout)
    {
        if (outboxItems == 0)
        {
            return null;
        }

        string found = outboxItems < 0
            ? "The Outbox item count could not be read, so an empty Outbox cannot be told from a full one"
            : "The profile's Outbox holds " + outboxItems.ToString(CultureInfo.InvariantCulture) + " item(s)";
        return found + ". This test closes Outlook, which is forbidden while anything may be queued to go out, "
            + "so it closed nothing and proved nothing about " + provedNothingAbout + ". That fails on every machine "
            + "profile instead of skipping. On a test guest nothing but a test ever queues mail, so this is residue "
            + "the zero-artifact rule forbids - a send the local sink never delivered, an earlier run's leftovers or a "
            + "corpus build's strays; LiveMailSink.EnsureOutboxDrained refuses a whole run for the same state. On a working "
            + "profile it may be your own unsent mail: send or clear it, then re-run.";
    }

    /// <summary>
    /// One argument for the command line, in double quotes, so that a name with a space stays one argument. A name with
    /// a double quote in it cannot be passed that way and is refused.
    /// </summary>
    internal static string QuotedArgument(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        if (value.Contains('"', StringComparison.Ordinal))
        {
            throw new InvalidOperationException("A profile name holding a double quote cannot be passed to OUTLOOK.EXE on its command line.");
        }

        return "\"" + value + "\"";
    }

    /// <summary>The profile that Outlook opens by default (DefaultProfile under HKCU
    /// Software\Microsoft\Office\16.0\Outlook), or null.</summary>
    internal static string? DefaultProfileName()
    {
        using RegistryKey? key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Outlook");
        return key?.GetValue("DefaultProfile") as string;
    }

    /// <summary>The path of OUTLOOK.EXE by App Paths, or else Office's usual place.</summary>
    internal static string OutlookExePath(string scenario)
    {
        foreach (RegistryKey root in new[] { Registry.CurrentUser, Registry.LocalMachine })
        {
            using RegistryKey? key = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE");
            if (key?.GetValue(null) is string path && File.Exists(path))
            {
                return path;
            }
        }

        const string Default = @"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE";
        return File.Exists(Default)
            ? Default
            : throw new InvalidOperationException(scenario + ": OUTLOOK.EXE was not found under App Paths or at its default location.");
    }

    /// <summary>
    /// The folder that <see cref="StartWindowed"/> starts Outlook in: the one OUTLOOK.EXE is in. A path that is not
    /// complete is refused, because it would be read from the test host's current folder, the one that Outlook must not
    /// run in.
    /// </summary>
    internal static string StartFolder(string exe)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(exe);
        if (!Path.IsPathFullyQualified(exe))
        {
            throw new InvalidOperationException("OUTLOOK.EXE's path is not fully qualified, so it names no folder of its own: " + exe);
        }

        return Path.GetDirectoryName(exe)
            ?? throw new InvalidOperationException("OUTLOOK.EXE's path names no folder: " + exe);
    }

    /// <summary>
    /// For a test that let another program click, as <see cref="LiveAccountSettings.WhatOutlookShows"/> does: Windows counts
    /// that as a person's input, so this waits until nothing was typed or clicked for as long as
    /// <see cref="NobodyAtTheKeyboard"/> asks. What a test sends through <see cref="TestInput"/> needs no wait.
    /// </summary>
    internal static void WaitUntilNobodyIsAtTheKeyboard()
    {
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(600);
        while (WindowProbe.UserIdleSeconds() < IdleSecondsBeforeClosing + 2)
        {
            Assert.True(wait.HasTimeLeft, "the desktop kept receiving input");
            Thread.Sleep(5_000);
        }
    }

    /// <summary>
    /// Whether a window may be closed or shown now: true when no person has touched the keyboard or the mouse for
    /// <see cref="IdleSecondsBeforeClosing"/> seconds. If not, every profile but Production fails here; on Production
    /// it says so in one line, leaves Outlook alone and gives false.
    /// </summary>
    private static bool NobodyAtTheKeyboard(LiveTestSettings settings, string observed, string scenario, Action<string> log)
    {
        double idle = WindowProbe.PersonIdleSeconds();
        if (idle >= IdleSecondsBeforeClosing)
        {
            return true;
        }

        LivePopulationCoverage.StandAsideForAUser(
            settings,
            observed + " and the user was active " + idle.ToString("0", CultureInfo.InvariantCulture) + " s ago",
            scenario,
            RecentInputOnAnUnattendedMachine,
            log);
        return false;
    }

    /// <summary>Waits for Outlook to end after a step, and pauses when it did.</summary>
    private static bool Ended(TimeSpan budget, string after, Action<string> log)
    {
        if (!WaitForNoOutlook(budget))
        {
            return false;
        }

        log("stop: OUTLOOK.EXE ended after " + after);
        Thread.Sleep(SettleAfterExitMs);
        return true;
    }

    /// <summary>
    /// Closes every Explorer of an Outlook that shows none, by the product's own <c>TryCloseInvisibleExplorers</c>,
    /// which refuses while a window is visible. The session for it is short and makes no hidden Explorer itself. When
    /// the session dies meanwhile, Outlook was going already; that can come as an <c>ObjectDisposedException</c> as
    /// well as an RPC error.
    /// </summary>
    internal static int CloseHiddenExplorers(Action<string> log)
    {
        try
        {
            return Bounded("closing the hidden Explorers", StepBudget, () =>
            {
                using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: false, onOutlookGone: null, lifetimePin: false);
                return session.TryCloseInvisibleExplorers();
            });
        }
        catch (Exception ex) when (IsOutlookGoing(ex))
        {
            log("stop: the session died under the Explorer close (" + DescribeGone(ex) + ") - Outlook was already going");
            return 0;
        }
    }

    /// <summary>
    /// Shows one Explorer on the top of the test mailbox, as <c>goto_folder</c> does, from a short session that is gone
    /// before the window is closed. Returns the window, or null when none could be shown.
    /// </summary>
    private static IntPtr? ShowOneExplorer(LiveTestSettings settings, string scenario, Action<string> log)
    {
        IReadOnlyList<IntPtr> before = WindowProbe.VisibleOutlookWindows();
        string? refused;
        try
        {
            refused = Bounded(scenario + ": showing one Explorer on the hub", StepBudget, () =>
            {
                using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: false, onOutlookGone: null, lifetimePin: false);
                ComStoreDetail? hub = session.GetStoreDetails().FirstOrDefault(
                    d => string.Equals(d.DisplayName, settings.TestHubStoreDisplayName, StringComparison.OrdinalIgnoreCase));
                if (hub == null)
                {
                    return "the hub is not a store of the running profile";
                }

                ComExplorerState? state = session.TryGotoFolder(null, hub.StoreId, out string? error);
                return state == null ? (error ?? "the goto surface showed no Explorer") : null;
            });
        }
        catch (Exception ex) when (IsOutlookGoing(ex))
        {
            log("stop: the session died while showing an Explorer (" + DescribeGone(ex) + ") - Outlook was already going");
            return null;
        }

        if (refused != null)
        {
            log("stop: no Explorer could be shown on the hub - " + refused);
            return null;
        }

        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(15);
        while (wait.HasTimeLeft)
        {
            IntPtr shown = WindowProbe.VisibleOutlookWindows().FirstOrDefault(h => !before.Contains(h));
            if (shown != IntPtr.Zero)
            {
                return shown;
            }

            Thread.Sleep(250);
        }

        log("stop: the Explorer shown on the hub did not become visible within 15 s");
        return null;
    }

    /// <summary>
    /// Whether a call failed because its session's Outlook went away, in every form that <see cref="ComGateway"/>
    /// counts as that: a COM disconnect, or a session that was already disposed because Outlook ended.
    /// </summary>
    internal static bool IsSessionGone(Exception ex)
    {
        return ex is ObjectDisposedException
            || ex is InvalidComObjectException
            || (ex is COMException com && (com.HResult == RpcServerUnavailable || com.HResult == RpcDisconnected));
    }

    /// <summary>Such a failure for the log: the HRESULT of a COM disconnect, or else the type of the
    /// exception.</summary>
    internal static string DescribeGone(Exception ex)
    {
        return ex is COMException com ? "0x" + com.HResult.ToString("X8", CultureInfo.InvariantCulture) : ex.GetType().Name;
    }

    /// <summary>A step that failed because Outlook is going or has gone.</summary>
    private static bool IsOutlookGoing(Exception ex)
    {
        return IsSessionGone(ex) || (ex is InvalidOperationException && OutlookProcessCount() == 0);
    }

    private static void QuitFromAnEmptyClient()
    {
        // The client that calls Quit holds nothing but the Application object and lets go of it at once: Outlook stays
        // until every client has let go.
        Bounded<object?>("Application.Quit", StepBudget, () =>
        {
            Thread sta = new Thread(() =>
            {
                object? app = null;
                try
                {
                    Type type = Type.GetTypeFromProgID("Outlook.Application")!;
                    if (OutlookProcessCount() == 0)
                    {
                        return;
                    }

                    app = Activator.CreateInstance(type);
                    ((dynamic)app!).Quit();
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                }
                finally
                {
                    Q149Com.Release(app);
                }
            })
            {
                IsBackground = true,
                Name = "LiveOutlookRestart.Quit",
            };
            sta.SetApartmentState(ApartmentState.STA);
            sta.Start();
            sta.Join();
            return null;
        });
    }
}

/// <summary>
/// What a <see cref="LiveOutlookRestart.Restart"/> did, by the ids of the OUTLOOK.EXE processes.
/// </summary>
/// <param name="ProcessIdsBefore">The ids before the stop.</param>
/// <param name="ProcessIdsAfter">The ids after the start.</param>
internal sealed record OutlookRestart(IReadOnlyList<int> ProcessIdsBefore, IReadOnlyList<int> ProcessIdsAfter)
{
    /// <summary>True when an OUTLOOK.EXE runs and none of them ran before.</summary>
    public bool IsNewOutlook => ProcessIdsAfter.Count > 0 && !ProcessIdsAfter.Any(ProcessIdsBefore.Contains);

    public string Describe()
    {
        return "OUTLOOK.EXE before " + Ids(ProcessIdsBefore) + ", after " + Ids(ProcessIdsAfter)
            + (IsNewOutlook ? " - a new Outlook" : " - NOT a new Outlook");
    }

    private static string Ids(IReadOnlyList<int> ids)
    {
        return ids.Count == 0 ? "none" : "pid " + string.Join(", ", ids.Select(i => i.ToString(CultureInfo.InvariantCulture)));
    }
}

/// <summary>Outlook's visible windows (class rctrl_renwnd32), a WM_CLOSE to one, and how long nobody has typed or
/// clicked.</summary>
internal static class WindowProbe
{
    internal static IReadOnlyList<IntPtr> VisibleOutlookWindows()
    {
        HashSet<int> outlookPids = new(LiveOutlookRestart.OutlookProcessIds());

        List<IntPtr> result = new();
        if (outlookPids.Count == 0)
        {
            return result;
        }

        NativeWindows.EnumWindows((hwnd, _) =>
        {
            if (!NativeWindows.IsWindowVisible(hwnd))
            {
                return true;
            }

            NativeWindows.GetWindowThreadProcessId(hwnd, out uint pid);
            if (!outlookPids.Contains((int)pid))
            {
                return true;
            }

            StringBuilder className = new(64);
            _ = NativeWindows.GetClassNameW(hwnd, className, className.Capacity);
            if (string.Equals(className.ToString(), "rctrl_renwnd32", StringComparison.Ordinal))
            {
                result.Add(hwnd);
            }

            return true;
        }, IntPtr.Zero);
        return result;
    }

    internal static void PostClose(IntPtr hwnd)
    {
        const uint WmClose = 0x0010;
        _ = TestWin32.PostMessageW(hwnd, WmClose, IntPtr.Zero, IntPtr.Zero);
    }

    /// <summary>Seconds since the last keyboard or mouse input, whoever sent it. Windows goes by this too when it
    /// decides who may take the foreground.</summary>
    internal static double UserIdleSeconds() => SecondsSince(LastInputTick());

    /// <summary>Seconds since a person's last keyboard or mouse input: what the test run sent itself
    /// (<see cref="TestInput"/>) is left out.</summary>
    internal static double PersonIdleSeconds() => SecondsSince(TestInput.Own.LastOfAPerson(LastInputTick()));

    // Not knowing counts as somebody who was active just now.
    private static double SecondsSince(int? tick) => tick is int at ? (TestWin32.GetTickCount() - at) / 1000.0 : 0;

    /// <summary>The time of the last input, in Windows' tick count, or null when Windows does not say.</summary>
    internal static int? LastInputTick()
    {
        NativeMethods.LASTINPUTINFO info = new()
        {
            cbSize = (uint)Marshal.SizeOf<NativeMethods.LASTINPUTINFO>(),
        };
        return NativeMethods.GetLastInputInfo(ref info) ? (int)info.dwTime : null;
    }

    private static class NativeMethods
    {
        [StructLayout(LayoutKind.Sequential)]
        internal struct LASTINPUTINFO
        {
            internal uint cbSize;
            internal uint dwTime;
        }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);
    }
}
