using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Where the windows of the drafts OutlookAI makes open, measured (2026-12-21). The maintainer's report, on release
/// 3.1.0.325 and Outlook 2021: <i>"when I use OutlookAI to draft an email and the agent is done drafting. I can see it in
/// the taskbar, but the position is off-screen. So I always have to do right click move to get it back on screen."</i>
/// <para>
/// Each cell starts Outlook afresh - with its window as a person starts it, or not at all, so that the server starts it
/// with none - and drives a server over stdio through the calls an agent makes: this commit's server, or the released
/// one the runner stages with <c>-ReleasedServer</c>. After every call it reads each of Outlook's frames from outside
/// (<see cref="OutlookWindowReadings"/>): the rectangle, the monitor, the show state and the restored place, hidden
/// frames too, and the two places Outlook keeps in the registry for its next windows. Two flows, each in an Outlook of
/// its own:
/// </para>
/// <list type="bullet">
/// <item><b>shown</b> - the tools as an agent calls them, <c>display</c> left at its default: new_draft opens the draft,
/// each update_draft opens it again; then the person closes it, open_in_outlook opens it once more, and a second
/// new_draft follows;</item>
/// <item><b>unshown</b> - every call with <c>display</c> off, then open_in_outlook, then an update_draft that shows it.</item>
/// </list>
/// <para>
/// Every cell also does what the person does himself: a mail of his own opened in the same Outlook - in the unshown flow
/// before any draft has shown, so that it takes a window the drafts left hidden - and, the server gone and Outlook ended,
/// Outlook started again, its main window, and a mail opened there. That mail is opened by <c>Display()</c> from a client of
/// the test's own, the call Outlook opens a window by; nobody double-clicked. Both places Outlook keeps in the registry are
/// put back before each cell, so no cell starts from what another left.
/// </para>
/// <para>
/// The <c>WayBack</c> cells ask what a person can do about a draft that opened off the screen: its taskbar button clicked,
/// then Windows key + Left arrow, or Windows key + Shift + Left arrow; and where the draft opens the next time. The last
/// one asks whether an Outlook left open, minimized, keeps the drafts on the screen.
/// </para>
/// <para>
/// A measurement: it records and asserts only that it measured. The live tests that hold the product to it are in
/// <c>LiveDraftWindowPlaceTests</c>. Its writes are drafts in the hub, tagged, marked and in the run's allowlist from the
/// moment a tool returns them; every draft's own window is closed as a person closes it (WM_CLOSE).
/// </para>
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LiveWindowPlaceMeasurementTests
{
    /// <summary>The released server's exe on the test machine, set by the runner's <c>-ReleasedServer</c>.</summary>
    internal const string ReleasedServerVariable = "OUTLOOKAI_LIVE_RELEASED_SERVER";

    /// <summary>The release the runner staged, for the lines: a tag, never a path.</summary>
    internal const string ReleasedServerRefVariable = "OUTLOOKAI_LIVE_RELEASED_SERVER_REF";

    /// <summary>How long after a call the windows are watched before they are read: a place can land after the call returned.</summary>
    private const int WatchMs = 2_500;

    /// <summary><c>ShowWindow</c>: minimize the window.</summary>
    private const int SwMinimize = 6;

    /// <summary>What the checkpoint's Outlook kept for its next windows, read before the first cell.</summary>
    private static readonly Lazy<(byte[]? Message, byte[]? Main)> StoredAtTheStart = new(
        () => (OutlookWindowReadings.StoredPlace(OutlookWindowReadings.MessageWindow), OutlookWindowReadings.StoredPlace(OutlookWindowReadings.MainWindow)));

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;
    private string _cell = string.Empty;
    private string _server = string.Empty;
    private int _step;

    public LiveWindowPlaceMeasurementTests(LiveQ149Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private Q149Run Run => _fixture.Run;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ThisCommit_OutlookWithItsWindow_DraftsShown()
    {
        await Measure("WP-this-windowed-shown", released: false, windowed: true, shown: true);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ThisCommit_OutlookWithItsWindow_DraftsUnshown()
    {
        await Measure("WP-this-windowed-unshown", released: false, windowed: true, shown: false);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ThisCommit_OutlookWithNoWindow_DraftsShown()
    {
        await Measure("WP-this-windowless-shown", released: false, windowed: false, shown: true);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ThisCommit_OutlookWithNoWindow_DraftsUnshown()
    {
        await Measure("WP-this-windowless-unshown", released: false, windowed: false, shown: false);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task Released_OutlookWithItsWindow_DraftsShown()
    {
        await Measure("WP-released-windowed-shown", released: true, windowed: true, shown: true);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task Released_OutlookWithItsWindow_DraftsUnshown()
    {
        await Measure("WP-released-windowed-unshown", released: true, windowed: true, shown: false);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task Released_OutlookWithNoWindow_DraftsShown()
    {
        await Measure("WP-released-windowless-shown", released: true, windowed: false, shown: true);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task Released_OutlookWithNoWindow_DraftsUnshown()
    {
        await Measure("WP-released-windowless-unshown", released: true, windowed: false, shown: false);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ReleasedWayBack_OutlookWithNoWindow_WindowsAndLeft()
    {
        await MeasureTheWayBack("WP-way-back-windowless-win-left", windowed: false, "Windows key + Left arrow", TestInput.WindowsKey, TestInput.LeftArrow);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ReleasedWayBack_OutlookWithNoWindow_WindowsShiftAndLeft()
    {
        await MeasureTheWayBack(
            "WP-way-back-windowless-win-shift-left", windowed: false, "Windows key + Shift + Left arrow", TestInput.WindowsKey, TestInput.ShiftKey, TestInput.LeftArrow);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ReleasedWayBack_OutlookWithItsWindow_WindowsAndLeft()
    {
        await MeasureTheWayBack("WP-way-back-windowed-win-left", windowed: true, "Windows key + Left arrow", TestInput.WindowsKey, TestInput.LeftArrow);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ReleasedWayBack_OutlookLeftOpenMinimized()
    {
        const string cell = "WP-way-back-outlook-minimized";
        if (!TryStart(cell, released: true, out string? exe))
        {
            return;
        }

        StartOutlookAfresh(windowed: true);
        foreach (IntPtr window in WindowProbe.VisibleOutlookWindows())
        {
            _ = NativeWindows.ShowWindow(window, SwMinimize);
        }

        Thread.Sleep(1_500);
        Observe("baseline: Outlook's window open, minimized", new HashSet<IntPtr>(), events: null, tool: null);
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(15), outlookReachingTools: McpStdioClient.OutlookReachingToolsAllowed, exePath: exe);
        string draft = await NewDraft(client, "first", display: true);
        await UpdateDraft(client, draft, "second text", display: true);
        await UpdateDraft(client, draft, "third text", display: true);
        ThePersonClosesTheDrafts();
        await Call("open_in_outlook", client, "open_in_outlook", new { id = draft });
        ThePersonClosesTheDrafts();
        await UpdateDraft(client, draft, "text after its window was closed", display: true);
        ThePersonClosesTheDrafts();
        _ = await NewDraft(client, "another", display: true);
        ThePersonClosesTheDrafts();
    }

    /// <summary>
    /// A draft the released server opened off the screen, brought back the way a person can: another program in front, the
    /// draft's taskbar button clicked, the keys pressed. Then where the draft opens the next time: revised while its window
    /// is open, opened again after the person closed it, and the next new draft.
    /// </summary>
    private async Task MeasureTheWayBack(string cell, bool windowed, string keysName, params ushort[] keys)
    {
        if (!TryStart(cell, released: true, out string? exe))
        {
            return;
        }

        StartOutlookAfresh(windowed);
        Observe("baseline", new HashSet<IntPtr>(), events: null, tool: null);
        await using (McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(15), outlookReachingTools: McpStdioClient.OutlookReachingToolsAllowed, exePath: exe))
        {
            string draft;
            if (windowed)
            {
                // Outlook with its window: a draft opens off the screen once it was revised while no window showed it.
                draft = await NewDraft(client, "first", display: false);
                await UpdateDraft(client, draft, "second text", display: false);
                await UpdateDraft(client, draft, "third text", display: true);
            }
            else
            {
                draft = await NewDraft(client, "first", display: true);
            }

            OutlookWindowReadings.Frame lost = OutlookWindowReadings.Take(Run.Marker).Single(f => f.Visible && f.Tagged);
            Assert.True(lost.Monitor == 0, "the draft did not open off the screen, so there is nothing to bring back: " + lost.Describe());
            ThePersonBringsItBack(windowed, keysName, keys);

            await UpdateDraft(client, draft, "text the agent changed next, the window still open", display: true);
            ThePersonClosesTheDrafts();
            await Call("open_in_outlook", client, "open_in_outlook", new { id = draft });
            ThePersonClosesTheDrafts();
            _ = await NewDraft(client, "another", display: true);
            ThePersonClosesTheDrafts();
        }

        WaitUntilNobodyIsAtTheKeyboard();
        Assert.True(_step > 8, "the cell ended early, after " + _step.ToString(CultureInfo.InvariantCulture) + " steps");
    }

    private void ThePersonBringsItBack(bool windowed, string keysName, ushort[] keys)
    {
        IntPtr draft = OutlookWindowReadings.Take(Run.Marker).Single(f => f.Visible && f.Tagged).Handle;
        using Q149ForegroundHolder desk = new();
        Observe("another program in front: " + desk.TakeForeground().ToString(), new HashSet<IntPtr>(), events: null, tool: null);

        // One window: a click on the button takes the person to it. Two, and the button offers both; picking the draft's is
        // what the holder, which has the foreground and so may hand it on, does here.
        string? refused = windowed ? "not clicked: the button stands for two windows" : OutlookTaskbarButton.Click();
        Thread.Sleep(1_500);
        if (TestWin32.GetForegroundWindow() != draft)
        {
            Observe("the click left another window in front (" + (refused ?? "clicked") + ")", new HashSet<IntPtr>(), events: null, tool: null);
            _ = TestWin32.SetForegroundWindow(draft);
            Thread.Sleep(1_000);
        }

        Observe("the draft's taskbar button picked (" + (refused ?? "clicked") + ")", new HashSet<IntPtr>(), events: null, tool: null);
        Assert.Equal(draft, TestWin32.GetForegroundWindow());
        Assert.True(TestInput.Press(keys), "Windows did not take the keys");
        Thread.Sleep(2_000);
        Observe(keysName, new HashSet<IntPtr>(), events: null, tool: null);

        // Windows offers the other windows for the other half of the screen; Escape puts the offer away.
        _ = TestInput.Press(TestInput.EscapeKey);
        Thread.Sleep(1_000);
        Observe("and Escape", new HashSet<IntPtr>(), events: null, tool: null);
    }

    /// <summary>Waits until the desktop has had no input for as long as the shared stop asks before it closes a window.</summary>
    private void WaitUntilNobodyIsAtTheKeyboard()
    {
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(600);
        while (WindowProbe.UserIdleSeconds() < LiveOutlookRestart.IdleSecondsBeforeClosing + 2)
        {
            Assert.True(wait.HasTimeLeft, "the desktop kept receiving input");
            Thread.Sleep(5_000);
        }
    }

    /// <summary>Whether the cell runs, its lines' names, and the released server's exe when it drives that one.</summary>
    private bool TryStart(string cell, bool released, out string? exe)
    {
        exe = null;
        if (!_fixture.Begin(_output))
        {
            return false;
        }

        _cell = cell;
        _step = 0;
        _server = "this commit";
        if (released)
        {
            exe = Environment.GetEnvironmentVariable(ReleasedServerVariable);
            if (string.IsNullOrWhiteSpace(exe))
            {
                Run.Log("NOT RUN: no released server on this machine - Invoke-LiveTierOnGuest.ps1 -ReleasedServer <tag> stages one (" + cell + ").");
                return false;
            }

            _server = Environment.GetEnvironmentVariable(ReleasedServerRefVariable) ?? "released";
        }

        return true;
    }

    /// <summary>Outlook ended, the places it keeps for its next windows as the checkpoint had them, and - when asked - Outlook started with its window.</summary>
    private void StartOutlookAfresh(bool windowed)
    {
        _ = StoredAtTheStart.Value;
        _fixture.ReleaseService();
        LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        OutlookWindowReadings.PutStoredPlaceBack(OutlookWindowReadings.MessageWindow, StoredAtTheStart.Value.Message);
        OutlookWindowReadings.PutStoredPlaceBack(OutlookWindowReadings.MainWindow, StoredAtTheStart.Value.Main);
        if (windowed)
        {
            LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
        }
    }

    private async Task Measure(string cell, bool released, bool windowed, bool shown)
    {
        if (!TryStart(cell, released, out string? exe))
        {
            return;
        }

        StartOutlookAfresh(windowed);
        Observe("baseline", new HashSet<IntPtr>(), events: null, tool: null);
        await using (McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(15), outlookReachingTools: McpStdioClient.OutlookReachingToolsAllowed, exePath: exe))
        {
            if (!released)
            {
                // The release before the writing rules has no such gate, and nothing to spend on it.
                await client.PrimeWritingRulesGateAsync();
            }

            if (!windowed)
            {
                // Outlook up before the first draft, as an agent's first question leaves it - and with it the window watch.
                await Call("list_accounts, which starts Outlook", client, "list_accounts", new { });
            }

            if (shown)
            {
                string first = await NewDraft(client, "first", display: true);
                await UpdateDraft(client, first, "second text", display: true);
                await UpdateDraft(client, first, "third text", display: true);
                ThePersonClosesTheDrafts();
                await Call("open_in_outlook", client, "open_in_outlook", new { id = first });
                ThePersonClosesTheDrafts();
                _ = await NewDraft(client, "another", display: true);
                ThePersonClosesTheDrafts();
            }
            else
            {
                string draft = await NewDraft(client, "first", display: false);
                await UpdateDraft(client, draft, "second text", display: false);
                await UpdateDraft(client, draft, "third text", display: false);

                // Before any draft has shown: closing the only window there is ends an Outlook that has no window of its own.
                ThePersonOpensAMail("a mail of the person's own, after the drafts nobody saw", leaveOpen: true);
                await Call("open_in_outlook", client, "open_in_outlook", new { id = draft });
                ThePersonClosesTheDrafts();
                await UpdateDraft(client, draft, "fourth text", display: true);
                ThePersonClosesTheDrafts();
            }

            ThePersonOpensAMail("a mail of the person's own, the server still there");
            Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(60)), "the server did not leave when its stdin closed");
        }

        Thread.Sleep(5_000);
        Observe("the server gone", new HashSet<IntPtr>(), events: null, tool: null);
        LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        Observe("Outlook ended", new HashSet<IntPtr>(), events: null, tool: null);
        LiveOutlookRestart.StartWindowed(LiveComposeProbe.Scenario, Run.Log);
        Observe("the person starts Outlook", new HashSet<IntPtr>(), events: null, tool: null);
        ThePersonOpensAMail("a mail of the person's own, in the new Outlook");
        Assert.True(_step > 8, "the cell ended early, after " + _step.ToString(CultureInfo.InvariantCulture) + " steps");
    }

    private async Task<string> NewDraft(McpStdioClient client, string label, bool display)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "new_draft");
        JsonElement made = await Call("new_draft " + (display ? "shown" : "unshown"), client, "new_draft", new
        {
            account = Run.HubAddress,
            to = Run.HubAddress,
            subject = Run.TaggedSubject(label),
            body = "The first text.",
            display,
        });
        string entryId = made.TryGetProperty("entryId", out JsonElement id) ? id.GetString() ?? string.Empty : string.Empty;
        Run.Allow(entryId);
        Assert.True(entryId.Length > 0, "new_draft returned no draft: " + Brief(made));
        return entryId;
    }

    private async Task UpdateDraft(McpStdioClient client, string entryId, string text, bool display)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "update_draft");
        JsonElement updated = await Call("update_draft " + (display ? "shown" : "unshown"), client, "update_draft", new { id = entryId, body = "The " + text + ".", display });
        Assert.True(updated.TryGetProperty("entryId", out _), "update_draft did not revise the draft: " + Brief(updated));
    }

    /// <summary>One tool call, and Outlook's frames from before it to <see cref="WatchMs"/> after it returned.</summary>
    private async Task<JsonElement> Call(string step, McpStdioClient client, string tool, object arguments)
    {
        HashSet<IntPtr> known = OutlookWindowReadings.Take(Run.Marker).Select(f => f.Handle).ToHashSet();
        IReadOnlyList<int> pids = LiveOutlookRestart.OutlookProcessIds();
        using Q149WindowWatch? watch = pids.Count == 1 ? new Q149WindowWatch(pids[0]) : null;
        Stopwatch clock = Stopwatch.StartNew();
        JsonElement answer = await client.CallToolAsync(tool, arguments);
        int retries = 0;
        while (StartingFor(answer) is int seconds && retries < 8)
        {
            // Outlook was not running and is being started: the answer says when to ask again, and an agent does.
            retries++;
            await Task.Delay(TimeSpan.FromSeconds(seconds));
            clock.Restart();
            answer = await client.CallToolAsync(tool, arguments);
        }

        long took = clock.ElapsedMilliseconds;
        await Task.Delay(WatchMs);
        Observe(
            step,
            known,
            watch?.Events,
            Brief(answer) + " in " + took.ToString(CultureInfo.InvariantCulture) + " ms" + (retries == 0 ? string.Empty : ", asked again " + retries.ToString(CultureInfo.InvariantCulture) + " time(s) while Outlook started"));
        return answer;
    }

    /// <summary>
    /// How long to wait before asking again when the answer says that Outlook is only now starting; null otherwise. update_draft
    /// says it inside an outcome it calls unknown, whose advice is to re-issue the same call; an agent does, and so does this.
    /// </summary>
    private static int? StartingFor(JsonElement answer)
    {
        if (answer.ValueKind != JsonValueKind.Object
            || !answer.TryGetProperty("error", out JsonElement error)
            || error.ValueKind != JsonValueKind.Object
            || !error.TryGetProperty("type", out JsonElement type))
        {
            return null;
        }

        if (type.GetString() == "OutlookStarting")
        {
            return error.TryGetProperty("retryAfterSeconds", out JsonElement seconds) && seconds.TryGetInt32(out int value)
                ? Math.Clamp(value, 1, 60)
                : 25;
        }

        return type.GetString() == "OperationFailed"
            && error.TryGetProperty("message", out JsonElement message)
            && (message.GetString() ?? string.Empty).Contains(OutlookStartingWords, StringComparison.Ordinal)
            ? 25
            : null;
    }

    /// <summary>The words a refusal opens with while Outlook starts, as the COM host writes them.</summary>
    private static readonly string OutlookStartingWords = new ComHostStartingException(1, "-").Message.Split('(')[0];

    /// <summary>
    /// Closes every shown window that carries this run's marker, as a person closes it, and reads what is left. When that was
    /// the last window of an Outlook with none of its own, Outlook ends (Office LTSC 2024), and the next call starts it again:
    /// it is waited for, as a person who closed it would not open it again within the second.
    /// </summary>
    private void ThePersonClosesTheDrafts()
    {
        HashSet<IntPtr> known = OutlookWindowReadings.Take(Run.Marker).Select(f => f.Handle).ToHashSet();
        IReadOnlyList<int> outlook = LiveOutlookRestart.OutlookProcessIds();
        int closed = CloseTheTaggedWindows();
        bool ended = closed > 0 && LiveOutlookRestart.EndedWithItsLastWindow(outlook);
        Observe(
            "the person closes " + closed.ToString(CultureInfo.InvariantCulture) + " window(s)" + (ended ? "; they were Outlook's last, and Outlook ended" : string.Empty),
            known,
            events: null,
            tool: null);
    }

    private int CloseTheTaggedWindows()
    {
        List<OutlookWindowReadings.Frame> shown = OutlookWindowReadings.Take(Run.Marker).Where(f => f.Visible && f.Tagged).ToList();
        foreach (OutlookWindowReadings.Frame window in shown)
        {
            WindowProbe.PostClose(window.Handle);
        }

        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(20);
        while (wait.HasTimeLeft && OutlookWindowReadings.Take(Run.Marker).Any(f => f.Visible && f.Tagged))
        {
            Thread.Sleep(200);
        }

        Thread.Sleep(500);
        string[] left = OutlookWindowReadings.Take(Run.Marker).Where(f => f.Visible && f.Tagged).Select(f => f.Describe()).ToArray();
        Assert.True(left.Length == 0, "a draft's window did not close: " + string.Join("; ", left) + "; Outlook shows " + string.Join("; ", Q149Native.DescribeVisibleOutlookWindows()));
        return shown.Count;
    }

    /// <summary>
    /// A mail no tool ever touched, opened by <c>Display()</c> from a client of the test's own, read and - unless it is left
    /// open - closed. This client starts no Outlook: where none runs, a line says so and nothing is opened.
    /// </summary>
    private void ThePersonOpensAMail(string step, bool leaveOpen = false)
    {
        if (LiveOutlookRestart.OutlookProcessCount() == 0)
        {
            Observe("no Outlook runs, so not opened: " + step, new HashSet<IntPtr>(), events: null, tool: null);
            return;
        }

        HashSet<IntPtr> known;
        IReadOnlyList<string> events;
        using (Q149OutlookClient person = Q149OutlookClient.Connect(Stopwatch.StartNew(), allowStart: false))
        {
            (string entryId, string storeId, _) = Q149Drafts.CreateTaggedDraft(
                Run, person, "own-" + _step.ToString(CultureInfo.InvariantCulture), "<html><body><p>A mail of the person's own.</p></body></html>", addressToHub: true);
            known = OutlookWindowReadings.Take(Run.Marker).Select(f => f.Handle).ToHashSet();
            using Q149WindowWatch watch = new(LiveOutlookRestart.OutlookProcessIds().Single());
            _ = person.Run<object?>((app, ns) =>
            {
                dynamic? item = null;
                try
                {
                    item = ns.GetItemFromID(entryId, storeId);
                    item.Display();
                    return null;
                }
                finally
                {
                    Q149Com.Release((object?)item);
                }
            });
            Thread.Sleep(WatchMs);
            events = watch.Events;
        }

        Observe(step, known, events, tool: null);
        if (!leaveOpen)
        {
            ThePersonClosesTheDrafts();
        }
    }

    private void Observe(string step, ISet<IntPtr> known, IReadOnlyList<string>? events, string? tool)
    {
        IReadOnlyList<OutlookWindowReadings.Frame> frames = OutlookWindowReadings.Take(Run.Marker);
        List<OutlookWindowReadings.Frame> shownDrafts = frames.Where(f => f.Visible && f.Tagged).ToList();
        Q149Attempt line = new(_cell, ++_step);
        line.Set("server", _server)
            .Set("step", step)
            .Set("tool", tool)
            .Set("outlookProcesses", LiveOutlookRestart.OutlookProcessCount())
            .Set("monitors", OutlookWindowReadings.DescribeMonitors())
            .Set("frames", frames.Select(f => f.Describe(known.Count == 0 ? null : known)).ToArray())
            .Set("shownDrafts", shownDrafts.Count)
            .Set("shownDraftsOffScreen", shownDrafts.Count(f => !f.Reachable))
            .Set("shownOffScreen", frames.Count(f => f.Visible && !f.Minimized && !f.Reachable))
            .Set("parkedFrames", frames.Count(f => f.AtTheParkingPlace))
            .Set("foreground", Q149Native.DescribeForeground())
            .Set("storedMessagePlace", OutlookWindowReadings.DescribeStoredPlace(OutlookWindowReadings.MessageWindow))
            .Set("storedMainPlace", OutlookWindowReadings.DescribeStoredPlace(OutlookWindowReadings.MainWindow))
            .Set("events", events?.ToArray());
        Run.Write(line);
    }

    /// <summary>What a tool's answer said, without its text: the fields that name a route, a state or a refusal.</summary>
    private static string Brief(JsonElement answer)
    {
        List<string> said = new();
        foreach (string name in new[] { "kind", "status", "displayed", "bodyPlacement", "composeSurfacePromoted", "composeSurface", "composeSurfaceError" })
        {
            if (answer.ValueKind == JsonValueKind.Object && answer.TryGetProperty(name, out JsonElement value) && value.ValueKind != JsonValueKind.Null)
            {
                said.Add(name + "=" + value.ToString());
            }
        }

        if (answer.ValueKind == JsonValueKind.Object && answer.TryGetProperty("error", out JsonElement error))
        {
            said.Add("error=" + error.GetRawText());
        }

        return said.Count == 0 ? "answered" : string.Join(" ", said);
    }
}
