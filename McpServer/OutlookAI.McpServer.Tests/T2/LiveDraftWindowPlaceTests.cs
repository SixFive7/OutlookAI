using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Every window OutlookAI opens for a person opens on a monitor, and none of Outlook's windows is left on no monitor: the
/// maintainer's report of 2026-12-21, on release 3.1.0.325, <i>"I can see it in the taskbar, but the position is off-screen.
/// So I always have to do right click move to get it back on screen."</i> And his rule for the fix: a window of Outlook's that
/// has a taskbar button may never stand off the screen, not even for a while.
/// <para>
/// <b>What was wrong.</b> Outlook hides the window of a closed mail and opens the next mail in it, where it stands. The
/// editor's promotion moved every hidden window of Outlook to (-32000,-32000) and moved none back, so the next draft - or a
/// mail the person opened himself - showed on no monitor (runbook section 4.17, measured with release 3.1.0.325's own
/// server). The promotion moves no window now (<see cref="ComposeSurface"/>), and every window OutlookAI opens goes through
/// <see cref="OpenedWindows"/>, which first brings back what stands on no monitor and then holds what opened to within
/// reach. T1 <c>WindowPlacesTests</c> and <c>OpenedWindowsTests</c> pin the rules; only Outlook can show that they hold.
/// </para>
/// <para>
/// <b>Two Outlooks.</b> One with its window, as a person starts it, in which the test puts Outlook's hidden windows where
/// release 3.1.0.325 left them before each call, and once the draft's own open window - the state the maintainer met. And
/// one OutlookAI started with no window, where the first draft is the promotion and the person opens a mail of his own right
/// after it, in the window the promotion used; then his close of the last window ends that Outlook, as Office LTSC 2024 ends
/// it, and the next draft starts it again. After every call the test reads each of Outlook's windows from outside
/// (<see cref="OutlookWindowReadings"/>), hidden ones too, and a watch (<see cref="Q149WindowWatch"/>) sees every show and
/// move while the call runs: a window shown on no monitor for a moment fails the test as surely as one left there.
/// </para>
/// <para>
/// It writes drafts in the hub alone, tagged with this collection's marker, through the product and the tested mailer, and
/// deletes them before it ends; every window it opened it closes as a person closes one (WM_CLOSE). Outlook is ended by the
/// shared stop (<see cref="LiveOutlookRestart"/>) or by that close, which the test notes as an end on purpose. That is why it
/// sits in the Lifecycle collection, which runs last because it bounces Outlook.
/// </para>
/// </summary>
[Collection(LiveCollections.Lifecycle)]
[Trait("Category", "Live")]
public sealed class LiveDraftWindowPlaceTests
{
    /// <summary>What a stop names as what did not run.</summary>
    internal const string Scenario = "where the windows of OutlookAI's drafts open";

    /// <summary>How long after a call the windows are watched before they are read: a place can land after the call returned.</summary>
    private const int SettleMs = 2_500;

    /// <summary><c>ShowWindow</c>: minimized, without making it the active window.</summary>
    private const int SwShowMinNoActive = 7;

    /// <summary><c>ShowWindow</c>: back at its own place and size, without making it the active window.</summary>
    private const int SwShowNoActivate = 4;

    /// <summary>
    /// How long a start waits for Outlook's window. Generous: a slow start is not what this test is about, and the guests'
    /// Outlook took up to 585 s to show its window while the host was saturated (runbook section 4.5).
    /// </summary>
    private static readonly TimeSpan WindowBudget = TimeSpan.FromMinutes(10);

    private readonly LiveLifecycleFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDraftWindowPlaceTests(LiveLifecycleFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Hub;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public void InAnOutlookWithItsWindow_EveryWindowOpensOnAMonitor_AndWhatAnOlderVersionLeftOffTheScreenComesBack()
    {
        Assert.True(
            LiveOutlookRestart.EnsureWindowed(_fixture.Settings, Scenario, _output.WriteLine, WindowBudget),
            "the start stood aside for a person at the keyboard - nothing was proved");
        List<IntPtr> minimized = new();
        try
        {
            string own = SaveAMailOfThePersonsOwn("windowed-own");
            DraftOutcome draft = null!;
            Step("new_draft, not shown", "windowed-draft", shows: false, () => draft = NewDraft("windowed-draft", display: false));

            ParkTheHiddenWindows();
            Step(
                "update_draft, not shown, with Outlook's hidden windows where release 3.1.0.325 left them",
                "windowed-draft",
                shows: false,
                () => Service.UpdateDraft(draft.EntryId, body: "The second text.", display: false));

            ParkTheHiddenWindows();
            Step(
                "open_in_outlook, with Outlook's hidden windows where release 3.1.0.325 left them",
                "windowed-draft",
                shows: true,
                () => Service.OpenInOutlook(draft.EntryId));

            // The state the maintainer met: the draft open, in the taskbar, on no monitor.
            IntPtr shown = Assert.Single(Frames("windowed-draft"), f => f.Visible && f.Tagged).Handle;
            Q149Native.Park(shown);
            Assert.True(OutlookWindowReadings.ShownOnNoMonitor(shown), "the test could not put the draft's window where release 3.1.0.325 left it");
            Step("open_in_outlook, the draft's window open on no monitor", "windowed-draft", shows: true, () => Service.OpenInOutlook(draft.EntryId));
            ThePersonCloses("windowed-draft");

            ParkTheHiddenWindows();
            Step(
                "update_draft, shown",
                "windowed-draft",
                shows: true,
                () => Service.UpdateDraft(draft.EntryId, body: "The third text.", display: true));
            ThePersonCloses("windowed-draft");

            // Outlook's own windows minimized: Windows keeps a minimized window at the corner the old parking used, and it is
            // the person's to restore - the draft opens on a monitor all the same, and his windows stay as he left them.
            minimized.AddRange(OutlookWindowReadings.Take(_fixture.RunMarker).Where(f => f.Visible && !f.Minimized && f.Kind == "main").Select(f => f.Handle));
            Assert.True(minimized.Count > 0, "Outlook shows no main window to minimize");
            foreach (IntPtr window in minimized)
            {
                _ = NativeWindows.ShowWindow(window, SwShowMinNoActive);
            }

            Thread.Sleep(1_000);
            Assert.True(minimized.All(NativeWindows.IsIconic), "the test could not minimize Outlook's windows");
            ParkTheHiddenWindows();
            Step("new_draft, shown, Outlook's own windows minimized", "windowed-second", shows: true, () => _ = NewDraft("windowed-second", display: true));

            // OutlookAI moves no minimized window (T1 OpenedWindowsTests); whether Outlook restores one as it shows a draft is
            // Outlook's own, and Step has held every window that is not minimized to a monitor.
            _output.WriteLine(minimized.Count(NativeWindows.IsIconic).ToString(CultureInfo.InvariantCulture) + " of "
                + minimized.Count.ToString(CultureInfo.InvariantCulture) + " of Outlook's own windows still minimized after the draft showed");
            ThePersonCloses("windowed-second");

            Step("a mail of the person's own, opened by Outlook itself", "windowed-own", shows: true, () => ThePersonOpens(own));
            ThePersonCloses("windowed-own");
        }
        finally
        {
            foreach (IntPtr window in minimized.Where(NativeWindows.IsIconic))
            {
                _ = NativeWindows.ShowWindow(window, SwShowNoActivate);
            }

            CleanUp();
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public void InAnOutlookWithNoWindow_TheDraftsAndAMailThePersonOpens_OpenOnAMonitor_AlsoAfterOutlookWasClosed()
    {
        Assert.True(
            LiveOutlookRestart.Stop(_fixture.Settings, Scenario, _output.WriteLine),
            "the stop stood aside for a person at the keyboard - nothing was proved");
        try
        {
            StartWithNoWindow("OutlookAI starts Outlook, as an agent's first question does");
            string own = SaveAMailOfThePersonsOwn("windowless-own");
            DraftOutcome draft = null!;
            Step(
                "new_draft, not shown: the first draft in this Outlook, so the editor's promotion",
                "windowless-draft",
                shows: false,
                () => draft = NewDraft("windowless-draft", display: false));
            Assert.True(
                draft.ComposeSurfacePromoted == true,
                "the first draft in an Outlook with no window was not promoted - nothing here was about the promotion");

            // Right after the promotion, the mail opens in a window Outlook kept: the one the promotion used. Left open, so
            // that the person's close of the draft below does not close Outlook's last window.
            Step("a mail of the person's own, right after the promotion", "windowless-own", shows: true, () => ThePersonOpens(own));
            Step("open_in_outlook", "windowless-draft", shows: true, () => Service.OpenInOutlook(draft.EntryId));
            ThePersonCloses("windowless-draft");
            Step(
                "update_draft, shown",
                "windowless-draft",
                shows: true,
                () => Service.UpdateDraft(draft.EntryId, body: "The second text.", display: true));
            ThePersonCloses("windowless-draft");

            // His close of the last window: Office LTSC 2024 ends Outlook there, though OutlookAI holds it (runbook section 4.17).
            bool ended = ThePersonCloses("windowless-own");
            StartWithNoWindow(ended ? "OutlookAI starts Outlook again, after the person's close ended it" : "Outlook kept running with no window");
            DraftOutcome after = null!;
            Step(
                ended ? "new_draft, shown, in the Outlook started again" : "new_draft, shown, in the Outlook with no window",
                "windowless-after",
                shows: true,
                () => after = NewDraft("windowless-after", display: true));
            if (ended)
            {
                Assert.True(after.ComposeSurfacePromoted == true, "the first draft in the Outlook started again was not promoted");
            }

            _ = ThePersonCloses("windowless-after");
        }
        finally
        {
            CleanUp();
        }
    }

    /// <summary>
    /// One call, watched: Outlook's windows from before it to <see cref="SettleMs"/> after it returned. Then none of them may
    /// have shown on no monitor, none may stand on no monitor now - hidden ones included, minimized ones Windows' own - and the
    /// window of the item <paramref name="label"/> names shows within reach on a monitor, or does not show at all.
    /// </summary>
    private void Step(string step, string label, bool shows, Action call)
    {
        IReadOnlyList<int> outlook = LiveOutlookRestart.OutlookProcessIds();
        Assert.True(outlook.Count == 1, step + ": " + outlook.Count.ToString(CultureInfo.InvariantCulture) + " OUTLOOK.EXE processes run, where the watch needs one");
        IReadOnlyList<string> sightings;
        using (Q149WindowWatch watch = new(outlook[0]))
        {
            call();
            Thread.Sleep(SettleMs);
            sightings = watch.ShownOnNoMonitor;
        }

        IReadOnlyList<OutlookWindowReadings.Frame> frames = Frames(label);
        _output.WriteLine(step + ": " + string.Join("; ", frames.Select(f => f.Describe())));
        Assert.True(
            sightings.Count == 0,
            step + ": a window of Outlook's showed on no monitor while the call ran: " + string.Join("; ", sightings));
        string[] stranded = frames.Where(f => !f.Minimized && !OutlookWindowReadings.IsEmpty(f.Rect) && f.Monitor == 0).Select(f => f.Describe()).ToArray();
        Assert.True(stranded.Length == 0, step + ": a window of Outlook's stands on no monitor: " + string.Join("; ", stranded));
        List<OutlookWindowReadings.Frame> shown = frames.Where(f => f.Visible && f.Tagged).ToList();
        if (shows)
        {
            OutlookWindowReadings.Frame window = Assert.Single(shown);
            Assert.True(
                window.Reachable && !window.Minimized,
                step + ": the window is not where a person can take hold of it: " + window.Describe() + "; monitors "
                + string.Join(", ", OutlookWindowReadings.DescribeMonitors()));
        }
        else
        {
            Assert.True(shown.Count == 0, step + ": a window showed for a call that shows none: " + string.Join("; ", shown.Select(f => f.Describe())));
        }
    }

    /// <summary>A draft through the product, in the hub, tagged with this collection's marker.</summary>
    private DraftOutcome NewDraft(string label, bool display)
    {
        DraftOutcome made = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, Subject(label), "The first text.", display: display);
        Assert.Equal(display, made.Displayed);
        return made;
    }

    /// <summary>
    /// A tagged draft the tested mailer saves with no window, which no tool opens: what the person opens himself, by Outlook's
    /// own <c>Display()</c>, the call a double-click makes.
    /// </summary>
    private string SaveAMailOfThePersonsOwn(string label)
    {
        return LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(Hub, Subject(label), "A mail of the person's own.", Array.Empty<string>());
    }

    /// <summary>Opens <paramref name="entryId"/> as the person opens a mail: by Outlook itself, from a client of the test's own.</summary>
    private void ThePersonOpens(string entryId)
    {
        using Q149OutlookClient person = Q149OutlookClient.Connect(Stopwatch.StartNew(), allowStart: false);
        _ = person.Run<object?>((app, ns) =>
        {
            dynamic? store = null;
            dynamic? item = null;
            try
            {
                store = Q149Drafts.FindStore(ns, Hub) ?? throw new InvalidOperationException("the hub store is not in the profile");
                item = ns.GetItemFromID(entryId, (string)store.StoreID);
                item.Display();
                return null;
            }
            finally
            {
                Q149Com.Release((object?)item);
                Q149Com.Release((object?)store);
            }
        });
    }

    /// <summary>
    /// Closes the window of the item <paramref name="label"/> names as a person closes it, and waits until it has gone; true
    /// when that ended Outlook, which is then noted as an end on purpose (stream K2, question 9 (a)).
    /// </summary>
    private bool ThePersonCloses(string label)
    {
        IReadOnlyList<int> outlook = LiveOutlookRestart.OutlookProcessIds();
        List<OutlookWindowReadings.Frame> shown = Frames(label).Where(f => f.Visible && f.Tagged).ToList();
        Assert.True(shown.Count == 1, "the person was to close one window, and " + shown.Count.ToString(CultureInfo.InvariantCulture) + " show");
        WindowProbe.PostClose(shown[0].Handle);
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(30);
        while (wait.HasTimeLeft && LiveOutlookRestart.OutlookProcessCount() > 0 && NativeWindows.IsWindowVisible(shown[0].Handle))
        {
            Thread.Sleep(200);
        }

        Assert.False(LiveOutlookRestart.OutlookProcessCount() > 0 && NativeWindows.IsWindowVisible(shown[0].Handle), "the window did not close: " + shown[0].Describe());
        bool ended = LiveOutlookRestart.EndedWithItsLastWindow(outlook);
        _output.WriteLine("the person closed the window of " + label + (ended ? "; it was Outlook's last, and Outlook ended" : string.Empty));
        return ended;
    }

    /// <summary>Outlook running with no window, started by the product's own first call when none runs.</summary>
    private void StartWithNoWindow(string step)
    {
        bool wasRunning = LiveOutlookRestart.OutlookProcessCount() > 0;
        Assert.True(Service.ListAccounts().Accounts.Count > 0, "the product reached no account");
        IReadOnlyList<IntPtr> visible = WindowProbe.VisibleOutlookWindows();
        _output.WriteLine(step + ": " + (wasRunning ? "it was running" : "OutlookAI started it") + ", " + visible.Count.ToString(CultureInfo.InvariantCulture) + " window(s) shown");
        Assert.True(visible.Count == 0, step + ": Outlook shows a window, so nothing here is about an Outlook with none");
    }

    /// <summary>Moves every hidden window of Outlook's to where release 3.1.0.325 left them, as it moved them: position only.</summary>
    private void ParkTheHiddenWindows()
    {
        List<OutlookWindowReadings.Frame> hidden = OutlookWindowReadings.Take(_fixture.RunMarker).Where(f => !f.Visible).ToList();
        foreach (OutlookWindowReadings.Frame frame in hidden)
        {
            Q149Native.Park(frame.Handle);
        }

        _output.WriteLine(hidden.Count.ToString(CultureInfo.InvariantCulture) + " hidden window(s) of Outlook's moved where release 3.1.0.325 left them");
    }

    /// <summary>Closes every window this test may have left open, then deletes this collection's tagged items (S3).</summary>
    private void CleanUp()
    {
        try
        {
            foreach (OutlookWindowReadings.Frame frame in OutlookWindowReadings.Take(_fixture.RunMarker).Where(f => f.Visible && f.Tagged))
            {
                WindowProbe.PostClose(frame.Handle);
            }

            LiveWaitBudget wait = LiveWaitBudget.OfSeconds(30);
            while (wait.HasTimeLeft && OutlookWindowReadings.Take(_fixture.RunMarker).Any(f => f.Visible && f.Tagged))
            {
                Thread.Sleep(200);
            }

            if (LiveOutlookRestart.OutlookProcessCount() == 0)
            {
                // The person's close ended Outlook: started as the runner starts it, for the sweep and the tests after this one.
                LiveOutlookRestart.StartWindowed(Scenario, _output.WriteLine, WindowBudget);
            }
        }
        finally
        {
            int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                Hub, _fixture.RunMarker, window: TimeSpan.FromSeconds(60), stableFor: TimeSpan.FromSeconds(10));
            _output.WriteLine("cleanup: " + deleted.ToString(CultureInfo.InvariantCulture) + " tagged item(s) of this collection deleted (stable zero)");
        }
    }

    private IReadOnlyList<OutlookWindowReadings.Frame> Frames(string label)
    {
        return OutlookWindowReadings.Take(_fixture.RunMarker + " " + label);
    }

    private string Subject(string label)
    {
        return LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, label);
    }
}
