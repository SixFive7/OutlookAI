// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.WindowPlacesTests;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A window OutlookAI opens for a person is on a monitor, and none of Outlook's is left off them: that one shows in the
/// taskbar and cannot be reached. The rule that picks the windows to move is proved here; that every window goes through it,
/// and that nothing else moves one, is read out of the sources. The live half is <c>LiveDraftWindowPlaceTests</c>.
/// </summary>
public sealed class OpenedWindowsTests
{
    private const string Session = "Com/OutlookComSession";
    private const string Surface = "Com/ComposeSurface";
    private const string Opened = "Com/OpenedWindows";

    private static readonly MonitorArea[] Desktop = { new(Rect(0, 0, 1920, 1080), Rect(0, 0, 1920, 1040), primary: true) };

    private static readonly NativeWindows.RECT Parked = Rect(-32000, -32000, -31232, -31481);
    private static readonly NativeWindows.RECT OnScreen = Rect(100, 100, 868, 619);

    // ------------------------------------------------------------------ which windows move

    [Fact]
    public void AHiddenWindowOnNoMonitor_IsBroughtBack_ForOutlookOpensTheNextMailInIt()
    {
        KeyValuePair<IntPtr, NativeWindows.RECT> move = Assert.Single(Moves(shownBefore: null, Frame(1, visible: false, Parked), Frame(2, visible: false, OnScreen)));
        Assert.Equal(new IntPtr(1), move.Key);
        AssertPlace(Rect(576, 260, 1344, 779), move.Value);
    }

    [Fact]
    public void AShownWindowOnNoMonitor_IsBroughtBack_WhetherAWindowIsBeingOpenedOrNot()
    {
        Assert.Equal(new IntPtr(1), Assert.Single(Moves(shownBefore: null, Frame(1, visible: true, Parked))).Key);
        Assert.Equal(new IntPtr(1), Assert.Single(Moves(shownBefore: new[] { 1 }, Frame(1, visible: true, Parked))).Key);
        Assert.Equal(new IntPtr(1), Assert.Single(Moves(shownBefore: Array.Empty<int>(), Frame(1, visible: true, Parked))).Key);
    }

    [Fact]
    public void AWindowThatWasShownAlready_StaysWhereItsOwnerPutIt_EvenWithItsTitleBarOffTheScreen()
    {
        NativeWindows.RECT titleBarAbove = Rect(1000, -40, 1768, 479);
        Assert.Empty(Moves(shownBefore: new[] { 1 }, Frame(1, visible: true, titleBarAbove)));
        Assert.Empty(Moves(shownBefore: null, Frame(1, visible: true, titleBarAbove)));
    }

    [Fact]
    public void AWindowThatWasJustOpened_HasItsTitleBarWithinReach()
    {
        KeyValuePair<IntPtr, NativeWindows.RECT> move = Assert.Single(
            Moves(shownBefore: new[] { 2 }, Frame(1, visible: true, Rect(1000, -40, 1768, 479)), Frame(2, visible: true, OnScreen)));
        Assert.Equal(new IntPtr(1), move.Key);
        AssertPlace(Rect(1000, 0, 1768, 519), move.Value);
    }

    [Fact]
    public void AWindowThatIsWhereItShouldBe_IsNotTouched()
    {
        Assert.Empty(Moves(shownBefore: Array.Empty<int>(), Frame(1, visible: true, OnScreen), Frame(2, visible: false, OnScreen)));
    }

    [Fact]
    public void AMinimizedWindow_IsWindowsOwn_ThoughWindowsKeepsItAtTheSameCorner()
    {
        OutlookFrame minimized = new(new IntPtr(1), visible: true, minimized: true, Rect(-32000, -32000, -31840, -31972));
        Assert.Empty(OpenedWindows.SelectMoves(new[] { minimized }, shownBefore: null, Desktop));
        Assert.Empty(OpenedWindows.SelectMoves(new[] { minimized }, shownBefore: new HashSet<IntPtr>(), Desktop));
    }

    [Fact]
    public void WithNoMonitorKnown_OrNoSize_NothingMoves()
    {
        Assert.Empty(OpenedWindows.SelectMoves(new[] { Frame(1, visible: true, Parked) }, null, Array.Empty<MonitorArea>()));
        Assert.Empty(OpenedWindows.SelectMoves(new[] { Frame(1, visible: true, Parked) }, null, null!));
        Assert.Empty(OpenedWindows.SelectMoves(null!, null, Desktop));
        Assert.Empty(Moves(shownBefore: null, Frame(1, visible: false, Rect(-32000, -32000, -32000, -32000))));
    }

    /// <summary>
    /// When Windows does not answer the first look, which windows are new is not known: every one counts as there already, and
    /// one its owner put half off a screen stays where it is. The same for one whose place Windows did not give then.
    /// </summary>
    [Fact]
    public void WhenWindowsDoesNotSayWhichFramesShow_NoneCountsAsNew()
    {
        HashSet<IntPtr>? unknown = OpenedWindows.Tidy(shownBefore: null, () => throw new InvalidOperationException("Windows did not list every window."));
        Assert.Null(unknown);
        OutlookFrame halfOff = Frame(1, visible: true, Rect(1000, -40, 1768, 479));
        Assert.Empty(OpenedWindows.SelectMoves(new[] { halfOff }, unknown, Desktop));

        HashSet<IntPtr>? noPlace = OpenedWindows.Tidy(shownBefore: null, () => new[] { Frame(1, visible: true, default), Frame(2, visible: false, default) });
        Assert.Equal(new[] { new IntPtr(1) }, noPlace);
        Assert.Empty(OpenedWindows.SelectMoves(new[] { halfOff }, noPlace, Desktop));
    }

    /// <summary>What the test above rests on: a listing Windows broke off is a failure, and a frame without a place is listed.</summary>
    [Fact]
    public void AListingThatFailed_IsNeverHalfAList()
    {
        string listing = SourceText.CodeOnly(Body(Surface, "public static IReadOnlyList<WindowState> SnapshotOutlookWindows()"));
        Assert.Contains("return listedAll ? windows : throw", listing, StringComparison.Ordinal);
        string frames = SourceText.CodeOnly(Body(Opened, "private static IReadOnlyList<OutlookFrame> Frames()"));
        Assert.Contains("placed ? place : default", frames, StringComparison.Ordinal);
    }

    [Fact]
    public void AfterTheMoves_NothingIsLeftToMove()
    {
        OutlookFrame[] frames = { Frame(1, visible: true, Parked), Frame(2, visible: false, Parked), Frame(3, visible: true, Rect(1000, -40, 1768, 479)) };
        HashSet<IntPtr> none = new();
        Dictionary<IntPtr, NativeWindows.RECT> moves = OpenedWindows.SelectMoves(frames, none, Desktop).ToDictionary(m => m.Key, m => m.Value);
        Assert.Equal(3, moves.Count);
        Assert.Empty(OpenedWindows.SelectMoves(frames.Select(f => new OutlookFrame(f.Handle, f.Visible, f.Minimized, moves[f.Handle])), none, Desktop));
    }

    // ------------------------------------------------------------------ every window goes through it

    [Fact]
    public void EveryWindowTheServerOpens_IsOpenedThroughOpenedWindows()
    {
        List<string> bare = new();
        int opened = 0;
        int raised = 0;
        foreach ((_, string place, string code) in ServerCode())
        {
            if (!code.Contains(".Display(", StringComparison.Ordinal))
            {
                continue;
            }

            if (code.Contains("OpenedWindows.Open(() => ", StringComparison.Ordinal))
            {
                opened++;
            }
            else if (code.Contains("OpenedWindows.Raise(() => ", StringComparison.Ordinal))
            {
                raised++;
            }
            else
            {
                bare.Add(place);
            }
        }

        Assert.True(bare.Count == 0, "a window is opened without OpenedWindows.Open, so nothing sees to it that it is on a monitor: " + string.Join("; ", bare));

        // open_in_outlook, the shared end of new_draft, reply_draft and forward_draft, update_draft, and the main window
        // goto_folder and show_search_results open where there is none.
        Assert.Equal(4, opened);

        // update_draft on a draft the person has open: Display() of one that is open brings its window forward.
        Assert.Equal(1, raised);
    }

    [Fact]
    public void TheMainWindowTheServerRaises_IsRaisedThroughOpenedWindows()
    {
        string body = SourceText.CodeOnly(Body(Session, "private object? EnsureVisibleExplorer("));
        int raise = body.IndexOf("OpenedWindows.Raise(", StringComparison.Ordinal);
        int activate = body.IndexOf(".Activate()", StringComparison.Ordinal);
        Assert.True(raise >= 0 && activate > raise, "EnsureVisibleExplorer must bring the window to the front inside OpenedWindows.Raise");

        // Minimized, it comes back as it stood; Outlook's own WindowState makes a maximized one a normal one.
        Assert.Contains("ComposeSurface.ShowAgainWhereItStood(NativeWindows.WindowOf(explorer))", body, StringComparison.Ordinal);
        Assert.DoesNotContain(".WindowState", body, StringComparison.Ordinal);
    }

    [Fact]
    public void ADraftsEditorIsHad_OnlyAfterTheWindowsLeftOffTheMonitorsAreBack()
    {
        // Closing the draft's hidden window makes Outlook keep its place for the next one, whichever route the editor took.
        string body = SourceText.CodeOnly(Body(Surface, "internal static object? ObtainWordEditor("));
        int back = body.IndexOf("OpenedWindows.BringBackStranded()", StringComparison.Ordinal);
        int promote = body.IndexOf("PromoteForWordEditor(", StringComparison.Ordinal);
        int direct = body.IndexOf("ReadEditorDirectly(", StringComparison.Ordinal);
        Assert.True(back >= 0 && back < promote && back < direct, "ObtainWordEditor must bring stranded windows back before either route");
    }

    [Fact]
    public void AWindowIsLookedAtAgain_AlsoWhenOpeningItFailed()
    {
        string body = SourceText.CodeOnly(Body(Opened, "internal static bool Open(Action open)"));
        int open = body.IndexOf("open();", StringComparison.Ordinal);
        int whatever = body.IndexOf("finally", StringComparison.Ordinal);
        int look = body.IndexOf("BringWithinReach(shownBefore)", StringComparison.Ordinal);
        int settle = body.IndexOf("PumpedWait(SettleMilliseconds)", StringComparison.Ordinal);
        int again = body.LastIndexOf("BringWithinReach(shownBefore)", StringComparison.Ordinal);
        Assert.True(open >= 0 && whatever > open && look > whatever && settle > look && again > settle,
            "Open must look at the window in a finally, once when it is up and once after it settled");
    }

    // ------------------------------------------------------------------ and nothing else moves one

    [Fact]
    public void NothingElseInTheServer_MovesAWindow()
    {
        string[] movers = { "SetWindowPos(", "MoveWindow(", "SetWindowPlacement(", "DeferWindowPos(" };
        List<string> found = ServerCode()
            .Where(c => movers.Any(m => c.Code.Contains(m, StringComparison.Ordinal)) && !c.Code.Contains(" extern ", StringComparison.Ordinal))
            .Select(c => c.Type)
            .ToList();

        // One call, in the class that brings windows back. Any other one can leave Outlook's windows where nobody sees them.
        Assert.Equal(new[] { Opened }, found.ToArray());
    }

    [Fact]
    public void NothingInTheServer_KnowsAPlaceOffTheScreen()
    {
        Regex far = new(@"-\s*(?:[1-9]\d{4,}|[1-9]\d?_\d{3})\b", RegexOptions.CultureInvariant);
        Assert.Matches(far, "public const int ParkX = -32000;");
        Assert.Matches(far, "int x = -32_000;");
        Assert.Empty(ServerCode().Where(c => c.Type.StartsWith("Com/", StringComparison.Ordinal) && c.Type.Contains("Window", StringComparison.Ordinal) && far.IsMatch(c.Code)).Select(c => c.Place));
        Assert.Empty(ServerCode().Where(c => c.Type == Surface && far.IsMatch(c.Code)).Select(c => c.Place));
    }

    [Fact]
    public void ThePromotion_ShowsAndHidesTheDraftsWindow_ThenBringsBackWhatStandsOnNoMonitor()
    {
        string body = SourceText.CodeOnly(Body(Surface, "internal static object? PromoteForWordEditor(object inspectorObject, out string? error, out bool outlookWasWindowless)"));
        Assert.Contains(".Activate()", body, StringComparison.Ordinal);
        Assert.Contains("NativeWindows.WindowOf(inspectorObject)", body, StringComparison.Ordinal);
        Assert.Equal(2, Regex.Matches(body, @"HideTheDraftsWindow\(before, draftWindow\)").Count);

        // A draft's window that Outlook showed on no monitor is hidden there after the second hide. It comes back before the
        // draft is closed, which would make Outlook keep that place for the next window.
        int hidden = body.LastIndexOf("HideTheDraftsWindow(before, draftWindow)", StringComparison.Ordinal);
        int back = body.IndexOf("OpenedWindows.BringBackStranded()", StringComparison.Ordinal);
        int editor = body.IndexOf("ReadEditorDirectly(", StringComparison.Ordinal);
        Assert.True(back > hidden && editor > back, "the promotion must bring stranded windows back after its second hide and before it reads the editor");
    }

    /// <summary>
    /// Outlook's own thread hides the draft's window, so the window beside it is the active one again; hidden from this
    /// process it stays the active one with nobody seeing it. What Windows makes of it only a desktop shows: T2
    /// LiveDraftAsAskedTests.
    /// </summary>
    [Fact]
    public void OnlyOutlooksOwnThread_HidesAWindowOfOutlooks()
    {
        Assert.Contains("ShowWindowAsync(h, NativeWindows.SW_HIDE)", SourceText.CodeOnly(Body(Surface, "private static void HideTheDraftsWindow(")), StringComparison.Ordinal);
        Assert.Empty(ServerCode().Where(c => Regex.IsMatch(c.Code, @"\bShowWindow\([^)]*SW_HIDE")).Select(c => c.Place));
    }

    // ------------------------------------------------------------------ helpers

    private static IReadOnlyList<KeyValuePair<IntPtr, NativeWindows.RECT>> Moves(int[]? shownBefore, params OutlookFrame[] frames)
    {
        return OpenedWindows.SelectMoves(frames, shownBefore?.Select(h => new IntPtr(h)).ToHashSet(), Desktop);
    }

    private static OutlookFrame Frame(int handle, bool visible, NativeWindows.RECT place)
    {
        return new OutlookFrame(new IntPtr(handle), visible, minimized: false, place);
    }

    private static string Body(string type, string declaration)
    {
        return SourceText.MemberBody(SourceText.Lines(SourceText.OfType("McpServer/OutlookAI.Core/" + type)), declaration, "        ", type);
    }

    /// <summary>
    /// Every line of code in the sources of the server, of its Outlook helper and of what both are made of, with its type (from
    /// Core's folder, or from its project's), and its file and number.
    /// </summary>
    private static List<(string Type, string Place, string Code)> ServerCode()
    {
        List<(string Type, string Place, string Code)> code = new();
        HashSet<string> projects = new(StringComparer.Ordinal);
        foreach ((string folder, string path) in new[] { "OutlookAI.Core", "OutlookAI.Core.AddIn", "OutlookAI.McpServer", "OutlookAI.ComHost" }
            .Select(project => Path.GetFullPath(Path.Combine(RepoPaths.TestProjectDir(), "..", project)))
            .SelectMany(folder => Directory.EnumerateFiles(folder, "*.cs", SearchOption.AllDirectories), (folder, path) => (folder, path)))
        {
            string file = Path.GetRelativePath(folder, path).Replace('\\', '/');
            if (file.StartsWith("obj/", StringComparison.Ordinal) || file.StartsWith("bin/", StringComparison.Ordinal))
            {
                continue;
            }

            string type = file[..^Path.GetFileName(path).Length] + SourceText.TypeIn(path);
            string[] lines = SourceText.Lines(File.ReadAllText(path));
            for (int i = 0; i < lines.Length; i++)
            {
                if (!lines[i].TrimStart().StartsWith("//", StringComparison.Ordinal))
                {
                    code.Add((type, Path.GetFileName(folder) + "/" + file + " line " + (i + 1), lines[i]));
                    projects.Add(folder);
                }
            }
        }

        Assert.True(code.Count > 10_000 && projects.Count == 4, "the server's sources were not found where this test looks - it has stopped proving anything");
        return code;
    }
}
