// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The pane in a window that is too low for all of it, as Office LTSC 2021 opens a mail on a small screen. What is
/// below the pane's edge is reached with the wheel, wherever the pointer is, and with the Tab key.
/// </summary>
public sealed partial class LivePaneTests
{
    /// <summary>How far the wheel is turned at a place: enough to reach the end of the pane in such a window.</summary>
    private const int NotchesDown = -3;

    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    public void InALowWindow_TheWheelAndTheTabKeyReachWhatIsBelowThePanesEdge() => OnTheTestedAddIn(DriveALowPane);

    private void DriveALowPane()
    {
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: "", bodyAnswer: "No answer was chosen " + Marker);
        List<string> wrong = new();
        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-low"),
            "The agent's text " + Marker, display: true, signature: "none");
        try
        {
            IntPtr window = WaitFor(
                "the draft's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker), r => r.Window != IntPtr.Zero).Window;
            IntPtr Button(string caption) => WaitForWindow("the pane's button " + caption, () => PaneControls.Find(window, "WindowsForms10.BUTTON", caption));
            IntPtr last = Button("Edit selection only");
            IntPtr box = WaitForWindow("the pane's instruction box", () => PaneControls.Find(window, "WindowsForms10.EDIT", null));
            string opened = PlaceIn(last, window);
            for (int i = 0; i < 5 && PaneControls.IsInItsPane(last); i++)
            {
                // Just so much lower that the last button is below the edge. Outlook gives the pane its new height a
                // moment later.
                NativeWindows.RECT at = PaneControls.RectOf(window);
                int less = PaneControls.RectOf(PaneControls.PaneOf(last)).Bottom - PaneControls.RectOf(last).Top + 5;
                Assert.True(NativeWindows.SetWindowPos(
                    window, IntPtr.Zero, at.Left, at.Top, at.Right - at.Left, at.Bottom - at.Top - less, NativeWindows.SWP_NOZORDER | NativeWindows.SWP_NOACTIVATE));
                Thread.Sleep(1000);
            }

            _output.WriteLine("as Outlook opened it: " + opened + "; for the wheel: " + PlaceIn(last, window));
            Assert.False(PaneControls.IsInItsPane(last), "the pane still shows its last button");
            Assert.True(Q149ForegroundHolder.BringForward(window), "the draft's window did not come to the front");

            IntPtr pane = PaneControls.PaneOf(last);
            void Turn(string over, IntPtr control, bool scrollsThePane = true)
            {
                PaneControls.ScrollToTheTop(last);
                Thread.Sleep(300);
                int x = PaneControls.RectOf(control).Left + (control == pane ? 4 : 20);
                NativeWindows.RECT beside = PaneControls.RectOf(control == pane ? box : control);
                int y = (beside.Top + beside.Bottom) / 2;
                int before = PaneControls.RectOf(last).Top;
                int line = PaneControls.FirstLineOf(box);
                bool meant = PaneControls.At(x, y) == control;
                Assert.True(TestInput.TurnTheWheel(x, y, NotchesDown), "Windows did not take the wheel");
                Thread.Sleep(700);
                int moved = before - PaneControls.RectOf(last).Top;
                int lines = PaneControls.FirstLineOf(box) - line;
                _output.WriteLine($"MEASURED the wheel over {over} ({(meant ? "it" : "NOT it")} is at {x},{y}): the pane moved {moved} pixels, "
                    + $"its last button is {(PaneControls.IsInItsPane(last) ? "in" : "out of")} view, the box moved {lines} lines");
                if (!meant || (scrollsThePane ? !PaneControls.IsInItsPane(last) || lines != 0 : moved != 0 || lines <= 0))
                {
                    wrong.Add("the wheel over " + over);
                }
            }

            Turn("the button beside it", Button("Edit current draft"));
            Turn("the pane's own margin", pane);
            Turn("the empty box", box);
            PaneControls.SetText(box, string.Join("\r\n", Enumerable.Range(1, 30).Select(i => "Line " + i)));
            Turn("the box with 30 lines", box, scrollsThePane: false);
            PaneControls.SetText(box, "One line");
            Turn("the box with one line", box);
            PaneControls.SetText(box, string.Empty);

            // The Tab key, from the box on: what gets the keyboard has to come into view.
            PaneControls.ScrollToTheTop(last);
            Thread.Sleep(300);
            PaneControls.PressTheMouse(box);
            PaneControls.ParkPointer();
            WaitForTheKeyboardOn(box);
            bool reached = false;
            for (int press = 1; press <= 4 && !reached; press++)
            {
                Assert.True(TestInput.Press(TestInput.TabKey), "Windows did not take the key");
                Thread.Sleep(500);
                IntPtr now = Q149ForegroundHolder.KeyboardIsAt();
                reached = now == last;
                _output.WriteLine($"MEASURED Tab {press}: the keyboard is on {PaneControls.Describe(now)}, {(reached ? PlaceIn(last, window) : "")}");
            }

            if (!reached || !PaneControls.IsInItsPane(last))
            {
                wrong.Add("the Tab key");
            }

            Assert.True(wrong.Count == 0, "did not reach what is below the pane's edge, or moved something else: " + string.Join(", ", wrong));
        }
        finally
        {
            PaneControls.ParkPointer();
            CloseAndDelete(draft, "after the pane test in a low window");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private static string PlaceIn(IntPtr button, IntPtr window)
    {
        NativeWindows.RECT at = PaneControls.RectOf(window);
        NativeWindows.RECT pane = PaneControls.RectOf(PaneControls.PaneOf(button));
        return $"a window of {at.Right - at.Left}x{at.Bottom - at.Top}, a pane {pane.Bottom - pane.Top} high, "
            + $"\"Edit selection only\" from {PaneControls.RectOf(button).Top - pane.Top} to {PaneControls.RectOf(button).Bottom - pane.Top} in it";
    }
}
