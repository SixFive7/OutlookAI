// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Soak fix 22 (D49). The window-selection rule behind the invisible compose surface.
/// <para>
/// This function is the SAFETY boundary of the whole feature: promotion hides a real
/// top-level window of a running OUTLOOK.EXE, and the user may well be looking
/// at one of them. The rule is therefore pure and pinned here rather than left implicit
/// in the COM path, and it is expressed against Win32 <c>IsWindowVisible</c> - which is
/// TRUE for a minimized window and TRUE for a DWM-cloaked one, so "the user's Outlook is
/// minimized" can never be mistaken for "this window is mine to hide".
/// </para>
/// <para>
/// Until 2026-12-21 there was a second rule, which picked the hidden windows to move off the screen before the
/// activation. The promotion moves none any more; what sees to every window's place is
/// <see cref="OpenedWindowsTests"/>'s.
/// </para>
/// </summary>
public class ComposeSurfaceTests
{
    private static ComposeSurface.WindowState W(int handle, bool visible)
        => new ComposeSurface.WindowState(new IntPtr(handle), visible);

    /// <summary>
    /// Outlook's main window that stood maximized before it was minimized came back at its normal size with goto_folder and
    /// show_search_results: its own WindowState was set to that.
    /// </summary>
    [Theory]
    [InlineData(3, 3)] // SW_MAXIMIZE
    [InlineData(1, 1)] // SW_SHOWNORMAL
    public void AMinimizedWindow_ComesBackAsItWas(int before, uint after)
    {
        const uint overlappedWindow = 0x00CF0000;
        const int minimize = 6;
        IntPtr window = CreateWindowExW(0, "STATIC", string.Empty, overlappedWindow, 10, 10, 200, 100, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
        Assert.NotEqual(IntPtr.Zero, window);
        try
        {
            _ = NativeWindows.ShowWindow(window, before);
            _ = NativeWindows.ShowWindow(window, minimize);
            Assert.True(NativeWindows.IsIconic(window), "it should be minimized; without that this test proves nothing");

            ComposeSurface.ShowAgainWhereItStood(window);
            Assert.Equal(after, ShownAs(window));

            // And one that is not minimized stays as it is.
            ComposeSurface.ShowAgainWhereItStood(window);
            Assert.Equal(after, ShownAs(window));
        }
        finally
        {
            _ = DestroyWindow(window);
        }
    }

    private static uint ShownAs(IntPtr window)
    {
        NativeWindows.WINDOWPLACEMENT placement = new() { Length = (uint)Marshal.SizeOf<NativeWindows.WINDOWPLACEMENT>() };
        Assert.True(NativeWindows.GetWindowPlacement(window, ref placement));
        return placement.ShowCommand;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateWindowExW(
        uint extendedStyle, string className, string windowName, uint style, int x, int y, int width, int height,
        IntPtr parent, IntPtr menu, IntPtr instance, IntPtr parameter);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DestroyWindow(IntPtr window);

    /// <summary>The draft's own window in these tests.</summary>
    private static readonly IntPtr Draft = new(1);

    [Fact]
    public void Hide_TakesTheDraftsWindow_OnceThePromotionShowedIt()
    {
        var before = new[] { W(1, false), W(2, true) };
        var after = new[] { W(1, true), W(2, true) };

        Assert.Equal(new[] { Draft }, ComposeSurface.SelectWindowsToHide(before, after, Draft));
    }

    [Fact]
    public void Hide_LeavesAWindowTheUserOpenedMeanwhile()
    {
        // The user opens a mail while the draft's window is up for a moment. It became visible during the
        // promotion too, and hiding it would take the user's mail off the screen.
        var before = new[] { W(1, false), W(2, true), W(3, false) };
        var after = new[] { W(1, true), W(2, true), W(3, true), W(99, true) };

        Assert.Equal(new[] { Draft }, ComposeSurface.SelectWindowsToHide(before, after, Draft));
    }

    [Theory]
    [InlineData(0)] // Outlook would not name the draft's window
    [InlineData(777)] // or named one that is no top-level window of its own
    public void Hide_WithTheDraftsWindowUnknown_TakesWhateverThePromotionShowed(int named)
    {
        // Activate may also materialise a window that did not exist at entry. The rule is a set
        // difference over VISIBLE handles precisely so a brand-new handle is covered.
        var before = new[] { W(1, false), W(2, true) };
        var after = new[] { W(1, true), W(2, true), W(99, true) };

        Assert.Equal(new[] { new IntPtr(1), new IntPtr(99) }, ComposeSurface.SelectWindowsToHide(before, after, new IntPtr(named)));
    }

    [Fact]
    public void Hide_NeverTakesAWindowTheUserAlreadyHadOpen_TheDraftsOwnIncluded()
    {
        // The whole windowed-Outlook case: every window was visible before, so promotion
        // has nothing to hide and the user's session is untouched - a draft the user is looking at too.
        var windows = new[] { W(1, true), W(2, true), W(3, true) };

        Assert.Empty(ComposeSurface.SelectWindowsToHide(windows, windows, Draft));
        Assert.Empty(ComposeSurface.SelectWindowsToHide(windows, windows, IntPtr.Zero));
    }

    [Fact]
    public void Hide_IgnoresWindowsThatWentAwayOrStayedInvisible()
    {
        var before = new[] { W(1, false), W(2, true) };
        var after = new[] { W(1, false) }; // 2 closed, 1 still invisible

        Assert.Empty(ComposeSurface.SelectWindowsToHide(before, after, Draft));
        Assert.Empty(ComposeSurface.SelectWindowsToHide(before, after, IntPtr.Zero));
    }

    [Fact]
    public void Hide_TakesNothing_WhenItIsNotKnownWhatShowedBefore()
    {
        // With the first look missing, a window that shows may be the user's: until 2026-12-21 every one of them was hidden then.
        Assert.Empty(ComposeSurface.SelectWindowsToHide(null, new[] { W(1, true), W(5, true) }, Draft));
        Assert.Empty(ComposeSurface.SelectWindowsToHide(null, new[] { W(5, true) }, IntPtr.Zero));
        Assert.Empty(ComposeSurface.SelectWindowsToHide(new[] { W(1, false) }, null, Draft));
    }

    [Fact]
    public void Hide_NeverTakesAWindowThatWasVisible_InAnyArrangement()
    {
        // Property check across every arrangement of three windows, the draft's named and not: a handle selected for
        // hiding is by construction NOT visible at entry, the invariant the safety argument rests on.
        for (int mask = 0; mask < 8; mask++)
        {
            var before = new[]
            {
                W(1, (mask & 1) != 0),
                W(2, (mask & 2) != 0),
                W(3, (mask & 4) != 0),
            };
            var after = new[] { W(1, true), W(2, true), W(3, true) };
            HashSet<IntPtr> visibleBefore = before.Where(w => w.Visible).Select(w => w.Handle).ToHashSet();

            foreach (IntPtr draftWindow in new[] { Draft, IntPtr.Zero })
            {
                foreach (IntPtr h in ComposeSurface.SelectWindowsToHide(before, after, draftWindow))
                {
                    Assert.DoesNotContain(h, visibleBefore);
                }
            }
        }
    }
}
