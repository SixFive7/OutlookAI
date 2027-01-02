// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which window is hidden after a draft's editor was brought up. A wrong choice takes a window off the screen that
/// the person is looking at.
/// <para>
/// The rule goes by Windows' <c>IsWindowVisible</c>, which is true for a minimized window and for one the desktop
/// hides itself, so a minimized Outlook is never taken for a window that OutlookAI may hide. Where each window stands
/// is <see cref="OpenedWindowsTests"/>' subject.
/// </para>
/// </summary>
public class ComposeSurfaceTests
{
    private static ComposeSurface.WindowState W(int handle, bool visible)
        => new ComposeSurface.WindowState(new IntPtr(handle), visible);

    /// <summary>
    /// goto_folder and show_search_results show a minimized Outlook again, and one that was maximized has to come
    /// back maximized.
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
        // The user opens a mail while the draft's window shows for a moment. Hiding it too would take that mail off
        // the screen.
        var before = new[] { W(1, false), W(2, true), W(3, false) };
        var after = new[] { W(1, true), W(2, true), W(3, true), W(99, true) };

        Assert.Equal(new[] { Draft }, ComposeSurface.SelectWindowsToHide(before, after, Draft));
    }

    [Theory]
    [InlineData(0)] // Outlook would not name the draft's window
    [InlineData(777)] // or named one that is no top-level window of its own
    public void Hide_WithTheDraftsWindowUnknown_TakesNothing(int named)
    {
        // Any window that came up can be the user's, or a question Outlook waits on, which nobody could answer hidden.
        var before = new[] { W(1, false), W(2, true) };
        var after = new[] { W(1, true), W(2, true), W(99, true) };

        Assert.Empty(ComposeSurface.SelectWindowsToHide(before, after, new IntPtr(named)));
    }

    [Fact]
    public void Hide_TakesTheDraftsWindow_ThatWasMadeMeanwhile()
    {
        // Activate may also make a window that was not there before. The rule compares what is visible, so a new one counts.
        Assert.Equal(new[] { Draft }, ComposeSurface.SelectWindowsToHide(new[] { W(2, true) }, new[] { W(1, true), W(2, true) }, Draft));
    }

    [Fact]
    public void Hide_NeverTakesAWindowTheUserAlreadyHadOpen_TheDraftsOwnIncluded()
    {
        // Every window was visible before, so nothing is hidden, also not a draft the user is looking at.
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
        // Without the first look, any window that shows may be the user's.
        Assert.Empty(ComposeSurface.SelectWindowsToHide(null, new[] { W(1, true), W(5, true) }, Draft));
        Assert.Empty(ComposeSurface.SelectWindowsToHide(null, new[] { W(5, true) }, IntPtr.Zero));
        Assert.Empty(ComposeSurface.SelectWindowsToHide(new[] { W(1, false) }, null, Draft));
    }

    [Fact]
    public void Hide_NeverTakesAWindowThatWasVisible_InAnyArrangement()
    {
        // Every arrangement of three windows, with the draft's window named and not.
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
