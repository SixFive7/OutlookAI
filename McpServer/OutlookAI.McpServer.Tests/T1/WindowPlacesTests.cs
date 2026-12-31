// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Where a window stands on the monitors, and where it goes when a person cannot reach it: the rules behind every window
/// OutlookAI opens (<see cref="WindowPlaces"/>). The desktop here has a wide primary monitor, one upright to its left - so
/// with coordinates below zero - and one to its right, each with a taskbar 40 pixels high at the bottom.
/// </summary>
public sealed class WindowPlacesTests
{
    private static readonly MonitorArea Primary = new(Rect(0, 0, 1920, 1080), Rect(0, 0, 1920, 1040), primary: true);
    private static readonly MonitorArea Left = new(Rect(-1080, -400, 0, 1520), Rect(-1080, -400, 0, 1480), primary: false);
    private static readonly MonitorArea Right = new(Rect(1920, 0, 4480, 1440), Rect(1920, 0, 4480, 1400), primary: false);

    /// <summary>The desktop, the primary monitor not the first one on purpose: the rules may not lean on the order.</summary>
    private static readonly MonitorArea[] Desktop = { Left, Primary, Right };

    private static readonly MonitorArea[] PrimaryAlone = { Primary };

    /// <summary>Where 3.1.0.325 left the windows it had moved out of sight, at the size Outlook gives a new mail on a test machine.</summary>
    private static readonly NativeWindows.RECT Parked = Rect(-32000, -32000, -31232, -31481);

    [Theory]
    [InlineData(100, 100, 868, 619, true)] // in the open
    [InlineData(-8, -8, 1928, 1048, true)] // maximized: Windows lets the border run over the edge
    [InlineData(-900, -300, -132, 219, true)] // on the monitor to the left, where every coordinate is below zero
    [InlineData(1700, 100, 2468, 619, true)] // across two monitors, enough of the title bar on each
    [InlineData(1000, 900, 1768, 1419, true)] // its lower half below the screen: the title bar is what counts
    [InlineData(1000, 1030, 1768, 1549, false)] // the title bar behind the taskbar
    [InlineData(1000, -40, 1768, 479, false)] // the title bar above the top edge
    [InlineData(-32000, -32000, -31232, -31481, false)] // on no monitor
    public void AWindowIsReachable_WhenItsTitleBarLiesInTheFreePartOfAMonitor(int left, int top, int right, int bottom, bool reachable)
    {
        Assert.Equal(reachable, WindowPlaces.IsReachable(Rect(left, top, right, bottom), Desktop));
    }

    [Fact]
    public void ANarrowStripOfTheTitleBar_IsNotEnough_UnlessTheWindowIsNoWider()
    {
        Assert.False(WindowPlaces.IsReachable(Rect(1860, 100, 2628, 619), PrimaryAlone)); // 60 pixels of it
        Assert.True(WindowPlaces.IsReachable(Rect(1800, 100, 2568, 619), PrimaryAlone)); // 120
        Assert.True(WindowPlaces.IsReachable(Rect(1860, 100, 1920, 200), PrimaryAlone)); // the whole of a window 60 wide
    }

    [Fact]
    public void AWindowWithNoSize_OrNoMonitorKnown_IsNotReachable()
    {
        Assert.False(WindowPlaces.IsReachable(Rect(100, 100, 100, 100), Desktop));
        Assert.False(WindowPlaces.IsReachable(Rect(100, 100, 868, 619), Array.Empty<MonitorArea>()));
        Assert.False(WindowPlaces.IsReachable(Rect(100, 100, 868, 619), null!));
    }

    [Fact]
    public void TheMonitorOfAWindow_IsTheOneMostOfItLiesOn_AndNoneWhenItLiesOnNone()
    {
        Assert.Same(Primary, WindowPlaces.MonitorOf(Rect(1500, 100, 2268, 619), Desktop));
        Assert.Same(Right, WindowPlaces.MonitorOf(Rect(1700, 100, 2468, 619), Desktop));
        Assert.Same(Left, WindowPlaces.MonitorOf(Rect(-900, -300, -132, 219), Desktop));
        Assert.Null(WindowPlaces.MonitorOf(Parked, Desktop));
        Assert.Null(WindowPlaces.MonitorOf(Rect(100, 100, 868, 619), null!));
    }

    [Fact]
    public void AWindowWithinReach_StaysWhereItIs()
    {
        NativeWindows.RECT place = Rect(-900, -300, -132, 219);
        AssertPlace(place, WindowPlaces.WithinReach(place, Desktop));
    }

    [Fact]
    public void AWindowOnNoMonitor_GoesToTheMiddleOfThePrimaryOne_NotToTheNearest()
    {
        // The nearest one to the parking place is whichever stands furthest left - not where a person expects a new mail.
        AssertPlace(Rect(576, 260, 1344, 779), WindowPlaces.WithinReach(Parked, Desktop));
    }

    [Fact]
    public void AWindowOnNoMonitor_LargerThanThePrimaryOne_IsCutToItsFreePart()
    {
        AssertPlace(Rect(0, 0, 1920, 1040), WindowPlaces.WithinReach(Rect(-32000, -32000, -29120, -29500), Desktop));
    }

    [Theory]
    [InlineData(1000, -40, 1768, 479, 1000, 0, 1768, 519)] // the title bar above the top edge: down by as much as it takes
    [InlineData(1000, 1030, 1768, 1549, 1000, 521, 1768, 1040)] // behind the taskbar: up until the whole window is free
    [InlineData(-700, 100, 68, 619, 0, 100, 768, 619)] // 68 pixels of it on the only monitor: to the right
    public void AWindowPartlyOnAMonitor_MovesTheLeastThatBringsItIntoTheFreePart(
        int left, int top, int right, int bottom, int toLeft, int toTop, int toRight, int toBottom)
    {
        AssertPlace(Rect(toLeft, toTop, toRight, toBottom), WindowPlaces.WithinReach(Rect(left, top, right, bottom), PrimaryAlone));
    }

    [Fact]
    public void WhereverAWindowStood_ItIsWithinReachAfterwards()
    {
        foreach (MonitorArea[] desktop in new[] { Desktop, PrimaryAlone })
        {
            for (int left = -33000; left <= 6000; left += 437)
            {
                for (int top = -33000; top <= 3000; top += 389)
                {
                    foreach ((int width, int height) in new[] { (768, 519), (2880, 1563), (60, 20) })
                    {
                        NativeWindows.RECT place = Rect(left, top, left + width, top + height);
                        NativeWindows.RECT moved = WindowPlaces.WithinReach(place, desktop);
                        Assert.True(WindowPlaces.IsReachable(moved, desktop), $"({left},{top}) {width}x{height} went to ({moved.Left},{moved.Top}), which nobody can reach");
                        Assert.True(moved.Right - moved.Left <= width && moved.Bottom - moved.Top <= height, "a window never grows");
                    }
                }
            }
        }
    }

    [Fact]
    public void WithNoMonitorKnown_AWindowStaysWhereItIs()
    {
        AssertPlace(Parked, WindowPlaces.WithinReach(Parked, Array.Empty<MonitorArea>()));
        AssertPlace(Parked, WindowPlaces.WithinReach(Parked, null!));
    }

    internal static NativeWindows.RECT Rect(int left, int top, int right, int bottom)
    {
        return new NativeWindows.RECT { Left = left, Top = top, Right = right, Bottom = bottom };
    }

    internal static void AssertPlace(NativeWindows.RECT expected, NativeWindows.RECT actual)
    {
        Assert.Equal((expected.Left, expected.Top, expected.Right, expected.Bottom), (actual.Left, actual.Top, actual.Right, actual.Bottom));
    }
}
