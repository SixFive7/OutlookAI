// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>One monitor: the whole of it, the part the taskbar leaves free, and whether it is the primary one.</summary>
    public sealed class MonitorArea
    {
        public MonitorArea(NativeWindows.RECT bounds, NativeWindows.RECT work, bool primary)
        {
            Bounds = bounds;
            Work = work;
            Primary = primary;
        }

        /// <summary>The whole monitor, in screen coordinates.</summary>
        public NativeWindows.RECT Bounds { get; }

        /// <summary>The part of it the taskbar leaves free.</summary>
        public NativeWindows.RECT Work { get; }

        public bool Primary { get; }
    }

    /// <summary>
    /// Where a window stands on the monitors that are there now, and where it goes when a person cannot reach it: pure
    /// rules over rectangles, so T1 proves them without a window manager. A window counts as reachable when enough of its
    /// top edge - what a person takes hold of to move it - lies in the free part of some monitor.
    /// </summary>
    public static class WindowPlaces
    {
        /// <summary>How far down from a window's top edge a person can still take hold of its title bar.</summary>
        internal const int TitleStripHeight = 32;

        /// <summary>How much of the title bar's width has to be on one monitor - or the whole of it, on a narrower window.</summary>
        internal const int ReachableWidth = 120;

        /// <summary>How much of the title strip's height has to be on that monitor.</summary>
        internal const int ReachableHeight = 12;

        /// <summary>True when a person can see the top of a window at <paramref name="window"/> on one of the monitors, and take hold of it.</summary>
        public static bool IsReachable(NativeWindows.RECT window, IReadOnlyList<MonitorArea> monitors)
        {
            int width = window.Right - window.Left;
            int height = window.Bottom - window.Top;
            if (monitors == null || width <= 0 || height <= 0)
            {
                return false;
            }

            NativeWindows.RECT strip = window;
            strip.Bottom = window.Top + Math.Min(height, TitleStripHeight);
            foreach (MonitorArea monitor in monitors)
            {
                NativeWindows.RECT seen = Intersection(strip, monitor.Work);
                if (seen.Right - seen.Left >= Math.Min(width, ReachableWidth)
                    && seen.Bottom - seen.Top >= Math.Min(height, ReachableHeight))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>The monitor most of <paramref name="window"/> lies on; null when it lies on none.</summary>
        public static MonitorArea? MonitorOf(NativeWindows.RECT window, IReadOnlyList<MonitorArea> monitors)
        {
            MonitorArea? best = null;
            long most = 0;
            if (monitors == null)
            {
                return null;
            }

            foreach (MonitorArea monitor in monitors)
            {
                NativeWindows.RECT seen = Intersection(window, monitor.Bounds);
                long area = Math.Max(0L, seen.Right - seen.Left) * Math.Max(0L, seen.Bottom - seen.Top);
                if (area > most)
                {
                    most = area;
                    best = monitor;
                }
            }

            return best;
        }

        /// <summary>
        /// Where a window at <paramref name="window"/> has to stand for a person to see it and take hold of it. It stays
        /// where it is when it is within reach already, or when no monitor is known; one that lies partly on a monitor
        /// moves the least that brings it into that monitor's free part; and one that lies on none goes to the middle of
        /// the primary monitor, not to the nearest one, which for a window far to the left is whichever happens to stand
        /// there. It keeps its size, cut to what is free.
        /// </summary>
        public static NativeWindows.RECT WithinReach(NativeWindows.RECT window, IReadOnlyList<MonitorArea> monitors)
        {
            if (monitors == null || monitors.Count == 0 || IsReachable(window, monitors))
            {
                return window;
            }

            MonitorArea? lyingOn = MonitorOf(window, monitors);
            NativeWindows.RECT free = (lyingOn ?? monitors.FirstOrDefault(m => m.Primary) ?? monitors[0]).Work;
            int width = Math.Min(window.Right - window.Left, free.Right - free.Left);
            int height = Math.Min(window.Bottom - window.Top, free.Bottom - free.Top);
            int left = lyingOn == null
                ? free.Left + ((free.Right - free.Left - width) / 2)
                : Math.Max(free.Left, Math.Min(window.Left, free.Right - width));
            int top = lyingOn == null
                ? free.Top + ((free.Bottom - free.Top - height) / 2)
                : Math.Max(free.Top, Math.Min(window.Top, free.Bottom - height));
            return new NativeWindows.RECT { Left = left, Top = top, Right = left + width, Bottom = top + height };
        }

        /// <summary>The monitors of the desktop now, the primary one first; empty when Windows will not say.</summary>
        public static IReadOnlyList<MonitorArea> Monitors()
        {
            List<MonitorArea> monitors = new List<MonitorArea>();
            _ = NativeWindows.EnumDisplayMonitors(
                IntPtr.Zero,
                IntPtr.Zero,
                (IntPtr monitor, IntPtr deviceContext, ref NativeWindows.RECT bounds, IntPtr lParam) =>
                {
                    NativeWindows.MONITORINFO info = new NativeWindows.MONITORINFO
                    {
                        Size = (uint)System.Runtime.InteropServices.Marshal.SizeOf(typeof(NativeWindows.MONITORINFO)),
                    };
                    if (NativeWindows.GetMonitorInfo(monitor, ref info))
                    {
                        MonitorArea area = new MonitorArea(info.Bounds, info.Work, (info.Flags & NativeWindows.MONITORINFOF_PRIMARY) != 0);
                        monitors.Insert(area.Primary ? 0 : monitors.Count, area);
                    }

                    return true;
                },
                IntPtr.Zero);
            return monitors;
        }

        /// <summary>What two rectangles share; a width or height below zero says they share nothing.</summary>
        private static NativeWindows.RECT Intersection(NativeWindows.RECT a, NativeWindows.RECT b)
        {
            return new NativeWindows.RECT
            {
                Left = Math.Max(a.Left, b.Left),
                Top = Math.Max(a.Top, b.Top),
                Right = Math.Min(a.Right, b.Right),
                Bottom = Math.Min(a.Bottom, b.Bottom),
            };
        }
    }
}
