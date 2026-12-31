// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    // The part of NativeWindows only Core's code compiles, as NativeWindows.Tooltips.cs is.
    public static partial class NativeWindows
    {
        private const int VerticalBar = 1;
        private const uint RangeAndPage = 0x0001 | 0x0002;

        /// <summary>Whether a box with a vertical scroll bar of its own holds more lines than it shows, by what it told that bar.</summary>
        public static bool HoldsMoreThanItShows(IntPtr box)
        {
            var bar = new SCROLLINFO { Size = (uint)Marshal.SizeOf(typeof(SCROLLINFO)), Mask = RangeAndPage };
            return GetScrollInfo(box, VerticalBar, ref bar) && bar.Page > 0 && bar.Max - bar.Min + 1 > bar.Page;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct SCROLLINFO
        {
            public uint Size;
            public uint Mask;
            public int Min;
            public int Max;
            public uint Page;
            public int Position;
            public int TrackPosition;
        }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetScrollInfo(IntPtr hWnd, int bar, ref SCROLLINFO info);
    }
}
