// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// C# 5, AND NOTHING ELSE OF CORE, WITH THE USINGS INSIDE THE NAMESPACE: the testbed's scripts that look at windows
// compile this file with Add-Type after a source of their own, whose usings come first (Q171 (c), the survey's
// P10), and Windows PowerShell 5.1's Add-Type is the .NET Framework's C# 5 compiler. NativeWindows.OleWindow.cs
// holds the part only Core's code compiles. A script's process compiles it once: a second Add-Type of another
// source that carries it fails, the type already existing.
namespace OutlookAI.Core.AddIn
{
    using System;
    using System.Runtime.InteropServices;
    using System.Text;

    /// <summary>
    /// The Win32 window calls OutlookAI makes: finding a process's top-level windows, reading their
    /// state and placing them. One set of declarations for Core, the add-in and the testbed's scripts (the
    /// code-sharing refactor's stage S4, survey group A09, and Q171 (c) for the scripts' P10); until then
    /// each file that needed them declared its own, each a different subset. Nothing here finds Outlook: a
    /// caller passes the window or the process.
    /// </summary>
    public static partial class NativeWindows
    {
        /// <summary><c>SetWindowPos</c>: keep the window's size.</summary>
        public const uint SWP_NOSIZE = 0x0001;

        /// <summary><c>SetWindowPos</c>: keep the window's place in the Z order.</summary>
        public const uint SWP_NOZORDER = 0x0004;

        /// <summary><c>RedrawWindow</c>: the window has to be painted again.</summary>
        public const uint RDW_INVALIDATE = 0x0001;

        /// <summary><c>RedrawWindow</c>: its background too.</summary>
        public const uint RDW_ERASE = 0x0004;

        /// <summary><c>RedrawWindow</c>: the edge Windows draws around it too.</summary>
        public const uint RDW_FRAME = 0x0400;

        /// <summary><c>SetWindowPos</c>: do not activate the window.</summary>
        public const uint SWP_NOACTIVATE = 0x0010;

        /// <summary><c>ShowWindow</c>: hide the window.</summary>
        public const int SW_HIDE = 0;

        /// <summary><c>ShowWindow</c>: show a minimized window again where it stood.</summary>
        public const int SW_RESTORE = 9;

        /// <summary><c>GetMonitorInfo</c>: the monitor is the primary one.</summary>
        public const uint MONITORINFOF_PRIMARY = 0x00000001;

        /// <summary><see cref="DwmSetWindowAttribute"/>: a dark title bar. Windows 10 20H1 and later.</summary>
        public const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;

        /// <summary><see cref="SetThreadDpiAwarenessContext"/>: places and sizes in real pixels, on every monitor.</summary>
        public static readonly IntPtr DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = new IntPtr(-4);

        /// <summary>The callback <see cref="EnumWindows"/> calls once per top-level window; false stops it.</summary>
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        /// <summary>The callback <see cref="EnumDisplayMonitors"/> calls once per monitor; false stops it.</summary>
        public delegate bool MonitorEnumProc(IntPtr monitor, IntPtr deviceContext, ref RECT bounds, IntPtr lParam);

        /// <summary>A window's rectangle in screen coordinates.</summary>
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            /// <summary>The left edge.</summary>
            public int Left;

            /// <summary>The top edge.</summary>
            public int Top;

            /// <summary>The right edge.</summary>
            public int Right;

            /// <summary>The bottom edge.</summary>
            public int Bottom;
        }

        /// <summary>A point in screen coordinates.</summary>
        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            /// <summary>The horizontal coordinate.</summary>
            public int X;

            /// <summary>The vertical coordinate.</summary>
            public int Y;
        }

        /// <summary>One monitor, as <see cref="GetMonitorInfo"/> gives it; <see cref="Size"/> is set before the call.</summary>
        [StructLayout(LayoutKind.Sequential)]
        public struct MONITORINFO
        {
            /// <summary>The structure's size in bytes.</summary>
            public uint Size;

            /// <summary>The whole monitor, in screen coordinates.</summary>
            public RECT Bounds;

            /// <summary>The part of it the taskbar leaves free.</summary>
            public RECT Work;

            /// <summary><see cref="MONITORINFOF_PRIMARY"/> on the primary monitor.</summary>
            public uint Flags;
        }

        /// <summary>
        /// How a window is shown and where it stands when it is neither minimized nor maximized;
        /// <see cref="Length"/> is set before the call.
        /// </summary>
        [StructLayout(LayoutKind.Sequential)]
        public struct WINDOWPLACEMENT
        {
            /// <summary>The structure's size in bytes.</summary>
            public uint Length;

            /// <summary>WPF_ flags.</summary>
            public uint Flags;

            /// <summary>The show state: 1 normal, 2 minimized, 3 maximized.</summary>
            public uint ShowCommand;

            /// <summary>Where the window's corner is when it is minimized.</summary>
            public POINT MinPosition;

            /// <summary>Where the window's corner is when it is maximized.</summary>
            public POINT MaxPosition;

            /// <summary>The window's place when it is restored, in workspace coordinates.</summary>
            public RECT NormalPosition;
        }

        /// <summary>Has a window painted again, whole when both <paramref name="area"/> and <paramref name="region"/> are zero.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool RedrawWindow(IntPtr hWnd, IntPtr area, IntPtr region, uint flags);

        /// <summary>Calls <paramref name="callback"/> for every top-level window.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

        /// <summary>The thread that made the window, and the process it belongs to.</summary>
        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        /// <summary>
        /// Whether the window has the visible style - TRUE for a minimized window and for a
        /// DWM-cloaked one, which is why it is the right test for "the user might be able to see this".
        /// </summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        /// <summary>Whether the handle still names a window.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindow(IntPtr hWnd);

        /// <summary>Whether the window is minimized.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsIconic(IntPtr hWnd);

        /// <summary>The window's rectangle in screen coordinates.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

        /// <summary>Moves, sizes or reorders the window, as <paramref name="flags"/> say.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetWindowPos(IntPtr hWnd, IntPtr insertAfter, int x, int y, int cx, int cy, uint flags);

        /// <summary>Calls <paramref name="callback"/> for every monitor of the desktop.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumDisplayMonitors(IntPtr deviceContext, IntPtr clip, MonitorEnumProc callback, IntPtr lParam);

        /// <summary>One monitor's place and the part of it that is free.</summary>
        [DllImport("user32.dll", EntryPoint = "GetMonitorInfoW")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetMonitorInfo(IntPtr monitor, ref MONITORINFO info);

        /// <summary>
        /// How the calling thread's window coordinates are scaled from here on; the answer is how they were, zero when
        /// Windows did not take it. Windows 10 1607 and later: before that the call does not exist.
        /// </summary>
        [DllImport("user32.dll")]
        public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);

        /// <summary>The window's show state and its restored place.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWindowPlacement(IntPtr hWnd, ref WINDOWPLACEMENT placement);

        /// <summary>Shows or hides the window.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool ShowWindow(IntPtr hWnd, int cmdShow);

        /// <summary><see cref="ShowWindow"/>, carried out by the window's own thread once it takes messages.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool ShowWindowAsync(IntPtr hWnd, int cmdShow);

        /// <summary>Sets how Windows draws the window's frame; zero when Windows took it.</summary>
        [DllImport("dwmapi.dll")]
        public static extern int DwmSetWindowAttribute(IntPtr hWnd, int attribute, ref int value, int size);

        /// <summary>The theme Windows takes the window's parts from, its scroll bars for one; null for the one it has by itself. Zero when Windows took it.</summary>
        [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)]
        public static extern int SetWindowTheme(IntPtr hWnd, string application, string parts);

        /// <summary>The window's class name, into <paramref name="className"/>.</summary>
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassNameW(IntPtr hWnd, StringBuilder className, int maxCount);

        /// <summary>
        /// The window's class name, the name its class was registered under; empty when Windows will not say. A class
        /// name is at most 256 characters long.
        /// </summary>
        public static string ClassNameOf(IntPtr hWnd)
        {
            StringBuilder className = new StringBuilder(256);
            return GetClassNameW(hWnd, className, className.Capacity) > 0 ? className.ToString() : string.Empty;
        }

        /// <summary>Whether the window takes input. A window is switched off while a dialog of its own is open over it.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowEnabled(IntPtr hWnd);

        /// <summary>
        /// Windows' own judgement: true when the window's thread has stopped servicing
        /// its message queue. This is the same signal Explorer uses to grey out a
        /// window and offer to close it.
        /// </summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsHungAppWindow(IntPtr hWnd);

        /// <summary>When the message came that this thread took last, in milliseconds as <c>Environment.TickCount</c> counts them.</summary>
        [DllImport("user32.dll")]
        public static extern int GetMessageTime();

        /// <summary>This process's id, as Windows numbers it.</summary>
        [DllImport("kernel32.dll")]
        public static extern uint GetCurrentProcessId();
    }
}
