// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// C# 5, nothing else of Core, and the usings inside the namespace: the testbed's scripts that look at windows compile this
// file with Windows PowerShell 5.1's Add-Type, the .NET Framework's C# 5 compiler, after a source of their own whose usings
// come first. A script's process can compile it once: a second Add-Type fails, because the type already exists.
namespace OutlookAI.Core.AddIn
{
    using System;
    using System.Runtime.InteropServices;
    using System.Text;

    /// <summary>
    /// The Win32 window calls OutlookAI makes: finding a process's top-level windows, reading their state and placing them.
    /// Nothing here finds Outlook: a caller passes the window or the process.
    /// </summary>
    public static partial class NativeWindows
    {
        public const uint SWP_NOSIZE = 0x0001;

        public const uint SWP_NOZORDER = 0x0004;

        public const uint RDW_INVALIDATE = 0x0001;

        public const uint RDW_ERASE = 0x0004;

        /// <summary><c>RedrawWindow</c>: the edge Windows draws around the window too.</summary>
        public const uint RDW_FRAME = 0x0400;

        public const uint SWP_NOACTIVATE = 0x0010;

        public const int SW_HIDE = 0;

        /// <summary><c>ShowWindow</c>: show a minimized window again where it stood.</summary>
        public const int SW_RESTORE = 9;

        public const uint MONITORINFOF_PRIMARY = 0x00000001;

        /// <summary><see cref="DwmSetWindowAttribute"/>: a dark title bar. Windows 10 20H1 and later.</summary>
        public const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;

        /// <summary><see cref="SetThreadDpiAwarenessContext"/>: places and sizes in real pixels, on every monitor.</summary>
        public static readonly IntPtr DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = new IntPtr(-4);

        /// <summary>The callback <see cref="EnumWindows"/> calls once per top-level window; false stops it.</summary>
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        /// <summary>The callback <see cref="EnumDisplayMonitors"/> calls once per monitor; false stops it.</summary>
        public delegate bool MonitorEnumProc(IntPtr monitor, IntPtr deviceContext, ref RECT bounds, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left;

            public int Top;

            public int Right;

            public int Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;

            public int Y;
        }

        /// <summary>One monitor, as <see cref="GetMonitorInfo"/> gives it; <see cref="Size"/> is set before the call.</summary>
        [StructLayout(LayoutKind.Sequential)]
        public struct MONITORINFO
        {
            public uint Size;

            public RECT Bounds;

            /// <summary>The part of it the taskbar leaves free.</summary>
            public RECT Work;

            public uint Flags;
        }

        /// <summary>
        /// How a window is shown and where it stands when it is neither minimized nor maximized;
        /// <see cref="Length"/> is set before the call.
        /// </summary>
        [StructLayout(LayoutKind.Sequential)]
        public struct WINDOWPLACEMENT
        {
            public uint Length;

            public uint Flags;

            /// <summary>The show state: 1 normal, 2 minimized, 3 maximized.</summary>
            public uint ShowCommand;

            public POINT MinPosition;

            public POINT MaxPosition;

            /// <summary>The window's place when it is restored, in workspace coordinates.</summary>
            public RECT NormalPosition;
        }

        /// <summary>Has a window painted again, whole when both <paramref name="area"/> and <paramref name="region"/> are zero.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool RedrawWindow(IntPtr hWnd, IntPtr area, IntPtr region, uint flags);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        /// <summary>Whether the window has the visible style. A minimized window has it too, and one Windows keeps off the screen (cloaked).</summary>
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

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetWindowPos(IntPtr hWnd, IntPtr insertAfter, int x, int y, int cx, int cy, uint flags);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumDisplayMonitors(IntPtr deviceContext, IntPtr clip, MonitorEnumProc callback, IntPtr lParam);

        [DllImport("user32.dll", EntryPoint = "GetMonitorInfoW")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetMonitorInfo(IntPtr monitor, ref MONITORINFO info);

        /// <summary>
        /// How the calling thread's window coordinates are scaled from here on; the answer is how they were, zero when
        /// Windows did not take it. Windows 10 1607 and later: before that the call does not exist.
        /// </summary>
        [DllImport("user32.dll")]
        public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWindowPlacement(IntPtr hWnd, ref WINDOWPLACEMENT placement);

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

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassNameW(IntPtr hWnd, StringBuilder className, int maxCount);

        /// <summary>The window's class name; empty when Windows will not say. A class name is at most 256 characters long.</summary>
        public static string ClassNameOf(IntPtr hWnd)
        {
            StringBuilder className = new StringBuilder(256);
            return GetClassNameW(hWnd, className, className.Capacity) > 0 ? className.ToString() : string.Empty;
        }

        /// <summary>Whether the window takes input. A window is switched off while a dialog of its own is open over it.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowEnabled(IntPtr hWnd);

        /// <summary>Whether the window's thread has stopped taking messages, by the judgement Explorer greys out a window on.</summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsHungAppWindow(IntPtr hWnd);

        /// <summary>When the message came that this thread took last, in milliseconds as <c>Environment.TickCount</c> counts them.</summary>
        [DllImport("user32.dll")]
        public static extern int GetMessageTime();

        [DllImport("kernel32.dll")]
        public static extern uint GetCurrentProcessId();
    }
}
