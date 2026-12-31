// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The Win32 calls the live tests make that the product does not, declared once: the screen capture's and
/// the visible-window census's, and those the pane tests, the compose probe and the restart helper each
/// declared for themselves (the code-sharing refactor's S5a, the survey's A09). The window calls the product
/// makes too are Core's <see cref="NativeWindows"/>, which the tests call; a call one test file alone makes
/// stays in that file.
/// </summary>
internal static class TestWin32
{
    /// <summary>DwmGetWindowAttribute's window frame as drawn, a <see cref="NativeWindows.RECT"/>.</summary>
    internal const int DWMWA_EXTENDED_FRAME_BOUNDS = 9;

    /// <summary>Non-zero when DWM cloaks the window: drawn nowhere, though IsWindowVisible says TRUE.</summary>
    internal const int DWMWA_CLOAKED = 14;

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    internal static extern IntPtr FindWindowW(string? lpClassName, string? lpWindowName);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    internal static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool SetCursorPos(int x, int y);

    /// <summary>
    /// The count by which Windows keeps the time of the last key or click. <c>Environment.TickCount</c> is another one: up to
    /// 16 ms ahead of it (.NET 11.0.1, 2026-12-30), and without the time the machine slept.
    /// </summary>
    [DllImport("kernel32.dll")]
    internal static extern int GetTickCount();

    /// <summary>
    /// Asks for the foreground for a window the way a program a person clicked would have it: attached to the input of
    /// whatever has it now, so Windows' foreground lock lets the window have it. Whether it got it is
    /// <see cref="GetForegroundWindow"/>'s to say.
    /// </summary>
    internal static void TakeForeground(IntPtr window)
    {
        IntPtr current = GetForegroundWindow();
        uint mine = GetCurrentThreadId();
        uint theirs = current == IntPtr.Zero ? 0 : NativeWindows.GetWindowThreadProcessId(current, out _);
        bool attached = theirs != 0 && theirs != mine && AttachThreadInput(mine, theirs, true);
        try
        {
            _ = BringWindowToTop(window);
            _ = SetForegroundWindow(window);
        }
        finally
        {
            if (attached)
            {
                _ = AttachThreadInput(mine, theirs, false);
            }
        }
    }

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool BringWindowToTop(IntPtr hwnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AttachThreadInput(uint attach, uint attachTo, [MarshalAs(UnmanagedType.Bool)] bool doAttach);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool EnumChildWindows(IntPtr parent, NativeWindows.EnumWindowsProc callback, IntPtr lParam);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    internal static extern int GetWindowTextW(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    internal static extern int GetWindowTextLengthW(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool PostMessageW(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

    [DllImport("dwmapi.dll")]
    internal static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out NativeWindows.RECT pvAttribute, int cbAttribute);

    [DllImport("dwmapi.dll")]
    internal static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out int pvAttribute, int cbAttribute);
}
