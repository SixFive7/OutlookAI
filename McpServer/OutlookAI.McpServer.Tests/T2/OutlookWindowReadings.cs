// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Where Outlook's own windows stand, read from outside it: each frame's rectangle, its show state and its restored
/// place, and the monitor each lies on - hidden frames too, because Outlook keeps some and uses them again. And the two
/// places Outlook keeps in the registry, for the next message window and the next main window it opens.
/// <para>
/// Nothing here asks Outlook's object model, so a reading can be taken between two calls of the product's: a test opens
/// a draft itself only after the product's last call on it (runbook section 4.15). A title is reduced to the window's
/// kind and whether it carries the run's marker; no subject is written.
/// </para>
/// </summary>
internal static class OutlookWindowReadings
{
    /// <summary>The class of Outlook's own frames: its main window and every message window alike.</summary>
    internal const string FrameClass = "rctrl_renwnd32";

    /// <summary>The registry key (under Outlook's own) that keeps a message window's last place.</summary>
    internal const string MessageWindow = "Message";

    /// <summary>The registry key (under Outlook's own) that keeps the main window's last place.</summary>
    internal const string MainWindow = "Office Explorer";

    private const string OutlookKey = @"Software\Microsoft\Office\16.0\Outlook\";

    private const string PlaceValue = "Frame";

    /// <summary>One of Outlook's frames, as read.</summary>
    internal sealed record Frame(
        IntPtr Handle,
        string Kind,
        bool Tagged,
        bool Visible,
        bool Minimized,
        bool Cloaked,
        NativeWindows.RECT Rect,
        int Monitor,
        bool Reachable,
        uint ShowCommand,
        NativeWindows.RECT Normal,
        int NormalMonitor)
    {
        /// <summary>True when the frame stands exactly where the product parked a window until 2026-12-21.</summary>
        public bool AtTheParkingPlace => Rect.Left == Q149Native.ParkX && Rect.Top == Q149Native.ParkY;

        /// <summary>One line: the handle, what it is, whether it shows, where it stands and on which monitor (0: none).</summary>
        public string Describe(ISet<IntPtr>? known = null)
        {
            return string.Create(
                CultureInfo.InvariantCulture,
                $"0x{Handle.ToInt64():X} {Kind}{(Tagged ? " tagged" : string.Empty)}{(known == null ? string.Empty : known.Contains(Handle) ? " was-there" : " NEW")} "
                + $"{(Visible ? "visible" : "hidden")}{(Minimized ? " minimized" : string.Empty)}{(Cloaked ? " cloaked" : string.Empty)} "
                + $"rect={Text(Rect)} monitor={Monitor} reachable={Reachable} show={ShowCommand} normal={Text(Normal)} normalMonitor={NormalMonitor}");
        }
    }

    /// <summary>Outlook's frames now, with the monitors as they are now. <paramref name="marker"/> is the run's.</summary>
    internal static IReadOnlyList<Frame> Take(string marker)
    {
        IReadOnlyList<MonitorArea> monitors = WindowPlaces.Monitors();
        List<Frame> frames = new();
        foreach (ComposeSurface.WindowState window in ComposeSurface.SnapshotOutlookWindows())
        {
            if (!string.Equals(NativeWindows.ClassNameOf(window.Handle), FrameClass, StringComparison.Ordinal)
                || !NativeWindows.GetWindowRect(window.Handle, out NativeWindows.RECT rect))
            {
                continue;
            }

            NativeWindows.WINDOWPLACEMENT placement = new() { Length = (uint)Marshal.SizeOf<NativeWindows.WINDOWPLACEMENT>() };
            _ = NativeWindows.GetWindowPlacement(window.Handle, ref placement);
            string title = TitleOf(window.Handle);
            bool cloaked = TestWin32.DwmGetWindowAttribute(window.Handle, TestWin32.DWMWA_CLOAKED, out int c, sizeof(int)) == 0 && c != 0;
            frames.Add(new Frame(
                window.Handle,
                KindOf(title),
                title.Contains(marker, StringComparison.Ordinal),
                window.Visible,
                NativeWindows.IsIconic(window.Handle),
                cloaked,
                rect,
                NumberOf(rect, monitors),
                WindowPlaces.IsReachable(rect, monitors),
                placement.ShowCommand,
                placement.NormalPosition,
                NumberOf(placement.NormalPosition, monitors)));
        }

        return frames;
    }

    /// <summary>
    /// True when <paramref name="window"/> is one of Outlook's frames, shown and not minimized, of real size, and on no
    /// monitor: a window a person sees in the taskbar and nowhere else. False while Windows names no monitor at all.
    /// </summary>
    internal static bool ShownOnNoMonitor(IntPtr window)
    {
        if (!NativeWindows.IsWindowVisible(window)
            || NativeWindows.IsIconic(window)
            || !string.Equals(NativeWindows.ClassNameOf(window), FrameClass, StringComparison.Ordinal)
            || !NativeWindows.GetWindowRect(window, out NativeWindows.RECT rect)
            || IsEmpty(rect))
        {
            return false;
        }

        IReadOnlyList<MonitorArea> monitors = WindowPlaces.Monitors();
        return monitors.Count > 0 && WindowPlaces.MonitorOf(rect, monitors) == null;
    }

    /// <summary>True when <paramref name="rect"/> has no width or no height: a frame Outlook keeps with no place at all.</summary>
    internal static bool IsEmpty(NativeWindows.RECT rect)
    {
        return rect.Right <= rect.Left || rect.Bottom <= rect.Top;
    }

    /// <summary>The monitors, one line each: the whole of it, the free part, and whether it is the primary one.</summary>
    internal static string[] DescribeMonitors()
    {
        return WindowPlaces.Monitors()
            .Select((m, i) => string.Create(
                CultureInfo.InvariantCulture,
                $"{i + 1}: {Text(m.Bounds)} free {Text(m.Work)}{(m.Primary ? " primary" : string.Empty)}"))
            .ToArray();
    }

    /// <summary>The place Outlook keeps for its next window of this kind, as one line; null when it keeps none.</summary>
    internal static string? DescribeStoredPlace(string window)
    {
        byte[]? raw = StoredPlace(window);
        if (raw == null)
        {
            return null;
        }

        // A 4-byte number of Outlook's own, then a WINDOWPLACEMENT.
        int size = Marshal.SizeOf<NativeWindows.WINDOWPLACEMENT>();
        if (raw.Length < 4 + size || BitConverter.ToInt32(raw, 4) != size)
        {
            return "unreadable (" + raw.Length.ToString(CultureInfo.InvariantCulture) + " bytes)";
        }

        NativeWindows.WINDOWPLACEMENT placement = MemoryMarshal.Read<NativeWindows.WINDOWPLACEMENT>(raw.AsSpan(4, size));
        return string.Create(
            CultureInfo.InvariantCulture,
            $"show={placement.ShowCommand} normal={Text(placement.NormalPosition)} monitor={NumberOf(placement.NormalPosition, WindowPlaces.Monitors())}");
    }

    /// <summary>The bytes Outlook keeps for its next window of this kind; null when it keeps none.</summary>
    internal static byte[]? StoredPlace(string window)
    {
        using RegistryKey? key = Registry.CurrentUser.OpenSubKey(OutlookKey + window);
        return key?.GetValue(PlaceValue) as byte[];
    }

    /// <summary>
    /// Puts the place Outlook keeps for its next window of this kind back as it was - only while no Outlook runs, which
    /// would write its own over it. A test guest's own setting, and its checkpoint takes it back in any case.
    /// </summary>
    internal static void PutStoredPlaceBack(string window, byte[]? place)
    {
        if (LiveOutlookRestart.OutlookProcessCount() > 0)
        {
            throw new InvalidOperationException("Outlook runs; the place it keeps for its next window is not written under it.");
        }

        using RegistryKey key = Registry.CurrentUser.CreateSubKey(OutlookKey + window);
        if (place == null)
        {
            key.DeleteValue(PlaceValue, throwOnMissingValue: false);
        }
        else
        {
            key.SetValue(PlaceValue, place, RegistryValueKind.Binary);
        }
    }

    /// <summary>"(left,top)-(right,bottom)".</summary>
    internal static string Text(NativeWindows.RECT r)
    {
        return string.Create(CultureInfo.InvariantCulture, $"({r.Left},{r.Top})-({r.Right},{r.Bottom})");
    }

    private static int NumberOf(NativeWindows.RECT rect, IReadOnlyList<MonitorArea> monitors)
    {
        MonitorArea? monitor = WindowPlaces.MonitorOf(rect, monitors);
        return monitor == null ? 0 : monitors.ToList().IndexOf(monitor) + 1;
    }

    private static string KindOf(string title)
    {
        string trimmed = title.TrimEnd();
        return trimmed.Length == 0 ? "untitled"
            : trimmed.Contains(" - Message (", StringComparison.Ordinal) ? "message"
            : trimmed.EndsWith("Outlook", StringComparison.Ordinal) ? "main"
            : "other";
    }

    private static string TitleOf(IntPtr handle)
    {
        int length = TestWin32.GetWindowTextLengthW(handle);
        StringBuilder title = new(Math.Max(length, 0) + 1);
        _ = TestWin32.GetWindowTextW(handle, title, title.Capacity);
        return title.ToString();
    }
}
