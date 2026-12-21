using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>One of Outlook's frames - its main window or a message window, shown or hidden - as Windows has it.</summary>
    public sealed class OutlookFrame
    {
        public OutlookFrame(IntPtr handle, bool visible, bool minimized, NativeWindows.RECT place)
        {
            Handle = handle;
            Visible = visible;
            Minimized = minimized;
            Place = place;
        }

        public IntPtr Handle { get; }

        /// <summary>Win32 <c>IsWindowVisible</c>: TRUE for a minimized window too.</summary>
        public bool Visible { get; }

        /// <summary>A minimized window stands at (-32000,-32000): Windows puts it there, and takes it from there when it is restored.</summary>
        public bool Minimized { get; }

        /// <summary>Its rectangle in screen coordinates.</summary>
        public NativeWindows.RECT Place { get; }
    }

    /// <summary>
    /// Every window OutlookAI opens for a person, opened where that person can see it. All of them go through
    /// <see cref="Open"/> and <see cref="Raise"/>: a draft shown by the draft tools, an item opened by open_in_outlook, and
    /// Outlook's main window for goto_folder and show_search_results (T1 <c>OpenedWindowsTests</c> reads the sources for it).
    /// <para>
    /// WHY (the maintainer's report of 2026-12-21, on release 3.1.0.325: <i>"I can see it in the taskbar, but the position is
    /// off-screen. So I always have to do right click move to get it back on screen."</i>). Outlook hides the window of a
    /// closed mail and uses it again for the next one, where it stands. Until that day the editor's promotion moved every
    /// hidden window of Outlook to (-32000,-32000) and moved none back, so the next mail to open took a window that stood on
    /// no monitor: the draft just made, or a mail the person opened himself. Measured on Office LTSC 2024 with release
    /// 3.1.0.325's own server, in an Outlook with no window and in one with its window (runbook section 4.17).
    /// </para>
    /// <para>
    /// Nothing in OutlookAI moves a window off the monitors any more (<see cref="ComposeSurface"/>). What is left for this
    /// class is what others leave: windows an older OutlookAI parked in an Outlook that still runs, a place Outlook kept from
    /// one, a monitor that is gone. It asks Windows alone, never Outlook - a further reference to a draft's inspector is what
    /// the crash of runbook section 4.15 needs - and it changes neither the focus nor which window is in front.
    /// </para>
    /// </summary>
    internal static class OpenedWindows
    {
        /// <summary>
        /// How long a window that has not shown yet is waited for. <c>Display()</c> returns with its window up (LTSC 2024),
        /// so this is spent only where no window appears: an item whose window was open already.
        /// </summary>
        internal const int AppearBudgetMilliseconds = 500;

        /// <summary>The pumped wait between two looks at whether the window is up.</summary>
        internal const int LookIntervalMilliseconds = 50;

        /// <summary>How long after the window is up it is looked at once more, for a layout pass of Outlook's own that moves it.</summary>
        internal const int SettleMilliseconds = 100;

        /// <summary>
        /// Runs <paramref name="open"/>, which opens a window for a person, and sees to it that the window stands within
        /// reach on a monitor - also when <paramref name="open"/> failed, since its window may be up all the same. A failure
        /// is the caller's, as it was thrown. On the session's STA thread.
        /// </summary>
        internal static void Open(Action open)
        {
            HashSet<IntPtr> shownBefore = BringBackStranded();
            try
            {
                open();
            }
            finally
            {
                Stopwatch elapsed = Stopwatch.StartNew();
                while (!BringWithinReach(shownBefore) && elapsed.ElapsedMilliseconds < AppearBudgetMilliseconds)
                {
                    PumpedStaRunner.PumpedWait(LookIntervalMilliseconds);
                }

                PumpedStaRunner.PumpedWait(SettleMilliseconds);
                _ = BringWithinReach(shownBefore);
            }
        }

        /// <summary>
        /// Runs <paramref name="raise"/>, which brings a window that is open already before the person - restores it, puts it
        /// in front - and sees to it that it stands on a monitor. Nothing is waited for: no window appears.
        /// </summary>
        internal static void Raise(Action raise)
        {
            HashSet<IntPtr> shownBefore = BringBackStranded();
            try
            {
                raise();
            }
            finally
            {
                _ = BringWithinReach(shownBefore);
            }
        }

        /// <summary>
        /// Puts every frame of Outlook's that stands on no monitor back on one, hidden ones too - Outlook opens the next mail
        /// in one of those - and says which frames are shown. Before any window is opened, before a draft's editor is had,
        /// and once more after the promotion hid the draft's window: closing a draft's hidden window makes Outlook keep that
        /// window's place for the next one it makes.
        /// </summary>
        internal static HashSet<IntPtr> BringBackStranded()
        {
            HashSet<IntPtr> shown = new HashSet<IntPtr>();
            _ = Tidy(shownBefore: null, shown);
            return shown;
        }

        /// <summary>
        /// Which frames have to move, and where to. A frame that stands on no monitor at all, shown or hidden, whoever left
        /// it there; and, once a window was opened, a frame shown since then whose title bar no person can take hold of.
        /// Every other window stays where its owner put it, half off a screen included, and a minimized one is Windows' own.
        /// Pure, so T1 proves it without a window manager.
        /// </summary>
        /// <param name="shownBefore">The frames shown before the window was opened; null when none was opened.</param>
        internal static IReadOnlyList<KeyValuePair<IntPtr, NativeWindows.RECT>> SelectMoves(
            IEnumerable<OutlookFrame> frames,
            ICollection<IntPtr>? shownBefore,
            IReadOnlyList<MonitorArea> monitors)
        {
            List<KeyValuePair<IntPtr, NativeWindows.RECT>> moves = new List<KeyValuePair<IntPtr, NativeWindows.RECT>>();
            if (frames == null || monitors == null || monitors.Count == 0)
            {
                return moves;
            }

            foreach (OutlookFrame frame in frames)
            {
                bool empty = frame.Place.Right <= frame.Place.Left || frame.Place.Bottom <= frame.Place.Top;
                if (frame.Minimized || empty)
                {
                    continue;
                }

                bool opened = shownBefore != null && frame.Visible && !shownBefore.Contains(frame.Handle);
                bool stays = opened
                    ? WindowPlaces.IsReachable(frame.Place, monitors)
                    : WindowPlaces.MonitorOf(frame.Place, monitors) != null;
                if (!stays)
                {
                    moves.Add(new KeyValuePair<IntPtr, NativeWindows.RECT>(frame.Handle, WindowPlaces.WithinReach(frame.Place, monitors)));
                }
            }

            return moves;
        }

        /// <summary>One look after a window was opened or raised; true when a frame shows that did not show before.</summary>
        private static bool BringWithinReach(HashSet<IntPtr> shownBefore)
        {
            HashSet<IntPtr> shown = new HashSet<IntPtr>();
            return Tidy(shownBefore, shown) && shown.Any(h => !shownBefore.Contains(h));
        }

        /// <summary>
        /// Moves what <see cref="SelectMoves"/> names, and fills <paramref name="shown"/> with the frames that show. False
        /// when Windows would not say; a window's place is never a reason to fail the draft or the item it belongs to.
        /// </summary>
        private static bool Tidy(HashSet<IntPtr>? shownBefore, HashSet<IntPtr> shown)
        {
            try
            {
                using (new RealPixels())
                {
                    List<OutlookFrame> frames = Frames();
                    foreach (KeyValuePair<IntPtr, NativeWindows.RECT> move in SelectMoves(frames, shownBefore, WindowPlaces.Monitors()))
                    {
                        NativeWindows.RECT to = move.Value;
                        _ = NativeWindows.SetWindowPos(
                            move.Key,
                            IntPtr.Zero,
                            to.Left,
                            to.Top,
                            to.Right - to.Left,
                            to.Bottom - to.Top,
                            NativeWindows.SWP_NOZORDER | NativeWindows.SWP_NOACTIVATE);
                    }

                    shown.UnionWith(frames.Where(f => f.Visible).Select(f => f.Handle));
                    return true;
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return false;
            }
        }

        /// <summary>Outlook's frames now: its main windows and its message windows, the hidden ones it keeps among them.</summary>
        private static List<OutlookFrame> Frames()
        {
            List<OutlookFrame> frames = new List<OutlookFrame>();
            foreach (ComposeSurface.WindowState window in ComposeSurface.SnapshotOutlookWindows())
            {
                if (string.Equals(NativeWindows.ClassNameOf(window.Handle), OutlookLiveness.ExplorerWindowClass, StringComparison.Ordinal)
                    && NativeWindows.GetWindowRect(window.Handle, out NativeWindows.RECT place))
                {
                    frames.Add(new OutlookFrame(window.Handle, window.Visible, NativeWindows.IsIconic(window.Handle), place));
                }
            }

            return frames;
        }

        /// <summary>
        /// The thread's window coordinates in real pixels for as long as this lives. The server's process says nothing about
        /// scaling, so on a screen scaled above 100 % Windows would tell it made-up places, and monitors scaled differently
        /// would overlap or leave gaps in them.
        /// </summary>
        private sealed class RealPixels : IDisposable
        {
            private readonly IntPtr _before;

            internal RealPixels()
            {
                try
                {
                    _before = NativeWindows.SetThreadDpiAwarenessContext(NativeWindows.DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
                }
                catch (EntryPointNotFoundException)
                {
                    // Windows before 10 1607: what coordinates it gives are all there are.
                    _before = IntPtr.Zero;
                }
            }

            public void Dispose()
            {
                if (_before != IntPtr.Zero)
                {
                    _ = NativeWindows.SetThreadDpiAwarenessContext(_before);
                }
            }
        }
    }
}
