// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>How Outlook looks from the outside, judged without touching COM.</summary>
    public enum OutlookLivenessState
    {
        /// <summary>No OUTLOOK.EXE for this user.</summary>
        NotRunning = 0,

        /// <summary>
        /// Running, but it has not created its windows yet: almost certainly still starting. Also when the look itself failed,
        /// which names no process: whoever waits for a start looks again a moment later.
        /// </summary>
        Starting = 1,

        /// <summary>Running and pumping messages.</summary>
        Responsive = 2,

        /// <summary>Running, but Windows itself reports its windows as hung. COM calls into it will not return.</summary>
        Hung = 3,
    }

    /// <summary>
    /// One look at Outlook from the outside: Windows' verdict, and what the same walk over the windows saw on the way. The
    /// start checks (<see cref="OutlookStartObserver"/>) need no second walk.
    /// </summary>
    public sealed class OutlookLivenessSnapshot
    {
        internal OutlookLivenessSnapshot(
            OutlookLivenessState state,
            string detail,
            int? processId,
            int? mainThreadId,
            IntPtr mainWindow,
            bool hasVisibleWindow)
        {
            State = state;
            Detail = detail;
            ProcessId = processId;
            MainThreadId = mainThreadId;
            MainWindow = mainWindow;
            HasVisibleWindow = hasVisibleWindow;
        }

        /// <summary>Windows' verdict on Outlook.</summary>
        public OutlookLivenessState State { get; }

        /// <summary>What the probe saw, in a few words, for health output and the start log.</summary>
        public string Detail { get; }

        /// <summary>
        /// The OUTLOOK.EXE this look is about, or null when none runs or the look failed. Outlook runs once per user, but one can
        /// be ending while the next one starts: then it is the one with windows, and one that answers before one that hangs.
        /// </summary>
        public int? ProcessId { get; }

        /// <summary>
        /// Outlook's main thread: the one that owns its windows, or null before Outlook has created any. Read from the
        /// hidden "Microsoft Outlook" window where there is one, which an Outlook with no window on screen has too.
        /// </summary>
        public int? MainThreadId { get; }

        /// <summary>One of the main thread's windows, for asking whether that thread answers. Zero when none.</summary>
        internal IntPtr MainWindow { get; }

        /// <summary>
        /// Whether an Explorer or Inspector window of Outlook's is visible, minimized ones included. False for an Outlook
        /// started by a program, with no window.
        /// </summary>
        public bool HasVisibleWindow { get; }
    }

    /// <summary>One window of Outlook's main thread, as Windows described it.</summary>
    internal readonly struct OutlookUiWindow
    {
        internal OutlookUiWindow(IntPtr handle, int processId, int threadId, bool isHiddenMain, bool isHung, bool isVisible)
        {
            Handle = handle;
            ProcessId = processId;
            ThreadId = threadId;
            IsHiddenMain = isHiddenMain;
            IsHung = isHung;
            IsVisible = isVisible;
        }

        internal IntPtr Handle { get; }

        internal int ProcessId { get; }

        internal int ThreadId { get; }

        /// <summary>The hidden "Microsoft Outlook" window, and not one that a person sees.</summary>
        internal bool IsHiddenMain { get; }

        internal bool IsHung { get; }

        internal bool IsVisible { get; }
    }

    /// <summary>
    /// Answers whether Outlook is alive with Win32 alone: no COM, so nothing that can block.
    /// <para>
    /// A COM call into a wedged Outlook costs its whole time limit, tens of seconds. Windows already knows whether the
    /// thread that owns a window reads its messages, and <c>IsHungAppWindow</c> says so at once.
    /// </para>
    /// <para>
    /// Only <see cref="OutlookLivenessState.Hung"/> means "do not call", and it is given only when Windows calls every
    /// candidate window hung. One busy window during a long operation is normal.
    /// </para>
    /// </summary>
    public static class OutlookLiveness
    {
        /// <summary>
        /// The Explorer and Inspector window class: the windows a user sees. This one and the next exist only once
        /// Outlook's main thread is up. Other windows of the process can be helpers that other components made on threads of
        /// their own.
        /// </summary>
        internal const string ExplorerWindowClass = "rctrl_renwnd32";

        /// <summary>The hidden "Microsoft Outlook" top-level window, which exists in a window-less Outlook too.</summary>
        private const string HiddenMainWindowClass = "mspim_wnd32";

        /// <summary>Probes Outlook. Never throws, never blocks.</summary>
        public static OutlookLivenessState Probe()
        {
            return Probe(out _);
        }

        /// <summary>Probes Outlook, reporting how many candidate windows were seen and how many were hung.</summary>
        public static OutlookLivenessState Probe(out string detail)
        {
            OutlookLivenessSnapshot snapshot = Snapshot();
            detail = snapshot.Detail;
            return snapshot.State;
        }

        /// <summary>Probes Outlook and keeps what the walk over its windows saw. Never throws, never blocks.</summary>
        public static OutlookLivenessSnapshot Snapshot()
        {
            List<int>? processes = ListProcesses();
            return Judge(processes, processes == null || processes.Count == 0 ? null : ListUiWindows(processes));
        }

        /// <summary>
        /// The verdict on what Windows said. <paramref name="processes"/> is null when it did not list the processes, and
        /// <paramref name="windows"/> when it did not list the windows.
        /// </summary>
        internal static OutlookLivenessSnapshot Judge(IReadOnlyList<int>? processes, IReadOnlyList<OutlookUiWindow>? windows)
        {
            if (processes == null || (processes.Count > 0 && windows == null))
            {
                // "Not running" would have an Outlook started beside one that runs, and a process that had windows and now has
                // none counts as closing.
                return new OutlookLivenessSnapshot(
                    OutlookLivenessState.Starting, (processes == null ? "process" : "window") + " enumeration failed", null, null, IntPtr.Zero, false);
            }

            if (processes.Count == 0)
            {
                return new OutlookLivenessSnapshot(OutlookLivenessState.NotRunning, "no OUTLOOK.EXE", null, null, IntPtr.Zero, false);
            }

            if (windows!.Count == 0)
            {
                // On a normal start this lasts a second or two. How long is too long is the start policy's question
                // (OutlookStartPolicy.StartingLimitMilliseconds).
                return new OutlookLivenessSnapshot(
                    OutlookLivenessState.Starting, "running, no UI windows yet", processes[0], null, IntPtr.Zero, false);
            }

            List<OutlookUiWindow> its = windows.GroupBy(w => w.ProcessId).Select(w => w.ToList()).OrderBy(w => w.All(one => one.IsHung)).First();
            int hung = its.Count(w => w.IsHung);
            OutlookUiWindow main = its.OrderByDescending(w => w.IsHiddenMain).First();
            return new OutlookLivenessSnapshot(
                hung == its.Count ? OutlookLivenessState.Hung : OutlookLivenessState.Responsive,
                hung + " of " + its.Count + " UI windows hung",
                main.ProcessId,
                main.ThreadId,
                main.Handle,
                its.Any(w => !w.IsHiddenMain && w.IsVisible));
        }

        /// <summary>This session's OUTLOOK.EXE, or null when Windows did not say.</summary>
        internal static List<int>? ListProcesses()
        {
            try
            {
                List<int> pids = new List<int>();
                foreach (Process process in OutlookProcesses.InThisSession())
                {
                    using (process)
                    {
                        pids.Add(process.Id);
                    }
                }

                return pids;
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>The UI windows of these processes, or null when Windows did not list its windows.</summary>
        private static List<OutlookUiWindow>? ListUiWindows(List<int> processes)
        {
            List<OutlookUiWindow> windows = new List<OutlookUiWindow>();
            try
            {
                return NativeWindows.EnumWindows(
                    (handle, unusedLParam) =>
                    {
                        // Not `_` for the lParam: the discards below would then assign to it.
                        uint thread = NativeWindows.GetWindowThreadProcessId(handle, out uint owner);
                        if (!processes.Contains((int)owner))
                        {
                            return true;
                        }

                        StringBuilder className = new StringBuilder(64);
                        _ = NativeWindows.GetClassNameW(handle, className, className.Capacity);
                        string name = className.ToString();
                        bool isHiddenMain = string.Equals(name, HiddenMainWindowClass, StringComparison.Ordinal);
                        if (isHiddenMain || string.Equals(name, ExplorerWindowClass, StringComparison.Ordinal))
                        {
                            windows.Add(new OutlookUiWindow(
                                handle, (int)owner, unchecked((int)thread), isHiddenMain,
                                NativeWindows.IsHungAppWindow(handle), NativeWindows.IsWindowVisible(handle)));
                        }

                        return true;
                    },
                    IntPtr.Zero)
                    ? windows
                    : null;
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>Human-readable one-liner for health output.</summary>
        public static string Describe(OutlookLivenessState state)
        {
            switch (state)
            {
                case OutlookLivenessState.NotRunning:
                    return "not running";
                case OutlookLivenessState.Starting:
                    return "starting";
                case OutlookLivenessState.Responsive:
                    return "responsive";
                case OutlookLivenessState.Hung:
                    return "not responding";
                default:
                    return "unknown";
            }
        }
    }
}
