// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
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

        /// <summary>Running, but it has not created its windows yet: almost certainly still starting.</summary>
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
        /// The OUTLOOK.EXE this look found, or null when none runs. The first one Windows lists, as
        /// <c>OutlookComSession</c> does when it watches its process: Outlook runs once per user.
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
        /// <summary>The Explorer and Inspector window class - the windows a user sees.</summary>
        internal const string ExplorerWindowClass = "rctrl_renwnd32";

        /// <summary>The hidden "Microsoft Outlook" top-level window, which exists in a window-less Outlook too.</summary>
        private const string HiddenMainWindowClass = "mspim_wnd32";

        /// <summary>
        /// Window classes that exist only once Outlook's UI thread is up. Other windows of the process can be helpers that
        /// other components made on threads of their own.
        /// </summary>
        private static readonly string[] UiWindowClasses =
        {
            ExplorerWindowClass,     // Explorer / Inspector - the real Outlook UI windows
            HiddenMainWindowClass,   // "Microsoft Outlook" hidden top-level window
        };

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
            List<int> pids = new List<int>();
            try
            {
                foreach (Process process in OutlookProcesses.InThisSession())
                {
                    try
                    {
                        pids.Add(process.Id);
                    }
                    finally
                    {
                        process.Dispose();
                    }
                }
            }
            catch (Exception)
            {
                // Read as no Outlook, so the caller goes on to start or attach to one.
                return new OutlookLivenessSnapshot(
                    OutlookLivenessState.NotRunning, "process enumeration failed", null, null, IntPtr.Zero, false);
            }

            if (pids.Count == 0)
            {
                return new OutlookLivenessSnapshot(OutlookLivenessState.NotRunning, "no OUTLOOK.EXE", null, null, IntPtr.Zero, false);
            }

            int candidates = 0;
            int hung = 0;
            bool visible = false;
            IntPtr mainWindow = IntPtr.Zero;
            int? mainThread = null;
            bool mainWindowIsHidden = false;
            try
            {
                NativeWindows.EnumWindows(
                    (handle, unusedLParam) =>
                    {
                        // Not `_` for the lParam: the discards below would then assign to it.
                        uint owner;
                        uint thread = NativeWindows.GetWindowThreadProcessId(handle, out owner);
                        if (!pids.Contains((int)owner))
                        {
                            return true;
                        }

                        StringBuilder className = new StringBuilder(64);
                        _ = NativeWindows.GetClassNameW(handle, className, className.Capacity);
                        string name = className.ToString();
                        for (int i = 0; i < UiWindowClasses.Length; i++)
                        {
                            if (string.Equals(name, UiWindowClasses[i], StringComparison.Ordinal))
                            {
                                candidates++;
                                if (NativeWindows.IsHungAppWindow(handle))
                                {
                                    hung++;
                                }

                                bool isHiddenMain = string.Equals(name, HiddenMainWindowClass, StringComparison.Ordinal);
                                if (mainWindow == IntPtr.Zero || (isHiddenMain && !mainWindowIsHidden))
                                {
                                    mainWindow = handle;
                                    mainThread = unchecked((int)thread);
                                    mainWindowIsHidden = isHiddenMain;
                                }

                                if (!isHiddenMain && NativeWindows.IsWindowVisible(handle))
                                {
                                    visible = true;
                                }

                                break;
                            }
                        }

                        return true;
                    },
                    IntPtr.Zero);
            }
            catch (Exception)
            {
                return new OutlookLivenessSnapshot(OutlookLivenessState.Starting, "window enumeration failed", pids[0], null, IntPtr.Zero, false);
            }

            if (candidates == 0)
            {
                // On a normal start this lasts a second or two. How long is too long is the start policy's question
                // (OutlookStartPolicy.StartingLimitMilliseconds).
                return new OutlookLivenessSnapshot(
                    OutlookLivenessState.Starting, "running, no UI windows yet", pids[0], null, IntPtr.Zero, false);
            }

            string detail = hung + " of " + candidates + " UI windows hung";
            return new OutlookLivenessSnapshot(
                hung == candidates ? OutlookLivenessState.Hung : OutlookLivenessState.Responsive,
                detail,
                pids[0],
                mainThread,
                mainWindow,
                visible);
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
