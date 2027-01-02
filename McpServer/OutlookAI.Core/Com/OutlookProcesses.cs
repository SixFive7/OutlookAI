// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The OUTLOOK.EXE processes of the caller's own Windows session: this user's Outlook. Windows runs an Outlook per
    /// signed-in session, and another user signed in to the same machine, by fast user switching or on a terminal server,
    /// has their own. Theirs cannot be attached to from here and its windows are on another desktop. Counted as this
    /// user's, it would read as an Outlook that is still starting, then as a stuck one, with the other user's process id
    /// for this user to end. Every lookup of Outlook's process in the server goes through this class.
    /// </summary>
    public static class OutlookProcesses
    {
        private const string ProcessName = "OUTLOOK";

        private static readonly Lazy<int?> CallerSession = new Lazy<int?>(ReadCallerSession);

        /// <summary>This process's Windows session; null when it could not be read.</summary>
        public static int? CallerSessionId => CallerSession.Value;

        /// <summary>
        /// This session's OUTLOOK.EXE processes, in the order Windows listed them; the caller disposes them.
        /// </summary>
        public static Process[] InThisSession()
        {
            Process[] all = Process.GetProcessesByName(ProcessName);
            List<KeyValuePair<int, int?>> sessions = new List<KeyValuePair<int, int?>>(all.Length);
            foreach (Process process in all)
            {
                sessions.Add(new KeyValuePair<int, int?>(process.Id, SessionOf(process)));
            }

            HashSet<int> mine = new HashSet<int>(InSession(sessions, CallerSessionId));
            List<Process> kept = new List<Process>(mine.Count);
            foreach (Process process in all)
            {
                if (mine.Contains(process.Id))
                {
                    kept.Add(process);
                }
                else
                {
                    process.Dispose();
                }
            }

            return kept.ToArray();
        }

        /// <summary>
        /// The Outlook with the id <paramref name="processId"/>, or the only one that runs; the caller disposes it. Null when none
        /// runs, and when several do and none has that id: one Outlook can still be ending while the next one starts, and the
        /// order Windows lists them in does not say which of them answers.
        /// </summary>
        internal static Process? TheOne(int? processId)
        {
            Process[] running = InThisSession();
            int chosen = Choose(running.Select(p => p.Id).ToList(), processId);
            for (int i = 0; i < running.Length; i++)
            {
                if (i != chosen)
                {
                    running[i].Dispose();
                }
            }

            return chosen < 0 ? null : running[chosen];
        }

        /// <summary>The place in <paramref name="running"/> of <see cref="TheOne"/>, or -1.</summary>
        internal static int Choose(List<int> running, int? processId)
        {
            int named = processId is int id ? running.IndexOf(id) : -1;
            return named < 0 && running.Count == 1 ? 0 : named;
        }

        /// <summary>
        /// This session's Outlooks, each with when it started: 0 for one whose start Windows does not tell.
        /// </summary>
        internal static IReadOnlyList<ProcessStamp> StampsInThisSession()
        {
            Process[] outlooks = InThisSession();
            try
            {
                return outlooks.Select(o => ProcessStamp.Of(o) ?? new ProcessStamp(o.Id, 0)).ToList();
            }
            finally
            {
                foreach (Process outlook in outlooks)
                {
                    outlook.Dispose();
                }
            }
        }

        public static bool AnyInThisSession()
        {
            Process[] mine = InThisSession();
            try
            {
                return mine.Length > 0;
            }
            finally
            {
                foreach (Process process in mine)
                {
                    process.Dispose();
                }
            }
        }

        /// <summary>
        /// Of <paramref name="processes"/>, each an id and its session or null where it could not be read, the ids in
        /// <paramref name="callerSession"/>, in order. A process whose session could not be read is left out: this user's
        /// own Outlook can always be read. With the caller's own session unknown every one is kept, so that an Outlook that
        /// runs is not reported as none.
        /// </summary>
        internal static List<int> InSession(IEnumerable<KeyValuePair<int, int?>> processes, int? callerSession)
        {
            List<int> ids = new List<int>();
            foreach (KeyValuePair<int, int?> process in processes)
            {
                if (callerSession == null || process.Value == callerSession)
                {
                    ids.Add(process.Key);
                }
            }

            return ids;
        }

        private static int? SessionOf(Process process)
        {
            try
            {
                return process.SessionId;
            }
            catch (Exception ex) when (ex is InvalidOperationException || ex is Win32Exception || ex is NotSupportedException)
            {
                // Gone since the listing, or not readable from this session.
                return null;
            }
        }

        private static int? ReadCallerSession()
        {
            try
            {
                using (Process self = Process.GetCurrentProcess())
                {
                    return self.SessionId;
                }
            }
            catch (Exception ex) when (ex is InvalidOperationException || ex is Win32Exception || ex is NotSupportedException)
            {
                return null;
            }
        }
    }
}
