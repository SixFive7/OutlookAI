// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// UTC "now" for measuring how long ago something in this process happened: a clock that only moves forward, given
    /// as a <see cref="DateTime"/>.
    /// <para>
    /// Use it where both moments were read by this process and only the time between them counts, as for the age of a
    /// cache entry or the life of a token. <see cref="DateTime.UtcNow"/> is wrong there because it can jump (a time
    /// correction, a change by the user, a VM that resumes from a snapshot): a jump back makes everything live longer
    /// by as much, and a jump forward makes it all expire at once.
    /// </para>
    /// <para>
    /// Never use it for a moment in real time: a time in a log, the name of a backup, or anything compared with a date
    /// from Outlook, the index or a file. It is the system's clock as read once, plus the time elapsed since, so it
    /// drifts from that clock by every correction the clock gets.
    /// </para>
    /// <para>
    /// It runs on <see cref="Stopwatch"/> because .NET Framework 4.8 has no <c>Environment.TickCount64</c>.
    /// </para>
    /// </summary>
    public static class MonotonicClock
    {
        private static readonly DateTime AnchorUtc = DateTime.UtcNow;
        private static readonly Stopwatch SinceAnchor = Stopwatch.StartNew();

        /// <summary>
        /// The system's clock as read at the start plus the time elapsed since. Only the difference between two
        /// readings means anything.
        /// </summary>
        public static DateTime UtcNow => AnchorUtc + SinceAnchor.Elapsed;
    }
}
