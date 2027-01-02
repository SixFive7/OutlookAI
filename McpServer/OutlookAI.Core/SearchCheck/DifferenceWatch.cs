// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Remembers since when a folder's two numbers have stood apart as they are now while Windows Search was idle.
    /// <para>
    /// "Idle, with nothing waiting" does not yet mean that Windows Search knows of every change: Outlook announces its
    /// changes a while after it made them, and until then the catalog says it is done. So a difference counts as final
    /// only once it has stood still, with Windows Search idle, for longer than an announcement was seen to take.
    /// </para>
    /// <para>
    /// Two numbers are no mail: when nobody looked for a while, one mail can have gone and another come, and the numbers are what
    /// they were. So the time counts only over looks that followed each other (<see cref="NobodyLooked"/>), and what a look mail by mail
    /// found missing before has a time of its own (<see cref="FolderLook.MissingSince"/>).
    /// </para>
    /// <para>
    /// No reading says it at one look. The newest change in a folder does not, because a mail that was deleted or moved keeps its old time of
    /// change, and a data file has no time of a folder's own last change (0x8004010F).
    /// </para>
    /// </summary>
    public sealed class DifferenceWatch
    {
        /// <summary>
        /// How long a difference has to stand: the longest wait that was measured between the last change in Outlook and Windows Search
        /// starting on it, doubled and rounded up (Docs/magic-numbers.md). Too long only keeps saying "not yet"; too short would call a mail
        /// unreadable that is on its way in.
        /// </summary>
        public static readonly TimeSpan AnnouncementTime = TimeSpan.FromSeconds(40);

        /// <summary>
        /// The longest wait that was measured, 16.8 s, rounded up: how long an answer says that Windows Search takes to hear of a mail that has
        /// just come in.
        /// </summary>
        public static readonly TimeSpan LongestAnnouncementSeen = TimeSpan.FromSeconds(20);

        /// <summary>
        /// After how long without a look a difference counts as a new one: no search that waits lets this much time go by between two looks,
        /// so nobody is following it up any more.
        /// </summary>
        public static readonly TimeSpan NobodyLooked = TimeSpan.FromSeconds(FolderLooker.MostSeconds);

        private readonly object _lock = new object();
        private readonly Dictionary<string, Standing> _standing = new Dictionary<string, Standing>(StringComparer.OrdinalIgnoreCase);
        private DateTime _clearedUtc;

        /// <summary>How many differences are remembered.</summary>
        internal int Remembered
        {
            get
            {
                lock (_lock)
                {
                    return _standing.Count;
                }
            }
        }

        /// <summary>
        /// How long this folder's numbers have been what they are now, over the looks this server took. Zero at the first look, after a change
        /// of either number, after a time without a look, whenever Windows Search has work, and at the first look that finds it idle again: it
        /// can finish between the index's count and the look at its state, and that count is then an old one. <paramref name="nowUtc"/> comes
        /// from a clock that never goes back.
        /// </summary>
        public TimeSpan StoodFor(string folder, long inOutlook, long inIndex, bool windowsIdle, DateTime nowUtc)
        {
            if (folder == null)
            {
                throw new ArgumentNullException(nameof(folder));
            }

            lock (_lock)
            {
                // One that nobody followed up counts as new when it comes back, so nothing is lost with it.
                if (nowUtc - _clearedUtc > NobodyLooked)
                {
                    _clearedUtc = nowUtc;
                    _standing.Where(s => nowUtc - s.Value.LookedAtUtc > NobodyLooked).Select(s => s.Key).ToList().ForEach(key => _standing.Remove(key));
                }

                if (inOutlook == inIndex || !windowsIdle)
                {
                    _standing.Remove(folder);
                    return TimeSpan.Zero;
                }

                if (!_standing.TryGetValue(folder, out Standing? seen) || seen.InOutlook != inOutlook || seen.InIndex != inIndex
                    || nowUtc - seen.LookedAtUtc > NobodyLooked)
                {
                    _standing[folder] = new Standing(inOutlook, inIndex, nowUtc);
                    return TimeSpan.Zero;
                }

                seen.LookedAtUtc = nowUtc;
                return nowUtc - seen.SinceUtc;
            }
        }

        private sealed class Standing
        {
            internal Standing(long inOutlook, long inIndex, DateTime sinceUtc)
            {
                InOutlook = inOutlook;
                InIndex = inIndex;
                SinceUtc = LookedAtUtc = sinceUtc;
            }

            internal long InOutlook { get; }

            internal long InIndex { get; }

            internal DateTime SinceUtc { get; }

            internal DateTime LookedAtUtc { get; set; }
        }
    }
}
