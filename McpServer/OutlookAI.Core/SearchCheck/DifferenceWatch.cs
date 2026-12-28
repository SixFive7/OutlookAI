using System;
using System.Collections.Generic;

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
    /// No number says it at one look, so the time stays (measured 2026-12-28). The newest change of a folder on both sides, for 15 to
    /// 30 ms a folder, does show an edited draft and one draft put in another's place, for which the counts alone were equal too early, for up
    /// to 9.3 s and 5.2 s. But it says nothing of a difference: a mail that was deleted or moved keeps its old time of change. And a
    /// data file has no time of its folders' own last change (0x8004010F).
    /// </para>
    /// </summary>
    public sealed class DifferenceWatch
    {
        /// <summary>
        /// How long a difference has to stand. The longest wait that was measured between the last change in Outlook and
        /// Windows Search starting on it, doubled (Docs/magic-numbers.md). Too long only keeps saying "not yet"; too
        /// short would call a mail unreadable that is on its way in.
        /// </summary>
        public static readonly TimeSpan AnnouncementTime = TimeSpan.FromSeconds(40);

        /// <summary>
        /// After how long it is worth looking again: the longest wait that was measured, 16.8 s, rounded up. A difference
        /// that is only on its way is gone by then as a rule; one that is not is final after <see cref="AnnouncementTime"/>.
        /// </summary>
        public static readonly TimeSpan LongestAnnouncementSeen = TimeSpan.FromSeconds(20);

        /// <summary>
        /// After how long without a look a difference counts as a new one: nobody is told to wait longer than this before looking again,
        /// so nobody is following it up any more.
        /// </summary>
        public static readonly TimeSpan NobodyLooked = TimeSpan.FromSeconds(FolderLooker.MostSeconds);

        private readonly object _lock = new object();
        private readonly Dictionary<string, Standing> _standing = new Dictionary<string, Standing>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// How long this folder's numbers have been what they are now, over the looks this server took; zero at the first
        /// look, after a change of either number, after a time without a look, whenever Windows Search has work, and at the first look that finds it idle
        /// again: it can finish between the index's count and the look at its state, and that count is then an old one.
        /// <paramref name="nowUtc"/> comes from a clock that never goes back.
        /// </summary>
        public TimeSpan StoodFor(string folder, long inOutlook, long inIndex, bool windowsIdle, DateTime nowUtc)
        {
            if (folder == null)
            {
                throw new ArgumentNullException(nameof(folder));
            }

            lock (_lock)
            {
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

        /// <summary>
        /// For a difference that has stood for <paramref name="stood"/> with Windows Search idle, and not long enough to be
        /// final: in how many seconds to look again, and whether one that still stands then is final. The first time is when
        /// Windows Search has heard of the change as a rule, so that nobody waits for the last word who need not.
        /// </summary>
        public static (int Seconds, bool Final) NextLook(TimeSpan stood)
        {
            bool final = stood >= LongestAnnouncementSeen;
            return ((int)Math.Ceiling(((final ? AnnouncementTime : LongestAnnouncementSeen) - stood).TotalSeconds), final);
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
