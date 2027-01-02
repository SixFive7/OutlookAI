// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// What keeps a search from answering and comes by itself, with what is known of how long that takes. A refusal that has these is not given
    /// before the search has waited (<see cref="SearchPatience"/>).
    /// </summary>
    internal sealed class SearchWait
    {
        private SearchWait()
        {
        }

        /// <summary>A change in Outlook that Windows Search has not taken in yet, or an index that is changing at this moment.</summary>
        internal static SearchWait ForAChange { get; } = new SearchWait();

        /// <summary>A folder that is looked at mail by mail beside the search; null for every other.</summary>
        internal LookUnderWay? Look { get; private set; }

        /// <summary>How long the mails that Windows Search was asked to read again have for that; null for every other.</summary>
        internal TimeSpan? ReadAgain { get; private set; }

        /// <summary>How many mails Windows Search still has to take in; null for every other.</summary>
        internal long? ToTakeIn { get; private set; }

        internal static SearchWait ForLook(LookUnderWay look) => new SearchWait { Look = look };

        internal static SearchWait ForReadingAgain(int seconds) => new SearchWait { ReadAgain = TimeSpan.FromSeconds(seconds) };

        internal static SearchWait ForTakingIn(long mails) => new SearchWait { ToTakeIn = mails };
    }

    /// <summary>
    /// How long one search goes on waiting for what comes by itself, so that no answer asks the caller to come back for that. Each thing
    /// has the time it is known to take: a look at a folder until it is done, as long as it gets on, a mail that is read again
    /// <see cref="MailsReadAgain.Time"/>, and what Windows Search has to hear of <see cref="DifferenceWatch.AnnouncementTime"/>. After each pause
    /// the whole search is done anew, so that an answer stands for the moment it is given. Every one of these ends, whatever takes turns with
    /// what: a mailbox in which something comes and goes all day does not keep a search. For one search; the caller does the waiting.
    /// </summary>
    internal sealed class SearchPatience
    {
        /// <summary>
        /// The shortest pause between two looks. After a look that took longer the pause is as long as that look, so that Outlook, which serves
        /// one caller at a time, is free for half the time at least. A change is taken in within 8 to 17 seconds, and a mail that is read again
        /// is there in 3 as a rule.
        /// </summary>
        internal static readonly TimeSpan ShortestPause = TimeSpan.FromSeconds(5);

        /// <summary>
        /// Up to so many missing mails count as just come in, and have their time. More of them is an index that is being built: then what came in
        /// since the first look says whether the rest does in time.
        /// </summary>
        internal const int FewMails = 50;

        /// <summary>
        /// So many looks at one folder are waited for: one that finds a mail missing, and one after that mail was read again. A folder that
        /// needs more has mail coming and going all the time, and a further look counts as a change.
        /// </summary>
        private const int LooksAtAFolder = 2;

        /// <summary>
        /// The time of two readings: a mail that is read again beside one that was asked for before has its own, and what is missing after that
        /// is in a mailbox in which Windows Search passes over mail all the time.
        /// </summary>
        private static readonly TimeSpan ReadingsAgain = TimeSpan.FromTicks(2 * MailsReadAgain.Time.Ticks);

        /// <summary>
        /// So long a look may stand aside for other callers without a step between: the longest that one is said to take. Calls that follow each
        /// other without a gap would keep the search waiting for ever.
        /// </summary>
        private static readonly TimeSpan LookWithoutAStep = TimeSpan.FromSeconds(FolderLooker.MostSeconds);

        private readonly Dictionary<string, HashSet<int>> _looks = new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Until when it waits for a change and for what Windows Search takes in, together: a mail that comes in is the one and then the other.
        /// </summary>
        private DateTime? _until;
        private DateTime? _readAgainUntil;
        private DateTime? _takingInSince;
        private long _toTakeInAtFirst;
        private int? _heldAtStep;
        private DateTime _heldSince;

        /// <summary>
        /// After a look that began at <paramref name="beganUtc"/> and has <paramref name="waits"/>: how long to wait before the next one. It waits
        /// for all of them, and looks again when the first can be over. Null when there is nothing to wait for, or the time of one is over
        /// without it: the refusal stands.
        /// </summary>
        internal TimeSpan? NextPause(IReadOnlyList<SearchWait> waits, DateTime beganUtc, DateTime nowUtc)
        {
            foreach (LookUnderWay look in waits.Select(w => w.Look).OfType<LookUnderWay>())
            {
                if (!_looks.TryGetValue(look.Folder, out HashSet<int>? taken))
                {
                    _looks[look.Folder] = taken = new HashSet<int>();
                }

                taken.Add(look.Number);
            }

            int? heldAtStep = waits.Max(w => w.Look?.HeldAtStep);
            if (heldAtStep != _heldAtStep)
            {
                _heldAtStep = heldAtStep;
                _heldSince = nowUtc;
            }

            // Where only a look or a reading is waited for, what changes after that has its time anew.
            List<long> toTakeIn = waits.Select(w => w.ToTakeIn).OfType<long>().ToList();
            _until = toTakeIn.Count > 0 || waits.Any(IsChange) ? _until ?? nowUtc + DifferenceWatch.AnnouncementTime : (DateTime?)null;
            TimeSpan takingIn = TimeToTakeIn(toTakeIn.Count == 0 ? (long?)null : toTakeIn.Sum(), nowUtc);
            TimeSpan pause = Longer(ShortestPause, nowUtc - beganUtc);
            TimeSpan? next = null;
            foreach (SearchWait wait in waits)
            {
                bool untilItIsDone = wait.Look != null && !IsChange(wait);
                TimeSpan left = wait.ToTakeIn != null ? takingIn : TimeFor(wait, nowUtc);
                if (left <= TimeSpan.Zero)
                {
                    return null;
                }

                // A look beside the search stands still while a search is at work, and ends the pause itself when it is done.
                TimeSpan own = untilItIsDone ? Longer(left, pause) : Shorter(left, pause);
                next = next == null ? own : Shorter(next.Value, own);
            }

            return next;
        }

        private bool IsChange(SearchWait wait)
        {
            return wait.Look == null
                ? wait.ReadAgain == null && wait.ToTakeIn == null
                : _looks[wait.Look.Folder].Count > LooksAtAFolder;
        }

        private TimeSpan TimeFor(SearchWait wait, DateTime nowUtc)
        {
            if (IsChange(wait))
            {
                return _until!.Value - nowUtc;
            }

            if (wait.Look != null)
            {
                return _heldAtStep != null && nowUtc - _heldSince >= LookWithoutAStep ? TimeSpan.Zero : TimeSpan.FromSeconds(wait.Look.Seconds);
            }

            _readAgainUntil ??= nowUtc + ReadingsAgain;
            return Shorter(wait.ReadAgain!.Value, _readAgainUntil.Value - nowUtc);
        }

        /// <summary>For the <paramref name="mails"/> of all mailboxes together; null when Windows Search has none to take in.</summary>
        private TimeSpan TimeToTakeIn(long? mails, DateTime nowUtc)
        {
            if (mails == null)
            {
                _takingInSince = null;
                return TimeSpan.Zero;
            }

            if (_takingInSince == null)
            {
                _takingInSince = nowUtc;
                _toTakeInAtFirst = mails.Value;
            }

            TimeSpan left = _until!.Value - nowUtc;
            double seconds = (nowUtc - _takingInSince.Value).TotalSeconds;
            double cameIn = _toTakeInAtFirst - mails.Value;
            return seconds <= 0 || mails <= FewMails || mails.Value * seconds <= cameIn * left.TotalSeconds ? left : TimeSpan.Zero;
        }

        private static TimeSpan Longer(TimeSpan one, TimeSpan other) => one > other ? one : other;

        private static TimeSpan Shorter(TimeSpan one, TimeSpan other) => one < other ? one : other;
    }
}
