// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Has Windows Search read the mails again that it passed over, and remembers for which that was done. When one of its helpers crashes or
    /// hangs, the mail that helper was at stays out of the index, and Windows Search says it is done; asked for the mail by its address,
    /// it reads it (22 of 22 that were tried). So a mail counts as one it cannot read only when that has not helped. Each is asked for
    /// once: a mail that a second reading would bring in was brought in by the first. One that was asked for while Windows Search had other
    /// work is asked for once more when it is done, because only then is the time it takes known. In memory, for one server process.
    /// </summary>
    internal sealed class MailsReadAgain
    {
        /// <summary>
        /// How long a mail that was asked for has to come into the index: the longest that was measured, 64 seconds, doubled and rounded up
        /// (Docs/magic-numbers.md). It is back in 3 as a rule, and a search answers from then on.
        /// </summary>
        internal static readonly TimeSpan Time = TimeSpan.FromSeconds(130);

        /// <summary>
        /// The same while Windows Search has other work, which can be before it. The longest that mails were measured to wait behind others
        /// Outlook had announced, 9.6 minutes behind 19,800, doubled and rounded up (Docs/magic-numbers.md). Without it one mail that cannot be
        /// read would keep every search from answering for as long as a PC is busy, and no repair would be offered.
        /// </summary>
        internal static readonly TimeSpan TimeBesideOtherWork = TimeSpan.FromMinutes(20);

        /// <summary>
        /// The most other work that time holds for: what Windows Search takes in within it at the slowest measured, 9.6 mails a second. With
        /// more, an index is being built, and a mail can wait for hours: of a mailbox of 68 mails none was there 24 minutes after a restart of
        /// Outlook, behind one of 160,000.
        /// </summary>
        internal const long MostOtherWork = 11_500;

        private readonly object _lock = new object();
        private readonly Dictionary<string, (DateTime AtUtc, bool WhenDone)> _asked =
            new Dictionary<string, (DateTime AtUtc, bool WhenDone)>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _inVain = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private int? _indexer;

        /// <summary>
        /// Asks for those of <paramref name="mails"/> that the indexer of process <paramref name="indexer"/> was not asked for since they
        /// became missing: one that came back and is missing once more is another case, and so is an indexer that was started anew.
        /// <paramref name="ask"/> says of each address whether Windows Search took it; one it did not take is not waited for, and the next search
        /// tries it again. A mail without an address is left alone. <paramref name="done"/>: Windows Search has nothing else to do.
        /// </summary>
        /// <returns>False when <paramref name="ask"/> gives null, because it could not ask: nothing is known of these mails then, and no time runs for them.</returns>
        internal bool Ask(
            IEnumerable<MissingMailView> mails, Func<MissingMailView, DateTime> missingSinceUtc, int? indexer, bool done, DateTime nowUtc,
            Func<IReadOnlyList<string>, IReadOnlyList<bool>?> ask)
        {
            List<MissingMailView> now;
            lock (_lock)
            {
                if (indexer != _indexer)
                {
                    Forget();
                    _indexer = indexer;
                }

                now = mails
                    .Where(m => m.IndexUrl != null
                        && !(_asked.TryGetValue(m.EntryId, out var before) && before.AtUtc >= missingSinceUtc(m) && (before.WhenDone || !done)))
                    .ToList();

                // Before the question, so that a search that comes here meanwhile does not ask it too.
                now.ForEach(m => _asked[m.EntryId] = (nowUtc, done));
                _inVain.ExceptWith(now.Select(m => m.EntryId));
            }

            if (now.Count == 0)
            {
                return true;
            }

            IReadOnlyList<bool>? taken = ask(now.Select(m => m.IndexUrl!).ToList());
            lock (_lock)
            {
                foreach (MissingMailView refused in now.Where((mail, i) => taken == null || !taken[i]))
                {
                    _asked.Remove(refused.EntryId);
                }
            }

            return taken != null;
        }

        /// <summary>For when more than <see cref="MostOtherWork"/> waits: no mail has had its time then, and each is asked for anew after it.</summary>
        internal void Forget()
        {
            lock (_lock)
            {
                _asked.Clear();
                _inVain.Clear();
            }
        }

        /// <summary>When the last of <paramref name="mails"/> was asked for that this indexer took; null when it took none of them.</summary>
        internal DateTime? AskedUtc(IEnumerable<MissingMailView> mails, int? indexer)
        {
            lock (_lock)
            {
                return indexer != _indexer
                    ? null
                    : mails.Select(m => _asked.TryGetValue(m.EntryId, out var asked) ? asked.AtUtc : (DateTime?)null).Max();
            }
        }

        /// <summary>Notes that the index still lacked these mails when the time they had was over.</summary>
        internal void WasInVain(IEnumerable<MissingMailView> mails)
        {
            lock (_lock)
            {
                _inVain.UnionWith(mails.Select(m => m.EntryId));
            }
        }

        /// <summary>
        /// Whether that was noted of all of <paramref name="mails"/> and none was asked for since. Windows Search can have other work by then, and that
        /// makes no mail readable again.
        /// </summary>
        internal bool IsInVain(IEnumerable<MissingMailView> mails, int? indexer)
        {
            lock (_lock)
            {
                return indexer == _indexer && mails.All(m => _inVain.Contains(m.EntryId));
            }
        }

        /// <summary>In how many seconds that time is over for these mails; null when it is, or when none of them was asked for.</summary>
        internal int? SecondsLeft(IEnumerable<MissingMailView> mails, int? indexer, DateTime nowUtc)
        {
            return AskedUtc(mails, indexer) is DateTime asked && nowUtc - asked < Time ? (int)Math.Ceiling((Time - (nowUtc - asked)).TotalSeconds) : (int?)null;
        }
    }
}
