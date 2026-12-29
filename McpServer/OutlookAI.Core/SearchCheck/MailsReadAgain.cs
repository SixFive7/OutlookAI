using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Has Windows Search read the mails again that it passed over, and remembers for which that was done. When one of its helpers crashes or
    /// hangs, the mail that helper was at stays out of the index, and Windows Search says it is done; asked for the mail by its address,
    /// it reads it (measured 2026-12-28 and 29: 22 of 22). So a mail counts as one it cannot read only when that has not helped. Each is asked for
    /// once: a mail that a second reading would bring in was brought in by the first. In memory, for one server process.
    /// </summary>
    internal sealed class MailsReadAgain
    {
        /// <summary>
        /// How long a mail that was asked for has to come into the index. The longest that was measured, 64 seconds, doubled
        /// (Docs/magic-numbers.md). It is back in 3 as a rule, and a search answers from then on.
        /// </summary>
        internal static readonly TimeSpan Time = TimeSpan.FromSeconds(130);

        private readonly object _lock = new object();
        private readonly Dictionary<string, DateTime> _asked = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        private int? _indexer;

        /// <summary>
        /// Asks for those of <paramref name="mails"/> that the indexer of process <paramref name="indexer"/> was not asked for since they
        /// became missing: one that came back and is missing once more is another case, and so is an indexer that was started
        /// anew. <paramref name="ask"/> says of each address whether Windows Search took it; one it did not take is not waited for,
        /// and the next search tries it again. A mail without an address is left alone.
        /// </summary>
        internal void Ask(
            IEnumerable<MissingMailView> mails, Func<MissingMailView, DateTime> missingSinceUtc, int? indexer, DateTime nowUtc,
            Func<IReadOnlyList<string>, IReadOnlyList<bool>> ask)
        {
            List<MissingMailView> now;
            lock (_lock)
            {
                if (indexer != _indexer)
                {
                    _asked.Clear();
                    _indexer = indexer;
                }

                now = mails
                    .Where(m => m.IndexUrl != null && !(_asked.TryGetValue(m.EntryId, out DateTime before) && before >= missingSinceUtc(m)))
                    .ToList();

                // Before the question, so that a search that comes here meanwhile does not ask it too.
                now.ForEach(m => _asked[m.EntryId] = nowUtc);
            }

            if (now.Count == 0)
            {
                return;
            }

            IReadOnlyList<bool> taken = ask(now.Select(m => m.IndexUrl!).ToList());
            lock (_lock)
            {
                foreach (MissingMailView refused in now.Where((mail, i) => !taken[i]))
                {
                    _asked.Remove(refused.EntryId);
                }
            }
        }

        /// <summary>When the last of <paramref name="mails"/> was asked for that this indexer took; null when it took none of them.</summary>
        internal DateTime? AskedUtc(IEnumerable<MissingMailView> mails, int? indexer)
        {
            lock (_lock)
            {
                return indexer != _indexer
                    ? null
                    : mails.Select(m => _asked.TryGetValue(m.EntryId, out DateTime asked) ? asked : (DateTime?)null).Max();
            }
        }

        /// <summary>In how many seconds that time is over for these mails; null when it is, or when none of them was asked for.</summary>
        internal int? SecondsLeft(IEnumerable<MissingMailView> mails, int? indexer, DateTime nowUtc)
        {
            return AskedUtc(mails, indexer) is DateTime asked && nowUtc - asked < Time ? (int)Math.Ceiling((Time - (nowUtc - asked)).TotalSeconds) : (int?)null;
        }
    }
}
