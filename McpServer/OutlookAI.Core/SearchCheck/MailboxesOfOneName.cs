// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Which of several shared mailboxes of one name the index holds below an account that opened them. It files them all under
    /// that name, and an address there does not say whose it is. The numbers of mails per folder do: the index holds those
    /// whose numbers together are its own. Pure.
    /// </summary>
    internal static class MailboxesOfOneName
    {
        /// <summary>
        /// The right ones have to come out this many times nearer than any others, and one mail in this many may be off. A mail can
        /// come in or go while all this is counted, and a mailbox Windows Search has only begun to take in can look like a small one.
        /// </summary>
        private const int Nearer = 10;

        /// <summary>Every way to put them together is tried, so more than this many are not told apart.</summary>
        private const int Most = 8;

        /// <summary>
        /// The positions in <paramref name="inOutlook"/> of those the index holds, from the mails Outlook has per folder name of each and
        /// from what the index has under such a name; null when the numbers do not say. One without a mail is never among them.
        /// </summary>
        internal static IReadOnlyCollection<int>? HeldOf(IReadOnlyList<IReadOnlyDictionary<string, long>> inOutlook, Func<string, long> inIndex)
        {
            List<int> withMail = Enumerable.Range(0, inOutlook.Count).Where(i => inOutlook[i].Values.Any(mails => mails > 0)).ToList();
            if (withMail.Count <= 1)
            {
                return withMail;
            }

            if (withMail.Count > Most)
            {
                return null;
            }

            Dictionary<string, long> held = inOutlook.SelectMany(folders => folders.Keys)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToDictionary(name => name, inIndex, StringComparer.OrdinalIgnoreCase);
            List<int> best = new List<int>();
            long off = long.MaxValue;
            long next = long.MaxValue;
            for (int some = 0; some < 1 << withMail.Count; some++)
            {
                List<int> these = withMail.Where((_, bit) => (some >> bit & 1) != 0).ToList();
                long theirs = held.Sum(folder => Math.Abs(
                    folder.Value - these.Sum(i => inOutlook[i].TryGetValue(folder.Key, out long mails) ? mails : 0)));
                next = Math.Min(next, Math.Max(off, theirs));
                if (theirs < off)
                {
                    off = theirs;
                    best = these;
                }
            }

            return off * Nearer < next && off * Nearer <= Math.Max(Nearer, held.Values.Sum()) ? best : null;
        }
    }
}
