using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>What pairing a folder's mails with its index entries found.</summary>
    public sealed class MissingMailsResult
    {
        internal MissingMailsResult(IReadOnlyList<ComFolderRow> missing, IReadOnlyList<ComFolderRow> indexedAsItWas, int leftovers)
        {
            Missing = missing;
            IndexedAsItWas = indexedAsItWas;
            Leftovers = leftovers;
        }

        /// <summary>Mails of Outlook's the index holds no entry for.</summary>
        public IReadOnlyList<ComFolderRow> Missing { get; }

        /// <summary>
        /// Mails the index holds by the same subject and arrival time and another size: indexed before their last
        /// change. They are found by their old text.
        /// </summary>
        public IReadOnlyList<ComFolderRow> IndexedAsItWas { get; }

        /// <summary>Index entries no mail of the folder answers to.</summary>
        public int Leftovers { get; }
    }

    /// <summary>
    /// Names the mails of one folder the index misses (question 260), by pairing Outlook's own table of the folder with
    /// the index's entries: an index entry's id does not open in Outlook on Exchange, so the two are paired on arrival
    /// time, size and subject, and on the last change where those leave a choice. Each entry pairs once, so two equal
    /// mails need two entries. Pure.
    /// </summary>
    public static class MissingMails
    {
        /// <summary>Pairs the two lists.</summary>
        public static MissingMailsResult Pair(IReadOnlyList<ComFolderRow> outlook, IReadOnlyList<IndexFolderRow> index)
        {
            if (outlook == null)
            {
                throw new ArgumentNullException(nameof(outlook));
            }

            if (index == null)
            {
                throw new ArgumentNullException(nameof(index));
            }

            List<ComFolderRow> unpaired = PairOn(outlook, index, out List<IndexFolderRow> left, withSize: true);
            List<ComFolderRow> missing = PairOn(unpaired, left, out List<IndexFolderRow> leftovers, withSize: false);
            HashSet<ComFolderRow> stillMissing = new HashSet<ComFolderRow>(missing);
            return new MissingMailsResult(missing, unpaired.Where(m => !stillMissing.Contains(m)).ToList(), leftovers.Count);
        }

        private static List<ComFolderRow> PairOn(
            IReadOnlyList<ComFolderRow> outlook, IReadOnlyList<IndexFolderRow> index, out List<IndexFolderRow> left, bool withSize)
        {
            var bySecond = new Dictionary<(string, long, long), List<IndexFolderRow>>();
            foreach (IndexFolderRow entry in index)
            {
                (string, long, long) key = (TextKey(entry.Subject), withSize ? entry.Size ?? -1 : 0, SecondOf(entry.ReceivedUtc));
                if (!bySecond.TryGetValue(key, out List<IndexFolderRow>? entries))
                {
                    bySecond[key] = entries = new List<IndexFolderRow>();
                }

                entries.Add(entry);
            }

            List<ComFolderRow> unpaired = new List<ComFolderRow>();
            foreach (ComFolderRow mail in outlook)
            {
                if (!TakeEntry(bySecond, mail, withSize))
                {
                    unpaired.Add(mail);
                }
            }

            left = bySecond.Values.SelectMany(entries => entries).ToList();
            return unpaired;
        }

        private static bool TakeEntry(Dictionary<(string, long, long), List<IndexFolderRow>> bySecond, ComFolderRow mail, bool withSize)
        {
            // The two sides round a fraction of a second their own way, so the seconds beside the mail's own count too.
            long second = SecondOf(mail.ReceivedUtc);
            foreach (long candidate in mail.ReceivedUtc.HasValue ? new[] { second, second - 1, second + 1 } : new[] { second })
            {
                if (!bySecond.TryGetValue((TextKey(mail.Subject), withSize ? mail.Size ?? -1 : 0, candidate), out List<IndexFolderRow>? entries)
                    || entries.Count == 0)
                {
                    continue;
                }

                int best = entries.FindIndex(e => SecondOf(e.ModifiedUtc) == SecondOf(mail.ModifiedUtc));
                entries.RemoveAt(best < 0 ? entries.Count - 1 : best);
                return true;
            }

            return false;
        }

        /// <summary>Outlook's table cuts a subject off (<see cref="OutlookComSession.TableTextLimit"/>); the index does not.</summary>
        private static string TextKey(string? subject)
        {
            string text = subject ?? string.Empty;
            return (text.Length > OutlookComSession.TableTextLimit ? text.Substring(0, OutlookComSession.TableTextLimit) : text).TrimEnd();
        }

        private static long SecondOf(DateTime? moment)
        {
            return moment.HasValue ? moment.Value.Ticks / TimeSpan.TicksPerSecond : -1;
        }
    }
}
