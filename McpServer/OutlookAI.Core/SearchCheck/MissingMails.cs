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
        internal MissingMailsResult(IReadOnlyList<ComFolderRow> missing, IReadOnlyList<ComFolderRow> indexedAsItWas, IReadOnlyList<IndexFolderRow> leftoverEntries)
        {
            Missing = missing;
            IndexedAsItWas = indexedAsItWas;
            LeftoverEntries = leftoverEntries;
        }

        /// <summary>Mails of Outlook's the index holds no entry for.</summary>
        public IReadOnlyList<ComFolderRow> Missing { get; }

        /// <summary>
        /// Mails the index holds by the same subject and arrival time and another size: indexed before their last
        /// change. They are found by their old text.
        /// </summary>
        public IReadOnlyList<ComFolderRow> IndexedAsItWas { get; }

        /// <summary>Index entries no mail of the folder answers to.</summary>
        public int Leftovers => LeftoverEntries.Count;

        /// <summary>Those entries, with the address a search's hit is known by.</summary>
        public IReadOnlyList<IndexFolderRow> LeftoverEntries { get; }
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

            // Strictest first, so that of two equal mails the one whose last change the index holds keeps its entry.
            List<ComFolderRow> changed = PairOn(outlook, index, out List<IndexFolderRow> left, withSize: true, withLastChange: true);
            List<ComFolderRow> unpaired = PairOn(changed, left, out left, withSize: true, withLastChange: false);
            List<ComFolderRow> missing = PairOn(unpaired, left, out List<IndexFolderRow> leftovers, withSize: false, withLastChange: false);
            HashSet<ComFolderRow> stillMissing = new HashSet<ComFolderRow>(missing);
            return new MissingMailsResult(missing, unpaired.Where(m => !stillMissing.Contains(m)).ToList(), leftovers);
        }

        private static List<ComFolderRow> PairOn(
            IReadOnlyList<ComFolderRow> outlook, IReadOnlyList<IndexFolderRow> index, out List<IndexFolderRow> left, bool withSize, bool withLastChange)
        {
            var entries = new Dictionary<(string, long, long, long), Stack<IndexFolderRow>>();
            foreach (IndexFolderRow entry in index)
            {
                (string, long, long, long) key = KeyOf(entry.Subject, entry.Size, entry.ModifiedUtc, SecondOf(entry.ReceivedUtc));
                if (!entries.TryGetValue(key, out Stack<IndexFolderRow>? equal))
                {
                    entries[key] = equal = new Stack<IndexFolderRow>();
                }

                equal.Push(entry);
            }

            List<ComFolderRow> unpaired = new List<ComFolderRow>();
            foreach (ComFolderRow mail in outlook)
            {
                // The two sides round a fraction of a second their own way, so the seconds beside the mail's own count too.
                long second = SecondOf(mail.ReceivedUtc);
                long[] seconds = mail.ReceivedUtc.HasValue ? new[] { second, second - 1, second + 1 } : new[] { second };
                Stack<IndexFolderRow>? equal = seconds
                    .Select(s => entries.TryGetValue(KeyOf(mail.Subject, mail.Size, mail.ModifiedUtc, s), out Stack<IndexFolderRow>? found) ? found : null)
                    .FirstOrDefault(found => found?.Count > 0);
                if (equal == null)
                {
                    unpaired.Add(mail);
                }
                else
                {
                    equal.Pop();
                }
            }

            left = entries.Values.SelectMany(equal => equal).ToList();
            return unpaired;

            (string, long, long, long) KeyOf(string? subject, long? size, DateTime? lastChange, long received)
                => (TextKey(subject), withSize ? size ?? -1 : 0, withLastChange ? SecondOf(lastChange) : 0, received);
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
