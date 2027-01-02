// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>What pairing a folder's mails with its index entries found.</summary>
    public sealed class MissingMailsResult
    {
        internal MissingMailsResult(
            IReadOnlyList<ComFolderRow> missing, IReadOnlyList<ComFolderRow> indexedAsItWas, IReadOnlyList<IndexFolderRow> leftoverEntries,
            IReadOnlyList<IndexFolderRow> entries)
        {
            Missing = missing;
            IndexedAsItWas = indexedAsItWas;
            LeftoverEntries = leftoverEntries;
            Entries = entries;
        }

        /// <summary>The index's entries it went by, the last it was given of each time.</summary>
        internal IReadOnlyList<IndexFolderRow> Entries { get; }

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
    /// Names the mails of one folder the index misses, by pairing Outlook's own table of the folder with the index's entries. On Exchange
    /// an index entry's id does not open in Outlook, so the two are paired on arrival time, size and subject, and on the last change where
    /// those leave a choice. Each entry pairs once, so two equal mails need two entries.
    /// </summary>
    public static class MissingMails
    {
        /// <summary>
        /// Pairs a folder's mails with what the index held right <paramref name="before"/> they were read and with what it holds now, for which
        /// it is asked. Reading takes ten seconds and more in a large folder, and mail comes and goes meanwhile: missing is what the index held at
        /// neither time, and left over what it held at both and answers to no mail. So the second question is only about what the first
        /// pairing left open. Which of several equal entries is left does not depend on the order the index gives them in.
        /// </summary>
        /// <param name="now">The entries the index has now, of those that arrived then.</param>
        internal static MissingMailsResult Pair(
            IReadOnlyList<ComFolderRow> outlook, IReadOnlyList<IndexFolderRow> before, Func<Arrivals, IReadOnlyList<IndexFolderRow>> now)
        {
            static List<IndexFolderRow> InOrder(IReadOnlyList<IndexFolderRow> index) => index.OrderBy(e => e.ItemUrl, StringComparer.Ordinal).ToList();
            MissingMailsResult first = Pair(outlook, InOrder(before));
            List<DateTime?> open = first.Missing.Select(m => m.ReceivedUtc).Concat(first.LeftoverEntries.Select(e => e.ReceivedUtc)).ToList();
            if (open.Count == 0)
            {
                return first;
            }

            Arrivals around = Around(open, outlook.Select(m => m.ReceivedUtc));
            MissingMailsResult last = Pair(outlook, InOrder(before.Where(e => !around.Cover(e.ReceivedUtc)).Concat(now(around)).ToList()));
            var missing = new HashSet<string>(first.Missing.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
            var left = new HashSet<string>(first.LeftoverEntries.Select(e => e.ItemUrl).OfType<string>(), StringComparer.OrdinalIgnoreCase);
            return new MissingMailsResult(
                last.Missing.Where(m => missing.Contains(m.EntryId)).ToList(),
                last.IndexedAsItWas,
                last.LeftoverEntries.Where(e => e.ItemUrl != null && left.Contains(e.ItemUrl)).ToList(),
                last.Entries);
        }

        /// <summary>
        /// The periods around these moments in which <paramref name="mails"/> and entries pair with each other and with none outside. A mail pairs
        /// with an entry of its own second or of one beside it, so mails up to two seconds apart can pair with the same entry: they are taken
        /// together, with one second more on either side.
        /// </summary>
        internal static Arrivals Around(IReadOnlyCollection<DateTime?> moments, IEnumerable<DateTime?> mails)
        {
            var wanted = new HashSet<long>(moments.Select(SecondOf));
            var near = new List<List<long>>();
            foreach (long second in moments.Concat(mails).Select(SecondOf).Where(s => s > 0).Distinct().OrderBy(s => s))
            {
                if (near.Count == 0 || second - near[near.Count - 1].Last() > 2)
                {
                    near.Add(new List<long>());
                }

                near[near.Count - 1].Add(second);
            }

            static DateTime At(long second) => new DateTime(second * TimeSpan.TicksPerSecond, DateTimeKind.Utc);
            return Arrivals.In(
                near.Where(seconds => seconds.Any(wanted.Contains)).Select(seconds => (At(seconds[0] - 1), At(seconds.Last() + 2))).ToList(),
                undated: wanted.Contains(SecondOf(null)));
        }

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
            return new MissingMailsResult(missing, unpaired.Where(m => !stillMissing.Contains(m)).ToList(), leftovers, index);
        }

        /// <summary>
        /// The mails of a folder the index holds exactly as they are, each with the address of its entry: same subject, size
        /// and last change. Any edit moves the last change, so what the index holds of such a mail is what the mail says now,
        /// which equal numbers do not show. The arrival time is not asked for, because a draft never arrived. Mails that are
        /// alike in all three count only when the index has as many entries alike: which of them it lacks is not to be told. For the same
        /// reason an entry that goes with two mails vouches for neither.
        /// </summary>
        internal static IReadOnlyDictionary<string, string> Unchanged(IReadOnlyList<ComFolderRow> outlook, IReadOnlyList<IndexFolderRow> index)
        {
            ILookup<(string, long?), ComFolderRow> mailsAlike = outlook.ToLookup(m => (TextKey(m.Subject), m.Size));
            ILookup<(string, long?), IndexFolderRow> entriesAlike = index.ToLookup(e => (TextKey(e.Subject), e.Size));
            var held = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<(string, long?), ComFolderRow> alike in mailsAlike)
            {
                // The two sides round a fraction of a second their own way.
                List<ComFolderRow> mails = alike.Where(m => m.ModifiedUtc != null).OrderBy(m => m.ModifiedUtc).ToList();
                List<IndexFolderRow> entries = entriesAlike[alike.Key].Where(e => e.ModifiedUtc != null && e.ItemUrl != null).OrderBy(e => e.ModifiedUtc).ToList();
                foreach (ComFolderRow mail in mails)
                {
                    bool At(DateTime? change) => Math.Abs(SecondOf(change) - SecondOf(mail.ModifiedUtc)) <= 1;
                    List<ComFolderRow> peers = mails.Where(m => At(m.ModifiedUtc)).ToList();
                    List<IndexFolderRow> theirs = entries.Where(e => At(e.ModifiedUtc)).ToList();
                    if (peers.Count == theirs.Count)
                    {
                        held[mail.EntryId] = theirs[peers.IndexOf(mail)].ItemUrl!;
                    }
                }
            }

            return held.GroupBy(mail => mail.Value, StringComparer.Ordinal).Where(entry => entry.Count() == 1)
                .ToDictionary(entry => entry.Single().Key, entry => entry.Key, StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Where Windows Search files a mail of one folder, for a mail it has no entry for: the address of the folder with the mail's own id
        /// behind it. Outlook can give a mail another id than the one the index files it under, so this counts only when the index has the id of one of
        /// the mails that do have an entry, <paramref name="heldEntryIds"/>, in that entry's address. Where none has, nothing is there to try it on,
        /// and the folder's address goes by <paramref name="folderUrl"/>, null when that is not known. Gives null for a mail without an address.
        /// </summary>
        internal static Func<string, string?> AddressesIn(
            IReadOnlyCollection<string> heldEntryIds, IReadOnlyList<IndexFolderRow> entries, string? folderUrl)
        {
            static string? In(string? folder, string entryId) =>
                folder != null && EntryIdCodec.TryEncodeMessageEntryId(entryId, out string? tail) ? folder + "/" + tail : null;
            if (heldEntryIds.Count == 0)
            {
                return entryId => entryId.StartsWith("00000000", StringComparison.Ordinal) ? In(folderUrl, entryId) : null;
            }

            // By the ids and not by the whole addresses, which can differ in front (EntryIdCodec.TryEncodeMessageEntryId).
            var held = new HashSet<string>(heldEntryIds, StringComparer.OrdinalIgnoreCase);
            string? beside = entries.Select(e => e.ItemUrl).OfType<string>().FirstOrDefault(
                url => MapiItemUrl.TryParse(url, out MapiItemUrl? parsed) && !parsed!.IsAttachment
                    && parsed.TryDecodeEntryId(out DecodedEntryId? id) && held.Contains(id!.EntryIdHex));
            string? folder = beside?.Substring(0, beside.LastIndexOf('/'));
            return entryId => In(folder, entryId);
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

        /// <summary>Whether a mail and an index entry have the same subject, as far as Outlook's table gives one.</summary>
        internal static bool SameSubject(string? subject, IndexFolderRow entry) => SameSubject(subject, entry.Subject);

        /// <summary>The same for a subject from Outlook's table and one from the index.</summary>
        internal static bool SameSubject(string? inTable, string? inIndex) => string.Equals(TextKey(inTable), TextKey(inIndex), StringComparison.Ordinal);

        private static long SecondOf(DateTime? moment)
        {
            return moment.HasValue ? moment.Value.Ticks / TimeSpan.TicksPerSecond : -1;
        }
    }
}
