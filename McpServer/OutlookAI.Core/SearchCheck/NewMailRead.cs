using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// The mails a search's new-mail check read from Outlook itself, by folder: when each arrived, and from when on the
    /// check read everything. The search finds those mails whatever the index holds, so the search check compares only
    /// the mails before that moment (<see cref="ReadBesidesTheIndex"/>).
    /// </summary>
    public sealed class NewMailRead
    {
        private readonly Dictionary<string, FolderArrivals> _byFolder;

        private NewMailRead(Dictionary<string, FolderArrivals> byFolder)
        {
            _byFolder = byFolder;
        }

        /// <summary>The earliest moment from which on a folder was read whole; null when none was.</summary>
        public DateTime? EarliestUtc => _byFolder.Count == 0 ? (DateTime?)null : _byFolder.Values.Min(f => f.WholeFromUtc);

        /// <summary>
        /// Reads what a sweep handed back. <paramref name="sinceUtc"/> gives the moment the sweep looked back to in a
        /// mailbox, by its name. A folder in which the sweep stopped at <paramref name="perFolderCap"/> mails, newest
        /// first, was read whole from the oldest of those on; one Outlook would not sort was not, and is left out.
        /// </summary>
        public static NewMailRead Of(ComSweepResult sweep, Func<string, DateTime> sinceUtc, int perFolderCap)
        {
            if (sweep == null)
            {
                throw new ArgumentNullException(nameof(sweep));
            }

            if (sinceUtc == null)
            {
                throw new ArgumentNullException(nameof(sinceUtc));
            }

            var byFolder = new Dictionary<string, FolderArrivals>(StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string?, ComMailBrief> folder in sweep.Items.GroupBy(m => m.FolderEntryId, StringComparer.OrdinalIgnoreCase))
            {
                List<DateTime> arrived = folder.Where(m => m.ReceivedTime.HasValue).Select(m => m.ReceivedTime!.Value).OrderBy(t => t).ToList();
                if (folder.Key == null || arrived.Count == 0)
                {
                    continue;
                }

                DateTime from = sinceUtc(folder.First().StoreDisplayName);
                if (folder.Count() >= perFolderCap)
                {
                    if (sweep.ItemCappedFoldersUnsorted.Count > 0)
                    {
                        continue;
                    }

                    from = arrived[0] > from ? arrived[0] : from;
                }

                byFolder[folder.Key] = new FolderArrivals(from, arrived);
            }

            return new NewMailRead(byFolder);
        }

        /// <summary>
        /// The number to add to the index's count of a folder so that it can be compared with Outlook's: the mails read
        /// from Outlook, less the index's own entries of the same time, which would count them twice - or count a mail
        /// that has just left the folder. Zero when the new-mail check read nothing in one of these folders.
        /// <para>
        /// <paramref name="folderEntryIds"/> are the Outlook folders the index files as one,
        /// <paramref name="indexArrivalsUtc"/> the arrival times it holds for them since <see cref="EarliestUtc"/>.
        /// </para>
        /// </summary>
        public long ReadBesidesTheIndex(IReadOnlyList<string> folderEntryIds, IReadOnlyCollection<DateTime> indexArrivalsUtc)
        {
            if (folderEntryIds == null)
            {
                throw new ArgumentNullException(nameof(folderEntryIds));
            }

            if (indexArrivalsUtc == null)
            {
                throw new ArgumentNullException(nameof(indexArrivalsUtc));
            }

            List<FolderArrivals> read = new List<FolderArrivals>(folderEntryIds.Count);
            foreach (string id in folderEntryIds)
            {
                if (!_byFolder.TryGetValue(id, out FolderArrivals? folder))
                {
                    return 0;
                }

                read.Add(folder);
            }

            if (read.Count == 0)
            {
                return 0;
            }

            // Outlook and the index write one arrival down with different fractions of a second, so the border between
            // "read by the check" and "looked up in the index" is moved to a moment with no mail within a second of it.
            TimeSpan apart = TimeSpan.FromSeconds(1);
            DateTime border = read.Max(f => f.WholeFromUtc);
            foreach (DateTime moment in read.SelectMany(f => f.ArrivedUtc).Concat(indexArrivalsUtc).OrderBy(t => t))
            {
                if ((moment - border).Duration() <= apart)
                {
                    border = moment + apart + TimeSpan.FromTicks(1);
                }
            }

            return read.Sum(f => f.ArrivedUtc.Count(t => t >= border)) - indexArrivalsUtc.Count(t => t >= border);
        }

        private sealed class FolderArrivals
        {
            internal FolderArrivals(DateTime wholeFromUtc, IReadOnlyList<DateTime> arrivedUtc)
            {
                WholeFromUtc = wholeFromUtc;
                ArrivedUtc = arrivedUtc;
            }

            internal DateTime WholeFromUtc { get; }

            internal IReadOnlyList<DateTime> ArrivedUtc { get; }
        }
    }
}
