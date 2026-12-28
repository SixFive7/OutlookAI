using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// The mails a search's new-mail check read from Outlook itself, by folder: when each arrived, and from when on the
    /// check read everything. The search finds those mails whatever the index holds, so the search check compares only
    /// the older ones with the index.
    /// </summary>
    public sealed class NewMailRead
    {
        private readonly Dictionary<string, FolderArrivals> _byFolder;

        private readonly Dictionary<string, long> _readWhole;
        private readonly HashSet<string> _entryIds;

        private NewMailRead(Dictionary<string, FolderArrivals> byFolder, Dictionary<string, long> readWhole, HashSet<string> entryIds)
        {
            _byFolder = byFolder;
            _readWhole = readWhole;
            _entryIds = entryIds;
        }

        /// <summary>
        /// Reads what a sweep handed back. <paramref name="sinceUtc"/> gives the moment the sweep looked back to in a
        /// mailbox, by its entry id. A folder in which the sweep stopped at <paramref name="perFolderCap"/> mails or because its
        /// time was up, newest first, was read whole from the oldest of those on; one Outlook would not sort was not, and is
        /// left out.
        /// <paramref name="toUtc"/> turns the wall-clock time Outlook gives a mail into UTC.
        /// </summary>
        public static NewMailRead Of(ComSweepResult sweep, Func<string?, DateTime> sinceUtc, int perFolderCap, Func<DateTime?, DateTime?> toUtc)
        {
            if (sweep == null)
            {
                throw new ArgumentNullException(nameof(sweep));
            }

            if (sinceUtc == null)
            {
                throw new ArgumentNullException(nameof(sinceUtc));
            }

            if (toUtc == null)
            {
                throw new ArgumentNullException(nameof(toUtc));
            }

            var byFolder = new Dictionary<string, FolderArrivals>(StringComparer.OrdinalIgnoreCase);
            var readWhole = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
            var stoppedInTime = new HashSet<string>(sweep.FoldersStoppedInTime, StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string?, ComMailBrief> folder in sweep.Items.GroupBy(m => m.FolderEntryId, StringComparer.OrdinalIgnoreCase))
            {
                if (folder.Key != null && OutlookComSession.IsReadWhole(folder.First().FolderKind))
                {
                    // Read from its first item to its last, whenever each was written. At the cap, or when its time was up, it
                    // was not, and then it goes by the index like a folder the check read nothing in.
                    if (folder.Count() < OutlookComSession.WholeFolderCap && !stoppedInTime.Contains(folder.Key))
                    {
                        readWhole[folder.Key] = folder.Count();
                    }

                    continue;
                }

                List<DateTime> arrived = folder.Select(m => toUtc(m.ReceivedTime)).Where(t => t.HasValue).Select(t => t!.Value).OrderBy(t => t).ToList();
                if (folder.Key == null || arrived.Count == 0)
                {
                    continue;
                }

                DateTime from = sinceUtc(folder.First().StoreId);
                if (folder.Count() >= perFolderCap || stoppedInTime.Contains(folder.Key))
                {
                    if (sweep.ItemCappedFoldersUnsorted.Count > 0)
                    {
                        continue;
                    }

                    from = arrived[0] > from ? arrived[0] : from;
                }

                byFolder[folder.Key] = new FolderArrivals(from, arrived);
            }

            return new NewMailRead(byFolder, readWhole, new HashSet<string>(sweep.Items.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase));
        }

        /// <summary>
        /// How many items stand in a folder the check read whole - the Outbox and Drafts
        /// (<see cref="OutlookComSession.IsReadWhole"/>) - or null for any other folder.
        /// </summary>
        public long? CountReadWhole(string? folderEntryId)
        {
            return folderEntryId != null && _readWhole.TryGetValue(folderEntryId, out long items) ? items : (long?)null;
        }

        /// <summary>Whether the check read this very mail, so that the search has it whatever the index holds.</summary>
        public bool HasRead(string entryId)
        {
            return _entryIds.Contains(entryId);
        }

        /// <summary>
        /// The moment that parts the mails the check read from the ones to look up in the index, for the folders of one
        /// mailbox; null when the check read nothing in them. From then on every folder it read was read whole, and no
        /// mail arrived within a second of it: Outlook and the index write one arrival down with different fractions of
        /// a second, and a mail must not be new on one side and old on the other. A whole second, as the index's
        /// statement takes no less.
        /// </summary>
        public DateTime? BorderUtc(IEnumerable<string?> folderEntryIds)
        {
            List<FolderArrivals> read = Read(folderEntryIds).Where(f => f != null).Select(f => f!).ToList();
            if (read.Count == 0)
            {
                return null;
            }

            TimeSpan apart = TimeSpan.FromSeconds(1);
            DateTime border = WholeSecond(read.Max(f => f.WholeFromUtc) + apart);
            foreach (DateTime arrived in read.SelectMany(f => f.ArrivedUtc).OrderBy(t => t))
            {
                if ((arrived - border).Duration() <= apart)
                {
                    border = WholeSecond(arrived + apart);
                }
            }

            return border;
        }

        /// <summary>
        /// How many mails the check read since <paramref name="borderUtc"/> in the folders the index files as one. Null
        /// when it read nothing in one of them: whether it looked there at all is then not known.
        /// </summary>
        public long? CountSince(IReadOnlyCollection<string?> folderEntryIds, DateTime borderUtc)
        {
            IReadOnlyList<FolderArrivals?> read = Read(folderEntryIds);
            return read.Count == 0 || read.Contains(null) ? (long?)null : read.Sum(f => (long)f!.ArrivedUtc.Count(t => t >= borderUtc));
        }

        private IReadOnlyList<FolderArrivals?> Read(IEnumerable<string?> folderEntryIds)
        {
            return (folderEntryIds ?? throw new ArgumentNullException(nameof(folderEntryIds)))
                .Select(id => id != null && _byFolder.TryGetValue(id, out FolderArrivals? folder) ? folder : null)
                .ToList();
        }

        /// <summary>The first whole second after this moment.</summary>
        private static DateTime WholeSecond(DateTime moment)
        {
            return new DateTime(((moment.Ticks / TimeSpan.TicksPerSecond) + 1) * TimeSpan.TicksPerSecond, moment.Kind);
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
