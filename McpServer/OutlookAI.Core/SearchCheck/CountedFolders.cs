using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Outlook's numbers per folder that go with one check of new mail, and are used again as long as that check is
    /// (<see cref="Services.SweepCache"/>). A folder's number takes Outlook 6 to 9 ms (measured 2026-12-26), so for 320 folders
    /// that is 2 to 3 s of every search. They are good for an answer about these last seconds and never for a refusal, and for no
    /// longer than the index's own numbers of the mailbox stay what they were: a folder that was made or filled since shows there.
    /// </summary>
    internal sealed class CountedFolders
    {
        private readonly ConcurrentDictionary<string, Kept> _kept = new ConcurrentDictionary<string, Kept>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// The numbers of a mailbox, or of one folder with or without what is below it: those kept, or else the ones
        /// <paramref name="count"/> gives. <paramref name="inIndex"/> is what the index holds now, by folder, where the mailbox is filed.
        /// </summary>
        internal ComFolderCounts Of(
            string storeEntryId, int? profilePosition, string? folderEntryId, bool includeSubfolders, IReadOnlyDictionary<string, long> inIndex,
            Func<ComFolderCounts> count)
        {
            string place = storeEntryId + "/" + profilePosition + "/" + folderEntryId + "/" + includeSubfolders;
            if (_kept.TryGetValue(place, out Kept? kept) && kept.StandsFor(inIndex))
            {
                return kept.Counts;
            }

            ComFolderCounts counted = count();
            if (counted.AllRead)
            {
                _kept[place] = new Kept(counted, inIndex);
            }

            return counted;
        }

        /// <summary>Takes over the numbers of an earlier check, with those that were asked for once more since.</summary>
        internal void TakeOver(CountedFolders earlier, IReadOnlyDictionary<string, long?> askedAgain)
        {
            foreach (KeyValuePair<string, Kept> kept in earlier._kept)
            {
                _kept[kept.Key] = new Kept(
                    new ComFolderCounts(
                        kept.Value.Counts.Folders
                            .Select(f => f.EntryId != null && askedAgain.TryGetValue(f.EntryId, out long? items)
                                ? new ComFolderCount(f.Path, f.Name, f.EntryId, items, f.IsMailFolder)
                                : f)
                            .ToList(),
                        allRead: true),
                    kept.Value.InIndex);
            }
        }

        private sealed class Kept
        {
            internal Kept(ComFolderCounts counts, IReadOnlyDictionary<string, long> inIndex)
            {
                Counts = counts;
                InIndex = inIndex;
            }

            internal ComFolderCounts Counts { get; }

            /// <summary>What the index held when they were taken.</summary>
            internal IReadOnlyDictionary<string, long> InIndex { get; }

            internal bool StandsFor(IReadOnlyDictionary<string, long> inIndex)
            {
                return inIndex.Count == InIndex.Count && inIndex.All(f => InIndex.TryGetValue(f.Key, out long then) && then == f.Value);
            }
        }
    }
}
