// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>What one look at every mail of a folder found (<see cref="MissingMails"/>).</summary>
    internal sealed class FolderLook
    {
        /// <summary>
        /// A look that began at <paramref name="takenUtc"/>, under the indexer's process <paramref name="indexer"/>: one that was started
        /// anew is told again what the one before had been told. <paramref name="before"/> is the look before it, and
        /// <paramref name="stood"/> how long the folder's two numbers had stood apart.
        /// </summary>
        internal FolderLook(MissingMailsView found, DateTime takenUtc, int? indexer, FolderLook? before, TimeSpan stood)
        {
            Found = found.ToKeep();
            Leftovers = found.LeftoverEntries;
            TakenUtc = takenUtc;
            Indexer = indexer;

            // A mail the look before did not find missing has become so since it. If the numbers were these then too, their time says
            // nothing about this mail, and it counts from now on.
            FolderLook? known = before?.Indexer == indexer ? before : null;
            DateTime since = takenUtc - stood;
            if (known != null)
            {
                since = known.IsOf(found.InOutlook, found.InIndex) ? takenUtc : since > known.TakenUtc ? since : known.TakenUtc;
            }

            MissingSince = found.Missing.ToDictionary(
                m => m.EntryId,
                m => known != null && known.MissingSince.TryGetValue(m.EntryId, out DateTime earlier) ? earlier : since,
                StringComparer.OrdinalIgnoreCase);
        }

        private FolderLook(FolderLook look, IReadOnlyList<IndexFolderRow> leftovers, bool isPast = false)
        {
            Found = isPast ? look.Found.With(Array.Empty<MissingMailView>()) : look.Found;
            Leftovers = leftovers;
            _isPast = isPast || look._isPast;
            TakenUtc = look.TakenUtc;
            Indexer = look.Indexer;
            MissingSince = isPast ? new Dictionary<string, DateTime>() : look.MissingSince;
        }

        /// <summary>Whether the folder was found whole after this look, so that only its leftovers still say something.</summary>
        private readonly bool _isPast;

        /// <summary>The look's own report, with the mails the index misses.</summary>
        internal MissingMailsView Found { get; }

        /// <summary>The entries of mail that is gone.</summary>
        internal IReadOnlyList<IndexFolderRow> Leftovers { get; }

        /// <summary>When it began.</summary>
        internal DateTime TakenUtc { get; }

        /// <summary>The process of the indexer that ran then.</summary>
        internal int? Indexer { get; }

        /// <summary>Since when each of the mails it found missing has been, as far as the looks of this server show, by entry id.</summary>
        internal IReadOnlyDictionary<string, DateTime> MissingSince { get; }

        /// <summary>
        /// Whether it read this many mails and this many entries. A folder that changed while it was read has other numbers by then,
        /// and the look says nothing about those.
        /// </summary>
        internal bool IsOf(long inOutlook, long inIndex) => !_isPast && Found.InOutlook == inOutlook && Found.InIndex == inIndex;

        /// <summary>
        /// How long the one of <paramref name="mails"/> has been missing that is missing the shortest, while the indexer of process
        /// <paramref name="indexer"/> ran; zero for one this look did not find.
        /// </summary>
        internal TimeSpan MissingFor(IEnumerable<MissingMailView> mails, int? indexer, DateTime nowUtc)
        {
            return indexer != Indexer
                ? TimeSpan.Zero
                : mails.Select(m => MissingSince.TryGetValue(m.EntryId, out DateTime since) ? nowUtc - since : TimeSpan.Zero).DefaultIfEmpty(TimeSpan.Zero).Min();
        }

        /// <summary>How many of them the index's count of mail from before <paramref name="borderUtc"/> holds, or its whole count when that is null.</summary>
        internal long LeftoversBefore(DateTime? borderUtc)
        {
            return borderUtc == null ? Leftovers.Count : Leftovers.Count(l => l.ReceivedUtc == null || l.ReceivedUtc < borderUtc);
        }

        /// <summary>
        /// The same look once the index holds the whole folder: what was missing is indexed by now, or gone. A mail that is missing
        /// later has been so since then, even if it is one of those that were.
        /// </summary>
        internal FolderLook NothingMissingAnyMore() => new FolderLook(this, Leftovers, isPast: true);

        /// <summary>The same look with only the leftovers the index still holds. The mails it found missing stand for its own two numbers.</summary>
        internal FolderLook KeepOnly(ICollection<string> urls)
        {
            return new FolderLook(this, Leftovers.Where(l => l.ItemUrl != null && urls.Contains(l.ItemUrl)).ToList());
        }
    }

    /// <summary>
    /// Remembers what the looks at whole folders found. Such a look takes seconds in a large folder, and the entries of mail that is gone can
    /// stay for weeks, so a search subtracts the ones that are known and looks again only when that does not explain the numbers.
    /// In memory, for one server process; the folder that was not asked for longest makes room.
    /// </summary>
    internal sealed class FolderLooks
    {
        /// <summary>
        /// The most leftovers and missing mails that are kept together, which is all that is kept of a look. One is an address of some 200
        /// characters, so this is about 20 MB. The look at one folder with more of them than this is kept all the same, because every search of
        /// that folder would take it anew.
        /// </summary>
        internal const int MostEntries = 50_000;

        private readonly object _lock = new object();
        private readonly int _mostEntries;
        private readonly Dictionary<string, (FolderLook Look, DateTime AskedUtc)> _looks =
            new Dictionary<string, (FolderLook Look, DateTime AskedUtc)>(StringComparer.OrdinalIgnoreCase);

        internal FolderLooks(int mostEntries = MostEntries)
        {
            _mostEntries = mostEntries;
        }

        /// <summary>What is remembered of a folder; null when nothing is. <paramref name="nowUtc"/> comes from a clock that never goes back.</summary>
        internal FolderLook? Find(string folder, DateTime nowUtc)
        {
            lock (_lock)
            {
                if (!_looks.TryGetValue(folder, out (FolderLook Look, DateTime AskedUtc) kept))
                {
                    return null;
                }

                _looks[folder] = (kept.Look, nowUtc);
                return kept.Look;
            }
        }

        /// <summary>Remembers a look in place of an earlier one at the same folder.</summary>
        internal void Remember(string folder, FolderLook look, DateTime nowUtc)
        {
            lock (_lock)
            {
                _looks[folder] = (look, nowUtc);
                while (_looks.Count > 1 && _looks.Values.Sum(l => SizeOf(l.Look)) > _mostEntries)
                {
                    _looks.Remove(_looks.Where(l => !string.Equals(l.Key, folder, StringComparison.OrdinalIgnoreCase)).OrderBy(l => l.Value.AskedUtc).First().Key);
                }
            }
        }

        /// <summary>An empty look counts too, so that folders without either are bounded as well.</summary>
        private static int SizeOf(FolderLook look)
        {
            return 1 + look.Leftovers.Count + look.Found.Missing.Count;
        }
    }
}
