using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>What one look at every mail of a folder found (<see cref="MissingMails"/>).</summary>
    internal sealed class FolderLook
    {
        /// <summary>A look taken because of two numbers, which it stands for: while they stay the same it is not taken again.</summary>
        internal FolderLook(MissingMailsView found, long inOutlook, long inIndex)
            : this(found, inOutlook, inIndex, found.LeftoverEntries)
        {
        }

        private FolderLook(MissingMailsView found, long inOutlook, long inIndex, IReadOnlyList<IndexFolderRow> leftovers)
        {
            Found = found;
            InOutlook = inOutlook;
            InIndex = inIndex;
            Leftovers = leftovers;
        }

        /// <summary>The look's own report, with the mails the index misses.</summary>
        internal MissingMailsView Found { get; }

        /// <summary>Outlook's number it was taken for.</summary>
        internal long InOutlook { get; }

        /// <summary>The index's number it was taken for.</summary>
        internal long InIndex { get; }

        /// <summary>The entries of mail that is gone.</summary>
        internal IReadOnlyList<IndexFolderRow> Leftovers { get; }

        /// <summary>How many of them the index's count of mail from before <paramref name="borderUtc"/> holds, or its whole count when that is null.</summary>
        internal long LeftoversBefore(DateTime? borderUtc)
        {
            return borderUtc == null ? Leftovers.Count : Leftovers.Count(l => l.ReceivedUtc == null || l.ReceivedUtc < borderUtc);
        }

        /// <summary>The same look with only the leftovers the index still holds. The mails it found missing stand for its own two numbers.</summary>
        internal FolderLook KeepOnly(ICollection<string> urls)
        {
            return new FolderLook(Found, InOutlook, InIndex, Leftovers.Where(l => l.ItemUrl != null && urls.Contains(l.ItemUrl)).ToList());
        }
    }

    /// <summary>
    /// Remembers what the looks at whole folders found. A look reads every mail of a folder from Outlook and from the index -
    /// 88,037 mails took 67 seconds (measured 2026-12-28) - and the entries of mail that is gone can stay for weeks, so a
    /// search subtracts the ones that are known and looks again only when that does not explain the numbers.
    /// In memory, for one server process; the folder that was not asked for longest makes room.
    /// </summary>
    internal sealed class FolderLooks
    {
        /// <summary>
        /// The most leftovers and missing mails that are kept together. One is an address of some 200 characters, so this is
        /// about 20 MB at the very most.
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
