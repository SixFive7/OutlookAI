// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>One folder path of the index and the number of items filed under it.</summary>
    public sealed class IndexFolderCount
    {
        /// <summary>Creates a count.</summary>
        public IndexFolderCount(string? folderPath, long items)
        {
            FolderPath = folderPath;
            Items = items;
        }

        /// <summary><c>System.ItemFolderPathDisplay</c>: <c>/store/folder/subfolder</c>; null for rows that carry none.</summary>
        public string? FolderPath { get; }

        /// <summary>Items in that folder itself, not in the folders below it.</summary>
        public long Items { get; }
    }

    /// <summary>One item of a folder as the index holds it: what a mail of Outlook's is paired with.</summary>
    public sealed class IndexFolderRow
    {
        /// <summary>Creates a row.</summary>
        public IndexFolderRow(string? subject, long? size, DateTime? receivedUtc, DateTime? modifiedUtc, string? itemUrl = null)
        {
            ItemUrl = itemUrl;
            Subject = subject;
            Size = size;
            ReceivedUtc = receivedUtc;
            ModifiedUtc = modifiedUtc;
        }

        /// <summary>The index's own address of the item, by which a hit is known again.</summary>
        public string? ItemUrl { get; }

        /// <summary>The subject.</summary>
        public string? Subject { get; }

        /// <summary>The size in bytes.</summary>
        public long? Size { get; }

        /// <summary>When it arrived, UTC.</summary>
        public DateTime? ReceivedUtc { get; }

        /// <summary>When it last changed, UTC.</summary>
        public DateTime? ModifiedUtc { get; }
    }

    /// <summary>
    /// How many items the index holds per folder, each folder under the index store it belongs to (question 260).
    /// <para>
    /// A folder path starts with its store's NAME and does not carry the store's hash, so two index stores of one
    /// name - a rebuilt data file's old copy beside the live one, or another Outlook profile's - would add up under
    /// one path. One statement counts everything; a store that shares its name with another is counted by a statement
    /// of its own, whose scope does carry the hash.
    /// </para>
    /// </summary>
    public sealed class IndexFolderCounts
    {
        private readonly Dictionary<string, Dictionary<string, long>> _byStore;

        private IndexFolderCounts(Dictionary<string, Dictionary<string, long>> byStore, long unplaced, bool cut)
        {
            _byStore = byStore;
            Unplaced = unplaced;
            Cut = cut;
        }

        /// <summary>Items whose folder path names no store that was asked for.</summary>
        public long Unplaced { get; }

        /// <summary>True when the index holds more folders than were read, so a count can be missing.</summary>
        public bool Cut { get; }

        /// <summary>Items in all the stores that were asked for.</summary>
        public long Total => _byStore.Values.Sum(folders => folders.Values.Sum());

        /// <summary>
        /// Counts every folder under <paramref name="userRoot"/> and files each under one of <paramref name="stores"/> -
        /// every store root the index lists (<see cref="IndexSearchService.ListStoreRoots"/>), so that a name two of
        /// them share is seen. With <paramref name="arrivedBeforeUtc"/> it leaves out what arrived from then on.
        /// </summary>
        public static IndexFolderCounts Read(
            IndexSearchService index, string userRoot, IReadOnlyList<StoreScopeInfo> stores, int maxFolders, int? commandTimeoutSeconds = null,
            DateTime? arrivedBeforeUtc = null)
        {
            if (index == null)
            {
                throw new ArgumentNullException(nameof(index));
            }

            IReadOnlyList<IndexFolderCount> all = index.CountItemsPerFolder(userRoot, maxFolders, out bool cut, commandTimeoutSeconds, arrivedBeforeUtc);
            List<StoreScopeInfo> sharedNames = SharingAName(stores);
            var apart = new Dictionary<string, IReadOnlyList<IndexFolderCount>>(StringComparer.OrdinalIgnoreCase);
            foreach (StoreScopeInfo store in sharedNames)
            {
                apart[store.StorePrefix] = index.CountItemsPerFolder(
                    store.StorePrefix, maxFolders, out bool storeCut, commandTimeoutSeconds, arrivedBeforeUtc);
                cut |= storeCut;
            }

            return Place(all, stores, apart, cut);
        }

        /// <summary>
        /// Files the counts of one statement under the stores whose names their paths start with, and takes the counts
        /// in <paramref name="apart"/> - keyed by store prefix - for the stores that share a name. Pure.
        /// </summary>
        public static IndexFolderCounts Place(
            IReadOnlyList<IndexFolderCount> all,
            IReadOnlyList<StoreScopeInfo> stores,
            IReadOnlyDictionary<string, IReadOnlyList<IndexFolderCount>> apart,
            bool cut = false)
        {
            if (all == null)
            {
                throw new ArgumentNullException(nameof(all));
            }

            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            if (apart == null)
            {
                throw new ArgumentNullException(nameof(apart));
            }

            var byStore = new Dictionary<string, Dictionary<string, long>>(StringComparer.OrdinalIgnoreCase);
            foreach (StoreScopeInfo store in stores)
            {
                byStore[store.StorePrefix] = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
            }

            // The longest name first: a store's name may hold a '/', and "a/b" must not be read as folder b of store a.
            List<StoreScopeInfo> byLength = stores.OrderByDescending(s => s.StoreDisplayName.Length).ToList();
            long unplaced = 0;
            foreach (IndexFolderCount count in all)
            {
                StoreScopeInfo? store = byLength.FirstOrDefault(s => TryRelative(count.FolderPath, s, out _));
                if (store == null)
                {
                    unplaced += count.Items;
                }
                else if (!apart.ContainsKey(store.StorePrefix))
                {
                    TryRelative(count.FolderPath, store, out string relative);
                    Add(byStore[store.StorePrefix], relative, count.Items);
                }
            }

            foreach (KeyValuePair<string, IReadOnlyList<IndexFolderCount>> own in apart)
            {
                StoreScopeInfo? store = stores.FirstOrDefault(s => string.Equals(s.StorePrefix, own.Key, StringComparison.OrdinalIgnoreCase));
                foreach (IndexFolderCount count in own.Value)
                {
                    if (store != null && TryRelative(count.FolderPath, store, out string relative))
                    {
                        Add(byStore[store.StorePrefix], relative, count.Items);
                    }
                    else
                    {
                        unplaced += count.Items;
                    }
                }
            }

            return new IndexFolderCounts(byStore, unplaced, cut);
        }

        /// <summary>The stores whose name another index store carries too: each is counted by a statement of its own.</summary>
        public static List<StoreScopeInfo> SharingAName(IReadOnlyList<StoreScopeInfo> stores)
        {
            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            return stores
                .GroupBy(s => s.StoreDisplayName, StringComparer.OrdinalIgnoreCase)
                .Where(g => g.Count() > 1)
                .SelectMany(g => g)
                .ToList();
        }

        /// <summary>
        /// The folders of one index store with their counts, each named by its path below the store: <c>Inbox/Sub</c>.
        /// A shared mailbox's folders stand under the account that opened it, flat, as <c>mailbox/folder</c>.
        /// </summary>
        public IReadOnlyDictionary<string, long> Of(StoreScopeInfo store)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            return _byStore.TryGetValue(store.StorePrefix, out Dictionary<string, long>? folders)
                ? folders
                : new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>The items of one folder of an index store; none where the index has no such folder.</summary>
        internal long CountOf(StoreScopeInfo store, string folderPath)
        {
            return Of(store).TryGetValue(folderPath, out long items) ? items : 0;
        }

        /// <summary>The stores that hold a folder below <paramref name="sharedMailbox"/>: the accounts a shared mailbox is filed under.</summary>
        public IReadOnlyList<string> StoresHolding(string sharedMailbox)
        {
            string below = sharedMailbox + "/";
            return _byStore
                .Where(store => store.Value.Keys.Any(path => path.StartsWith(below, StringComparison.OrdinalIgnoreCase)))
                .Select(store => store.Key)
                .ToList();
        }

        /// <summary>
        /// Splits <c>/store/folder</c> into the folder's path below <paramref name="store"/>; the store's own top folder
        /// is the empty path. False when the path is another store's.
        /// </summary>
        private static bool TryRelative(string? folderPath, StoreScopeInfo store, out string relative)
        {
            relative = string.Empty;
            string top = "/" + store.StoreDisplayName;
            if (folderPath == null || !folderPath.StartsWith(top, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (folderPath.Length == top.Length)
            {
                return true;
            }

            if (folderPath[top.Length] != '/')
            {
                return false;
            }

            relative = folderPath.Substring(top.Length + 1);
            return true;
        }

        private static void Add(Dictionary<string, long> folders, string path, long items)
        {
            folders.TryGetValue(path, out long before);
            folders[path] = before + items;
        }
    }
}
