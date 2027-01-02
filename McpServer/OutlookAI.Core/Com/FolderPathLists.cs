// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The folders of a mailbox as Outlook listed them last, kept for a while. Listing them asks Outlook twice about each folder,
    /// and in a shared mailbox its server too, while every hit in one folder needs the same list. It holds what one Outlook said:
    /// the next one can run with another profile.
    /// </summary>
    public sealed class FolderPathLists
    {
        private readonly TimeSpan _keptFor;

        private readonly ConcurrentDictionary<string, (ComFolderPathList Paths, DateTime ListedUtc)> _lists =
            new ConcurrentDictionary<string, (ComFolderPathList, DateTime)>(StringComparer.OrdinalIgnoreCase);

        public FolderPathLists(TimeSpan keptFor)
        {
            _keptFor = keptFor;
        }

        /// <summary>The list of this mailbox; null when there is none, or it is too old.</summary>
        public ComFolderPathList? Of(string storeDisplayName, string? storeEntryId)
        {
            return _lists.TryGetValue(KeyOf(storeDisplayName, storeEntryId), out (ComFolderPathList Paths, DateTime ListedUtc) kept)
                && MonotonicClock.UtcNow - kept.ListedUtc <= _keptFor
                    ? kept.Paths
                    : null;
        }

        /// <summary>
        /// Keeps a new list. One without any folder says nothing and is not kept. Nor is one that lacks a folder: a hit could be taken
        /// for a mail that is just like it, in the one folder of that name the list has.
        /// </summary>
        public void Keep(string storeDisplayName, string? storeEntryId, ComFolderPathList paths)
        {
            if (paths.Segments.Count > 0 && !paths.Incomplete)
            {
                _lists[KeyOf(storeDisplayName, storeEntryId)] = (paths, MonotonicClock.UtcNow);
            }
        }

        private static string KeyOf(string storeDisplayName, string? storeEntryId) =>
            string.IsNullOrEmpty(storeEntryId) ? storeDisplayName : storeEntryId!;
    }
}
