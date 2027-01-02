// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// Where <c>System.ItemPathDisplay</c> says an item is: <c>/store/folder/.../item</c>, so its folders are what stands between
    /// the first and the last part. For a hit whose address does not lead to its mail.
    /// <para>
    /// A <c>/</c> in a subject looks the same as one between two folders, so what stands before it in the subject is taken for a
    /// folder.
    /// </para>
    /// </summary>
    public sealed class ItemPathFallback
    {
        private ItemPathFallback(string storeDisplayName, IReadOnlyList<string> folderPath, string itemDisplayName)
        {
            StoreDisplayName = storeDisplayName;
            FolderPath = folderPath;
            ItemDisplayName = itemDisplayName;
        }

        /// <summary>The first part.</summary>
        public string StoreDisplayName { get; }

        /// <summary>The folders from the store's top down.</summary>
        public IReadOnlyList<string> FolderPath { get; }

        /// <summary>The last part, for a mail its subject.</summary>
        public string ItemDisplayName { get; }

        /// <summary>Takes the path apart. False when it does not begin with '/' or has nothing behind the store.</summary>
        public static bool TryDerive(string? itemPathDisplay, out ItemPathFallback? fallback)
        {
            fallback = null;
            if (string.IsNullOrEmpty(itemPathDisplay) || itemPathDisplay![0] != '/')
            {
                return false;
            }

            string[] segments = itemPathDisplay.Substring(1).Split('/');
            if (segments.Length < 2 || segments[0].Length == 0)
            {
                return false;
            }

            List<string> folders = new List<string>();
            for (int i = 1; i < segments.Length - 1; i++)
            {
                folders.Add(segments[i]);
            }

            fallback = new ItemPathFallback(segments[0], folders, segments[segments.Length - 1]);
            return true;
        }
    }
}
