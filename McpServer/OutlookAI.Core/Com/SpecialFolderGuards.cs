// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Whether a folder is one of a store's special folders, for the tools that write: move_mail takes no mail to the Outbox, to
    /// Deleted Items or below it, and update_draft and discard_draft touch only what stands in Drafts or below it.
    /// <para>
    /// The special folders are looked up with <see cref="SpecialFolders.Resolve"/>, which makes none. A folder that the store
    /// does not have needs no check: nothing stands in it and nothing can be moved to it.
    /// </para>
    /// <para>
    /// A check that could not be made refuses, and says that it could not be made: when a special folder or its EntryID does not
    /// read, and when the folders above the one in question do not read up to the top of the store (<see cref="IsOrIsUnder"/>).
    /// </para>
    /// </summary>
    public static class SpecialFolderGuards
    {
        /// <summary>move_mail and create_folder: the folder is for something else than what would be put in it.</summary>
        public const string TargetNotAMailFolder = "TargetNotAMailFolder";

        /// <summary>move_mail: the target is the store's Outbox.</summary>
        public const string TargetIsOutbox = "TargetIsOutbox";

        /// <summary>move_mail: the target is the store's Deleted Items or a folder under it.</summary>
        public const string TargetIsDeletedItems = "TargetIsDeletedItems";

        /// <summary>
        /// move_mail: where the store's Deleted Items or Outbox is could not be established, for the target or for a mail that can be
        /// waiting to be sent, so the move is refused.
        /// </summary>
        public const string TargetGuardUnreadable = "TargetGuardUnreadable";

        /// <summary>move_mail: a folder above the target did not read, so whether it stands in Deleted Items is not known, and the move is refused.</summary>
        public const string TargetPathUnreadable = "TargetPathUnreadable";

        /// <summary>update_draft / discard_draft: the item is not in its store's Drafts folder (or the store has none).</summary>
        public const string NotInDraftsFolder = "NotInDraftsFolder";

        /// <summary>update_draft / discard_draft: which folder is the store's Drafts could not be established, so the item is refused.</summary>
        public const string DraftsFolderUnreadable = "DraftsFolderUnreadable";

        /// <summary>update_draft / discard_draft: the item's folder, or one above it, did not read, so whether it stands in Drafts is not known, and the item is refused.</summary>
        public const string ItemFolderUnreadable = "ItemFolderUnreadable";

        /// <summary>
        /// Why mail may not be moved into a folder, or null when it may. The Outbox, and Deleted Items with what is below it, are
        /// named as the reason also when the other of the two did not read.
        /// </summary>
        /// <param name="store">The store the item and the target live in (moves are same-store).</param>
        /// <param name="targetEntryId">The target folder's EntryID.</param>
        /// <param name="targetIsOrIsUnder">
        /// Whether the target folder, or any folder above it, has the given EntryID; null when that is not known
        /// (<see cref="IsOrIsUnder"/>). Asked only when the store has a Deleted Items.
        /// </param>
        public static string? MoveTargetRefusal(ISpecialFolderStore store, string? targetEntryId, Func<string, bool?> targetIsOrIsUnder)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            if (targetIsOrIsUnder == null)
            {
                throw new ArgumentNullException(nameof(targetIsOrIsUnder));
            }

            OutlookComSession.DefaultFolderResolution deletedItems =
                ResolveEntryId(store, SpecialFolders.OlFolderDeletedItems, out string? deletedItemsEntryId);
            OutlookComSession.DefaultFolderResolution outbox =
                ResolveEntryId(store, SpecialFolders.OlFolderOutbox, out string? outboxEntryId);

            if (string.IsNullOrEmpty(targetEntryId))
            {
                // It cannot be shown that this is neither folder.
                return TargetGuardUnreadable;
            }

            if (outbox == OutlookComSession.DefaultFolderResolution.Resolved
                && OutlookComSession.SameId(targetEntryId, outboxEntryId))
            {
                return TargetIsOutbox;
            }

            bool? isDeletedItems = deletedItems == OutlookComSession.DefaultFolderResolution.Resolved ? targetIsOrIsUnder(deletedItemsEntryId!) : false;
            if (isDeletedItems == true)
            {
                return TargetIsDeletedItems;
            }

            if (deletedItems == OutlookComSession.DefaultFolderResolution.Unreadable
                || outbox == OutlookComSession.DefaultFolderResolution.Unreadable)
            {
                return TargetGuardUnreadable;
            }

            return isDeletedItems == null ? TargetPathUnreadable : null;
        }

        /// <summary>
        /// Why a draft may not be changed or thrown away, or null when it may: it has to stand in its store's Drafts folder or
        /// below it.
        /// </summary>
        /// <param name="store">The store the item lives in.</param>
        /// <param name="itemFolderIsOrIsUnder">
        /// Whether the item's folder, or any folder above it, has the given EntryID; null when that is not known
        /// (<see cref="IsOrIsUnder"/>). Asked only when the store has a Drafts folder.
        /// </param>
        public static string? DraftsFolderRefusal(ISpecialFolderStore store, Func<string, bool?> itemFolderIsOrIsUnder)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            if (itemFolderIsOrIsUnder == null)
            {
                throw new ArgumentNullException(nameof(itemFolderIsOrIsUnder));
            }

            switch (ResolveEntryId(store, SpecialFolders.OlFolderDrafts, out string? draftsEntryId))
            {
                case OutlookComSession.DefaultFolderResolution.Resolved:
                    return itemFolderIsOrIsUnder(draftsEntryId!) switch
                    {
                        true => null,
                        false => NotInDraftsFolder,
                        null => ItemFolderUnreadable,
                    };
                case OutlookComSession.DefaultFolderResolution.Absent:
                    return NotInDraftsFolder;
                default:
                    return DraftsFolderUnreadable;
            }
        }

        /// <summary>Where the store's Deleted Items is.</summary>
        public static OutlookComSession.DefaultFolderResolution DeletedItems(ISpecialFolderStore store, out string? entryId)
        {
            return ResolveEntryId(store ?? throw new ArgumentNullException(nameof(store)), SpecialFolders.OlFolderDeletedItems, out entryId);
        }

        /// <summary>
        /// Whether <paramref name="folder"/>, or any folder above it, has the EntryID <paramref name="wantedEntryId"/>. False
        /// only when the walk came to the top of the store: its root by its EntryID
        /// (<see cref="ISpecialFolderStore.RootEntryId"/>), or a folder with the session above it. Either is enough, because it
        /// has not been seen whether the root of a shared mailbox gives its EntryID. Null, not known, when a folder on the way
        /// did not give its parent or its EntryID, and past <see cref="OutlookComSession.FolderWalkDepthGuard"/> levels: "no"
        /// would let a move into Deleted Items through. <paramref name="folderEntryId"/> is the folder's own EntryID when the
        /// caller has it. The caller keeps and releases <paramref name="folder"/>.
        /// </summary>
        internal static bool? IsOrIsUnder(ISpecialFolderStore store, object folder, string? folderEntryId, string wantedEntryId)
        {
            string? topEntryId = store.RootEntryId;
            object? above = null;
            try
            {
                object current = folder;
                string? currentEntryId = folderEntryId ?? store.EntryIdOf(current);
                for (int depth = 0; depth < OutlookComSession.FolderWalkDepthGuard && !string.IsNullOrEmpty(currentEntryId); depth++)
                {
                    if (OutlookComSession.SameId(currentEntryId, wantedEntryId))
                    {
                        return true;
                    }

                    if (OutlookComSession.SameId(currentEntryId, topEntryId))
                    {
                        return false;
                    }

                    object? up = store.ParentOf(current);
                    store.Release(above);
                    above = up;
                    if (up == null)
                    {
                        return null;
                    }

                    if (store.IsSession(up))
                    {
                        return false;
                    }

                    current = up;
                    currentEntryId = store.EntryIdOf(current);
                }

                return null;
            }
            finally
            {
                store.Release(above);
            }
        }

        /// <summary>
        /// Whether a draft lies in its store's Deleted Items or below it, for send. False when that is not known: it is a reason
        /// to think about sending, and none to refuse.
        /// </summary>
        /// <param name="store">The store the item lives in.</param>
        /// <param name="itemFolderIsOrIsUnder">As for <see cref="DraftsFolderRefusal"/>.</param>
        public static bool IsInDeletedItems(ISpecialFolderStore store, Func<string, bool?> itemFolderIsOrIsUnder)
        {
            return ResolveEntryId(store, SpecialFolders.OlFolderDeletedItems, out string? deletedItemsEntryId)
                    == OutlookComSession.DefaultFolderResolution.Resolved
                && itemFolderIsOrIsUnder(deletedItemsEntryId!) == true;
        }

        /// <summary>
        /// One special folder's EntryID, looked up without making the folder. A folder that does not give its EntryID is
        /// unreadable: it cannot be compared.
        /// </summary>
        internal static OutlookComSession.DefaultFolderResolution ResolveEntryId(
            ISpecialFolderStore store,
            int olDefaultFolderId,
            out string? entryId)
        {
            entryId = null;
            OutlookComSession.DefaultFolderResolution resolution =
                SpecialFolders.Resolve(store, olDefaultFolderId, out object? folder, out _);
            if (resolution != OutlookComSession.DefaultFolderResolution.Resolved)
            {
                return resolution;
            }

            try
            {
                entryId = store.EntryIdOf(folder!);
            }
            finally
            {
                store.Release(folder);
            }

            return string.IsNullOrEmpty(entryId)
                ? OutlookComSession.DefaultFolderResolution.Unreadable
                : OutlookComSession.DefaultFolderResolution.Resolved;
        }
    }
}
