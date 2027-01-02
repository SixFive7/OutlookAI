// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Com
{
    // Moving a mail, and the Archive folder of a mailbox.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// Finds the folder to which Outlook's own Archive button sends mail, without making it, and checks that it is
        /// a mail folder of this store and not another default folder. It is found by what the mailbox says and never
        /// by its name, which depends on the language. The error is <c>NoDesignatedArchiveFolder</c> when the store has
        /// none. See <see cref="ArchiveFolderResolution.ResolveReadOnly"/>.
        /// </summary>
        public ComArchiveFolderInfo? TryResolveArchiveFolder(string storeDisplayName, out string? error)
        {
            return ResolveArchiveFolderCore(storeDisplayName, null, allowCreate: false, out _, out error);
        }

        /// <summary>
        /// The same for archive_mail, which may let Outlook make the folder, because the caller asked to move mail into
        /// it. <paramref name="createdFolderPath"/> names a folder that this call made, also when the folder was then
        /// refused. See <see cref="ArchiveFolderResolution.ResolveForMove"/>.
        /// </summary>
        public ComArchiveFolderInfo? TryResolveOrCreateArchiveFolder(
            string storeDisplayName,
            string? storeEntryId,
            out string? createdFolderPath,
            out string? error)
        {
            return ResolveArchiveFolderCore(storeDisplayName, storeEntryId, allowCreate: true, out createdFolderPath, out error);
        }

        private ComArchiveFolderInfo? ResolveArchiveFolderCore(
            string storeDisplayName,
            string? storeEntryId,
            bool allowCreate,
            out string? createdFolderPath,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            string? capturedError = null;
            string? capturedCreated = null;
            ComArchiveFolderInfo? result = _runner.Run<ComArchiveFolderInfo?>(() =>
            {
                dynamic? store = FindStore(storeDisplayName, storeEntryId, out capturedError);
                if (store == null)
                {
                    return null;
                }

                try
                {
                    string storeId = (string)store.StoreID;
                    ComSpecialFolderStore special = new ComSpecialFolderStore((object)store, _namespace!, storeId);
                    ArchiveFolderAnswer answer = allowCreate
                        ? ArchiveFolderResolution.ResolveForMove(special, storeId)
                        : ArchiveFolderResolution.ResolveReadOnly(special, storeId);

                    if (answer.Created)
                    {
                        capturedCreated = ToStoreRelativeFolderPath(answer.FolderPath, storeDisplayName);
                    }

                    if (answer.Error != null)
                    {
                        capturedError = answer.Error;
                        return null;
                    }

                    if (answer.EntryId == null || answer.Name == null)
                    {
                        capturedError = "ArchiveFolderVerificationFailed:probe";
                        return null;
                    }

                    return new ComArchiveFolderInfo(
                        storeDisplayName,
                        storeId,
                        answer.EntryId,
                        answer.Name,
                        ToStoreRelativeFolderPath(answer.FolderPath, storeDisplayName),
                        answer.Via ?? ArchiveFolderResolution.ViaOutlookDefaultFolder);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(store);
                }
            });

            createdFolderPath = capturedCreated;
            error = capturedError;
            return result;
        }

        /// <summary>
        /// Moves one mail into another folder of its own store. Refused with a token: a target in another store
        /// (<c>CrossStoreTarget:&lt;store&gt;</c>), the top folder (<c>TargetIsStoreRoot</c>), Deleted Items and what
        /// is below it (that would be deleting), the Outbox, a folder that is not for mail, and the folder the mail is
        /// in. Makes no folder.
        /// <para>
        /// A move gives the mail a new EntryID. The result has the old and the new one, and the folder it came from, so
        /// that the move can be undone.
        /// </para>
        /// </summary>
        public ComMoveItemResult? TryMoveItemToFolder(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            out string? error,
            bool anyClass = false)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            if (string.IsNullOrWhiteSpace(targetFolderEntryId))
            {
                throw new ArgumentException("Target folder entry id must not be blank.", nameof(targetFolderEntryId));
            }

            string? capturedError = null;
            ComMoveItemResult? result = _runner.Run<ComMoveItemResult?>(() =>
            {
                dynamic ns = _namespace!;
                object? item = null;
                object? parent = null;
                object? itemStore = null;
                object? targetFolder = null;
                object? targetStore = null;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out item, anyClass);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    MoveOrigin origin = ReadMoveOrigin(item!, out parent, out itemStore);
                    dynamic ownStore = itemStore!;

                    targetFolder = OpenFolderByEntryId(ns, targetFolderEntryId, origin.StoreId);
                    if (targetFolder == null)
                    {
                        capturedError = "TargetFolderNotFound";
                        return null;
                    }

                    object openedTarget = targetFolder;
                    targetStore = ((dynamic)openedTarget).Store;
                    object targetStoreObject = targetStore!;
                    string? targetStoreId = TryGetString(() => (string?)((dynamic)targetStoreObject).StoreID);
                    if (!string.Equals(targetStoreId, origin.StoreId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "CrossStoreTarget:" + origin.StoreName;
                        return null;
                    }

                    TryReadRootFolder(itemStore!, out _, out string? rootEntryId);
                    if (rootEntryId != null
                        && string.Equals(TryReadFolderEntryId(openedTarget), rootEntryId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "TargetIsStoreRoot";
                        return null;
                    }

                    string? guardError = VerifyMoveTarget(ownStore, (object)ns, openedTarget, origin.FolderEntryId);
                    if (guardError != null)
                    {
                        capturedError = guardError;
                        return null;
                    }

                    return ExecuteMove((object)ns, ref item, openedTarget, entryIdHex, origin, out capturedError);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = FailureOfChange(started: false, ex);
                    return null;
                }
                finally
                {
                    Release(targetStore);
                    Release(targetFolder);
                    Release(itemStore);
                    Release(parent);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Moves one mail into a folder that the caller has checked already; archive_mail does so with the folder from
        /// <see cref="TryResolveOrCreateArchiveFolder"/>. Refused when the mail is in another store than
        /// <paramref name="targetStoreId"/>, or is in that folder already. The result is as for
        /// <see cref="TryMoveItemToFolder"/>.
        /// </summary>
        public ComMoveItemResult? TryMoveItemToFolderId(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            string targetStoreId,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            if (string.IsNullOrWhiteSpace(targetFolderEntryId) || string.IsNullOrWhiteSpace(targetStoreId))
            {
                throw new ArgumentException("Target folder identity must not be blank.", nameof(targetFolderEntryId));
            }

            string? capturedError = null;
            ComMoveItemResult? result = _runner.Run<ComMoveItemResult?>(() =>
            {
                dynamic ns = _namespace!;
                object? item = null;
                object? parent = null;
                object? itemStore = null;
                object? targetFolder = null;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out item);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    MoveOrigin origin = ReadMoveOrigin(item!, out parent, out itemStore);
                    if (!string.Equals(origin.StoreId, targetStoreId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "CrossStoreTarget:" + origin.StoreName;
                        return null;
                    }

                    if (string.Equals(origin.FolderEntryId, targetFolderEntryId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "AlreadyInTargetFolder";
                        return null;
                    }

                    try
                    {
                        targetFolder = ns.GetFolderFromID(targetFolderEntryId, targetStoreId);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        capturedError = "TargetFolderNotFound";
                        return null;
                    }

                    return ExecuteMove((object)ns, ref item, targetFolder!, entryIdHex, origin, out capturedError);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = FailureOfChange(started: false, ex);
                    return null;
                }
                finally
                {
                    Release(targetFolder);
                    Release(itemStore);
                    Release(parent);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Why a mail may not be moved into this folder, or null: it is there already, or <see cref="TargetRefusal"/>
        /// refuses it. Runs on the STA thread.
        /// </summary>
        private static string? VerifyMoveTarget(dynamic store, object session, object targetFolderObject, string sourceParentEntryId)
        {
            dynamic target = targetFolderObject;
            string targetEntryId = (string)target.EntryID;
            if (string.Equals(targetEntryId, sourceParentEntryId, StringComparison.OrdinalIgnoreCase))
            {
                return "AlreadyInTargetFolder";
            }

            int? itemType = null;
            try
            {
                itemType = (int)target.DefaultItemType;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            return TargetRefusal((object)store, session, targetFolderObject, targetEntryId, itemType == 0);
        }

        /// <summary>
        /// Why no mail may go into this folder, and no folder be made below it, or null. Refused are a folder of
        /// another kind, also when its kind did not read, and the Outbox, Deleted Items and everything below it,
        /// because moving mail there is deleting it. Both are looked up without making them. A lookup or a parent
        /// folder that does not read refuses too (<see cref="SpecialFolderGuards.MoveTargetRefusal"/>). Runs on the STA
        /// thread.
        /// </summary>
        private static string? TargetRefusal(object storeObject, object session, object targetFolderObject, string targetEntryId, bool rightKind)
        {
            if (!rightKind)
            {
                return SpecialFolderGuards.TargetNotAMailFolder;
            }

            string? storeId = TryGetString(() => (string?)((dynamic)storeObject).StoreID);
            ComSpecialFolderStore special = new ComSpecialFolderStore(storeObject, session, storeId);

            // A folder below Deleted Items counts as Deleted Items.
            return SpecialFolderGuards.MoveTargetRefusal(
                special,
                targetEntryId,
                deletedItemsEntryId => SpecialFolderGuards.IsOrIsUnder(special, targetFolderObject, targetEntryId, deletedItemsEntryId));
        }

        /// <summary>The folder and the store that an item is in before it is moved.</summary>
        internal readonly struct MoveOrigin
        {
            public MoveOrigin(string folderPath, string folderEntryId, string storeName, string storeId)
            {
                FolderPath = folderPath;
                FolderEntryId = folderEntryId;
                StoreName = storeName;
                StoreId = storeId;
            }

            public string FolderPath { get; }

            public string FolderEntryId { get; }

            public string StoreName { get; }

            public string StoreId { get; }
        }

        /// <summary>
        /// Reads where an item is now. The caller releases <paramref name="parent"/> and <paramref name="store"/>,
        /// which are set as soon as each was read, so also when a later read throws. Runs on the STA thread.
        /// </summary>
        private static MoveOrigin ReadMoveOrigin(object mailItem, out object? parent, out object? store)
        {
            store = null;
            parent = ((dynamic)mailItem).Parent;
            dynamic folder = parent!;
            string folderPath = (string)folder.FolderPath;
            string folderEntryId = (string)folder.EntryID;
            store = folder.Store;
            dynamic ownStore = store!;
            return new MoveOrigin(folderPath, folderEntryId, (string)ownStore.DisplayName, (string)ownStore.StoreID);
        }

        /// <summary>
        /// Moves the item and returns what is known of it afterwards, with its new EntryID. When the move itself fails,
        /// <see cref="FindAfterFailedMove"/> looks where the item is now; it is not moved a second time. A failure
        /// before the move goes to the caller, for whom nothing was moved then. Runs on the STA thread; internal so
        /// that a test can pass a stand-in.
        /// </summary>
        internal static ComMoveItemResult? ExecuteMove(
            object session, ref object? item, object targetFolderObject, string oldEntryId, MoveOrigin origin, out string? error)
        {
            error = null;
            dynamic mail = item!;
            dynamic target = targetFolderObject;
            string toFolderPath = ToStoreRelativeFolderPath((string?)target.FolderPath, origin.StoreName);
            string? toFolderEntryId = TryReadFolderEntryId(targetFolderObject);
            string? newEntryId;
            object? moved = null;
            try
            {
                moved = mail.Move(target);
                newEntryId = (string)((dynamic)moved!).EntryID;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                // Outlook can go on showing an item that is still held as it was before the move.
                Release(item);
                item = null;
                newEntryId = FindAfterFailedMove(session, oldEntryId, origin.StoreId, origin.FolderEntryId, toFolderEntryId, ex, out error);
                if (newEntryId == null)
                {
                    return null;
                }
            }
            finally
            {
                Release(moved);
            }

            return new ComMoveItemResult(
                oldEntryId,
                newEntryId,
                origin.StoreName,
                ToStoreRelativeFolderPath(origin.FolderPath, origin.StoreName),
                toFolderPath,
                Array.Empty<string>(),
                origin.FolderEntryId,
                toFolderEntryId);
        }

        /// <summary>
        /// Where a mail or a contact is after Outlook reported that moving it failed. When it is in the target folder
        /// it was moved all the same, and this returns its EntryID. Otherwise null, with
        /// <see cref="ComErrorTokens.NotMoved"/> in <paramref name="error"/> when it is still in its old folder, or the
        /// bare failure when it was found in neither: an item that was moved does not open by its old EntryID, so
        /// nobody can tell. Runs on the STA thread.
        /// </summary>
        private static string? FindAfterFailedMove(
            object session, string oldEntryId, string? storeId, string? fromFolderEntryId, string? toFolderEntryId, Exception failure, out string? error)
        {
            error = DescribeComFailure(failure);
            object? found = null;
            object? folder = null;
            try
            {
                found = OpenItem(session, oldEntryId, storeId);
                folder = ((dynamic)found).Parent;
                string? now = (string?)((dynamic)folder!).EntryID;
                if (SameId(now, fromFolderEntryId))
                {
                    error = ComErrorTokens.With(ComErrorTokens.NotMoved, error);
                }
                else if (SameId(now, toFolderEntryId))
                {
                    string newEntryId = (string)((dynamic)found).EntryID;
                    error = null;
                    return newEntryId;
                }
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                // It was not found. The failure of the move stands.
            }
            finally
            {
                Release(folder);
                Release(found);
            }

            return null;
        }
    }
}
