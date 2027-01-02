// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>Moving mails: archive_mail, and what move_mail shares with it.</summary>
    public sealed partial class MailService
    {
        /// <summary>What an id gets when what is left of <see cref="MoveBatchBudgetMs"/> is too little to begin with it.</summary>
        internal const string BatchBudgetExhaustedMessage =
            "Not attempted: the 4 minutes in which one call starts its moves were over. A wait for another call to Outlook "
            + "counts too. Call again with the rest.";

        /// <summary>The most ids one move_mail or archive_mail call takes.</summary>
        public const int MoveIdsCap = 50;

        /// <summary>What an answer says when a mail was moved.</summary>
        public const string MoveEntryIdAdvice =
            "Each mail has a new EntryID now: use newEntryId from now on, not the old one. To undo a move, call move_mail with "
            + "newEntryId and folder_id = its fromFolderId.";

        /// <summary>
        /// Archives 1 to 50 mails, each to the Archive folder of its own mailbox: the one that Outlook's own Archive
        /// button uses, whatever it is called (<see cref="ArchiveFolderResolution"/>). Where a mailbox has none, as
        /// with a POP or IMAP account or a data file, Outlook makes one, and
        /// <see cref="ArchiveMailOutcome.CreatedFolders"/> says so. The rest is as for <see cref="MoveMail"/>.
        /// </summary>
        public ArchiveMailOutcome ArchiveMail(IReadOnlyList<string>? ids)
        {
            IReadOnlyList<string> requestIds = ValidateMoveIds(ids);

            // By each store's own id: two mailboxes can have one name.
            Dictionary<string, (ComArchiveFolderInfo? Info, string? Error, string? Created)> archiveByStore =
                new Dictionary<string, (ComArchiveFolderInfo?, string?, string?)>(StringComparer.OrdinalIgnoreCase);
            List<MoveItemView> items = MoveBatch(
                requestIds,
                (string id, int itemBudgetMs, out bool auditFailed) => ArchiveOne(id, archiveByStore, itemBudgetMs, out auditFailed));

            int archivedCount = items.Count(i => i.HasMoved);
            List<ArchiveFolderView> resolved = archiveByStore.Values
                .Where(v => v.Info != null)
                .Select(v => new ArchiveFolderView
                {
                    Store = v.Info!.StoreDisplayName,
                    StoreId = OutlookIds.StoreIdOfEntryId(v.Info!.EntryId),
                    Folder = v.Info!.StoreRelativePath,
                    FolderId = OutlookIds.FolderIdFromEntryId(v.Info!.EntryId),
                    Via = v.Info!.Via,
                })
                .OrderBy(v => v.Store, StringComparer.OrdinalIgnoreCase)
                .ToList();

            // Every folder a resolution CREATED, whether that mailbox's mail then moved or not.
            List<string> created = archiveByStore.Values
                .Where(v => v.Created != null)
                .Select(v => v.Created!)
                .OrderBy(label => label, StringComparer.OrdinalIgnoreCase)
                .ToList();

            return new ArchiveMailOutcome
            {
                Requested = requestIds.Count,
                Archived = archivedCount,
                Failed = items.Count - archivedCount,
                ArchiveFolders = resolved.Count > 0 ? resolved : null,
                CreatedFolders = created.Count > 0 ? created : null,
                Items = items,
                Advice = archivedCount > 0 ? new[] { MoveEntryIdAdvice } : null,
            };
        }

        /// <summary>
        /// How archive_mail names a folder it made: <c>mailbox/path</c>, because the mails of one call can be in
        /// several mailboxes.
        /// </summary>
        public static string CreatedArchiveFolderLabel(string store, string storeRelativePath)
        {
            return store + "/" + storeRelativePath;
        }

        /// <summary>
        /// Moves one mail of a batch: its result, and whether its line in the audit log could not be written.
        /// </summary>
        private delegate MoveItemView MoveOneItem(string id, int itemBudgetMs, out bool auditFailed);

        /// <summary>
        /// Goes through the ids of a move_mail or archive_mail call with <paramref name="moveOne"/>. An id that the
        /// time left does not cover is reported and not tried. After a line that could not be written to the audit log
        /// nothing more is moved, because every move has to be in it.
        /// </summary>
        private static List<MoveItemView> MoveBatch(IReadOnlyList<string> requestIds, MoveOneItem moveOne)
        {
            List<MoveItemView> items = new List<MoveItemView>(requestIds.Count);
            bool auditBroken = false;
            Stopwatch batchClock = Stopwatch.StartNew();
            foreach (string id in requestIds)
            {
                if (auditBroken)
                {
                    items.Add(FailedItem(id, "Not attempted: the audit log is unavailable (every move must be audited)."));
                    continue;
                }

                int itemBudgetMs = RemainingBatchBudgetMs(batchClock);
                if (itemBudgetMs < MinimumItemBudgetMs)
                {
                    items.Add(FailedItem(id, BatchBudgetExhaustedMessage));
                    continue;
                }

                MoveItemView item;
                try
                {
                    item = moveOne(id, itemBudgetMs, out bool auditFailed);
                    auditBroken |= auditFailed;
                }
                catch (OutlookUnavailableException ex) when (items.Count > 0)
                {
                    // Outlook closed and setup began between two mails. This one was not asked for, and the answer has
                    // to keep what became of the ones before it.
                    item = FailedItem(id, ex.Message);
                }

                items.Add(item);
            }

            return items;
        }

        /// <summary>
        /// What is left of <see cref="MoveBatchBudgetMs"/>. The next mail is begun with it, so that it cannot take a
        /// whole deadline of its own past the end of the batch.
        /// </summary>
        private static int RemainingBatchBudgetMs(Stopwatch batchClock)
        {
            long remaining = MoveBatchBudgetMs - batchClock.ElapsedMilliseconds;
            return remaining > 0 ? (int)remaining : 0;
        }

        /// <summary>
        /// What an id gets whose time ran out while the mail was being moved. The COM host was ended, so nobody knows
        /// whether the mail moved.
        /// </summary>
        internal static string BatchItemTimedOutMessage(string detail)
        {
            return "The move did not answer in time (" + detail
                + "). Whether it took effect is UNKNOWN. Look where the mail is now (search for it, or read it) before you move it "
                + "again, and pass the rest as a smaller batch.";
        }

        /// <summary>
        /// What an id gets whose time ran out before the move: while the mail was read or the Archive folder was looked
        /// up, which can make that folder.
        /// </summary>
        internal static string NotMovedInTimeMessage(string detail, bool archiveFolderAsked)
        {
            return "Outlook did not answer in time (" + detail + "), before it was asked to move the item. The item was not moved."
                + (archiveFolderAsked ? " Outlook was looking up the mailbox's Archive folder, and may have made one where there was none." : string.Empty)
                + " Re-issue it, in a smaller batch when there were more.";
        }

        private MoveItemView ArchiveOne(
            string id,
            Dictionary<string, (ComArchiveFolderInfo? Info, string? Error, string? Created)> archiveByStore,
            int itemBudgetMs,
            out bool auditFailed)
        {
            // Up to four calls share the item's budget, so each gets what the ones before it left.
            Stopwatch itemClock = Stopwatch.StartNew();
            int TimeLeft() => (int)Math.Max(0, itemBudgetMs - itemClock.ElapsedMilliseconds);
            auditFailed = false;
            MoveItemView? unresolved = ResolveMoveId(id, itemBudgetMs, out string entryId, out string? storeId, out string? hitId);
            if (unresolved != null)
            {
                return unresolved;
            }

            if (TimeLeft() < MinimumItemBudgetMs)
            {
                return FailedItem(id, BatchBudgetExhaustedMessage);
            }

            bool archiveFolderAsked = false;
            bool moveAsked = false;
            try
            {
                // First the mailbox of the mail, then the Archive folder of that mailbox, which is looked up once for
                // each call.
                ComDraftInfo? info = _gateway.Run(
                    s =>
                {
                    ComDraftInfo? r = s.TryGetMailInfo(entryId, storeId, out string? infoError);
                    if (ShouldSearchOtherStores(storeId, r != null, infoError))
                    {
                        // Only while the item does not open.
                        foreach (ComStoreDetail candidate in GetStoreDetails(s))
                        {
                            r = s.TryGetMailInfo(entryId, candidate.StoreId, out infoError);
                            if (!KeepSearchingStores(r != null, infoError))
                            {
                                break;
                            }
                        }
                    }

                    return r;
                },
                    TimeLeft(),
                    allowConnectFloor: true);
                if (info?.StoreDisplayName == null)
                {
                    return FailedItem(id, "The item could not be opened. Re-run search - it may have moved (EntryIDs change on moves).");
                }

                string store = string.IsNullOrEmpty(info.StoreId) ? info.StoreDisplayName : info.StoreId!;
                if (!archiveByStore.TryGetValue(store, out (ComArchiveFolderInfo? Info, string? Error, string? Created) archive))
                {
                    if (TimeLeft() < MinimumItemBudgetMs)
                    {
                        return FailedItem(id, BatchBudgetExhaustedMessage);
                    }

                    // This may make the Archive folder, because mail is moved into it.
                    archiveFolderAsked = true;
                    string? madePath = null;
                    archive = _gateway.Run(
                        s =>
                        {
                            ComArchiveFolderInfo? resolvedInfo = s.TryResolveOrCreateArchiveFolder(
                                info.StoreDisplayName, info.StoreId, out string? createdPath, out string? resolveError);
                            madePath = createdPath;
                            return (resolvedInfo, resolveError, createdPath == null ? null : CreatedArchiveFolderLabel(info.StoreDisplayName, createdPath));
                        },
                        TimeLeft(),
                        allowConnectFloor: true);
                    archiveByStore[store] = archive;
                    if (archive.Created != null)
                    {
                        try
                        {
                            AuditCreatedFolder(
                                info.StoreDisplayName, StoreIdForEntries(info.StoreId, archive.Info?.EntryId), null, null, madePath, archive.Info?.EntryId);
                        }
                        catch (InvalidOperationException ex)
                        {
                            auditFailed = true;
                            return FailedItem(
                                id, "The item was not moved, because the audit log is unavailable: " + ex.Message + DescribeCreatedFolderResidue(new[] { archive.Created }));
                        }
                    }
                }

                if (archive.Info == null)
                {
                    return FailedItem(
                        id,
                        DescribeArchiveResolutionFailure(info.StoreDisplayName, archive.Error)
                            + DescribeCreatedFolderResidue(
                                archive.Created == null ? null : new[] { archive.Created }));
                }

                if (TimeLeft() < MinimumItemBudgetMs)
                {
                    return FailedItem(id, BatchBudgetExhaustedMessage);
                }

                ComArchiveFolderInfo target = archive.Info;
                moveAsked = true;
                (ComMoveItemResult? moved, string? moveError) = _gateway.Run(
                    s =>
                    {
                        ComMoveItemResult? r = s.TryMoveItemToFolder(entryId, info.StoreId ?? storeId, target.EntryId, out string? e);
                        return (r, e);
                    },
                    TimeLeft(),
                    allowConnectFloor: true);
                if (moved == null)
                {
                    return FailedItem(
                        id,
                        DescribeMoveFailure(moveError, target.StoreRelativePath),
                        MoveFailureOutcome(moveError));
                }

                return CompleteMove("archive_mail", id, hitId, moved, out auditFailed);
            }
            catch (OutlookUnavailableException)
            {
                throw;
            }
            catch (OutlookNotReadyException ex)
            {
                // Not asked for: Outlook was starting, stuck, or busy with an earlier request until this item's time
                // was up.
                return FailedItem(id, ex.Message);
            }
            catch (TimeoutException ex)
            {
                // The time of this one mail ran out, so the rest is still worth trying. Once the move was asked for,
                // nobody knows whether it was done.
                return moveAsked
                    ? FailedItem(id, BatchItemTimedOutMessage(ex.Message), Com.MutationOutcome.Unknown)
                    : FailedItem(id, NotMovedInTimeMessage(ex.Message, archiveFolderAsked));
            }
            catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException)
            {
                // Whatever it was, it is this mail's: ending the call here would lose what became of the mails before it.
                return FailedItem(id, ex.Message, moveAsked ? OutcomeOf(ex) : Com.MutationOutcome.Unchanged);
            }
        }

        /// <summary>
        /// After a move: makes the id of a hit go on to the new EntryID, and writes the line of the move to the audit log.
        /// When that cannot be written the mail has moved all the same: the result says so beside all that undoes the
        /// move, and the caller stops the batch. Of a mail whose new EntryID did not read it says how to find it.
        /// </summary>
        private MoveItemView CompleteMove(string operation, string id, string? hitId, ComMoveItemResult moved, out bool auditFailed)
        {
            auditFailed = false;
            if (moved.NewEntryId != null && hitId != null && _hits.TryGetValue(hitId, out CachedHit? cached))
            {
                cached.LocatedEntryId = moved.NewEntryId;
                cached.LocatedVia = "cached";
            }

            MoveItemView item = new MoveItemView
            {
                Id = id,
                Ok = true,
                Store = moved.StoreDisplayName,
                StoreId = OutlookIds.StoreIdOfEntryId(moved.ToFolderEntryId ?? moved.NewEntryId),
                FromFolder = moved.FromFolderPath,
                FromFolderId = OutlookIds.FolderIdFromEntryId(moved.FromFolderEntryId),
                ToFolder = moved.ToFolderPath,
                ToFolderId = OutlookIds.FolderIdFromEntryId(moved.ToFolderEntryId),
                OldEntryId = moved.OldEntryId,
                NewEntryId = moved.NewEntryId,
            };
            if (item.NewEntryId == null)
            {
                MovedBut("Outlook did not give its new EntryID. Do not move it again: search for it when you need it.");
            }

            try
            {
                Audit.AuditLog.Append(
                    operation,
                    ("entryId", item.OldEntryId),
                    ("newEntryId", item.NewEntryId),
                    ("store", item.Store),
                    ("fromFolder", item.FromFolder),
                    ("fromFolderId", item.FromFolderId),
                    ("toFolder", item.ToFolder),
                    ("toFolderId", item.ToFolderId),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException ex)
            {
                auditFailed = true;
                MovedBut("the audit line could not be written: " + ex.Message);
            }

            return item;

            void MovedBut(string what)
            {
                item.Ok = false;
                item.Outcome = Com.MutationOutcome.Applied;
                item.Error = item.Error == null ? "The item WAS moved, but " + what : item.Error + " And " + what;
            }
        }

        /// <summary>
        /// Finds the mail an id of a batch names. Gives the failed result for this id when it names none or Outlook did
        /// not find it: nothing was moved yet, and the mails before it keep their results. Looking for the mail of a
        /// hit takes from the time of this item.
        /// </summary>
        private MoveItemView? ResolveMoveId(string id, int itemBudgetMs, out string entryId, out string? storeId, out string? hitId)
        {
            entryId = string.Empty;
            storeId = null;
            hitId = null;
            try
            {
                (entryId, storeId, _, _, hitId) = ResolveToEntryId(id, itemBudgetMs);
                return null;
            }
            catch (TimeoutException ex) when (ex is not OutlookNotReadyException)
            {
                return FailedItem(id, NotMovedInTimeMessage(ex.Message, archiveFolderAsked: false));
            }
            catch (Exception ex) when (ex is not OutlookUnavailableException && ex is not OperationCanceledException && ex is not OutOfMemoryException)
            {
                return FailedItem(id, ex.Message);
            }
        }

        /// <summary>
        /// The result of a mail that did not go well. <paramref name="outcome"/> tells one that is where it was from one of
        /// which nobody knows.
        /// </summary>
        private static MoveItemView FailedItem(string id, string error, string outcome = Com.MutationOutcome.Unchanged)
        {
            return new MoveItemView { Id = id, Ok = false, Error = error, Outcome = outcome };
        }

        /// <summary>
        /// What may be said of a mail after this failure. An <see cref="OperationOutcomeException"/> knows; after any
        /// other, nobody does.
        /// </summary>
        private static string OutcomeOf(Exception ex)
        {
            return ex is OperationOutcomeException stated ? stated.Outcome : Com.MutationOutcome.Unknown;
        }

        /// <summary>
        /// Whether a failure says itself that nothing was changed, as a COM host that would not start does.
        /// </summary>
        private static bool SaysNothingChanged(Exception ex) => OutcomeOf(ex) == Com.MutationOutcome.Unchanged;

        /// <summary>
        /// Whether a write failed before it was with Outlook: Outlook or its COM host was not ready (<see cref="OutlookNotReadyException"/>),
        /// OutlookAI is being updated, the client gave up first, or the failure says so itself. Nothing was changed then.
        /// </summary>
        private static bool WasNeverSent(Exception ex)
        {
            return ex is OutlookNotReadyException || ex is OutlookUnavailableException || ex is OperationCanceledException || SaysNothingChanged(ex);
        }

        /// <summary>
        /// Whether a move that failed left the mail where it was. That is so for every code named here: each comes
        /// before <c>Move()</c>, or from a look at the mail after it (<see cref="Com.ComErrorTokens.NotMoved"/>). For
        /// anything else nobody knows.
        /// </summary>
        public static string MoveFailureOutcome(string? comError)
        {
            if (comError == null)
            {
                return Com.MutationOutcome.Unknown;
            }

            if (comError.StartsWith("CrossStoreTarget:", StringComparison.Ordinal)
                || Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotStarted, out _)
                || Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.WindowsNotRead, out _)
                || Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotMoved, out _))
            {
                return Com.MutationOutcome.Unchanged;
            }

            switch (comError)
            {
                case ComErrorTokens.ItemNotFound:
                case "NotAMailItem":
                case "TargetFolderNotFound":
                case "TargetIsStoreRoot":
                case "TargetNotAMailFolder":
                case "TargetIsDeletedItems":
                case "TargetIsOutbox":
                case SpecialFolderGuards.TargetGuardUnreadable:
                case SpecialFolderGuards.TargetPathUnreadable:
                case "AlreadyInTargetFolder":
                case Com.ComErrorTokens.WaitsInOutbox:
                case Com.ComErrorTokens.OpenWithUnsavedChanges:
                case "RootFolderUnavailable":
                    return Com.MutationOutcome.Unchanged;
                default:
                    return Com.MutationOutcome.Unknown;
            }
        }

        /// <summary>
        /// Checks the ids of a move_mail or archive_mail call before Outlook is asked: 1 to <see cref="MoveIdsCap"/>,
        /// none empty, none twice.
        /// </summary>
        public static IReadOnlyList<string> ValidateMoveIds(IReadOnlyList<string>? ids)
        {
            if (ids == null || ids.Count == 0)
            {
                throw new ArgumentException(
                    "ids is required: 1-" + MoveIdsCap + " hit ids (from search/thread) or EntryID hex strings.", nameof(ids));
            }

            if (ids.Count > MoveIdsCap)
            {
                throw new ArgumentException(
                    "Too many ids (" + ids.Count + "): at most " + MoveIdsCap + " items per call - split the batch.", nameof(ids));
            }

            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<string> cleaned = new List<string>(ids.Count);
            foreach (string? id in ids)
            {
                if (string.IsNullOrWhiteSpace(id))
                {
                    throw new ArgumentException("ids must not contain blank entries.", nameof(ids));
                }

                string trimmed = id!.Trim();
                if (!seen.Add(trimmed))
                {
                    throw new ArgumentException(
                        "Duplicate id '" + trimmed + "' - each item can be moved once per call.", nameof(ids));
                }

                cleaned.Add(trimmed);
            }

            return cleaned;
        }

        /// <summary>What a move that failed or was refused tells the caller, by the code of the COM side.</summary>
        public static string DescribeMoveFailure(string? comError, string targetFolder)
        {
            return DescribeMoveRefusal(comError, targetFolder);
        }

        /// <summary>What is added when the call had made folders before it failed; empty when it had not.</summary>
        private static string DescribeCreatedFolderResidue(IReadOnlyList<string>? createdFolderPaths)
        {
            if (createdFolderPaths == null || createdFolderPaths.Count == 0)
            {
                return string.Empty;
            }

            return " NOTE: " + createdFolderPaths.Count.ToString(CultureInfo.InvariantCulture)
                + (createdFolderPaths.Count == 1 ? " folder was" : " folders were")
                + " CREATED before this failed and " + (createdFolderPaths.Count == 1 ? "it is" : "they are")
                + " still there: " + string.Join(", ", createdFolderPaths)
                + ". Delete " + (createdFolderPaths.Count == 1 ? "it" : "them")
                + " in Outlook if unwanted - this server cannot remove folders.";
        }

        private static string DescribeMoveRefusal(string? comError, string targetFolder)
        {
            if (comError != null && comError.StartsWith("CrossStoreTarget:", StringComparison.Ordinal))
            {
                string itemStore = comError.Substring("CrossStoreTarget:".Length);
                return "Cross-store move refused: the item lives in store '" + itemStore + "' and the target folder '"
                    + targetFolder + "' is in another store. Mail moves only within its own store: pick a folder there. find_folder "
                    + "gives the store of every folder it finds.";
            }

            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotStarted, out string earlyFailure))
            {
                return "Outlook failed before the move began (" + earlyFailure + "). The item was not moved. Retry when Outlook is "
                    + "responsive (see outlook_health).";
            }

            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.WindowsNotRead, out string unanswered))
            {
                return "A window of Outlook did not say which mail it shows (" + unanswered + "), so the user can have this draft open "
                    + "there and be working in it. Nothing was moved. Call again; if it keeps happening, ask them to close the draft and "
                    + "any message Outlook waits on.";
            }

            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotMoved, out string refusedMove))
            {
                return "Outlook answered the move with an error (" + refusedMove + "). Nothing was moved: the mail is still in its folder, with "
                    + "the same EntryID. The same call can be sent again. When it fails again, ask the user to move that mail in Outlook, "
                    + "which says why it cannot be moved.";
            }

            switch (comError)
            {
                case ComErrorTokens.ItemNotFound:
                    return "The item could not be opened. Re-run search - it may have moved (EntryIDs change on moves).";
                case "NotAMailItem":
                    return "Only mail items can be moved by this tool.";
                case "TargetFolderNotFound":
                    return "The target folder '" + targetFolder + "' could not be opened - it may have been deleted. Get a "
                        + "current folderId from find_folder or list_folders.";
                case "TargetIsStoreRoot":
                    return "Refused: the target is the top of the store's folder tree, which is not a folder mail lives in. "
                        + "Pick a folder under it, or make one there with create_folder.";
                case "TargetNotAMailFolder":
                    return "Target folder '" + targetFolder + "' is not a mail folder.";
                case "TargetIsDeletedItems":
                    return "Refused: this server cannot delete mail, so it moves none to Deleted Items or a folder in it. Ask the user "
                        + "to delete it in Outlook.";
                case "TargetIsOutbox":
                    return "Refused: mail is not moved to the Outbox. A draft is sent with send.";
                case SpecialFolderGuards.TargetGuardUnreadable:
                    return "Refused: Outlook would not say which folders are the store's Deleted Items and its Outbox. So it could not be "
                        + "checked that mail may go to '" + targetFolder + "', and that it does not wait to be sent. Nothing was moved. Retry "
                        + "when Outlook is responsive (see outlook_health).";
                case SpecialFolderGuards.TargetPathUnreadable:
                    return "Refused: whether '" + targetFolder + "' stands in Deleted Items could not be checked - Outlook did not give "
                        + "every folder above it - so the move was refused. Nothing was moved. Retry when Outlook is responsive (see "
                        + "outlook_health).";
                case "AlreadyInTargetFolder":
                    return "The item is already in the target folder - nothing to move.";
                case Com.ComErrorTokens.WaitsInOutbox:
                    return "This mail waits in the Outbox to be sent, and from another folder it would never go out. Nothing was moved. "
                        + "If the user does not want it sent, they take it out of the Outbox in Outlook.";
                case Com.ComErrorTokens.OpenWithUnsavedChanges:
                    return "The user has this draft open in Outlook with changes that are not saved: they are working in it. Nothing was "
                        + "moved. Ask them to save the draft or to close its window, and then call again.";
                case "RootFolderUnavailable":
                    return "The item's store root could not be opened; retry when Outlook is responsive (see outlook_health).";
                default:
                    // The mail was seen neither in its old folder nor in the new one, so it may have moved. A plain
                    // advice to try again would be wrong: after a move the old EntryID opens nothing.
                    return "The move failed (" + (comError ?? "unknown") + "). WHETHER THE MOVE TOOK EFFECT IS UNKNOWN - find the mail "
                        + "before you move it again (search for it), because a move that did happen has changed its EntryID. Check "
                        + "outlook_health too.";
            }
        }

        /// <summary>
        /// What an id gets when the Archive folder of its mailbox was not had. Nothing was moved. The caller adds a
        /// folder that was made on the way.
        /// </summary>
        public static string DescribeArchiveResolutionFailure(string store, string? resolveError)
        {
            if (resolveError == ArchiveFolderResolution.NoDesignatedArchiveFolder)
            {
                return "Store '" + store + "' has no designated Archive folder. Nothing was created. The user can set one up with "
                    + "Outlook's Archive button; until then move_mail takes the mail to a folder they choose.";
            }

            if (resolveError == ArchiveFolderResolution.ArchiveFolderStateUnreadable)
            {
                return "Store '" + store + "': its top-level folders could not be listed, so whether archiving would "
                    + "CREATE an Archive folder there could not be checked. Nothing was moved or created - retry when "
                    + "Outlook is responsive (see outlook_health).";
            }

            if (resolveError == ArchiveFolderResolution.ArchiveDesignationUnreadable)
            {
                return "Store '" + store + "': whether it has a designated Archive folder could not be read without asking Outlook to "
                    + "create one. Nothing was moved or created. Move the mail with move_mail to a folder the user names.";
            }

            if (resolveError == ArchiveFolderResolution.ArchiveFolderCreationUnverified)
            {
                return "Store '" + store + "': Outlook was asked for its Archive folder, and what it did is not clear: it gave none and the "
                    + "top-level folders are not the same as before, or they could not be listed again. So it may have CREATED one. "
                    + "Nothing was moved - check the store's top-level folders in Outlook before retrying.";
            }

            if (resolveError == StoreTwins.NameNotUnique)
            {
                return "More than one open mailbox is called '" + store + "', and Outlook did not say which one the mail is in. Nothing was "
                    + "moved. Move the mail with move_mail, with the folderId of a folder in that mailbox.";
            }

            if (resolveError == SpecialFolderGuards.TargetIsDeletedItems)
            {
                return "Store '" + store + "': its Archive folder is in Deleted Items, so mail that is archived there would go when Deleted "
                    + "Items is emptied. Nothing was moved. Tell the user, who can move that folder back out in Outlook, or move the mail "
                    + "with move_mail to a folder they name.";
            }

            if (resolveError == SpecialFolderGuards.TargetGuardUnreadable || resolveError == SpecialFolderGuards.TargetPathUnreadable)
            {
                return "Store '" + store + "': whether its Archive folder is in Deleted Items could not be checked, because Outlook did not "
                    + "give every folder that takes. Nothing was moved. Retry when Outlook is responsive (see outlook_health).";
            }

            if (resolveError != null && resolveError.StartsWith("ArchiveFolderVerificationFailed", StringComparison.Ordinal))
            {
                return "Store '" + store + "': the folder Outlook gave as its Archive folder did not pass the check ("
                    + resolveError + "), so nothing was moved. Move the mail with move_mail to a folder the user names.";
            }

            return "Store '" + store + "': Outlook did not give its Archive folder ("
                + (resolveError ?? "unknown") + "). Nothing was moved. See outlook_health and try again.";
        }
    }
}
