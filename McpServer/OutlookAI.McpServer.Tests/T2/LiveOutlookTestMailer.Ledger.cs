// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's second look after a run: every item that the ledger (<see cref="LiveArtifactLedger"/>) has recorded is
/// opened by its EntryID, and what is still there is removed.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The marker that a draft saved without one is recorded with in the ledger: this run's, when its subject carries
    /// it, because every fixture's marker ends in it (<see cref="LiveRunMarker.ForFixture"/>). Otherwise null, and the
    /// ledger does not take the draft.
    /// </summary>
    private static string? LedgerMarkerOf(string subject)
    {
        return subject.Contains(LiveRunMarker.Current, StringComparison.Ordinal) ? LiveRunMarker.Current : null;
    }

    /// <summary>How many ledger entries one call on an STA thread takes, so that thousands of drafts stay inside its
    /// time.</summary>
    internal const int LedgerChunk = 400;

    /// <summary>
    /// Looks each of <paramref name="entries"/> up by its EntryID, and where <paramref name="mayDelete"/> deletes each
    /// one that carries the tag and a marker it was recorded with (<see cref="LedgerPurgePlan"/>,
    /// <see cref="PurgeLedgerItem"/>). Then each is looked up once more, by its old and its new EntryID.
    /// <para>
    /// It reaches an item that no folder's table lists. After a crash of Outlook a store can hold one: it opens by its
    /// EntryID, and no table shows it (runbook 4.15).
    /// </para>
    /// <para>
    /// It gives counts only, no EntryID and no subject. A delete that fails is counted, and the item stays where it is.
    /// </para>
    /// </summary>
    public static LedgerSweepTally SweepLedgerEntries(string storeDisplayName, IReadOnlyList<LedgerEntry> entries, bool mayDelete, string stage)
    {
        ArgumentNullException.ThrowIfNull(entries);
        if (entries.Count == 0)
        {
            // Nothing is looked up and nothing written, so the guard is not asked: a store where only drafts and
            // deletes are allowed would refuse the move, and fail the run over nothing.
            return new LedgerSweepTally(storeDisplayName, mayDelete, stage);
        }

        // A move is asked of the guard only where the store allows one. The identity tests' store allows none of mail,
        // so a mail found outside its Deleted Items is left there and counted (LedgerAction.LeaveForWantOfAMove). A
        // contact is moved under the permission for contacts (LedgerPurgePlan.MayMove).
        bool mayMove = mayDelete && LiveStoreWriteGuard.Allowlist.IsAllowed(storeDisplayName, StoreWriteKind.Move);
        if (mayDelete)
        {
            if (mayMove)
            {
                LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Move, nameof(SweepLedgerEntries));
            }

            if (LiveStoreWriteGuard.Allowlist.IsAllowed(storeDisplayName, StoreWriteKind.Contact))
            {
                LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Contact, nameof(SweepLedgerEntries));
            }

            LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(SweepLedgerEntries));
        }

        LedgerSweepTally tally = new(storeDisplayName, mayDelete, stage);
        for (int start = 0; start < entries.Count; start += LedgerChunk)
        {
            List<LedgerEntry> chunk = entries.Skip(start).Take(LedgerChunk).ToList();
            _ = WithStore<object?>(storeDisplayName, "the ledger sweep", (ns, store) =>
            {
                SweepLedgerChunk(
                    (object)ns, (object)store, chunk, mayDelete,
                    messageClass => LedgerPurgePlan.MayMove(LiveStoreWriteGuard.Allowlist, storeDisplayName, messageClass), tally);
                return null;
            });
        }

        return tally;
    }

    /// <summary>
    /// <see cref="SweepLedgerEntries"/> for one chunk, through one session. An item that Outlook neither opens nor says it
    /// does not have is counted apart, and the sweep then proves nothing.
    /// </summary>
    internal static void SweepLedgerChunk(
        object ns, object store, IReadOnlyList<LedgerEntry> chunk, bool mayDelete, Func<string?, bool> mayMove, LedgerSweepTally tally)
    {
        object? deletedItems = null;
        try
        {
            string storeId = (string)((dynamic)store).StoreID;
            string? deletedItemsId = null;
            if (ResolveWithoutCreating(ns, store, DeletedItemsFolderId, out deletedItems, out bool exchangeStore)
                == OutlookComSession.DefaultFolderResolution.Resolved)
            {
                deletedItemsId = TryRead<string>(() => (string?)((dynamic)deletedItems!).EntryID);
            }

            tally.ExchangeStore = exchangeStore;
            foreach (LedgerEntry entry in chunk)
            {
                tally.LookedUp++;
                try
                {
                    SweepLedgerEntry(entry);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    tally.NotKnown++;
                    tally.NotKnownWhy ??= "0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
                }
            }

            void SweepLedgerEntry(LedgerEntry entry)
            {
                (LedgerItemReading reading, string? subject, string? messageClass) = ReadLedgerItem(ns, storeId, entry.EntryId, deletedItemsId);
                if (reading == LedgerItemReading.NotFound)
                {
                    return;
                }

                tally.Found++;
                LedgerAction action = LedgerPurgePlan.Decide(reading, subject, entry.Markers, mayDelete, mayMove(messageClass));
                string? movedEntryId = null;
                if (action == LedgerAction.Refuse)
                {
                    tally.Refused++;
                }
                else if (action == LedgerAction.LeaveForWantOfAMove)
                {
                    tally.NotMoved++;
                }
                else if (action is LedgerAction.Delete or LedgerAction.MoveThenDelete)
                {
                    if (deletedItems == null)
                    {
                        // Deleted Items does not open without Outlook making it, so nothing is deleted.
                        tally.Errors++;
                    }
                    else
                    {
                        try
                        {
                            PurgeLedgerItem(ns, storeId, entry, action, deletedItems, ref movedEntryId);
                        }
                        catch (Exception ex) when (ex is InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
                        {
                            tally.Errors++;
                        }
                    }
                }

                bool moved = !string.IsNullOrWhiteSpace(movedEntryId);
                if (OpensByEntryId(ns, storeId, entry.EntryId) || (moved && OpensByEntryId(ns, storeId, movedEntryId!)))
                {
                    tally.Still++;
                }
                else if (action == LedgerAction.MoveThenDelete && !moved)
                {
                    // It may have gone to Deleted Items under an EntryID that nobody has.
                    tally.NotKnown++;
                    tally.NotKnownWhy ??= "a move that gave no EntryID";
                }
                else
                {
                    tally.Removed++;
                }
            }
        }
        finally
        {
            Release(deletedItems);
        }
    }

    /// <summary>
    /// Where one ledger item is: not found by its EntryID, in Deleted Items, or elsewhere; its subject and its message class.
    /// Throws when Outlook does not say whether it is there. Read-only.
    /// </summary>
    private static (LedgerItemReading Reading, string? Subject, string? MessageClass) ReadLedgerItem(object session, string storeId, string entryId, string? deletedItemsId)
    {
        dynamic ns = session;
        dynamic? item = null;
        dynamic? parent = null;
        try
        {
            try
            {
                item = ns.GetItemFromID(entryId, storeId);
            }
            catch (COMException ex) when (ComCorpusMailbox.SaysItIsGone(ex))
            {
                return (LedgerItemReading.NotFound, null, null);
            }

            string? subject = TagCarrier((object)item);
            string? messageClass = TryRead<string>(() => (string?)item.MessageClass);
            string? parentId;
            try
            {
                parent = item.Parent;
                parentId = (string?)parent.EntryID;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                parentId = null;
            }

            return (SameEntryId(parentId, deletedItemsId) ? LedgerItemReading.InDeletedItems : LedgerItemReading.Elsewhere, subject, messageClass);
        }
        finally
        {
            Release(parent);
            Release(item);
        }
    }

    /// <summary>Whether two EntryIDs are the same; the letter case of the hex does not count.</summary>
    private static bool SameEntryId(string? left, string? right)
    {
        return !string.IsNullOrWhiteSpace(left) && !string.IsNullOrWhiteSpace(right)
            && string.Equals(left.Trim(), right.Trim(), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Deletes one item of the ledger for good. It opens the item anew and checks it again, because it may have changed
    /// since it was judged. An item outside Deleted Items is moved there, opened by the EntryID that the move gave,
    /// checked again and deleted. It must not be the copy that the move returned: Delete() on that one can return
    /// without an error and leave the item there. <paramref name="movedEntryId"/> is set as soon as there is one, so
    /// that the look afterwards finds the moved copy also when a later step failed. Throws, with nothing deleted, when
    /// the item does not carry the tag and a recorded marker.
    /// </summary>
    private static void PurgeLedgerItem(object session, string storeId, LedgerEntry entry, LedgerAction action, object deletedItems, ref string? movedEntryId)
    {
        dynamic ns = session;
        dynamic? item = null;
        dynamic? moved = null;
        dynamic? again = null;
        try
        {
            item = ns.GetItemFromID(entry.EntryId, storeId);
            string? subject = TagCarrier((object)item);
            if (!LedgerPurgePlan.CarriesTagAndARecordedMarker(subject, entry.Markers))
            {
                throw new InvalidOperationException("Refusing the ledger purge: the item no longer carries the tag and a marker it was recorded with.");
            }

            if (action == LedgerAction.Delete)
            {
                item.Delete();
                return;
            }

            moved = item.Move((dynamic)deletedItems);
            movedEntryId = TryRead<string>(() => (string?)moved.EntryID);
            Release(moved);
            moved = null;
            Release(item);
            item = null;
            if (string.IsNullOrWhiteSpace(movedEntryId))
            {
                return;
            }

            again = ns.GetItemFromID(movedEntryId, storeId);
            string? movedSubject = TagCarrier((object)again);
            if (!LedgerPurgePlan.CarriesTagAndARecordedMarker(movedSubject, entry.Markers))
            {
                throw new InvalidOperationException("Refusing the ledger purge: the moved item does not carry the tag and a marker it was recorded with.");
            }

            again.Delete();
        }
        finally
        {
            Release(again);
            Release(moved);
            Release(item);
        }
    }

    /// <summary>
    /// Whether an item opens by <paramref name="entryId"/> in the store. Throws when Outlook does not say. Read-only.
    /// </summary>
    private static bool OpensByEntryId(object session, string storeId, string entryId)
    {
        dynamic? item = null;
        try
        {
            item = ((dynamic)session).GetItemFromID(entryId, storeId);
            return true;
        }
        catch (COMException ex) when (ComCorpusMailbox.SaysItIsGone(ex))
        {
            return false;
        }
        finally
        {
            Release(item);
        }
    }
}
