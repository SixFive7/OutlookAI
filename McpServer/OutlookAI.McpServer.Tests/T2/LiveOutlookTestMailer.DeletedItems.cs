// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's part for Deleted Items: it moves a mail of this run there and removes one from it for good.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The purge: takes the item <paramref name="pin"/> names, by its long-term EntryID and its exact subject, out of
    /// <paramref name="deletedItems"/> for good, and nothing else. It asks no guard itself; its caller does
    /// (<see cref="PurgeTaggedItemFromDeletedItems"/>).
    /// <para>
    /// In a cached Exchange mailbox a folder's table gives an item a short-term EntryID of 24 bytes, valid in this session of
    /// Outlook, while the item itself answers with its long-term one of 70 bytes. So every tagged row's item is opened for its
    /// long-term EntryID and judged by that and by its subject. Exactly one must be the item, or nothing is written.
    /// </para>
    /// <para>
    /// Then the folder's items are counted, and the item is opened afresh from its row: <c>Delete()</c> on a copy that a move
    /// handed back returns without an error and purges nothing. It is judged again, its parent must be this folder, and it is
    /// deleted. The rows and the count are read once more (<see cref="DeletedItemsPurge.ReadsGone"/>).
    /// </para>
    /// </summary>
    /// <returns>What it did.</returns>
    private static DeletedItemsPurge PurgeFromDeletedItems(object session, string storeId, object deletedItems, PinnedItem pin)
    {
        dynamic? item = null;
        dynamic? parent = null;
        try
        {
            string folderId = (string)((dynamic)deletedItems).EntryID;
            List<TaggedRow> rows = ReadTaggedRowsWithLongTermIds(session, storeId, deletedItems);
            PinnedItemSelection selection = pin.Select(rows.Select(r => (r.LongTermEntryId, r.Subject)));
            if (selection.Outcome == PinnedItemOutcome.Ambiguous)
            {
                throw new InvalidOperationException(
                    "More than one row of Deleted Items reads as the pinned item, which one EntryID cannot be; nothing was purged.");
            }

            if (selection.Outcome == PinnedItemOutcome.NotPresent)
            {
                int rowsNow = rows.Count(r => string.Equals(r.Subject, pin.Subject, StringComparison.Ordinal));
                bool goneAlready = DeletedItemsPurge.ReadsGone(false, selection.Outcome, rowsNow, -1, -1);
                return new DeletedItemsPurge(Present: false, Purged: false, goneAlready, selection.OtherTagged, rowsNow, -1, -1);
            }

            string tableEntryId = rows.First(r => SameEntryId(r.LongTermEntryId, selection.EntryId)).TableEntryId!;
            int itemsBefore = CountItems(deletedItems);
            item = ((dynamic)session).GetItemFromID(tableEntryId, storeId);
            string? openedEntryId = TryRead<string>(() => (string?)item.EntryID);
            string? openedSubject = TryRead<string>(() => (string?)item.Subject);
            if (!pin.IsTheItem(openedEntryId, openedSubject))
            {
                throw new InvalidOperationException(
                    "The item opened from its row is not the pinned item (its EntryID or subject differs); nothing was purged.");
            }

            parent = item.Parent;
            string? parentId = TryRead<string>(() => (string?)parent.EntryID);
            if (!SameEntryId(parentId, folderId))
            {
                throw new InvalidOperationException("The pinned item is not in Deleted Items; nothing was purged.");
            }

            item.Delete();
            Release(parent);
            parent = null;
            Release(item);
            item = null;

            DeletedItemsPurge afterwards = null!;
            _ = LookAgain(() =>
            {
                List<TaggedRow> rowsAfter = ReadTaggedRowsWithLongTermIds(session, storeId, deletedItems);
                PinnedItemSelection after = pin.Select(rowsAfter.Select(r => (r.LongTermEntryId, r.Subject)));
                int rowsWithSubject = rowsAfter.Count(r => string.Equals(r.Subject, pin.Subject, StringComparison.Ordinal));
                int itemsAfter = CountItems(deletedItems);
                bool gone = DeletedItemsPurge.ReadsGone(true, after.Outcome, rowsWithSubject, itemsBefore, itemsAfter);
                afterwards = new DeletedItemsPurge(Present: true, Purged: true, gone, after.OtherTagged, rowsWithSubject, itemsBefore, itemsAfter);
                return gone ? afterwards : null;
            });
            return afterwards;
        }
        finally
        {
            Release(parent);
            Release(item);
        }
    }

    /// <summary>
    /// The trial of that delete, first half: moves one item of this run to its store's Deleted Items, and gives the long
    /// EntryIDs of the rows there with its subject. Refuses unless the store may be moved and deleted in, and the item
    /// carries the tag and <paramref name="uniqueMarker"/>.
    /// </summary>
    public static IReadOnlyList<string?> MoveTaggedItemToDeletedItems(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Move, nameof(MoveTaggedItemToDeletedItems));
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(MoveTaggedItemToDeletedItems));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(MoveTaggedItemToDeletedItems));
        return WithStore(storeDisplayName, "the move to Deleted Items", (ns, store) =>
        {
            object? deletedItems = null;
            dynamic? item = null;
            dynamic? moved = null;
            try
            {
                string storeId = (string)store.StoreID;
                if (ResolveWithoutCreating((object)ns, (object)store, PinnedItem.DeletedItemsFolderId, out deletedItems, out _)
                    != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException("The store's Deleted Items could not be opened; nothing was moved.");
                }

                item = ns.GetItemFromID(entryIdHex, storeId);
                string? subject = TryRead<string>(() => (string?)item.Subject);
                RequireTagged(subject, uniqueMarker, "move the item");

                moved = item.Move((object)deletedItems!);
                string? movedEntryId = TryRead<string>(() => (string?)moved.EntryID);
                LiveArtifactLedger.Record(storeDisplayName, movedEntryId, uniqueMarker, nameof(MoveTaggedItemToDeletedItems));
                return LookAgain(() => ReadTaggedRowsWithLongTermIds((object)ns, storeId, deletedItems!)
                    .Where(r => string.Equals(r.Subject, subject, StringComparison.Ordinal))
                    .Select(r => r.LongTermEntryId)
                    .ToList() is { Count: > 0 } rows ? rows : null) ?? [];
            }
            finally
            {
                Release(moved);
                Release(item);
                Release(deletedItems);
            }
        });
    }

    /// <summary>
    /// The trial of that delete, second half: <see cref="PurgeFromDeletedItems"/> on an item of this run in the store's
    /// Deleted Items, named by its long EntryID and its exact subject. Refuses unless the store may be deleted in and
    /// the pin's subject carries the tag and <paramref name="uniqueMarker"/>. It records no removal, because the count
    /// of every store does not go by the test mailbox.
    /// </summary>
    public static DeletedItemsPurge PurgeTaggedItemFromDeletedItems(string storeDisplayName, string uniqueMarker, PinnedItem pin)
    {
        ArgumentNullException.ThrowIfNull(pin);
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(PurgeTaggedItemFromDeletedItems));
        RequireStrongMarker(uniqueMarker);

        RequireTagged(pin.Subject, uniqueMarker, "purge the item");

        return WithStore(storeDisplayName, "the purge from Deleted Items", (ns, store) =>
        {
            object? deletedItems = null;
            try
            {
                string storeId = (string)store.StoreID;
                if (ResolveWithoutCreating((object)ns, (object)store, PinnedItem.DeletedItemsFolderId, out deletedItems, out _)
                    != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException("The store's Deleted Items could not be opened; nothing was purged.");
                }

                return PurgeFromDeletedItems((object)ns, storeId, deletedItems!, pin);
            }
            finally
            {
                Release(deletedItems);
            }
        });
    }

    /// <summary>
    /// The rows of a folder whose subject has the tag's text, as EntryID and subject. Read from a table, so no item is
    /// opened. Outlook's own filter only makes the list shorter: every caller compares each row itself, letter for
    /// letter. Throws when the table cannot be read, so that such a folder never looks empty.
    /// </summary>
    private static List<(string? EntryId, string? Subject)> ReadTaggedRows(object folder)
    {
        dynamic? table = null;
        dynamic? columns = null;
        List<(string? EntryId, string? Subject)> rows = new();
        try
        {
            table = ((dynamic)folder).GetTable("@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + LiveArtifactSweep.TagText + "%'");
            columns = table.Columns;
            int entryIdAt = -1;
            int subjectAt = -1;
            int columnCount = (int)columns.Count;
            for (int i = 1; i <= columnCount; i++)
            {
                dynamic? column = null;
                try
                {
                    column = columns[i];
                    string? name = (string?)column.Name;
                    if (string.Equals(name, "EntryID", StringComparison.OrdinalIgnoreCase))
                    {
                        entryIdAt = i - 1;
                    }
                    else if (string.Equals(name, "Subject", StringComparison.OrdinalIgnoreCase))
                    {
                        subjectAt = i - 1;
                    }
                }
                finally
                {
                    Release(column);
                }
            }

            if (entryIdAt < 0 || subjectAt < 0)
            {
                throw new InvalidOperationException("The folder's table has no EntryID or no Subject column; nothing can be judged by them.");
            }

            while (!(bool)table.EndOfTable)
            {
                dynamic? row = null;
                try
                {
                    row = table.GetNextRow();
                    object[] values = (object[])row.GetValues();
                    string? entryId = entryIdAt < values.Length ? values[entryIdAt] as string : null;
                    string? subject = subjectAt < values.Length ? values[subjectAt] as string : null;
                    rows.Add((entryId, subject));
                }
                finally
                {
                    Release(row);
                }
            }

            return rows;
        }
        finally
        {
            Release(columns);
            Release(table);
        }
    }

    /// <summary>
    /// The same rows, each with the long EntryID that its item gives: in a cached Exchange mailbox the table gives a
    /// short one. Each item is opened only to read that, and released. A row whose item does not open has none, and
    /// then matches no pin.
    /// </summary>
    private static List<TaggedRow> ReadTaggedRowsWithLongTermIds(object session, string storeId, object folder)
    {
        List<TaggedRow> rows = new();
        foreach ((string? tableId, string? subject) in ReadTaggedRows(folder))
        {
            string? longTerm = null;
            if (!string.IsNullOrWhiteSpace(tableId))
            {
                dynamic? opened = null;
                try
                {
                    opened = ((dynamic)session).GetItemFromID(tableId, storeId);
                    longTerm = TryRead<string>(() => (string?)opened.EntryID);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    longTerm = null;
                }
                finally
                {
                    Release(opened);
                }
            }

            rows.Add(new TaggedRow(tableId, longTerm, subject));
        }

        return rows;
    }

    /// <summary>One such row: the table's EntryID, the item's long one, and the subject.</summary>
    private sealed record TaggedRow(string? TableEntryId, string? LongTermEntryId, string? Subject);

    private static int CountItems(object folder)
    {
        dynamic? items = null;
        try
        {
            items = ((dynamic)folder).Items;
            return (int)items.Count;
        }
        finally
        {
            Release(items);
        }
    }

    /// <summary>Whether two EntryIDs are the same; the letter case of the hex does not count.</summary>
    private static bool SameEntryId(string? left, string? right)
    {
        return !string.IsNullOrWhiteSpace(left) && !string.IsNullOrWhiteSpace(right)
            && string.Equals(left.Trim(), right.Trim(), StringComparison.OrdinalIgnoreCase);
    }
}
