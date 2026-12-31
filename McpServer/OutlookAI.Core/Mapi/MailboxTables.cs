// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Mapi
{
    /// <summary>One folder of a mailbox, as the mailbox's own table of folders has it.</summary>
    internal sealed class TableFolder
    {
        /// <summary>The folder's id (<see cref="MailboxTables.OutlooksId"/>); null when it is not known.</summary>
        internal string? EntryId { get; set; }

        /// <summary>The id of the folder it stands in; null for one at the top of the mailbox, and where that is not known.</summary>
        internal string? ParentId { get; set; }

        /// <summary>What tells it from every other folder on its server, 22 bytes as hex (PR_SOURCE_KEY).</summary>
        internal string? Key { get; set; }

        /// <summary>The folder's name.</summary>
        internal string Name { get; set; } = string.Empty;

        /// <summary>Its path below the top of the mailbox.</summary>
        internal string Path { get; set; } = string.Empty;

        /// <summary>Items in the folder itself (PR_CONTENT_COUNT); null when the table does not say.</summary>
        internal long? Items { get; set; }

        /// <summary>False for a folder of contacts, appointments, tasks, notes or journal entries.</summary>
        internal bool IsMailFolder { get; set; }

        /// <summary>Whether programs are asked not to show it, or a folder it stands in (PR_ATTR_HIDDEN).</summary>
        internal bool IsHidden { get; set; }

        /// <summary>For a folder of a shared mailbox: whether Outlook's copy on this PC holds it. Null for any other, which nobody asked.</summary>
        internal bool? IsHere { get; set; }
    }

    /// <summary>All folders of one mailbox, or why they were not read.</summary>
    internal sealed class MailboxTable
    {
        internal MailboxTable(IReadOnlyList<TableFolder> folders, string? outbox = null, IReadOnlyCollection<string>? syncIssues = null, string? notReadBecause = null)
        {
            Folders = folders;
            Outbox = outbox;
            SyncIssues = syncIssues ?? Array.Empty<string>();
            NotReadBecause = notReadBecause;
        }

        /// <summary>Every folder, each before the folders below it; empty when they were not read.</summary>
        internal IReadOnlyList<TableFolder> Folders { get; }

        /// <summary>The id of the folder the mailbox names as its Outbox; null when it names none. It can name one that is not there.</summary>
        internal string? Outbox { get; }

        /// <summary>The ids <see cref="SpecialFolders.SyncIssuesEntryIds"/> gives.</summary>
        internal IReadOnlyCollection<string> SyncIssues { get; }

        /// <summary>Why the folders were not read; null when they were.</summary>
        internal string? NotReadBecause { get; }

        internal static MailboxTable NotRead(string because) => new MailboxTable(Array.Empty<TableFolder>(), notReadBecause: because);
    }

    /// <summary>
    /// The folders of a mailbox with the number of items in each, in one table per mailbox. Outlook's object model has no such table: it
    /// has to be asked folder by folder, from another process, and every call waits for a processor on a busy PC. For 77 folders that took
    /// 0.7 s, and 3.9 s with every processor at work; the tables took 31 and 238 ms at most (measured 2026-12-29). Nothing here opens an
    /// item or can write.
    /// <para>
    /// A shared mailbox is read in another way, because Outlook's copy does not hold all of its folders: of one with 40 it held 23, all with
    /// an item among them (measured 2026-12-31). For each of the others Outlook, and the copy's own table as well, ask the server three times,
    /// one answer after the other. On a quiet line Outlook took 2.5 to 4.0 s and this way 0.9 to 1.8; on a busy one it was 5.5 to 9.6 s against
    /// 1.9 to 5.5, measured before this was finished (runbook 4.21). So the list of the folders comes from the server, in one table. The number
    /// of a folder the copy holds comes from the copy: it is Outlook's, with what was filed there a moment ago. The number of one it does
    /// not hold comes from the server at that moment, as Outlook's own does, which asks the server for it every time: this PC has no place for
    /// that folder's mail, so what is filed there is on the server at once. That last is reasoned and not measured, because no test writes in a
    /// shared mailbox. And the copy has to have the same folders as the server (<see cref="TakeWhatIsHere"/>).
    /// </para>
    /// </summary>
    internal static class MailboxTables
    {
        private const uint EveryDepth = 0x1 | MapiQuestions.Unicode; // CONVENIENT_DEPTH: the folders of every depth in one table

        /// <summary>The columns, in the order <see cref="FoldersIn"/> takes them.</summary>
        private static readonly uint[] Columns =
        {
            0x0FFF0102, // PR_ENTRYID
            0x0E090102, // PR_PARENT_ENTRYID
            0x65E00102, // PR_SOURCE_KEY
            0x3001001F, // PR_DISPLAY_NAME_W
            0x36020003, // PR_CONTENT_COUNT
            0x3613001F, // PR_CONTAINER_CLASS_W
            0x10F4000B, // PR_ATTR_HIDDEN
            0x360A000B, // PR_SUBFOLDERS
            0x66700102, // PR_LONGTERM_ENTRYID_FROM_TABLE
        };

        private const int IdColumn = 0;
        private const int ParentColumn = 1;
        private const int KeyColumn = 2;
        private const int ItemsColumn = 4;
        private const int HasFoldersColumn = 7;
        private const int LastingIdColumn = 8;

        /// <summary>
        /// Reads them for each of <paramref name="mailboxes"/>, in their order. Never throws: what went wrong stands in
        /// <see cref="MailboxTable.NotReadBecause"/>.
        /// </summary>
        internal static IReadOnlyList<MailboxTable> Read(string profile, IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer, int timeLimitMs)
        {
            return MapiQuestions.Ask(
                profile, mailboxes, onTheServer, timeLimitMs,
                (mapi, store, top, mailbox) => onTheServer ? new MailboxTable(FoldersIn(RowsOf(mapi, store, top), top))
                    : mailbox.IsShared ? TableOfAShared(mapi, store, top)
                    : TableOf(mapi, store, top),
                MailboxTable.NotRead);
        }

        private static MailboxTable TableOf(OutlookMapiLibrary mapi, IMapiStore store, byte[] top)
        {
            List<object?[]> rows = RowsOf(mapi, store, top);
            MapiSpecialFolderStore special = new MapiSpecialFolderStore(mapi, store, top);
            foreach (object?[] row in rows.Where(r => IdOf(r, top) == null && r[IdColumn] is byte[]))
            {
                row[LastingIdColumn] = special.LastingIdOf((byte[])row[IdColumn]!);
            }

            return WithTheNamed(FoldersIn(rows, top), special, isExchange: OutlookIds.Classify(top) != FolderIdLayout.Pst);
        }

        private static MailboxTable TableOfAShared(OutlookMapiLibrary mapi, IMapiStore store, byte[] top)
        {
            List<TableFolder> folders = FoldersIn(RowsOf(mapi, store, top, ReadFrom.TheServer), top);
            TakeWhatIsHere(
                folders,
                Hex.Upper(top),
                id =>
                {
                    IMapiFolder? here = MapiRows.OpenToRead(store, id, ReadFrom.TheCopyHere);
                    try
                    {
                        return here == null ? null : MapiRows.PropertiesOf(here.GetProps, mapi, Columns[ItemsColumn]);
                    }
                    finally
                    {
                        ComObjects.Release(here);
                    }
                },
                id => TableBelow(mapi, store, id, ReadFrom.WhereTheMailboxIs, MapiQuestions.Unicode, Columns[IdColumn], Columns[ItemsColumn]));
            return WithTheNamed(folders, new MapiSpecialFolderStore(mapi, store, top), isExchange: true);
        }

        /// <summary>
        /// Holds the server's list of a shared mailbox's folders against Outlook's copy, and puts the copy's numbers in it. Throws when the copy has
        /// other folders: one made on this PC a moment ago is not on the server yet, and one the copy lacks is one Outlook does not list. Outlook is
        /// asked then, folder by folder. Internal so that T1 can hand it a copy.
        /// <para>
        /// The copy asks the server three times for each folder in a table that it does not hold. In a folder for contacts, appointments and the like
        /// those are Exchange's own, seven in the contacts of a mailbox, so such a folder is not compared when it has any. What is passed over is a folder
        /// for mail that was made in one of those on this PC, until it is on the server.
        /// </para>
        /// </summary>
        /// <param name="top">The id of the mailbox's top folder, from Outlook.</param>
        /// <param name="numberOf">The number of a folder in the copy, alone in its row; null when the copy does not hold the folder.</param>
        /// <param name="foldersIn">
        /// The copy's folders right in this one, each with its id and its number. Only the ids it gives here lead further down: opened by the id that
        /// lasts, a folder of the copy has a table without a row in it, also where folders stand in it (measured 2026-12-31).
        /// </param>
        internal static void TakeWhatIsHere(
            IReadOnlyList<TableFolder> folders, string top, Func<byte[], object?[]?> numberOf, Func<byte[], IReadOnlyList<object?[]>> foldersIn)
        {
            foreach (TableFolder folder in folders)
            {
                object?[]? own = numberOf(BytesOf(folder.EntryId));
                folder.IsHere = own != null;
                if (own != null)
                {
                    folder.Items = Number(own[0]);
                }
            }

            ILookup<string, TableFolder> below = folders.ToLookup(f => f.ParentId ?? top, StringComparer.Ordinal);
            Queue<(string Id, byte[] InTheCopy)> toCompare = new Queue<(string, byte[])>();
            toCompare.Enqueue((top, BytesOf(top)));
            while (toCompare.Count > 0)
            {
                (string id, byte[] inTheCopy) = toCompare.Dequeue();
                Dictionary<string, object?[]> copy = foldersIn(inTheCopy).ToDictionary(
                    row => OutlookIds.FolderKeyOf(row[0] as byte[]) ?? throw new InvalidOperationException("a folder of the copy has no id"), StringComparer.Ordinal);
                if (copy.Count != below[id].Count() || !below[id].All(f => f.Key != null && copy.ContainsKey(f.Key)))
                {
                    throw new InvalidOperationException("the copy on this PC has other folders than the server");
                }

                foreach (TableFolder folder in below[id])
                {
                    object?[] row = copy[folder.Key!];
                    if (folder.IsHere == false)
                    {
                        folder.Items = Number(row[1]);
                    }
                    else if (folder.IsMailFolder || below[folder.EntryId!].All(f => f.IsHere == true))
                    {
                        toCompare.Enqueue((folder.EntryId!, (byte[])row[0]!));
                    }
                }
            }
        }

        private static byte[] BytesOf(string? id) => Hex.TryDecode(id, out byte[] bytes) ? bytes : throw new InvalidOperationException("a folder has no id that lasts");

        private static MailboxTable WithTheNamed(List<TableFolder> folders, MapiSpecialFolderStore special, bool isExchange)
        {
            _ = SpecialFolderGuards.ResolveEntryId(special, SpecialFolders.OlFolderOutbox, out string? outbox);
            return new MailboxTable(folders, outbox, SpecialFolders.SyncIssuesEntryIds(special, isExchange));
        }

        private static List<object?[]> RowsOf(OutlookMapiLibrary mapi, IMapiStore store, byte[] top, ReadFrom from = ReadFrom.WhereTheMailboxIs) =>
            RowsBelow(top, id => TableBelow(mapi, store, id, from, EveryDepth, Columns));

        private static List<object?[]> TableBelow(OutlookMapiLibrary mapi, IMapiStore store, byte[] id, ReadFrom from, uint depth, params uint[] columns)
        {
            IMapiFolder? folder = null;
            IMapiTable? table = null;
            try
            {
                folder = MapiRows.OpenToRead(store, id, from) ?? throw new InvalidOperationException("a folder is not there");
                MapiRows.Check("GetHierarchyTable", folder.GetHierarchyTable(depth, out table));
                return MapiRows.Read(table!, mapi, columns);
            }
            finally
            {
                ComObjects.Release(table);
                ComObjects.Release(folder);
            }
        }

        /// <summary>
        /// The rows of all folders below the top. An Exchange mailbox gives every depth in one table. A data file gives the folders right
        /// below alone (measured 2026-12-28), so each folder that has some, or does not say whether it has, and of which none came, is asked
        /// for them. Internal so that T1 can hand it tables.
        /// </summary>
        internal static List<object?[]> RowsBelow(byte[] top, Func<byte[], IReadOnlyList<object?[]>> tableOf)
        {
            List<object?[]> rows = new List<object?[]>();
            HashSet<string> parents = new HashSet<string>(StringComparer.Ordinal) { Hex.Upper(top) };
            Queue<byte[]> toAsk = new Queue<byte[]>();
            toAsk.Enqueue(top);
            while (toAsk.Count > 0)
            {
                IReadOnlyList<object?[]> found = tableOf(toAsk.Dequeue());
                rows.AddRange(found);
                parents.UnionWith(found.Select(r => r[ParentColumn]).OfType<byte[]>().Select(Hex.Upper));
                foreach (byte[] id in found.Where(r => r[HasFoldersColumn] is not false).Select(r => r[IdColumn]).OfType<byte[]>())
                {
                    if (parents.Add(Hex.Upper(id)))
                    {
                        toAsk.Enqueue(id);
                    }
                }
            }

            return rows;
        }

        /// <summary>
        /// The first of these ids of a folder that has the form in which Outlook gives them, as hex; null when none has. In a data file a
        /// folder has one id. In an Exchange mailbox a table gives one that is good for the session alone, of another length than the one that
        /// lasts, which is Outlook's (measured 2026-12-29); all lasting ids of a mailbox are as long as that of its top folder. A folder of a
        /// shared mailbox can name itself by one of that length in another form, which comes back as the one that lasts.
        /// </summary>
        /// <param name="top">The id of the mailbox's top folder, from Outlook.</param>
        internal static string? OutlooksId(byte[] top, params byte[]?[] ids)
        {
            byte[]? lasting = ids.FirstOrDefault(id => id?.Length == top.Length);
            return lasting == null ? null : OutlookIds.LastingFolderId(Hex.Upper(lasting));
        }

        private static long? Number(object? value) => value is int items && items >= 0 ? items : (long?)null;

        private static string? IdOf(object?[] row, byte[] top) => OutlooksId(top, row[IdColumn] as byte[], row[LastingIdColumn] as byte[]);

        /// <summary>
        /// The rows as folders, each before the folders below it. A value a row does not have is not known, never 0 or no. Throws when a
        /// row leads to no top, or when the folders at the top do not all stand in the same one: then a folder can be missing, or stand
        /// where it does not belong. Internal so that T1 can hand it rows.
        /// </summary>
        /// <param name="top">The id of the mailbox's top folder, from Outlook.</param>
        internal static List<TableFolder> FoldersIn(IReadOnlyList<object?[]> rows, byte[] top)
        {
            HashSet<string> ids = new HashSet<string>(rows.Select(r => r[IdColumn]).OfType<byte[]>().Select(Hex.Upper), StringComparer.Ordinal);
            string AboveOf(object?[] row) => row[ParentColumn] is byte[] parent && ids.Contains(Hex.Upper(parent)) ? Hex.Upper(parent) : string.Empty;
            ILookup<string, object?[]> below = rows.ToLookup(AboveOf, StringComparer.Ordinal);
            if (below[string.Empty].Select(r => r[ParentColumn] is byte[] parent ? Hex.Upper(parent) : string.Empty).Distinct(StringComparer.Ordinal).Count() > 1)
            {
                throw new InvalidOperationException("the folders do not make a tree: one stands in a folder that is not there");
            }

            List<TableFolder> folders = new List<TableFolder>(rows.Count);
            void Add(string parent, string? parentId, string path, bool hidden, int depth)
            {
                if (depth > OutlookComSession.FolderWalkDepthGuard)
                {
                    return;
                }

                foreach (object?[] row in below[parent])
                {
                    string name = row[3] as string ?? string.Empty;
                    byte[]? key = row[KeyColumn] as byte[];
                    TableFolder folder = new TableFolder
                    {
                        EntryId = IdOf(row, top),
                        ParentId = parentId,
                        Key = key is { Length: > 0 } ? Hex.Upper(key) : null,
                        Name = name,
                        Path = path.Length == 0 ? name : path + "/" + name,
                        Items = Number(row[ItemsColumn]),
                        IsMailFolder = OutlookComSession.IsMailFolderClass(row[5] as string),
                        IsHidden = hidden || row[6] is true,
                    };
                    folders.Add(folder);
                    if (row[IdColumn] is byte[] { Length: > 0 } id)
                    {
                        Add(Hex.Upper(id), folder.EntryId, folder.Path, folder.IsHidden, depth + 1);
                    }
                }
            }

            Add(string.Empty, null, string.Empty, false, 1);
            return folders.Count == rows.Count
                ? folders
                : throw new InvalidOperationException("the folders do not make a tree: " + (rows.Count - folders.Count).ToString(CultureInfo.InvariantCulture) + " lead to no top");
        }
    }
}
