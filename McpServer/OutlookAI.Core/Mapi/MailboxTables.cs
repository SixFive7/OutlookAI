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
        /// <summary>The folder's id as Outlook gives it (<see cref="MailboxTables.OutlooksId"/>); null when it is not known.</summary>
        internal string? EntryId { get; set; }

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
        private const int HasFoldersColumn = 7;
        private const int LastingIdColumn = 8;

        /// <summary>
        /// Reads them for each of <paramref name="mailboxes"/>, in their order. Never throws: what went wrong stands in
        /// <see cref="MailboxTable.NotReadBecause"/>.
        /// </summary>
        internal static IReadOnlyList<MailboxTable> Read(string profile, IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer, int timeLimitMs)
        {
            return MapiQuestions.Ask(
                profile, mailboxes, onTheServer, timeLimitMs, (mapi, store, top) => TableOf(mapi, store, top, onTheServer), MailboxTable.NotRead);
        }

        private static MailboxTable TableOf(OutlookMapiLibrary mapi, IMapiStore store, byte[] top, bool onTheServer)
        {
            List<object?[]> rows = RowsBelow(top, id => TableBelow(mapi, store, id));
            if (onTheServer)
            {
                return new MailboxTable(FoldersIn(rows, top));
            }

            MapiSpecialFolderStore special = new MapiSpecialFolderStore(mapi, store, top);
            foreach (object?[] row in rows.Where(r => IdOf(r, top) == null && r[IdColumn] is byte[]))
            {
                row[LastingIdColumn] = special.LastingIdOf((byte[])row[IdColumn]!);
            }

            List<TableFolder> folders = FoldersIn(rows, top);
            _ = SpecialFolderGuards.ResolveEntryId(special, SpecialFolders.OlFolderOutbox, out string? outbox);
            return new MailboxTable(folders, outbox, SpecialFolders.SyncIssuesEntryIds(special));
        }

        private static List<object?[]> TableBelow(OutlookMapiLibrary mapi, IMapiStore store, byte[] id)
        {
            object? folder = null;
            IMapiTable? table = null;
            try
            {
                MapiRows.Check("OpenEntry", store.OpenEntry((uint)id.Length, id, IntPtr.Zero, 0, out _, out folder));
                MapiRows.Check("GetHierarchyTable", ((IMapiFolder)folder!).GetHierarchyTable(EveryDepth, out table));
                return MapiRows.Read(table!, mapi, Columns);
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
        /// lasts, which is Outlook's (measured 2026-12-29); all lasting ids of a mailbox are as long as that of its top folder.
        /// </summary>
        /// <param name="top">The id of the mailbox's top folder, from Outlook.</param>
        internal static string? OutlooksId(byte[] top, params byte[]?[] ids)
        {
            byte[]? lasting = ids.FirstOrDefault(id => id?.Length == top.Length);
            return lasting == null ? null : Hex.Upper(lasting);
        }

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
            void Add(string parent, string path, bool hidden, int depth)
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
                        Key = key is { Length: > 0 } ? Hex.Upper(key) : null,
                        Name = name,
                        Path = path.Length == 0 ? name : path + "/" + name,
                        Items = row[4] is int items && items >= 0 ? items : (long?)null,
                        IsMailFolder = OutlookComSession.IsMailFolderClass(row[5] as string),
                        IsHidden = hidden || row[6] is true,
                    };
                    folders.Add(folder);
                    if (row[IdColumn] is byte[] { Length: > 0 } id)
                    {
                        Add(Hex.Upper(id), folder.Path, folder.IsHidden, depth + 1);
                    }
                }
            }

            Add(string.Empty, string.Empty, false, 1);
            return folders.Count == rows.Count
                ? folders
                : throw new InvalidOperationException("the folders do not make a tree: " + (rows.Count - folders.Count).ToString(CultureInfo.InvariantCulture) + " lead to no top");
        }
    }
}
