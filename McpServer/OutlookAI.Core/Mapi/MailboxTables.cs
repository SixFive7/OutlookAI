using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Mapi
{
    /// <summary>One folder of a mailbox, as the mailbox's own table of folders has it.</summary>
    internal sealed class TableFolder
    {
        /// <summary>The folder's id (PR_ENTRYID) as hex, which is how Outlook gives it; null when the table has none.</summary>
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

        /// <summary>The ids of "Sync Issues" and its three folders, as far as the mailbox names them.</summary>
        internal IReadOnlyCollection<string> SyncIssues { get; }

        /// <summary>Why the folders were not read; null when they were.</summary>
        internal string? NotReadBecause { get; }

        internal static MailboxTable NotRead(string because) => new MailboxTable(Array.Empty<TableFolder>(), notReadBecause: because);
    }

    /// <summary>
    /// The folders of a mailbox with the number of items in each, in one table per mailbox. Outlook's object model has no such table: it
    /// has to be asked folder by folder, from another process, and on a working PC with 180 mail folders in eight mailboxes that took 24 to 42 seconds
    /// (measured 2026-12-29). So this goes through a MAPI session of its own on the profile Outlook runs with, and Outlook is not used.
    /// It opens a mailbox as the profile has it, which is Outlook's own copy or data file, or on its server (MDB_ONLINE), of which the
    /// object model cannot speak at all where Outlook keeps a copy.
    /// <para>
    /// It shows no window: neither MAPI_LOGON_UI nor a dialog is asked for, so MAPI fails where it would have had to ask something.
    /// Nothing here opens an item or can write.
    /// </para>
    /// <para>
    /// MAPI is switched on once and stays on until this program ends, on the one thread that asks. The program with which this was
    /// measured first switched it off after its last question, and ended there with an access violation. The session and the mailboxes
    /// are let go of after every question: an open one holds the data file, which a user can want to move.
    /// </para>
    /// </summary>
    internal static class MailboxTables
    {
        // MAPIX.h: MAPI_NEW_SESSION, MAPI_EXTENDED and MAPI_NO_MAIL; MDB_NO_DIALOG, MDB_NO_MAIL and MDB_ONLINE. MAPIDefS.h:
        // MAPI_UNICODE and CONVENIENT_DEPTH, which asks for the folders of every depth in one table.
        private const uint Unicode = 0x80000000;
        private const uint SessionOfItsOwn = 0x2 | 0x20 | 0x8000 | Unicode;
        private const uint AsTheProfileHasIt = 0x1 | 0x80;
        private const uint OnTheServer = AsTheProfileHasIt | 0x100;
        private const uint EveryDepth = 0x1 | Unicode;
        private static readonly uint[] MultithreadNotifications = { 0, 1 }; // MAPIINIT_0: version, flags

        private const uint OutboxProperty = 0x35E20102; // PR_IPM_OUTBOX_ENTRYID, of the store
        private const uint DesignatedFolders = 0x36D81102; // PR_ADDITIONAL_REN_ENTRYIDS, of its root folder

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
        };

        private const int IdColumn = 0;
        private const int ParentColumn = 1;
        private const int HasFoldersColumn = 7;

        private static readonly object OneAtATime = new object();
        private static BlockingCollection<Asking>? _questions;
        private static Asking? _last;

        /// <summary>
        /// Reads them for each of <paramref name="mailboxes"/>, in one session, on the thread that asks: a call that hangs keeps that thread
        /// and nothing else, and the next question is not asked while it does. The answers stand in the order of the mailboxes. Never
        /// throws: what went wrong stands in <see cref="MailboxTable.NotReadBecause"/>.
        /// </summary>
        internal static IReadOnlyList<MailboxTable> Read(string profile, IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer, int timeLimitMs)
        {
            if (mailboxes.Count == 0)
            {
                return Array.Empty<MailboxTable>();
            }

            Asking asking = new Asking(profile, mailboxes, onTheServer);
            lock (OneAtATime)
            {
                if (_last is { IsOver: false })
                {
                    return mailboxes.Select(_ => MailboxTable.NotRead("an earlier question for folders has had no answer yet")).ToList();
                }

                if (_questions == null)
                {
                    _questions = new BlockingCollection<Asking>();
                    Thread thread = new Thread(Ask) { IsBackground = true, Name = "OutlookAI.MailboxTables" };
                    thread.SetApartmentState(ApartmentState.STA);
                    thread.Start();
                }

                _last = asking;
                _questions.Add(asking);
            }

            return asking.AnswersWithin(timeLimitMs);
        }

        private static void Ask()
        {
            OutlookMapiLibrary? mapi = null;
            foreach (Asking asking in _questions!.GetConsumingEnumerable())
            {
                asking.Answer(() =>
                {
                    if (mapi == null)
                    {
                        OutlookMapiLibrary library = OutlookMapiLibrary.Default;
                        MapiRows.Check("MAPIInitialize", library.Initialize(MultithreadNotifications));
                        mapi = library;
                    }

                    return mapi;
                });
            }
        }

        /// <summary>One question for some mailboxes.</summary>
        private sealed class Asking
        {
            private readonly string _profile;
            private readonly IReadOnlyList<ComMailboxToCount> _mailboxes;
            private readonly bool _onTheServer;
            private readonly MailboxTable?[] _answers;
            private readonly ManualResetEventSlim _over = new ManualResetEventSlim();
            private volatile bool _givenUp;

            internal Asking(string profile, IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer)
            {
                _profile = profile;
                _mailboxes = mailboxes;
                _onTheServer = onTheServer;
                _answers = new MailboxTable?[mailboxes.Count];
            }

            internal bool IsOver => _over.IsSet;

            internal IReadOnlyList<MailboxTable> AnswersWithin(int timeLimitMs)
            {
                _ = _over.Wait(timeLimitMs);
                _givenUp = true;
                return Enumerable.Range(0, _answers.Length).Select(i => Volatile.Read(ref _answers[i]) ?? MailboxTable.NotRead(
                    "no answer in " + (timeLimitMs / 1000d).ToString("0.#", CultureInfo.InvariantCulture) + " seconds")).ToList();
            }

            /// <summary>Asks for each mailbox in one session, on the thread that asks. Never throws, and is over afterwards.</summary>
            internal void Answer(Func<OutlookMapiLibrary> switchedOn)
            {
                IMapiSession? session = null;
                try
                {
                    OutlookMapiLibrary mapi = switchedOn();
                    MapiRows.Check("MAPILogonEx", mapi.LogonEx(IntPtr.Zero, _profile, null, SessionOfItsOwn, out session));
                    for (int i = 0; i < _mailboxes.Count && !_givenUp; i++)
                    {
                        Volatile.Write(ref _answers[i], AnswerFor(mapi, session!, _mailboxes[i]));
                    }
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    for (int i = 0; i < _answers.Length; i++)
                    {
                        Interlocked.CompareExchange(ref _answers[i], MailboxTable.NotRead(ex.Message), null);
                    }
                }
                finally
                {
                    _ = session?.Logoff(IntPtr.Zero, 0, 0);
                    ComObjects.Release(session);
                    _over.Set();
                }
            }

            private MailboxTable AnswerFor(OutlookMapiLibrary mapi, IMapiSession session, ComMailboxToCount mailbox)
            {
                try
                {
                    return TableOf(mapi, session, mailbox, _onTheServer);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    return MailboxTable.NotRead(ex.Message);
                }
            }
        }

        private static MailboxTable TableOf(OutlookMapiLibrary mapi, IMapiSession session, ComMailboxToCount mailbox, bool onTheServer)
        {
            if (!Hex.TryDecode(mailbox.StoreEntryId, out byte[] storeId) || !Hex.TryDecode(mailbox.TopFolderEntryId, out byte[] topId)
                || storeId.Length == 0 || topId.Length == 0)
            {
                throw new InvalidOperationException("Outlook gave no id to open the mailbox by");
            }

            IMapiStore? store = null;
            try
            {
                MapiRows.Check("OpenMsgStore", session.OpenMsgStore(
                    IntPtr.Zero, (uint)storeId.Length, storeId, IntPtr.Zero, onTheServer ? OnTheServer : AsTheProfileHasIt, out store));
                List<TableFolder> folders = FoldersIn(RowsBelow(topId, id => InFolder(store!, id, folder =>
                {
                    MapiRows.Check("GetHierarchyTable", folder.GetHierarchyTable(EveryDepth, out IMapiTable? table));
                    try
                    {
                        return MapiRows.Read(table!, mapi, Columns);
                    }
                    finally
                    {
                        ComObjects.Release(table);
                    }
                })));
                return onTheServer ? new MailboxTable(folders) : new MailboxTable(folders, OutboxOf(mapi, store!), SyncIssuesOf(mapi, store!));
            }
            finally
            {
                ComObjects.Release(store);
            }
        }

        /// <summary>Opens a folder of the mailbox, the root above its top one when no id is given, and lets go of it again.</summary>
        private static T InFolder<T>(IMapiStore store, byte[]? id, Func<IMapiFolder, T> ask)
        {
            MapiRows.Check("OpenEntry", store.OpenEntry((uint)(id?.Length ?? 0), id, IntPtr.Zero, 0, out _, out object? folder));
            try
            {
                return ask((IMapiFolder)folder!);
            }
            finally
            {
                ComObjects.Release(folder);
            }
        }

        private static string? OutboxOf(OutlookMapiLibrary mapi, IMapiStore store)
        {
            return MapiRows.PropertiesOf(store.GetProps, mapi, OutboxProperty)[0] is byte[] { Length: > 0 } id ? Hex.Upper(id) : null;
        }

        /// <summary>
        /// "Sync Issues" and its folders for conflicts, for what was not taken here and for what the server refused, as [MS-OXOSFLD] 2.2.4
        /// numbers them. A mailbox of somebody else can keep its root folder to itself: then they are not known.
        /// </summary>
        private static List<string> SyncIssuesOf(OutlookMapiLibrary mapi, IMapiStore store)
        {
            try
            {
                return InFolder(store, null, root => MapiRows.PropertiesOf(root.GetProps, mapi, DesignatedFolders))[0] is byte[][] designated
                    ? designated.Take(4).Where(id => id.Length > 0).Select(Hex.Upper).ToList()
                    : new List<string>();
            }
            catch (MapiCallException)
            {
                return new List<string>();
            }
        }

        /// <summary>
        /// The rows of all folders below the top. An Exchange mailbox gives every depth in one table. A data file gives the folders right
        /// below alone (measured 2026-12-28), so each folder that has some, and of which none came, is asked for them. Internal so that T1
        /// can hand it tables.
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
                foreach (byte[] id in found.Where(r => r[HasFoldersColumn] is true).Select(r => r[IdColumn]).OfType<byte[]>())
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
        /// The rows as folders, each before the folders below it. A value a row does not have is not known, never 0 or no. Throws when a
        /// row leads to no top: then a folder can be missing. Internal so that T1 can hand it rows.
        /// </summary>
        internal static List<TableFolder> FoldersIn(IReadOnlyList<object?[]> rows)
        {
            HashSet<string> ids = new HashSet<string>(rows.Select(r => r[IdColumn]).OfType<byte[]>().Select(Hex.Upper), StringComparer.Ordinal);
            string AboveOf(object?[] row) => row[ParentColumn] is byte[] parent && ids.Contains(Hex.Upper(parent)) ? Hex.Upper(parent) : string.Empty;
            ILookup<string, object?[]> below = rows.ToLookup(AboveOf, StringComparer.Ordinal);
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
                    TableFolder folder = new TableFolder
                    {
                        EntryId = row[IdColumn] is byte[] { Length: > 0 } id ? Hex.Upper(id) : null,
                        Key = row[2] is byte[] { Length: > 0 } key ? Hex.Upper(key) : null,
                        Name = name,
                        Path = path.Length == 0 ? name : path + "/" + name,
                        Items = row[4] is int items && items >= 0 ? items : (long?)null,
                        IsMailFolder = OutlookComSession.IsMailFolderClass(row[5] as string),
                        IsHidden = hidden || row[6] is true,
                    };
                    folders.Add(folder);
                    if (folder.EntryId != null)
                    {
                        Add(folder.EntryId, folder.Path, folder.IsHidden, depth + 1);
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
