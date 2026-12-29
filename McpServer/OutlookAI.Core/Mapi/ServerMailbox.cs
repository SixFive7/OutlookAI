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
    /// <summary>
    /// How many items the server holds in each folder of a mailbox that Outlook keeps a copy of on this PC. Outlook's object model
    /// speaks of the copy alone, so this goes through a MAPI session of its own on the same profile, with the mailbox opened on the
    /// server (MDB_ONLINE). Measured on an Exchange mailbox on 2026-12-28: 0.7 s to open it and 0.1 s for all its folders in one table,
    /// while Outlook worked on.
    /// <para>
    /// It shows no window: neither MAPI_LOGON_UI nor a dialog is asked for, so MAPI fails where it would have had to ask something.
    /// Nothing here opens an item or can write.
    /// </para>
    /// <para>
    /// MAPI is switched on once and stays on until this program ends, on the one thread that asks. The program with which this was
    /// measured switched it off after its last question, and ended there with an access violation.
    /// </para>
    /// </summary>
    internal static class ServerMailbox
    {
        // MAPIX.h: MAPI_NEW_SESSION, MAPI_EXTENDED and MAPI_NO_MAIL; MDB_NO_DIALOG, MDB_NO_MAIL and MDB_ONLINE. MAPIDefS.h:
        // MAPI_UNICODE and CONVENIENT_DEPTH, which gives the folders of every depth in one table.
        private const uint Unicode = 0x80000000;
        private const uint SessionOfItsOwn = 0x2 | 0x20 | 0x8000 | Unicode;
        private const uint OnTheServer = 0x1 | 0x80 | 0x100;
        private const uint EveryDepth = 0x1 | Unicode;
        private static readonly uint[] MultithreadNotifications = { 0, 1 }; // MAPIINIT_0: version, flags

        private const uint EntryIdColumn = 0x0FFF0102; // PR_ENTRYID
        private const uint ParentColumn = 0x0E090102; // PR_PARENT_ENTRYID
        private const uint KeyColumn = 0x65E00102; // PR_SOURCE_KEY
        private const uint NameColumn = 0x3001001F; // PR_DISPLAY_NAME_W
        private const uint ItemsColumn = 0x36020003; // PR_CONTENT_COUNT
        private const uint ClassColumn = 0x3613001F; // PR_CONTAINER_CLASS_W
        private const uint HiddenColumn = 0x10F4000B; // PR_ATTR_HIDDEN

        /// <summary>As the folder walk's own guard: a parent that leads back to itself ends here.</summary>
        private const int DeepestPath = 64;

        private static readonly object OneAtATime = new object();
        private static BlockingCollection<Asking>? _questions;
        private static Asking? _last;

        /// <summary>
        /// Reads them for each of <paramref name="mailboxes"/>, in one session, on the thread that asks: a call that hangs keeps that thread
        /// and nothing else, and the next question is not asked while it does. The answers stand in the order of the mailboxes. Never
        /// throws: what went wrong stands in <see cref="ComServerFolders.NotReadBecause"/>.
        /// </summary>
        internal static IReadOnlyList<ComServerFolders> Read(string profile, IReadOnlyList<ComServerQuestion> mailboxes, int timeLimitMs)
        {
            Asking asking = new Asking(profile, mailboxes);
            lock (OneAtATime)
            {
                if (_last is { IsOver: false })
                {
                    return mailboxes.Select(_ => ComServerFolders.NotRead("an earlier question to the server has had no answer yet")).ToList();
                }

                if (_questions == null)
                {
                    _questions = new BlockingCollection<Asking>();
                    Thread thread = new Thread(Ask) { IsBackground = true, Name = "OutlookAI.ServerMailbox" };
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
            private readonly IReadOnlyList<ComServerQuestion> _mailboxes;
            private readonly ComServerFolders?[] _answers;
            private readonly ManualResetEventSlim _over = new ManualResetEventSlim();
            private volatile bool _givenUp;

            internal Asking(string profile, IReadOnlyList<ComServerQuestion> mailboxes)
            {
                _profile = profile;
                _mailboxes = mailboxes;
                _answers = new ComServerFolders?[mailboxes.Count];
            }

            internal bool IsOver => _over.IsSet;

            internal IReadOnlyList<ComServerFolders> AnswersWithin(int timeLimitMs)
            {
                _ = _over.Wait(timeLimitMs);
                _givenUp = true;
                return Enumerable.Range(0, _answers.Length).Select(i => Volatile.Read(ref _answers[i]) ?? ComServerFolders.NotRead(
                    "the server gave no answer in " + (timeLimitMs / 1000).ToString(CultureInfo.InvariantCulture) + " seconds")).ToList();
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
                        Interlocked.CompareExchange(ref _answers[i], ComServerFolders.NotRead(ex.Message), null);
                    }
                }
                finally
                {
                    _ = session?.Logoff(IntPtr.Zero, 0, 0);
                    ComObjects.Release(session);
                    _over.Set();
                }
            }

            private static ComServerFolders AnswerFor(OutlookMapiLibrary mapi, IMapiSession session, ComServerQuestion mailbox)
            {
                try
                {
                    return new ComServerFolders(FoldersOf(mapi, session, mailbox), null);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    return ComServerFolders.NotRead(ex.Message);
                }
            }
        }

        private static List<ComServerFolder> FoldersOf(OutlookMapiLibrary mapi, IMapiSession session, ComServerQuestion mailbox)
        {
            if (!Hex.TryDecode(mailbox.StoreEntryId, out byte[] storeId) || !Hex.TryDecode(mailbox.TopFolderEntryId, out byte[] topId)
                || storeId.Length == 0 || topId.Length == 0)
            {
                throw new InvalidOperationException("Outlook gave no id to open the mailbox by");
            }

            IMapiStore? store = null;
            object? top = null;
            IMapiTable? table = null;
            try
            {
                MapiRows.Check("OpenMsgStore", session.OpenMsgStore(IntPtr.Zero, (uint)storeId.Length, storeId, IntPtr.Zero, OnTheServer, out store));
                MapiRows.Check("OpenEntry", store!.OpenEntry((uint)topId.Length, topId, IntPtr.Zero, 0, out _, out top));
                MapiRows.Check("GetHierarchyTable", ((IMapiFolder)top!).GetHierarchyTable(EveryDepth, out table));
                return FoldersIn(MapiRows.Read(table!, mapi, EntryIdColumn, ParentColumn, KeyColumn, NameColumn, ItemsColumn, ClassColumn, HiddenColumn));
            }
            finally
            {
                ComObjects.Release(table);
                ComObjects.Release(top);
                ComObjects.Release(store);
            }
        }

        /// <summary>
        /// The table's rows as folders, each with its path below the top. Internal so that T1 can hand it rows: a value a row does not
        /// have is null, and a folder whose number is missing has an unknown one.
        /// </summary>
        internal static List<ComServerFolder> FoldersIn(IReadOnlyList<object?[]> rows)
        {
            Dictionary<string, object?[]> byId = new Dictionary<string, object?[]>(StringComparer.Ordinal);
            foreach (object?[] row in rows)
            {
                if (row[0] is byte[] id)
                {
                    byId[Hex.Upper(id)] = row;
                }
            }

            string PathOf(object?[] row, int depth)
            {
                string name = row[3] as string ?? string.Empty;
                return depth < DeepestPath && row[1] is byte[] parent && byId.TryGetValue(Hex.Upper(parent), out object?[]? above)
                    ? PathOf(above, depth + 1) + "/" + name
                    : name;
            }

            return rows.Select(row => new ComServerFolder(
                row[2] is byte[] { Length: > 0 } key ? Hex.Upper(key) : null,
                PathOf(row, 0),
                row[4] is int items ? items : (long?)null,
                OutlookComSession.IsMailFolderClass(row[5] as string),
                row[6] is true)).ToList();
        }
    }
}
