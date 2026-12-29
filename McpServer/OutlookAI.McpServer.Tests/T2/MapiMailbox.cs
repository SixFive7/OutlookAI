using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A mailbox opened through a MAPI session of this process, on the profile Outlook runs on - for the one thing Outlook's own
/// object model cannot show: a cached mailbox as the SERVER holds it (<c>MDB_ONLINE</c>). Measured on the Exchange VM on
/// 2026-12-28: about 0.7 s to open, no window, and Outlook goes on as it was. On a mail file it opens the file itself, which is
/// how a test guest without Exchange proves the deletes.
/// <para>
/// Outlook's own store object is never used from here: one <c>GetProps</c> for every property through it ended OUTLOOK.EXE
/// twice that day.
/// </para>
/// </summary>
internal sealed class MapiMailbox : IServerCopy
{
    /// <summary>The time one opened mailbox may take, a minute of waiting for the server to catch up included.</summary>
    private static readonly TimeSpan Limit = TimeSpan.FromMinutes(5);

    private readonly IMapiStore _store;
    private readonly uint _access;

    private MapiMailbox(IMapiStore store, bool forWriting)
    {
        _store = store;
        _access = forWriting ? Modify : 0;
    }

    /// <summary>Opens the mailbox, does <paramref name="work"/> with it on a thread of its own, and lets go of all of it.</summary>
    /// <param name="profile">The profile Outlook runs on.</param>
    /// <param name="storeId">The store's id as Outlook gives it (<c>Store.StoreID</c>).</param>
    /// <param name="onServer">The server's copy of a cached mailbox; false opens the store as the profile has it.</param>
    /// <param name="forWriting">Whether <paramref name="work"/> deletes. Without it the server refuses every change.</param>
    internal static T Use<T>(string profile, byte[] storeId, bool onServer, bool forWriting, Func<MapiMailbox, T> work)
    {
        return LiveOutlookTestMailer.RunSta(
            () =>
            {
                Check("MAPIInitialize", MAPIInitialize(new uint[] { 0, MultithreadNotifications }));
                try
                {
                    // Without MAPI_LOGON_UI the logon fails where it would have shown a window.
                    Check("MAPILogonEx", MAPILogonEx(IntPtr.Zero, profile, null, NewSession | Extended | NoMail | Unicode, out IMapiSession? session));
                    return With(session, s =>
                    {
                        try
                        {
                            uint flags = NoDialog | StoreNoMail | (onServer ? Online : 0) | (forWriting ? Write : 0);
                            Check("OpenMsgStore", s.OpenMsgStore(IntPtr.Zero, (uint)storeId.Length, storeId, null, flags, out IMapiStore? opened));
                            return With(opened, store =>
                            {
                                if (onServer && Properties((t, f, out c, out v) => store.GetProps(t, f, out c, out v), StoreOffline)[0] is not false)
                                {
                                    throw new InvalidOperationException("The mailbox opened is this machine's own copy, not the server's.");
                                }

                                return work(new MapiMailbox(store, forWriting));
                            });
                        }
                        finally
                        {
                            _ = s.Logoff(IntPtr.Zero, 0, 0);
                        }
                    });
                }
                finally
                {
                    MAPIUninitialize();
                }
            },
            Limit);
    }

    /// <inheritdoc />
    public IReadOnlyList<ServerFolder> Read()
    {
        byte[] top = Properties((t, f, out c, out v) => _store.GetProps(t, f, out c, out v), IpmSubtree)[0] as byte[] ?? throw new InvalidOperationException("The mailbox names no top folder.");
        List<ServerFolder> folders = new();
        ReadBelow(top, 0);
        return folders;

        // Level by level. CONVENIENT_DEPTH asks for every level in one table, and a store may ignore it: a test guest's mail
        // file gave a test folder and not the folder inside it (2026-12-28).
        void ReadBelow(byte[] parent, int depth)
        {
            List<object?[]> rows = With(OpenFolder(parent, 0), folder =>
            {
                Check("GetHierarchyTable", folder.GetHierarchyTable(Unicode, out IMapiTable? table));
                return Rows(table, EntryId, DisplayName, ContentCount);
            });
            foreach (object?[] row in rows)
            {
                byte[] id = (byte[])row[0]!;
                folders.Add(new ServerFolder(id, row[1] as string ?? string.Empty, depth, row[2] is 0 ? [] : Items(id)));
                ReadBelow(id, depth + 1);
            }
        }
    }

    /// <summary>
    /// Every time that is kept with one folder at the top of the mailbox, by property, and its number of items. Asked of the machine's own copy it
    /// shows whether Outlook brought that folder up to date: Microsoft documents no property for it, so all of them are read and compared.
    /// </summary>
    internal (IReadOnlyDictionary<uint, DateTime> Times, int? Items) FolderState(string name)
    {
        byte[] top = Properties((t, f, out c, out v) => _store.GetProps(t, f, out c, out v), IpmSubtree)[0] as byte[] ?? throw new InvalidOperationException("The mailbox names no top folder.");
        List<object?[]> rows = With(OpenFolder(top, 0), folder =>
        {
            Check("GetHierarchyTable", folder.GetHierarchyTable(Unicode, out IMapiTable? table));
            return Rows(table, EntryId, DisplayName);
        });
        byte[] id = rows.Single(r => string.Equals(r[1] as string, name, StringComparison.Ordinal))[0] as byte[] ?? throw new InvalidOperationException("The folder has no id.");
        return With(OpenFolder(id, 0), folder =>
        {
            // An SPropTagArray, as Counted makes one.
            Check("GetPropList", folder.GetPropList(Unicode, out IntPtr list));
            uint[] times = Enumerable.Range(1, Marshal.ReadInt32(list)).Select(i => unchecked((uint)Marshal.ReadInt32(list, i * 4))).Where(t => (t & 0xFFFF) == 0x0040).ToArray();
            _ = MAPIFreeBuffer(list);
            object?[] values = Properties((t, f, out c, out v) => folder.GetProps(t, f, out c, out v), times.Append(ContentCount).ToArray());
            Dictionary<uint, DateTime> read = times.Zip(values).Where(p => p.Second is DateTime).ToDictionary(p => p.First, p => (DateTime)p.Second!);
            return ((IReadOnlyDictionary<uint, DateTime>)read, values[^1] as int?);
        });
    }

    private List<ServerItem> Items(byte[] folderId)
    {
        return With(OpenFolder(folderId, 0), folder =>
        {
            Check("GetContentsTable", folder.GetContentsTable(Unicode, out IMapiTable? table));
            return Rows(table, EntryId, Subject, MessageFlags, DeliveryTime)
                .Select(r => new ServerItem((byte[])r[0]!, r[1] as string, ((r[2] as int? ?? 0) & Submitted) != 0, r[3] as DateTime?)).ToList();
        });
    }

    /// <inheritdoc />
    public void DeleteItems(ServerFolder folder, IReadOnlyList<ServerItem> items)
    {
        // MAPI deletes no message that still waits to be sent. A call that fails here shows in the count after the deletes.
        foreach (ServerItem waiting in items.Where(i => i.WaitsToBeSent))
        {
            _ = _store.AbortSubmit((uint)waiting.Id.Length, waiting.Id, 0);
        }

        // An ENTRYLIST: the number of ids and a pointer to them, each a length and a pointer to its bytes.
        List<GCHandle> pinned = items.Select(i => GCHandle.Alloc(i.Id, GCHandleType.Pinned)).ToList();
        try
        {
            Binary[] ids = items.Select((item, i) => new Binary { Length = (uint)item.Id.Length, Bytes = pinned[i].AddrOfPinnedObject() }).ToArray();
            pinned.Add(GCHandle.Alloc(ids, GCHandleType.Pinned));
            Binary list = new() { Length = (uint)ids.Length, Bytes = pinned[^1].AddrOfPinnedObject() };
            With(OpenFolder(folder.Id, _access), open => Check("DeleteMessages", open.DeleteMessages(ref list, IntPtr.Zero, IntPtr.Zero, 0)));
        }
        finally
        {
            pinned.ForEach(p => p.Free());
        }
    }

    /// <inheritdoc />
    public void DeleteEmptyFolder(ServerFolder folder)
    {
        byte[] parent = With(OpenFolder(folder.Id, 0), open => Properties((t, f, out c, out v) => open.GetProps(t, f, out c, out v), ParentEntryId)[0]) as byte[]
            ?? throw new InvalidOperationException("The folder names no parent.");

        // No flag: DEL_MESSAGES and DEL_FOLDERS are what would let a folder go that still holds something.
        With(OpenFolder(parent, _access), open => Check("DeleteFolder", open.DeleteFolder((uint)folder.Id.Length, folder.Id, IntPtr.Zero, IntPtr.Zero, 0)));
    }

    private IMapiFolder OpenFolder(byte[] id, uint flags)
    {
        Check("OpenEntry", _store.OpenEntry((uint)id.Length, id, null, flags, out _, out object? opened));
        return (IMapiFolder)opened!;
    }

    // ------------------------------------------------------------------ what MAPI hands over, as plain values

    private static TResult With<TCom, TResult>(TCom? opened, Func<TCom, TResult> use)
        where TCom : class
    {
        try
        {
            return use(opened ?? throw new InvalidOperationException("MAPI answered success and gave no " + typeof(TCom).Name + "."));
        }
        finally
        {
            ComObjects.Release(opened);
        }
    }

    /// <summary>Throws when a call failed: the call and its number, never MAPI's own text, which can hold a name.</summary>
    private static int Check(string call, int result) => result >= 0
        ? result
        : throw new InvalidOperationException(call + " answered 0x" + result.ToString("X8", CultureInfo.InvariantCulture) + ".");

    private delegate int GetProps(uint[] tags, uint flags, out uint count, out IntPtr values);

    /// <summary>The properties asked for, in that order; null for one that is not there.</summary>
    private static object?[] Properties(GetProps ask, params uint[] tags)
    {
        Check("GetProps", ask(Counted(tags), Unicode, out uint count, out IntPtr values));
        return TakeValues(values, (int)count, tags.Length);
    }

    /// <summary>All rows of a table, each with the columns asked for; the table is let go of.</summary>
    private static List<object?[]> Rows(IMapiTable? table, params uint[] columns) => With(table, read =>
    {
        Check("SetColumns", read.SetColumns(Counted(columns), 0));
        List<object?[]> rows = new();
        int before;
        do
        {
            before = rows.Count;
            Check("QueryRows", read.QueryRows(500, 0, out IntPtr set));

            // An SRowSet: the number of rows, then per row a pad, the number of its values and a pointer to them, a buffer of its own.
            for (int i = 0; set != IntPtr.Zero && i < Marshal.ReadInt32(set); i++)
            {
                IntPtr row = set + IntPtr.Size + i * (8 + IntPtr.Size);
                rows.Add(TakeValues(Marshal.ReadIntPtr(row + 8), Marshal.ReadInt32(row + 4), columns.Length));
            }

            _ = MAPIFreeBuffer(set);
        }
        while (rows.Count > before);
        return rows;
    });

    /// <summary>The values of one buffer, which is freed.</summary>
    private static object?[] TakeValues(IntPtr values, int given, int asked)
    {
        object?[] taken = new object?[asked];
        for (int i = 0; i < Math.Min(given, asked); i++)
        {
            Value value = Marshal.PtrToStructure<Value>(values + i * Marshal.SizeOf<Value>());
            int number = unchecked((int)value.First.ToInt64());
            switch (value.Tag & 0xFFFF)
            {
                case 0x0003: // PT_LONG
                    taken[i] = number;
                    break;
                case 0x000B: // PT_BOOLEAN
                    taken[i] = (short)number != 0;
                    break;
                case 0x001F: // PT_UNICODE
                    taken[i] = Marshal.PtrToStringUni(value.First);
                    break;
                case 0x0040: // PT_SYSTIME, a FILETIME in the union itself
                    taken[i] = DateTime.FromFileTimeUtc(value.First.ToInt64());
                    break;
                case 0x0102: // PT_BINARY
                    byte[] bytes = new byte[number];
                    Marshal.Copy(value.Second, bytes, 0, number);
                    taken[i] = bytes;
                    break;
            }
        }

        _ = MAPIFreeBuffer(values);
        return taken;
    }

    /// <summary>An SPropTagArray: the number of tags, then the tags.</summary>
    private static uint[] Counted(uint[] tags) => tags.Prepend((uint)tags.Length).ToArray();

    /// <summary>An SPropValue: the tag, a pad, and a union that holds the value, a pointer to it, or its length and a pointer to it.</summary>
    [StructLayout(LayoutKind.Sequential)]
    private struct Value
    {
        public uint Tag;
        public uint Pad;
        public IntPtr First;
        public IntPtr Second;
    }

    /// <summary>An SBinary, and an SBinaryArray, which has the same shape: a number and a pointer.</summary>
    [StructLayout(LayoutKind.Sequential)]
    internal struct Binary
    {
        public uint Length;
        public IntPtr Bytes;
    }

    // ------------------------------------------------------------------ MAPI, from Microsoft's headers
    // github.com/microsoft/MAPIStubLibrary, folder include: MAPIX.h, MAPIDefS.h and MAPITags.h; PR_STORE_OFFLINE is EdkMdb.h's,
    // and MDB_ONLINE stands in Microsoft's page on IMAPISession::OpenMsgStore. The interfaces ship no type library, so they are declared by the rule at the top of
    // Testbed/guest/SearchCrawlScope.cs: every method in header order up to the last one called, because the CLR numbers a
    // vtable's slots in the order of declaration. What nothing here calls stands without parameters and must not be called.

    private const uint NewSession = 0x2;               // MAPI_NEW_SESSION
    private const uint Extended = 0x20;                // MAPI_EXTENDED
    private const uint NoMail = 0x8000;                // MAPI_NO_MAIL
    private const uint Unicode = 0x80000000;           // MAPI_UNICODE
    private const uint MultithreadNotifications = 0x1; // MAPI_MULTITHREAD_NOTIFICATIONS
    private const uint NoDialog = 0x1;                 // MDB_NO_DIALOG
    private const uint Write = 0x4;                    // MDB_WRITE
    private const uint StoreNoMail = 0x80;             // MDB_NO_MAIL
    private const uint Online = 0x100;                 // MDB_ONLINE
    private const uint Modify = 0x1;                   // MAPI_MODIFY
    private const int Submitted = 0x4;                 // MSGFLAG_SUBMIT

    private const uint Subject = 0x0037001F;           // PR_SUBJECT_W
    private const uint DeliveryTime = 0x0E060040;      // PR_MESSAGE_DELIVERY_TIME
    private const uint MessageFlags = 0x0E070003;      // PR_MESSAGE_FLAGS
    private const uint ParentEntryId = 0x0E090102;     // PR_PARENT_ENTRYID
    private const uint EntryId = 0x0FFF0102;           // PR_ENTRYID
    private const uint DisplayName = 0x3001001F;       // PR_DISPLAY_NAME_W
    private const uint IpmSubtree = 0x35E00102;        // PR_IPM_SUBTREE_ENTRYID
    private const uint ContentCount = 0x36020003;      // PR_CONTENT_COUNT
    private const uint StoreOffline = 0x6632000B;      // PR_STORE_OFFLINE: true when this is the copy in the machine's own file

    [DllImport("mapi32.dll")]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern int MAPIInitialize([In, MarshalAs(UnmanagedType.LPArray)] uint[] init);

    [DllImport("mapi32.dll")]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern void MAPIUninitialize();

    [DllImport("mapi32.dll")]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern int MAPILogonEx(
        IntPtr window, [MarshalAs(UnmanagedType.LPWStr)] string profile, [MarshalAs(UnmanagedType.LPWStr)] string? password, uint flags, out IMapiSession? session);

    [DllImport("mapi32.dll")]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern uint MAPIFreeBuffer(IntPtr buffer);
}

/// <summary>MAPIX.h, IMAPISession; the IID from MAPIGuid.h.</summary>
[ComImport]
[Guid("00020300-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IMapiSession
{
    void GetLastError();

    void GetMsgStoresTable();

    [PreserveSig]
    int OpenMsgStore(
        IntPtr window, uint idLength, [In, MarshalAs(UnmanagedType.LPArray)] byte[] id, [In, MarshalAs(UnmanagedType.LPArray)] byte[]? interfaceId, uint flags, out IMapiStore? store);

    void OpenAddressBook();

    void OpenProfileSection();

    void GetStatusTable();

    void OpenEntry();

    void CompareEntryIDs();

    void Advise();

    void Unadvise();

    void MessageOptions();

    void QueryDefaultMessageOpt();

    void EnumAdrTypes();

    void QueryIdentity();

    [PreserveSig]
    int Logoff(IntPtr window, uint flags, uint reserved);
}

/// <summary>MAPIDefS.h, IMsgStore: IMAPIProp's methods, then its own; the IID from MAPIGuid.h.</summary>
[ComImport]
[Guid("00020306-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IMapiStore
{
    void GetLastError();

    void SaveChanges();

    [PreserveSig]
    int GetProps([In, MarshalAs(UnmanagedType.LPArray)] uint[] tags, uint flags, out uint count, out IntPtr values);

    void GetPropList();

    void OpenProperty();

    void SetProps();

    void DeleteProps();

    void CopyTo();

    void CopyProps();

    void GetNamesFromIDs();

    void GetIDsFromNames();

    void Advise();

    void Unadvise();

    void CompareEntryIDs();

    [PreserveSig]
    int OpenEntry(
        uint idLength, [In, MarshalAs(UnmanagedType.LPArray)] byte[] id, [In, MarshalAs(UnmanagedType.LPArray)] byte[]? interfaceId, uint flags, out uint type, [MarshalAs(UnmanagedType.IUnknown)] out object? opened);

    void SetReceiveFolder();

    void GetReceiveFolder();

    void GetReceiveFolderTable();

    void StoreLogoff();

    [PreserveSig]
    int AbortSubmit(uint idLength, [In, MarshalAs(UnmanagedType.LPArray)] byte[] id, uint flags);
}

/// <summary>MAPIDefS.h, IMAPIFolder: IMAPIProp's methods, IMAPIContainer's, then its own; the IID from MAPIGuid.h.</summary>
[ComImport]
[Guid("0002030C-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IMapiFolder
{
    void GetLastError();

    void SaveChanges();

    [PreserveSig]
    int GetProps([In, MarshalAs(UnmanagedType.LPArray)] uint[] tags, uint flags, out uint count, out IntPtr values);

    [PreserveSig]
    int GetPropList(uint flags, out IntPtr tags);

    void OpenProperty();

    void SetProps();

    void DeleteProps();

    void CopyTo();

    void CopyProps();

    void GetNamesFromIDs();

    void GetIDsFromNames();

    [PreserveSig]
    int GetContentsTable(uint flags, out IMapiTable? table);

    [PreserveSig]
    int GetHierarchyTable(uint flags, out IMapiTable? table);

    void OpenEntry();

    void SetSearchCriteria();

    void GetSearchCriteria();

    void CreateMessage();

    void CopyMessages();

    [PreserveSig]
    int DeleteMessages(ref MapiMailbox.Binary ids, IntPtr window, IntPtr progress, uint flags);

    void CreateFolder();

    void CopyFolder();

    [PreserveSig]
    int DeleteFolder(uint idLength, [In, MarshalAs(UnmanagedType.LPArray)] byte[] id, IntPtr window, IntPtr progress, uint flags);
}

/// <summary>MAPIDefS.h, IMAPITable; the IID from MAPIGuid.h.</summary>
[ComImport]
[Guid("00020301-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IMapiTable
{
    void GetLastError();

    void Advise();

    void Unadvise();

    void GetStatus();

    [PreserveSig]
    int SetColumns([In, MarshalAs(UnmanagedType.LPArray)] uint[] tags, uint flags);

    void QueryColumns();

    void GetRowCount();

    void SeekRow();

    void SeekRowApprox();

    void QueryPosition();

    void FindRow();

    void Restrict();

    void CreateBookmark();

    void FreeBookmark();

    void SortTable();

    void QuerySortOrder();

    [PreserveSig]
    int QueryRows(int count, uint flags, out IntPtr rows);
}
