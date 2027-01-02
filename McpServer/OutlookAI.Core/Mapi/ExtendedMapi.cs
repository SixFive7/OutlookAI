// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Mapi
{
    // The part of Extended MAPI that reads the folders of a mailbox, for MapiQuestions. Its interfaces have no type library, so
    // they are declared by hand from Microsoft's headers (github.com/microsoft/MAPIStubLibrary): every method in the header's
    // order up to the last one called, because .NET numbers the slots by that order, and one left out sends each later call to
    // another method. Behind each stands its slot; 0 to 2 are IUnknown's. A method without parameters is one nothing calls,
    // SetProps and SaveChanges among them, so nothing here can write, however a mailbox was opened (T1/MapiReadsOnlyTests).
    //
    // Never call GetProps without a list of properties on a store that Outlook itself handed over: that ends Outlook with an
    // access violation (0xC0000005 in OUTLOOK.EXE).

    /// <summary>MAPIX.h, IMAPISession.</summary>
    [ComImport]
    [Guid("00020300-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IMapiSession
    {
        void GetLastError(); // 3

        void GetMsgStoresTable(); // 4

        [PreserveSig]
        int OpenMsgStore(
            IntPtr window, uint idLength, [In, MarshalAs(UnmanagedType.LPArray)] byte[] id, IntPtr interfaceId, uint flags, out IMapiStore? store); // 5

        void OpenAddressBook(); // 6

        void OpenProfileSection(); // 7

        void GetStatusTable(); // 8

        void OpenEntry(); // 9

        void CompareEntryIDs(); // 10

        void Advise(); // 11

        void Unadvise(); // 12

        void MessageOptions(); // 13

        void QueryDefaultMessageOpt(); // 14

        void EnumAdrTypes(); // 15

        void QueryIdentity(); // 16

        [PreserveSig]
        int Logoff(IntPtr window, uint flags, uint reserved); // 17
    }

    /// <summary>MAPIDefS.h, IMsgStore: IMAPIProp's methods, then its own.</summary>
    [ComImport]
    [Guid("00020306-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IMapiStore
    {
        void GetLastError(); // 3

        void SaveChanges(); // 4

        [PreserveSig]
        int GetProps([In, MarshalAs(UnmanagedType.LPArray)] uint[] tags, uint flags, out uint count, out IntPtr values); // 5

        void GetPropList(); // 6

        void OpenProperty(); // 7

        void SetProps(); // 8

        void DeleteProps(); // 9

        void CopyTo(); // 10

        void CopyProps(); // 11

        void GetNamesFromIDs(); // 12

        void GetIDsFromNames(); // 13

        void Advise(); // 14

        void Unadvise(); // 15

        void CompareEntryIDs(); // 16

        [PreserveSig]
        int OpenEntry(
            uint idLength, [In, MarshalAs(UnmanagedType.LPArray)] byte[]? id, IntPtr interfaceId, uint flags, out uint type,
            [MarshalAs(UnmanagedType.IUnknown)] out object? opened); // 17

        void SetReceiveFolder(); // 18

        [PreserveSig]
        int GetReceiveFolder(
            [MarshalAs(UnmanagedType.LPWStr)] string messageClass, uint flags, out uint idLength, out IntPtr id, IntPtr explicitClass); // 19
    }

    /// <summary>MAPIDefS.h, IMAPIFolder: IMAPIProp's methods, then IMAPIContainer's.</summary>
    [ComImport]
    [Guid("0002030C-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IMapiFolder
    {
        void GetLastError(); // 3

        void SaveChanges(); // 4

        [PreserveSig]
        int GetProps([In, MarshalAs(UnmanagedType.LPArray)] uint[] tags, uint flags, out uint count, out IntPtr values); // 5

        void GetPropList(); // 6

        void OpenProperty(); // 7

        void SetProps(); // 8

        void DeleteProps(); // 9

        void CopyTo(); // 10

        void CopyProps(); // 11

        void GetNamesFromIDs(); // 12

        void GetIDsFromNames(); // 13

        void GetContentsTable(); // 14

        [PreserveSig]
        int GetHierarchyTable(uint flags, out IMapiTable? table); // 15
    }

    /// <summary>MAPIDefS.h, IMAPITable.</summary>
    [ComImport]
    [Guid("00020301-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IMapiTable
    {
        void GetLastError(); // 3

        void Advise(); // 4

        void Unadvise(); // 5

        void GetStatus(); // 6

        [PreserveSig]
        int SetColumns([In, MarshalAs(UnmanagedType.LPArray)] uint[] tags, uint flags); // 7

        void QueryColumns(); // 8

        void GetRowCount(); // 9

        void SeekRow(); // 10

        void SeekRowApprox(); // 11

        void QueryPosition(); // 12

        void FindRow(); // 13

        void Restrict(); // 14

        void CreateBookmark(); // 15

        void FreeBookmark(); // 16

        void SortTable(); // 17

        void QuerySortOrder(); // 18

        [PreserveSig]
        int QueryRows(int count, uint flags, out IntPtr rows); // 19
    }

    /// <summary>A MAPI call that failed: which one, and its error number.</summary>
    internal sealed class MapiCallException : COMException
    {
        internal MapiCallException(string call, int result)
            : base(call + " answered 0x" + result.ToString("X8", CultureInfo.InvariantCulture), result)
        {
        }
    }

    /// <summary>
    /// The functions of Outlook's own MAPI library, loaded from the place Outlook writes in the registry. Not through Windows' own
    /// mapi32.dll: that hands the calls to whichever program is the default for mail, and shows a message box when that one is not
    /// Outlook or is built for other processors than this program. A library that does not load is an error number here.
    /// </summary>
    internal sealed class OutlookMapiLibrary
    {
        private const string RegisteredAt = @"SOFTWARE\Clients\Mail\Microsoft Outlook";
        private const uint WithItsOwnFolder = 0x8; // LOAD_WITH_ALTERED_SEARCH_PATH

        /// <summary>ERROR_BAD_EXE_FORMAT: a library for other processors than this program is built for.</summary>
        internal const int BadExeFormat = 193;

        private static readonly Lazy<OutlookMapiLibrary> Loaded = new Lazy<OutlookMapiLibrary>(() => new OutlookMapiLibrary(PlaceOf()));

        private OutlookMapiLibrary(string path)
        {
            IntPtr library = LoadLibraryExW(path, IntPtr.Zero, WithItsOwnFolder);
            if (library == IntPtr.Zero)
            {
                throw DoesNotLoad(Marshal.GetLastWin32Error());
            }

            Initialize = FunctionOf<InitializeCall>(library, "MAPIInitialize");
            LogonEx = FunctionOf<LogonExCall>(library, "MAPILogonEx");
            FreeBuffer = FunctionOf<FreeBufferCall>(library, "MAPIFreeBuffer");
        }

        /// <summary>One that only gives buffers back, for T1: nothing of Outlook is loaded.</summary>
        internal OutlookMapiLibrary(FreeBufferCall freeBuffer)
        {
            Initialize = _ => throw new NotSupportedException();
            LogonEx = (IntPtr _, string _, string? _, uint _, out IMapiSession? _) => throw new NotSupportedException();
            FreeBuffer = freeBuffer;
        }

        internal delegate int InitializeCall([In, MarshalAs(UnmanagedType.LPArray)] uint[] init);

        internal delegate int LogonExCall(
            IntPtr window, [MarshalAs(UnmanagedType.LPWStr)] string profile, [MarshalAs(UnmanagedType.LPWStr)] string? password, uint flags,
            out IMapiSession? session);

        internal delegate uint FreeBufferCall(IntPtr buffer);

        /// <summary>The library, loaded once and kept for as long as this program runs. Throws when Outlook has none that loads here.</summary>
        internal static OutlookMapiLibrary Default => Loaded.Value;

        internal InitializeCall Initialize { get; }

        internal LogonExCall LogonEx { get; }

        internal FreeBufferCall FreeBuffer { get; }

        /// <summary>Why the library does not load. Internal so T1 can ask it without one.</summary>
        internal static Exception DoesNotLoad(int error)
        {
            return error == BadExeFormat
                ? new InvalidOperationException(ComServerFolders.OutlookIs32Bit)
                : new Win32Exception(error, "Outlook's MAPI library does not load");
        }

        private static string PlaceOf()
        {
            return WindowsRegistry.Live.ReadMachine(RegisteredAt, "DllPathEx") as string is { Length: > 0 } path
                ? path
                : throw new InvalidOperationException("Outlook does not say where its MAPI library is");
        }

        private static T FunctionOf<T>(IntPtr library, string name)
            where T : Delegate
        {
            IntPtr at = GetProcAddress(library, name);
            return at == IntPtr.Zero
                ? throw new Win32Exception(Marshal.GetLastWin32Error(), "Outlook's MAPI library has no " + name)
                : Marshal.GetDelegateForFunctionPointer<T>(at);
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr LoadLibraryExW(string path, IntPtr reserved, uint flags);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, ExactSpelling = true, SetLastError = true, BestFitMapping = false, ThrowOnUnmappableChar = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr GetProcAddress(IntPtr library, string name);
    }

    /// <summary>
    /// From where a folder of a mailbox is read: the flag of OpenEntry for it, which is none, MAPI_NO_CACHE or MAPI_CACHE_ONLY
    /// (MAPIDefS.h).
    /// </summary>
    internal enum ReadFrom : uint
    {
        /// <summary>From where its mailbox was opened. A copy of a shared mailbox asks the server for a folder it does not hold.</summary>
        WhereTheMailboxIs = 0,

        /// <summary>From its server, past the copy on this PC.</summary>
        TheServer = 0x200,

        /// <summary>From the copy on this PC alone.</summary>
        TheCopyHere = 0x4000,
    }

    /// <summary>The rows of a MAPI table and the properties of a MAPI object as plain values.</summary>
    internal static class MapiRows
    {
        private const int RowsPerCall = 500;
        private const int ErrorType = 0x000A; // PT_ERROR

        /// <summary>GetProps of a store or a folder: a list of properties is what it takes, never none.</summary>
        internal delegate int GetPropsCall(uint[] tags, uint flags, out uint count, out IntPtr values);

        /// <summary>
        /// The folder with this id, for reading: <see cref="ReadFrom"/> has neither MAPI_MODIFY nor MAPI_BEST_ACCESS. Nothing in
        /// a mailbox is opened anywhere else. Null when the copy on this PC is asked for a folder it does not hold.
        /// </summary>
        internal static IMapiFolder? OpenToRead(IMapiStore store, byte[] id, ReadFrom from = ReadFrom.WhereTheMailboxIs)
        {
            int result = store.OpenEntry((uint)id.Length, id, IntPtr.Zero, (uint)from, out _, out object? folder);
            if (from == ReadFrom.TheCopyHere && result == SpecialFolders.MapiENotFound)
            {
                return null;
            }

            Check("OpenEntry", result);
            return (IMapiFolder)folder!;
        }

        /// <summary>The values of these properties, in their order; null for one the object does not have.</summary>
        internal static object?[] PropertiesOf(GetPropsCall ask, OutlookMapiLibrary mapi, params uint[] tags)
        {
            Check("GetProps", ask(Tags(tags), 0, out uint given, out IntPtr values));
            object?[] taken = new object?[tags.Length];
            try
            {
                for (int i = 0; values != IntPtr.Zero && i < taken.Length && i < given; i++)
                {
                    taken[i] = ValueAt(values, i);
                }
            }
            finally
            {
                Free(values, mapi);
            }

            return taken;
        }

        /// <summary>The value of one property, or that the object does not have it, or that it would not say.</summary>
        internal static PropertyRead PropertyOf(GetPropsCall ask, OutlookMapiLibrary mapi, uint tag)
        {
            int result = ask(Tags(new[] { tag }), 0, out uint given, out IntPtr values);
            if (result < 0 || values == IntPtr.Zero)
            {
                return result == SpecialFolders.MapiENotFound ? PropertyRead.Missing() : PropertyRead.Failure();
            }

            try
            {
                object? value = given == 0 ? null : ValueAt(values, 0);
                bool missing = given > 0 && (Marshal.ReadInt32(values) & 0xFFFF) == ErrorType && Marshal.ReadInt32(values + 8) == SpecialFolders.MapiENotFound;
                return value != null ? PropertyRead.Found(value) : missing ? PropertyRead.Missing() : PropertyRead.Failure();
            }
            finally
            {
                Free(values, mapi);
            }
        }

        /// <summary>The bytes of a buffer MAPI made, which is freed; null for none.</summary>
        internal static byte[]? TakeBytes(IntPtr buffer, uint length, OutlookMapiLibrary mapi)
        {
            if (buffer == IntPtr.Zero)
            {
                return null;
            }

            try
            {
                byte[] bytes = new byte[length];
                Marshal.Copy(buffer, bytes, 0, bytes.Length);
                return bytes;
            }
            finally
            {
                Free(buffer, mapi);
            }
        }

        /// <summary>Gives back what MAPI allocated. No session and no object frees it, so each reader does it also when a value does not read.</summary>
        private static void Free(IntPtr buffer, OutlookMapiLibrary mapi)
        {
            if (buffer != IntPtr.Zero)
            {
                _ = mapi.FreeBuffer(buffer);
            }
        }

        /// <summary>All rows, each with its values in the order of <paramref name="columns"/>; null for one a row does not have.</summary>
        internal static List<object?[]> Read(IMapiTable table, OutlookMapiLibrary mapi, params uint[] columns)
        {
            Check("SetColumns", table.SetColumns(Tags(columns), 0));
            List<object?[]> rows = new List<object?[]>();
            int before;
            do
            {
                before = rows.Count;
                Check("QueryRows", table.QueryRows(RowsPerCall, 0, out IntPtr set));
                Take(set, columns.Length, rows, mapi);
            }
            while (rows.Count > before);
            return rows;
        }

        /// <summary>SPropTagArray: how many, then the tags.</summary>
        private static uint[] Tags(uint[] tags) => new[] { (uint)tags.Length }.Concat(tags).ToArray();

        internal static void Check(string call, int result)
        {
            if (result < 0)
            {
                throw new MapiCallException(call, result);
            }
        }

        /// <summary>
        /// One SRowSet, freed: the number of rows, then for each a pad, the number of its values and a pointer to them, which is a
        /// buffer of its own.
        /// </summary>
        private static void Take(IntPtr set, int columns, List<object?[]> rows, OutlookMapiLibrary mapi)
        {
            if (set == IntPtr.Zero)
            {
                return;
            }

            int count = Marshal.ReadInt32(set);
            IntPtr RowAt(int r) => set + IntPtr.Size + (r * (8 + IntPtr.Size));
            try
            {
                for (int r = 0; r < count; r++)
                {
                    int given = Marshal.ReadInt32(RowAt(r) + 4);
                    IntPtr values = Marshal.ReadIntPtr(RowAt(r) + 8);
                    object?[] taken = new object?[columns];
                    for (int c = 0; c < columns && c < given; c++)
                    {
                        taken[c] = ValueAt(values, c);
                    }

                    rows.Add(taken);
                }
            }
            finally
            {
                for (int r = 0; r < count; r++)
                {
                    Free(Marshal.ReadIntPtr(RowAt(r) + 8), mapi);
                }

                Free(set, mapi);
            }
        }

        /// <summary>SPropValue: the tag, a pad, and a union that holds the value, or its length and a pointer to it.</summary>
        private static object? ValueAt(IntPtr values, int index)
        {
            IntPtr at = values + (index * (8 + (2 * IntPtr.Size)));
            int type = Marshal.ReadInt32(at) & 0xFFFF;
            at += 8;
            switch (type)
            {
                case 0x0003: // PT_LONG
                    return Marshal.ReadInt32(at);
                case 0x000B: // PT_BOOLEAN
                    return Marshal.ReadInt16(at) != 0;
                case 0x001F: // PT_UNICODE
                    return Marshal.PtrToStringUni(Marshal.ReadIntPtr(at));
                case 0x0102: // PT_BINARY
                    return BytesAt(at);
                case 0x1102: // PT_MV_BINARY: how many, and a pointer to as many of the former
                    IntPtr first = Marshal.ReadIntPtr(at + IntPtr.Size);
                    return Enumerable.Range(0, Marshal.ReadInt32(at)).Select(i => BytesAt(first + (i * 2 * IntPtr.Size))).ToArray();
                default: // PT_ERROR among them: the row has no such value.
                    return null;
            }
        }

        /// <summary>SBinary: the length, and a pointer to the bytes.</summary>
        private static byte[] BytesAt(IntPtr at)
        {
            byte[] bytes = new byte[Marshal.ReadInt32(at)];
            if (bytes.Length > 0)
            {
                Marshal.Copy(Marshal.ReadIntPtr(at + IntPtr.Size), bytes, 0, bytes.Length);
            }

            return bytes;
        }
    }
}
