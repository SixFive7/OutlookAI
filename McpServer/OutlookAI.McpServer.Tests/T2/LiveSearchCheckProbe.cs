using System.Diagnostics;
using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// TEMPORARY (stream S2, question 260): which step of the check is slow on a machine that has not read the index yet,
/// whether ADODB keeps a time limit, and what one table of all folders costs against a walk over them.
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveSearchCheckProbe
{
    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSearchCheckProbe(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    public void Probe()
    {
        Assert.NotNull(_fixture);
        string root = IndexSearchService.CurrentUserMapiRoot();
        IndexSearchService index = IndexSearchService.CreateDefault(out string provider);
        _output.WriteLine(provider);
        IReadOnlyList<StoreScopeInfo> stores = Array.Empty<StoreScopeInfo>();
        Try("list of stores", () => (stores = index.ListStoreRoots(root, 60)).Count);
        Try("a word, everywhere", () => index.Search(new IndexQuery { Terms = new[] { "invoice" }, Top = 25 }, 60).Hits.Count);
        foreach (StoreScopeInfo store in stores.Take(3))
        {
            Try("count one store", () => index.CountItemsPerFolder(store.StorePrefix, MailService.FolderWalkAbsoluteCap, out _, 60).Sum(f => f.Items));
        }

        for (int i = 0; i < 3; i++)
        {
            Try("count everything", () => index.CountItemsPerFolder(root, MailService.FolderWalkAbsoluteCap, out _, 60).Sum(f => f.Items));
        }

        foreach ((IIndexClient client, string order) in new (IIndexClient, string)[]
        {
            (new AdodbIndexClient(), "System.Message.FromName"), (new OleDbIndexClient(), "System.DateModified"),
        })
        {
            string slow = "SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + root + "' ORDER BY " + order;
            Try(client.Provider + " sorted, 1 s", () => client.ExecuteRows(slow, 1, 1).Count);
            Try(client.Provider + " sorted, 60 s", () => client.ExecuteRows(slow, 1, 60).Count);
        }

        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);
        foreach (ComStoreDetail store in session.GetStoreDetails())
        {
            for (int i = 0; i < 3; i++)
            {
                Stopwatch clock = Stopwatch.StartNew();
                ComFolderCounts counts = session.CountFolders(store.StoreId, null, true, MailService.FolderWalkAbsoluteCap);
                double counted = clock.Elapsed.TotalMilliseconds;
                try
                {
                    (IReadOnlyList<(string Id, long? Items)> rows, double tableMs) = OnSta(() => FolderTable(store.StoreId));
                    bool same = rows.OrderBy(r => r.Id, StringComparer.Ordinal)
                        .SequenceEqual(counts.Folders.Select(f => (f.EntryId!, f.Items)).OrderBy(f => f.Item1, StringComparer.Ordinal));
                    _output.WriteLine($"walk {counts.Folders.Count} folders {counted:F0} ms; one table {rows.Count} folders {tableMs:F1} ms, same {same}");
                }
                catch (Exception ex)
                {
                    _output.WriteLine($"walk {counts.Folders.Count} folders {counted:F0} ms; one table: {ex}");
                }
            }
        }
    }

    private void Try(string what, Func<long> ask)
    {
        Stopwatch clock = Stopwatch.StartNew();
        try
        {
            long answer = ask();
            _output.WriteLine($"{what}: {answer}, {clock.ElapsedMilliseconds} ms");
        }
        catch (Exception ex)
        {
            _output.WriteLine($"{what}: {clock.ElapsedMilliseconds} ms {ex.GetType().Name} 0x{ex.HResult:X8} {ex.Message}");
        }
    }

    private static T OnSta<T>(Func<T> work)
    {
        T result = default!;
        Exception? failure = null;
        Thread thread = new(() =>
        {
            try
            {
                result = work();
            }
            catch (Exception ex)
            {
                failure = ex;
            }
        })
        {
            IsBackground = true,
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        if (!thread.Join(TimeSpan.FromSeconds(60)))
        {
            throw new TimeoutException("no answer in 60 s");
        }

        return failure == null ? result : throw failure;
    }

    /// <summary>All folders of a store with their number of items, read from one MAPI table through the folder Outlook hands over.</summary>
    private static (IReadOnlyList<(string Id, long? Items)> Rows, double Ms) FolderTable(string storeId)
    {
        Marshal.ThrowExceptionForHR(MAPIInitialize(IntPtr.Zero));
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Outlook.Application", throwOnError: true)!)!;
        dynamic session = app.GetNamespace("MAPI");
        dynamic store = session.GetStoreFromID(storeId);
        dynamic top = store.GetRootFolder();
        Stopwatch clock = Stopwatch.StartNew();
        IMapiFolder folder = (IMapiFolder)(object)top.MAPIOBJECT;
        Marshal.ThrowExceptionForHR(folder.GetHierarchyTable(0x1u | 0x80000000u, out IMapiTable table)); // CONVENIENT_DEPTH, MAPI_UNICODE
        int[] columns = { 2, 0x0FFF0102, 0x36020003 };
        IntPtr tags = Marshal.AllocHGlobal(columns.Length * 4);
        List<(string, long?)> rows = new();
        try
        {
            Marshal.Copy(columns, 0, tags, columns.Length);
            Marshal.ThrowExceptionForHR(table.SetColumns(tags, 0));
            while (true)
            {
                Marshal.ThrowExceptionForHR(table.QueryRows(500, 0, out IntPtr set));
                int count = Marshal.ReadInt32(set);
                for (int r = 0; r < count; r++)
                {
                    // SRow: pad, number of values, pointer to the values; SPropValue: tag, pad, a union of two pointers.
                    IntPtr row = set + IntPtr.Size + r * (8 + IntPtr.Size);
                    IntPtr values = Marshal.ReadIntPtr(row + 8);
                    int size = 8 + 2 * IntPtr.Size;
                    byte[] id = new byte[Marshal.ReadInt32(values + 8)];
                    Marshal.Copy(Marshal.ReadIntPtr(values + 8 + IntPtr.Size), id, 0, id.Length);
                    long? items = Marshal.ReadInt32(values + size) == 0x36020003 ? Marshal.ReadInt32(values + size + 8) : null;
                    rows.Add((Convert.ToHexString(id), items));
                    _ = MAPIFreeBuffer(values);
                }

                _ = MAPIFreeBuffer(set);
                if (count == 0)
                {
                    break;
                }
            }
        }
        finally
        {
            Marshal.FreeHGlobal(tags);
            Marshal.ReleaseComObject(table);
            Marshal.ReleaseComObject(folder);
        }

        double ms = clock.Elapsed.TotalMilliseconds;
        Marshal.ReleaseComObject((object)top);
        Marshal.ReleaseComObject((object)store);
        Marshal.ReleaseComObject((object)session);
        Marshal.ReleaseComObject((object)app);
        return (rows, ms);
    }

    [DllImport("mapi32.dll")]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern int MAPIInitialize(IntPtr init);

    [DllImport("mapi32.dll")]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern uint MAPIFreeBuffer(IntPtr buffer);

    [ComImport]
    [Guid("0002030C-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IMapiFolder
    {
        void GetLastError();

        void SaveChanges();

        void GetProps();

        void GetPropList();

        void OpenProperty();

        void SetProps();

        void DeleteProps();

        void CopyTo();

        void CopyProps();

        void GetNamesFromIDs();

        void GetIDsFromNames();

        void GetContentsTable();

        [PreserveSig]
        int GetHierarchyTable(uint flags, out IMapiTable table);
    }

    [ComImport]
    [Guid("00020301-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IMapiTable
    {
        void GetLastError();

        void Advise();

        void Unadvise();

        void GetStatus();

        [PreserveSig]
        int SetColumns(IntPtr tags, uint flags);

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
}
