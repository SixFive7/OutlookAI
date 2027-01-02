// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Testbed.SearchScope;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What Windows Search says about itself at one moment, asked without administrator rights. A call that failed is its code.</summary>
internal sealed record CatalogReading(string Service, string Status, string Queue, string Items);

/// <summary>
/// The catalog's own readings (<c>ISearchCatalogManager</c>, through the interop <c>Testbed/guest/SearchCrawlScope.cs</c>
/// declares) and the change sink an indexed store tells Windows Search about its mails through.
/// </summary>
internal static class CatalogAsks
{
    private static readonly string[] StatusNames =
    {
        "IDLE", "PAUSED", "RECOVERING", "FULL_CRAWL", "INCREMENTAL_CRAWL", "PROCESSING_NOTIFICATIONS", "SHUTTING_DOWN",
    };

    /// <summary>Service first, by the service manager, so that asking the catalog - which starts a stopped service - is seen to.</summary>
    public static CatalogReading Read(bool askCatalog = true)
    {
        string service = ServiceState();
        if (!askCatalog)
        {
            return new CatalogReading(service, "-", "-", "-");
        }

        string status = string.Empty, queue = string.Empty, items = string.Empty;
        try
        {
            With(catalog =>
            {
                int hr = catalog.GetCatalogStatus(out int s, out _);
                status = hr < 0 ? Code(hr) : (s >= 0 && s < StatusNames.Length ? StatusNames[s] : s.ToString(CultureInfo.InvariantCulture));
                hr = catalog.NumberOfItemsToIndex(out int incremental, out int notifications, out int high);
                queue = hr < 0 ? Code(hr) : incremental + "/" + notifications + "/" + high;
                hr = catalog.NumberOfItems(out int n);
                items = hr < 0 ? Code(hr) : n.ToString(CultureInfo.InvariantCulture);
                return 0;
            });
        }
        catch (Exception ex) when (ex is COMException or InvalidCastException or UnauthorizedAccessException or InvalidOperationException)
        {
            status = "manager " + Code(ex.HResult);
        }

        return new CatalogReading(service, status, queue, items);
    }

    public static T With<T>(Func<ISearchCatalogManager, T> work)
    {
        object? manager = null;
        ISearchCatalogManager? catalog = null;
        try
        {
            manager = Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid(SearchApiGuids.CLSID_CSearchManager), true)!);
            int hr = ((ISearchManager)manager!).GetCatalog(CrawlScope.CatalogName, out catalog);
            Marshal.ThrowExceptionForHR(hr);
            return work(catalog);
        }
        finally
        {
            ComObjects.Release(catalog);
            ComObjects.Release(manager);
        }
    }

    /// <summary>Tells the indexer one address changed, as Outlook does. <paramref name="change"/>: 0 added, 1 deleted, 2 modified (SearchAPI.h:3233-3235).</summary>
    public static string Notify(int change, string url) => With(c =>
    {
        int hr = c.GetPersistentItemsChangedSink(out IntPtr raw);
        if (hr < 0)
        {
            return "GetPersistentItemsChangedSink " + Code(hr);
        }

        object? sink = null;
        try
        {
            sink = Marshal.GetObjectForIUnknown(raw);
            var entries = new[] { new PersistentChange { Change = change, Url = url, OldUrl = null, Priority = 1 } };
            var codes = new int[1];
            hr = ((ISearchPersistentItemsChangedSink)sink).OnItemsChanged(1, entries, codes);
            return "OnItemsChanged " + Code(hr) + ", item " + Code(codes[0]);
        }
        finally
        {
            Marshal.Release(raw);
            ComObjects.Release(sink);
        }
    });

    public static string Code(int hr) => "0x" + hr.ToString("X8", CultureInfo.InvariantCulture);

    private static string ServiceState()
    {
        IntPtr manager = OpenSCManager(null, null, 0x0001);
        IntPtr service = OpenService(manager, "WSearch", 0x0004);
        try
        {
            if (service == IntPtr.Zero || !QueryServiceStatus(service, out ServiceStatus status))
            {
                return "service error " + Marshal.GetLastWin32Error();
            }

            return status.CurrentState switch
            {
                1 => "stopped", 2 => "starting", 3 => "stopping", 4 => "running", 5 => "continuing", 6 => "pausing", 7 => "paused",
                _ => status.CurrentState.ToString(CultureInfo.InvariantCulture),
            };
        }
        finally
        {
            CloseServiceHandle(service);
            CloseServiceHandle(manager);
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ServiceStatus
    {
        public int ServiceType;
        public int CurrentState;
        public int ControlsAccepted;
        public int Win32ExitCode;
        public int ServiceSpecificExitCode;
        public int CheckPoint;
        public int WaitHint;
    }

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr OpenSCManager(string? machine, string? database, uint access);

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr OpenService(IntPtr manager, string name, uint access);

    [DllImport("advapi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool QueryServiceStatus(IntPtr service, out ServiceStatus status);

    [DllImport("advapi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CloseServiceHandle(IntPtr handle);

    /// <summary>SearchAPI.h:3381-3387 SEARCH_ITEM_PERSISTENT_CHANGE.</summary>
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct PersistentChange
    {
        public int Change;
        [MarshalAs(UnmanagedType.LPWStr)] public string Url;
        [MarshalAs(UnmanagedType.LPWStr)] public string? OldUrl;
        public int Priority;
    }

    /// <summary>SearchAPI.h:3394-3409, IID line 3394.</summary>
    [ComImport]
    [Guid("A2FFDF9B-4758-4F84-B729-DF81A1A0612F")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ISearchPersistentItemsChangedSink
    {
        [PreserveSig] int StartedMonitoringScope([MarshalAs(UnmanagedType.LPWStr)] string url);
        [PreserveSig] int StoppedMonitoringScope([MarshalAs(UnmanagedType.LPWStr)] string url);
        [PreserveSig] int OnItemsChanged(uint count, [In, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] PersistentChange[] changes,
            [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] int[] codes);
    }
}

/// <summary>Asks the guest's elevated helper (Testbed/guest/Serve-SearchServiceRequests.ps1) for one thing, by file.</summary>
internal static class SearchServiceRequests
{
    public const string Folder = @"C:\OutlookAI-Q5\search-requests";

    private static int _next;

    public static bool Served => File.Exists(Path.Combine(Folder, "serving"));

    public static string Ask(string verb, int timeoutSeconds = 300)
    {
        if (!Served)
        {
            return "NOT SERVED: the run was not given -SearchServiceRequests";
        }

        string stem = Path.Combine(Folder, Interlocked.Increment(ref _next).ToString("000", CultureInfo.InvariantCulture) + "-" + verb);
        File.WriteAllText(stem + ".tmp", verb);
        File.Move(stem + ".tmp", stem + ".request");
        var clock = Stopwatch.StartNew();
        while (!File.Exists(stem + ".answer"))
        {
            if (clock.Elapsed.TotalSeconds > timeoutSeconds)
            {
                return "NO ANSWER in " + timeoutSeconds + " s";
            }

            Thread.Sleep(100);
        }

        return WhenLetGo(stem + ".answer", TimeSpan.FromSeconds(10));
    }

    /// <summary>
    /// The text of a file that somebody may still hold: the helper moves its answer into place, and a reading can meet it in that
    /// moment. It is asked again until it opens, and refuses once the time is over.
    /// </summary>
    internal static string WhenLetGo(string path, TimeSpan patience)
    {
        var clock = Stopwatch.StartNew();
        while (true)
        {
            try
            {
                return File.ReadAllText(path);
            }
            catch (IOException) when (clock.Elapsed < patience)
            {
                Thread.Sleep(50);
            }
        }
    }
}
