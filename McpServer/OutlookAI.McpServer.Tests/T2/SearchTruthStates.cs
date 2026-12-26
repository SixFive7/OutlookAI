using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Testbed.SearchScope;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What Windows Search says about itself at one moment, asked without administrator rights. A call that failed is its code.</summary>
internal sealed record CatalogReading(string Service, string Status, string Paused, string Queue, string Items, string Url, int Ms)
{
    public string Key => Service + "|" + Status + "|" + Paused + "|" + Queue + "|" + (Url.Length > 0 ? "busy" : string.Empty);
}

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
        var clock = Stopwatch.StartNew();
        string service = ServiceState();
        if (!askCatalog)
        {
            return new CatalogReading(service, "-", "-", "-", "-", string.Empty, (int)clock.ElapsedMilliseconds);
        }

        string status = string.Empty, paused = string.Empty, queue = string.Empty, items = string.Empty, url = string.Empty;
        try
        {
            With(catalog =>
            {
                int hr = catalog.GetCatalogStatus(out int s, out int p);
                status = hr < 0 ? Code(hr) : (s >= 0 && s < StatusNames.Length ? StatusNames[s] : s.ToString(CultureInfo.InvariantCulture));
                paused = hr < 0 ? "-" : p.ToString(CultureInfo.InvariantCulture);
                hr = catalog.NumberOfItemsToIndex(out int incremental, out int notifications, out int high);
                queue = hr < 0 ? Code(hr) : incremental + "/" + notifications + "/" + high;
                hr = catalog.NumberOfItems(out int n);
                items = hr < 0 ? Code(hr) : n.ToString(CultureInfo.InvariantCulture);
                hr = catalog.URLBeingIndexed(out string u);
                url = hr < 0 ? Code(hr) : (u ?? string.Empty);
                return 0;
            });
        }
        catch (Exception ex) when (ex is COMException or InvalidCastException or UnauthorizedAccessException or InvalidOperationException)
        {
            status = "manager " + Code(ex.HResult);
        }

        return new CatalogReading(service, status, paused, queue, items, url, (int)clock.ElapsedMilliseconds);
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

    /// <summary>What the catalog calls the state of one address, or its error.</summary>
    public static string UrlState(string url) => With(c =>
    {
        int hr = c.GetURLIndexingState(url, out uint state);
        return hr < 0 ? Code(hr) : (hr == 0 ? string.Empty : Code(hr) + " ") + "0x" + state.ToString("X", CultureInfo.InvariantCulture);
    });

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

    /// <summary>Whether this process, as it runs, may stop the service: the service manager's own answer.</summary>
    public static string MayStopService()
    {
        IntPtr manager = OpenSCManager(null, null, 0x0001);
        IntPtr service = OpenService(manager, "WSearch", 0x0020);
        string answer = service == IntPtr.Zero ? "refused, error " + Marshal.GetLastWin32Error() : "granted";
        CloseServiceHandle(service);
        CloseServiceHandle(manager);
        return answer;
    }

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

        return File.ReadAllText(stem + ".answer");
    }
}

/// <summary>
/// One line a second, printed when it differs from the last: the service, the catalog, the index's count of the hub's
/// Inbox and what Outlook counts there.
/// </summary>
internal sealed class StateWatch
{
    private readonly string _hub;
    private readonly string _scope;
    private readonly Action<string> _say;

    public StateWatch(string hub, string scope, Action<string> say)
    {
        _hub = hub;
        _scope = scope;
        _say = say;
    }

    /// <summary>The scopes of other stores to count too, by name.</summary>
    public Dictionary<string, string> OtherScopes { get; } = new(StringComparer.Ordinal);

    public int LastOutlook { get; private set; }

    public int LastIndex { get; private set; }

    /// <summary>Watches until <paramref name="done"/> says so - given the index's and Outlook's count - or the budget is spent; true when done.</summary>
    public bool Watch(string phase, TimeSpan budget, Func<int, int, CatalogReading, bool>? done = null, bool askCatalog = true, bool askIndex = true, int everyMs = 1000)
    {
        _say("Q3 == " + phase);
        var clock = Stopwatch.StartNew();
        string last = string.Empty;
        int printed = 0;
        int samples = 0;
        int differedWhileIdle = 0;
        double worstQuery = 0;
        while (true)
        {
            long started = clock.ElapsedMilliseconds;
            int outlook = Outlook();
            CatalogReading catalog = CatalogAsks.Read(askCatalog);
            string index = askIndex ? Index(out int inbox, out int ms) : Skip(out inbox, out ms);
            worstQuery = Math.Max(worstQuery, ms);
            samples++;
            LastOutlook = outlook;
            LastIndex = inbox;
            if (catalog.Status == "IDLE" && catalog.Queue == "0/0/0" && inbox != outlook)
            {
                differedWhileIdle++;
            }

            string key = catalog.Key + "|" + index + "|" + outlook;
            if (key != last && printed < 90)
            {
                printed++;
                last = key;
                string url = catalog.Url.Length > 70 ? "..." + catalog.Url[^70..] : catalog.Url;
                _say("Q3   +" + (started / 1000.0).ToString("0.0", CultureInfo.InvariantCulture) + " s | service " + catalog.Service + " | " + catalog.Status
                    + " paused " + catalog.Paused + " | to index " + catalog.Queue + " | items " + catalog.Items + " | Inbox: index " + index + ", Outlook " + outlook
                    + " | asked in " + catalog.Ms + "+" + ms + " ms" + (url.Length == 0 ? string.Empty : " | at " + url));
            }

            bool finished = done != null && done(inbox, outlook, catalog);
            if (finished || clock.Elapsed >= budget)
            {
                _say("Q3   " + (done == null ? "watched" : finished ? "DONE" : "NOT DONE") + " after " + clock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture)
                    + " s, " + samples + " readings; IDLE with an empty queue while the counts differed: " + differedWhileIdle + "; slowest count " + worstQuery + " ms");
                return finished;
            }

            int rest = everyMs - (int)(clock.ElapsedMilliseconds - started);
            if (rest > 0)
            {
                Thread.Sleep(rest);
            }
        }
    }

    private int Outlook()
    {
        try
        {
            return OutlookAsks.FolderCounts(_hub).TryGetValue("/Inbox", out int n) ? n : -1;
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
        {
            return -2;
        }
    }

    private static string Skip(out int inbox, out int ms)
    {
        inbox = -1;
        ms = 0;
        return "not asked";
    }

    private string Index(out int inbox, out int ms)
    {
        var clock = Stopwatch.StartNew();
        inbox = -1;
        try
        {
            IReadOnlyDictionary<string, int> folders = IndexAsks.MailsPerFolder(_scope);
            inbox = folders.Where(f => f.Key.EndsWith("/Inbox", StringComparison.OrdinalIgnoreCase)).Sum(f => f.Value);
            string others = string.Concat(OtherScopes.Select(o => " " + o.Key + " " + IndexAsks.MailsPerFolder(o.Value).Sum(f => f.Value)));
            ms = (int)clock.ElapsedMilliseconds;
            return inbox.ToString(CultureInfo.InvariantCulture) + (others.Length == 0 ? string.Empty : " (mails of" + others + ")");
        }
        catch (Exception ex) when (ex is System.Data.Common.DbException or InvalidOperationException or COMException)
        {
            ms = (int)clock.ElapsedMilliseconds;
            return "ERROR " + CatalogAsks.Code(ex.HResult);
        }
    }
}
