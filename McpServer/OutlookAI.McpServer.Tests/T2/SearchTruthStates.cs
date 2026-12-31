// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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

        return WhenLetGo(stem + ".answer", TimeSpan.FromSeconds(10));
    }

    /// <summary>
    /// The text of a file that somebody may still hold: the helper moves its answer into place, and one reading in
    /// part A of the skipped mails met it in that moment. It is asked again until it opens, and refuses once the time is over.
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

/// <summary>
/// Reading after reading, one printed when it differs from the last: the service, the catalog, and folder by folder what
/// Outlook counts in the hub against what the index holds. It ends when the two agree - but for what already differed
/// when <see cref="Settle"/> was called - and says how long that took and how the catalog called itself meanwhile.
/// </summary>
internal sealed class StateWatch
{
    private readonly string _hub;
    private readonly string _scope;
    private readonly Action<string> _say;
    private Dictionary<string, int> _atRest = new(StringComparer.OrdinalIgnoreCase);
    private Dictionary<string, int>? _lastEven;

    public StateWatch(string hub, string scope, Action<string> say)
    {
        _hub = hub;
        _scope = scope;
        _say = say;
    }

    /// <summary>The scopes of other stores to count too, by name.</summary>
    public Dictionary<string, string> OtherScopes { get; } = new(StringComparer.Ordinal);

    /// <summary>What the index held of those stores at the last reading: name and mails of each.</summary>
    public string OtherCounts { get; private set; } = string.Empty;

    public int LastOutlook { get; private set; }

    public int LastIndex { get; private set; }

    /// <summary>True when every folder of the hub held as many mails in the index as in Outlook at the last reading.</summary>
    public bool Even { get; private set; }

    /// <summary>
    /// From Outlook's count changing to the counts agreeing, in the last watch; null when either did not happen. A change
    /// that Outlook had counted before the first reading is timed from that reading, so the true time is a little longer.
    /// </summary>
    public double? CaughtUpAfter { get; private set; }

    /// <summary>Takes what differs now, folder by folder, as the state of rest, and says it.</summary>
    public void Settle()
    {
        IReadOnlyDictionary<string, int> outlook = OutlookAsks.FolderCounts(_hub);
        IReadOnlyDictionary<string, int> index = Hub(IndexAsks.MailsPerFolder(_scope));
        _atRest = Differences(outlook, index);
        _lastEven = new Dictionary<string, int>(outlook, StringComparer.OrdinalIgnoreCase);
        LastOutlook = At(outlook, "/Inbox");
        LastIndex = At(index, "/Inbox");
        _say("at rest: " + outlook.Count + " folders and " + outlook.Values.Sum() + " items in Outlook, " + index.Values.Sum() + " in the index; "
            + (_atRest.Count == 0 ? "no folder differs" : "differing: " + Text(_atRest)));
    }

    /// <summary>Watches until <paramref name="done"/> says so - given the index's and Outlook's count of the Inbox - or the budget is spent; true when done.</summary>
    public bool Watch(string phase, TimeSpan budget, Func<int, int, CatalogReading, bool>? done = null, bool askCatalog = true, bool askIndex = true, int everyMs = 1000)
    {
        _say("== " + phase);
        var clock = Stopwatch.StartNew();
        string last = string.Empty;
        long lastPrinted = 0;
        int printed = 0;
        int samples = 0;
        int differedWhileIdle = 0;
        long idleSince = -1, longestIdle = 0, stillSince = 0, longestStill = 0, changedAt = -1, evenAt = -1;
        string stillKey = string.Empty, stillStatus = string.Empty;
        double worstQuery = 0;
        Dictionary<string, int>? first = _lastEven;
        while (true)
        {
            long started = clock.ElapsedMilliseconds;
            IReadOnlyDictionary<string, int> outlook = Outlook();
            CatalogReading catalog = CatalogAsks.Read(askCatalog);
            IReadOnlyDictionary<string, int>? index = askIndex ? Index(out string indexText, out int ms) : Skip(out indexText, out ms);
            long now = clock.ElapsedMilliseconds;
            worstQuery = Math.Max(worstQuery, ms);
            samples++;
            first ??= new Dictionary<string, int>(outlook, StringComparer.OrdinalIgnoreCase);
            Dictionary<string, int> differs = index == null ? new(StringComparer.OrdinalIgnoreCase) : Differences(outlook, index);
            Even = index != null && Differences(differs, _atRest).Count == 0;
            LastOutlook = At(outlook, "/Inbox");
            LastIndex = index == null ? -1 : At(index, "/Inbox");
            if (Differences(outlook, first).Count > 0)
            {
                changedAt = changedAt < 0 ? started : changedAt;
            }

            evenAt = !Even ? -1 : evenAt < 0 ? now : evenAt;
            _lastEven = Even ? new Dictionary<string, int>(outlook, StringComparer.OrdinalIgnoreCase) : _lastEven;

            // How long the catalog called itself idle, with nothing waiting, while the counts did not agree.
            if (index != null && !Even && catalog.Status == "IDLE" && catalog.Queue == "0/0/0")
            {
                differedWhileIdle++;
                idleSince = idleSince < 0 ? started : idleSince;
                longestIdle = Math.Max(longestIdle, now - idleSince);
            }
            else
            {
                idleSince = -1;
            }

            // How long nothing moved - neither a queue, nor the number of items, nor the address in work - while work waited.
            string moving = catalog.Queue + "|" + catalog.Items + "|" + catalog.Url;
            bool waiting = askCatalog && (catalog.Queue != "0/0/0" || catalog.Status is not ("IDLE" or "PAUSED"));
            if (moving != stillKey || !waiting)
            {
                stillKey = moving;
                stillSince = started;
            }
            else if (now - stillSince > longestStill)
            {
                longestStill = now - stillSince;
                stillStatus = catalog.Status + " " + catalog.Queue;
            }

            string text = indexText + (index == null ? string.Empty : Even ? "even" : "differs " + Text(Differences(differs, _atRest)));
            string key = catalog.Key + "|" + catalog.Items + "|" + text + "|" + LastOutlook;
            if (key != last && (printed < 40 || started - lastPrinted > 15_000) && printed < 200)
            {
                printed++;
                last = key;
                lastPrinted = started;
                _say("  +" + (started / 1000.0).ToString("0.0", CultureInfo.InvariantCulture) + " s | service " + catalog.Service + " | " + catalog.Status
                    + " paused " + catalog.Paused + " | to index " + catalog.Queue + " | items " + catalog.Items + " | Inbox: Outlook " + LastOutlook + ", index " + LastIndex
                    + " | " + text + " | asked in " + catalog.Ms + "+" + ms + " ms");
            }

            bool finished = done != null && done(LastIndex, LastOutlook, catalog);
            if (finished || clock.Elapsed >= budget)
            {
                CaughtUpAfter = changedAt >= 0 && evenAt >= changedAt ? (evenAt - changedAt) / 1000.0 : null;
                _say("  " + (done == null ? "watched" : finished ? "DONE" : "NOT DONE") + " after " + clock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture)
                    + " s, " + samples + " readings | Outlook's count changed at " + Seconds(changedAt) + ", the counts agreed from " + Seconds(evenAt)
                    + (CaughtUpAfter is double lag ? " = " + lag.ToString("0.0", CultureInfo.InvariantCulture) + " s later" : string.Empty)
                    + " | IDLE with nothing waiting while they differed: " + differedWhileIdle + " readings, at longest " + Seconds(longestIdle)
                    + " | nothing moved while work waited: at longest " + Seconds(longestStill) + (stillStatus.Length > 0 ? " (" + stillStatus + ")" : string.Empty)
                    + " | slowest count " + worstQuery + " ms");
                return finished;
            }

            int rest = everyMs - (int)(clock.ElapsedMilliseconds - started);
            if (rest > 0)
            {
                Thread.Sleep(rest);
            }
        }
    }

    /// <summary>Folder by folder, how many more <paramref name="a"/> holds than <paramref name="b"/>; a folder where they agree is left out. Pure.</summary>
    internal static Dictionary<string, int> Differences(IReadOnlyDictionary<string, int> a, IReadOnlyDictionary<string, int> b)
    {
        var differs = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (string folder in a.Keys.Concat(b.Keys).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            int by = At(a, folder) - At(b, folder);
            if (by != 0)
            {
                differs[folder] = by;
            }
        }

        return differs;
    }

    /// <summary>The index's folder paths without their first part, which names the store: <c>/store/Inbox</c> is <c>/Inbox</c>. Pure.</summary>
    internal static IReadOnlyDictionary<string, int> Hub(IReadOnlyDictionary<string, int> byPath)
    {
        var folders = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (KeyValuePair<string, int> one in byPath)
        {
            int cut = one.Key.Length > 1 ? one.Key.IndexOf('/', 1) : -1;
            folders[cut < 0 ? one.Key : one.Key[cut..]] = one.Value;
        }

        return folders;
    }

    private static int At(IReadOnlyDictionary<string, int> counts, string folder) => counts.TryGetValue(folder, out int n) ? n : 0;

    private static string Seconds(long ms) => ms < 0 ? "never" : (ms / 1000.0).ToString("0.0", CultureInfo.InvariantCulture) + " s";

    private static string Text(Dictionary<string, int> differs) =>
        string.Join(", ", differs.OrderBy(d => d.Key, StringComparer.Ordinal).Take(8).Select(d => d.Key + " " + d.Value.ToString("+0;-0", CultureInfo.InvariantCulture)));

    private IReadOnlyDictionary<string, int> Outlook()
    {
        try
        {
            return OutlookAsks.FolderCounts(_hub);
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
        {
            return new Dictionary<string, int> { ["/Outlook did not answer"] = 1 };
        }
    }

    private static IReadOnlyDictionary<string, int>? Skip(out string text, out int ms)
    {
        text = "index not asked";
        ms = 0;
        return null;
    }

    private IReadOnlyDictionary<string, int>? Index(out string text, out int ms)
    {
        var clock = Stopwatch.StartNew();
        try
        {
            IReadOnlyDictionary<string, int> folders = Hub(IndexAsks.MailsPerFolder(_scope));
            string others = OtherCounts = string.Concat(OtherScopes.Select(o => " " + o.Key + " " + IndexAsks.CountedByTheIndex(o.Value).Sum(f => f.Value)));
            text = others.Length == 0 ? string.Empty : "(mails of" + others + ") ";
            ms = (int)clock.ElapsedMilliseconds;
            return folders;
        }
        catch (Exception ex) when (ex is System.Data.Common.DbException or InvalidOperationException or COMException)
        {
            ms = (int)clock.ElapsedMilliseconds;
            text = "index ERROR " + CatalogAsks.Code(ex.HResult);
            return null;
        }
    }
}
