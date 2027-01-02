// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net.NetworkInformation;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    /// <summary>
    /// Looks for a newer release on GitHub while Outlook runs, downloads its installer, and has it run once Outlook is closed.
    /// </summary>
    internal static class UpdateService
    {
        private const string GitHubOwner = "SixFive7";
        private const string GitHubRepo = "OutlookAI";

        private static readonly TimeSpan PollInterval = UpdatePollSchedule.BaseInterval;

        private static readonly TimeSpan ApiTimeout = TimeSpan.FromMinutes(5);

        /// <summary>
        /// The largest installer the updater takes. <c>Tools/Publish-Release.ps1</c> refuses to release a larger one, which no
        /// installed copy would take, and <c>Tools/Checks/check-pinned-constants.ps1</c> holds the two to the same number.
        /// </summary>
        private const long MaxDownloadBytes = 50L * 1024 * 1024; // 50 MB

        /// <summary>The slowest transfer worth waiting for, from which <see cref="DownloadTimeout"/> follows.</summary>
        private const long MinDownloadBytesPerSecond = 64 * 1024; // 64 KB/s

        /// <summary>Long enough for the largest installer at the slowest transfer.</summary>
        private static readonly TimeSpan DownloadTimeout =
            TimeSpan.FromSeconds(MaxDownloadBytes / MinDownloadBytesPerSecond);

        private const string StatusUpToDate = "up to date";
        private const string StatusDeveloperBuild = "developer build";
        private const string StatusChecking = "checking…";

        /// <summary>
        /// What a person does about an AI chat that is open during an update: setup ends the mail servers, and whether one starts
        /// again is the app's own doing.
        /// </summary>
        internal const string OpenChats = "If an AI chat is open during an update: Claude Code in VS Code goes on by itself.\n"
            + "With Claude Code in a terminal, type /mcp reconnect outlookai; in Codex, start a new chat.";

        private static readonly HttpClient _httpClient = CreateHttpClient();

        /// <summary>
        /// What "checked 4m ago" is measured with. The PC's own clock can move while Outlook runs, for summer time or because somebody
        /// sets it.
        /// </summary>
        private static readonly Stopwatch _sinceStart = Stopwatch.StartNew();

        /// <summary>No check has completed yet.</summary>
        private const long NeverChecked = -1;

        /// <summary>
        /// When the last check completed, by <see cref="_sinceStart"/>. Through <see cref="Interlocked"/>, because 32-bit Outlook reads
        /// a long in two halves.
        /// </summary>
        private static long _checkedAtMs = NeverChecked;

        private static volatile string _etag;
        private static Timer _timer;
        private static Process _updateProcess;
        private static int _checking;

        /// <summary>
        /// How many checks in a row did not reach GitHub, which is what the poll slows down for (<see cref="UpdatePollSchedule"/>). A
        /// release without an installer, or with one that is refused, does not count: GitHub answered, and the next release puts it
        /// right.
        /// </summary>
        private static int _consecutiveFailures;

        /// <summary>Whether <see cref="Start"/> hooked <see cref="NetworkChange"/>, which fails where Windows' network service is off.</summary>
        private static bool _networkHooked;

        private static volatile string _lastChecked;
        private static volatile string _lastError;
        private static volatile string _status;

        /// <summary>When the last check completed, by the PC's clock. How long ago that is comes from <see cref="_sinceStart"/>.</summary>
        public static DateTime? LastChecked
        {
            get { var s = _lastChecked; return s == null ? (DateTime?)null : DateTime.ParseExact(s, "o", CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind); }
            private set
            {
                var text = value?.ToString("o");
                if (_lastChecked == text)
                    return;
                _lastChecked = text;
                RaiseStateChanged();
            }
        }
        public static string LastError
        {
            get { return _lastError; }
            private set
            {
                if (_lastError == value)
                    return;
                _lastError = value;
                RaiseStateChanged();
            }
        }
        public static string Status
        {
            get { return _status; }
            private set
            {
                if (_status == value)
                    return;
                _status = value;
                RaiseStateChanged();
            }
        }

        /// <summary>Notes that a check has just completed.</summary>
        private static void MarkChecked()
        {
            Interlocked.Exchange(ref _checkedAtMs, _sinceStart.ElapsedMilliseconds);
            // Last, because its setter tells the indicators.
            LastChecked = DateTime.Now;
        }

        /// <summary>Whether a check runs now, the poll's or one the person asked for.</summary>
        public static bool IsChecking
        {
            get { return Volatile.Read(ref _checking) != 0; }
        }

        /// <summary>
        /// Raised when something a version indicator shows has changed: <see cref="Status"/>, <see cref="LastError"/>,
        /// <see cref="LastChecked"/> or <see cref="IsChecking"/>. That time goes by is not announced; <see cref="VersionLineTickMs"/>
        /// is for that.
        /// <para>
        /// It comes on any thread, so a window has to get to its own before it touches a control. It is static, so whoever listens
        /// has to stop when it goes: a pane that does not is kept, with the window behind it, until Outlook closes.
        /// </para>
        /// </summary>
        public static event EventHandler StateChanged;

        /// <summary>
        /// Each subscriber on its own: one that throws must not keep the others from hearing, and on the poll's thread it would end
        /// Outlook.
        /// </summary>
        private static void RaiseStateChanged()
        {
            var handler = StateChanged;
            if (handler == null)
                return;
            foreach (EventHandler subscriber in handler.GetInvocationList())
            {
                try { subscriber(null, EventArgs.Empty); }
                catch (Exception ex) { Debug.WriteLine("UpdateService.StateChanged: " + ex.Message); }
            }
        }

        /// <summary>Takes the turn to check and tells the indicators; false while another check runs.</summary>
        private static bool TryClaimCheck()
        {
            if (Interlocked.CompareExchange(ref _checking, 1, 0) != 0)
                return false;
            RaiseStateChanged();
            return true;
        }

        /// <summary>Gives the turn back and tells the indicators.</summary>
        private static void ReleaseCheck()
        {
            if (Interlocked.Exchange(ref _checking, 0) != 0)
                RaiseStateChanged();
        }

        /// <summary>How often OutlookAI looks for an update, for every sentence that says so.</summary>
        public static string PollIntervalDescription
        {
            get { return DescribeInterval(PollInterval); }
        }

        /// <summary>How often an indicator reads <see cref="VersionLine"/> again only because time goes by. That line counts in minutes.</summary>
        public const int VersionLineTickMs = 30000;

        private static string DescribeInterval(TimeSpan span)
        {
            int minutes = (int)Math.Round(span.TotalMinutes);
            if (minutes >= 1)
                return minutes == 1 ? "1 minute" : minutes + " minutes";
            int seconds = (int)Math.Round(span.TotalSeconds);
            return seconds == 1 ? "1 second" : seconds + " seconds";
        }

        /// <summary>The line the pane and OutlookAI Settings both show: "v3.1.0.325 - checked 4m ago", or what the updater is busy with.</summary>
        public static string VersionLine()
        {
            var version = "v" + Assembly.GetExecutingAssembly().GetName().Version;
            var state = DescribeState();
            return state != null ? version + " - " + state : version;
        }

        /// <summary>
        /// What the updater does, or how long ago it last reached GitHub. Null when the first check failed, which the error line says.
        /// </summary>
        private static string DescribeState()
        {
            var error = LastError;
            var status = Status;

            // An update being downloaded or waiting to install outranks everything below.
            if (status != null && status != StatusUpToDate)
                return status;
            if (IsChecking)
                return StatusChecking;
            var checkedAtMs = Interlocked.Read(ref _checkedAtMs);
            if (checkedAtMs == NeverChecked)
                return error != null ? null : StatusChecking;

            var ago = TimeSpan.FromMilliseconds(_sinceStart.ElapsedMilliseconds - checkedAtMs);
            if (ago.TotalSeconds < 60)
                return "checked just now";
            if (ago.TotalMinutes < 60)
                return $"checked {(int)ago.TotalMinutes}m ago";
            if (ago.TotalHours < 24)
                return $"checked {(int)ago.TotalHours}h ago";
            return $"checked {(int)ago.TotalDays}d ago";
        }

        [System.Diagnostics.CodeAnalysis.SuppressMessage("Security", "CA5386:Avoid hardcoding SecurityProtocolType value",
            Justification = "In the VSTO host the runtime starts on its legacy list (Ssl3, Tls), which GitHub refuses, and there it rejects SystemDefault outright; adding TLS 1.2 is the only setting measured to reach GitHub. The installer that comes down is Authenticode-verified and signer-pinned whatever the transport.")]
        private static HttpClient CreateHttpClient()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var client = new HttpClient();
            client.DefaultRequestHeaders.Add("User-Agent", "OutlookAI-Updater");
            // Every request has a deadline of its own: this timeout does not cover a body that is read after the headers came.
            client.Timeout = Timeout.InfiniteTimeSpan;
            return client;
        }

        /// <summary>
        /// Starts polling; the first check waits until Outlook has had time to start. The timer fires once, and every path out of
        /// <see cref="RunCheckAsync"/> arms it again, because the interval grows while GitHub cannot be reached
        /// (<see cref="UpdatePollSchedule.DelayAfter"/>). A path that does not would end the updater for the session, without a sign.
        /// </summary>
        public static void Start()
        {
            _timer = new Timer(_ => _ = RunCheckAsync(), null,
                UpdatePollSchedule.SettleDelay, Timeout.InfiniteTimeSpan);
            HookNetworkAvailability();
        }

        public static void Stop()
        {
            UnhookNetworkAvailability();
            _timer?.Dispose();
            _timer = null;
        }

        /// <summary>Arms the timer for the next check. There may be none: never started, or stopped meanwhile.</summary>
        private static void Reschedule()
        {
            var timer = _timer;
            if (timer == null)
                return;
            var delay = UpdatePollSchedule.DelayAfter(Volatile.Read(ref _consecutiveFailures));
            try { timer.Change(delay, Timeout.InfiniteTimeSpan); }
            catch (ObjectDisposedException) { }
        }

        /// <summary>Counts a check that did not reach GitHub, and arms the timer again.</summary>
        private static void RecordCheckOutcome(bool reachedServer)
        {
            if (reachedServer)
                Interlocked.Exchange(ref _consecutiveFailures, 0);
            else
                Interlocked.Increment(ref _consecutiveFailures);
            Reschedule();
        }

        /// <summary>
        /// Has a PC that gets its network back check soon, where the grown interval can be two hours. Subscribing throws where Windows'
        /// network service is off; the poll goes on without it.
        /// </summary>
        private static void HookNetworkAvailability()
        {
            if (_networkHooked)
                return;
            try
            {
                NetworkChange.NetworkAvailabilityChanged += OnNetworkAvailabilityChanged;
                _networkHooked = true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("UpdateService: network availability hook unavailable: " + ex.Message);
            }
        }

        private static void UnhookNetworkAvailability()
        {
            if (!_networkHooked)
                return;
            try { NetworkChange.NetworkAvailabilityChanged -= OnNetworkAvailabilityChanged; }
            catch (Exception ex) { Debug.WriteLine("UpdateService: network unhook failed: " + ex.Message); }
            _networkHooked = false;
        }

        private static void OnNetworkAvailabilityChanged(object sender, NetworkAvailabilityEventArgs e)
        {
            // Only the network coming back matters here.
            if (!e.IsAvailable)
                return;

            Interlocked.Exchange(ref _consecutiveFailures, 0);
            var timer = _timer;
            if (timer == null)
                return;
            try { timer.Change(UpdatePollSchedule.SettleDelay, Timeout.InfiniteTimeSpan); }
            catch (ObjectDisposedException) { }
        }

        /// <summary>Checks now instead of at the poll's next turn, and is done when that check is. Does nothing while one runs.</summary>
        public static Task CheckNowAsync()
        {
            return RunCheckAsync();
        }

        /// <summary>
        /// Takes the turn on the calling thread, so that a window that paints when this returns shows that a check runs. The check
        /// itself runs on a worker thread: started on the UI thread, every step of the download would come back to it.
        /// </summary>
        private static Task RunCheckAsync()
        {
            // A build that is no release has version 99.99.99.0 and never updates itself. Before the turn is taken, because this path
            // does not give it back.
            if (Assembly.GetExecutingAssembly().GetName().Version.Major == 99)
            {
                Status = StatusDeveloperBuild;
                Reschedule();
                return Task.CompletedTask;
            }

            if (!TryClaimCheck())
            {
                // The check that runs arms the timer too, for the same time.
                Reschedule();
                return Task.CompletedTask;
            }

            try
            {
                return Task.Run((Func<Task>)CheckForUpdateAsync);
            }
            catch (Exception ex)
            {
                // It could not even be queued. With the turn kept, nothing would check again this session.
                ReleaseCheck();
                LastError = ex.Message;
                Reschedule();
                return Task.CompletedTask;
            }
        }

        // RunCheckAsync takes the turn and this gives it back, so never call it directly.
        private static async Task CheckForUpdateAsync()
        {
            string tempPath = null;
            bool installerHandedOff = false;
            // GitHub answered: whatever fails after that does not slow the poll down.
            bool reachedServer = false;
            try
            {
                var apiUrl = $"https://api.github.com/repos/{GitHubOwner}/{GitHubRepo}/releases/latest";
                Dictionary<string, object> release;
                string newEtag = null;
                using (var request = new HttpRequestMessage(HttpMethod.Get, apiUrl))
                using (var apiCts = new CancellationTokenSource(ApiTimeout))
                {
                    if (_etag != null)
                        request.Headers.IfNoneMatch.Add(new EntityTagHeaderValue(_etag));

                    // This reads the whole body too, so ApiTimeout covers it.
                    using (var response = await _httpClient.SendAsync(request, apiCts.Token))
                    {
                        if (response.StatusCode == HttpStatusCode.NotModified)
                        {
                            reachedServer = true;
                            MarkChecked();
                            LastError = null;
                            return;
                        }

                        if (!response.IsSuccessStatusCode)
                        {
                            LastError = $"GitHub API returned {(int)response.StatusCode} {response.ReasonPhrase}";
                            return;
                        }

                        reachedServer = true;
                        MarkChecked();
                        LastError = null;

                        newEtag = response.Headers.ETag?.Tag;

                        var json = await response.Content.ReadAsStringAsync();
                        var serializer = new JavaScriptSerializer();
                        release = serializer.Deserialize<Dictionary<string, object>>(json);
                    }
                }

                if (release == null || !release.TryGetValue("tag_name", out var tagObj) || !(tagObj is string tagName))
                {
                    LastError = "GitHub release response was missing a tag_name.";
                    return;
                }
                if (!Version.TryParse(tagName.TrimStart('v'), out var rv))
                {
                    LastError = $"Could not parse release version from tag '{tagName}'.";
                    return;
                }

                // Only for an answer that is a release: with the tag of a garbled one, every later check would hear "not modified".
                _etag = newEtag;

                var remoteVersion = new Version(rv.Major, rv.Minor, rv.Build < 0 ? 0 : rv.Build, 0);
                var lv = Assembly.GetExecutingAssembly().GetName().Version;
                var localVersion = new Version(lv.Major, lv.Minor, lv.Build, 0);

                if (remoteVersion <= localVersion)
                {
                    Status = StatusUpToDate;
                    return;
                }

                // An update that waits for Outlook to close is left alone. Without its process, it can be tried again.
                if (_updateProcess != null)
                {
                    if (!_updateProcess.HasExited)
                        return;
                    _updateProcess.Dispose();
                    _updateProcess = null;
                }

                // The tag's own four parts, by which a person finds the release: the comparison above has a 0 for the last.
                Status = $"downloading v{rv}\u2026";

                // The installer by its name, else any OutlookAI*.exe. What makes either safe is the signature, checked below.
                string downloadUrl = null;
                string fallbackUrl = null;
                var expectedName = "OutlookAI-" + tagName + ".exe";
                var assets = (ArrayList)release["assets"];
                foreach (Dictionary<string, object> asset in assets)
                {
                    var name = asset["name"] as string;
                    if (name == null || !name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                        continue;
                    if (string.Equals(name, expectedName, StringComparison.OrdinalIgnoreCase))
                    {
                        downloadUrl = (string)asset["browser_download_url"];
                        break;
                    }
                    if (fallbackUrl == null && name.StartsWith("OutlookAI", StringComparison.OrdinalIgnoreCase))
                        fallbackUrl = (string)asset["browser_download_url"];
                }
                if (downloadUrl == null)
                    downloadUrl = fallbackUrl;

                if (downloadUrl == null)
                {
                    LastError = "No installer asset found in latest release";
                    return;
                }

                RemoveEarlierDownloads();
                tempPath = Path.Combine(Path.GetTempPath(), UpdateInstaller.NewName());
                if (!CopyRefusedInstaller(rv, tempPath))
                {
                    using (var downloadCts = new CancellationTokenSource(DownloadTimeout))
                    using (var response2 = await _httpClient.GetAsync(
                        downloadUrl, HttpCompletionOption.ResponseHeadersRead, downloadCts.Token))
                    {
                        response2.EnsureSuccessStatusCode();
                        var contentLength = response2.Content.Headers.ContentLength;
                        if (contentLength.HasValue && contentLength.Value > MaxDownloadBytes)
                        {
                            LastError = "Installer download too large";
                            return;
                        }
                        // Disposing the response ends a read that gets no more bytes. Without it a stalled connection keeps the turn to check
                        // for the rest of the session.
                        using (downloadCts.Token.Register(() => { try { response2.Dispose(); } catch { } }))
                        {
                            try
                            {
                                using (var src = await response2.Content.ReadAsStreamAsync())
                                using (var dst = File.Create(tempPath))
                                {
                                    // The .NET default CopyTo buffer size.
                                    var buf = new byte[81920];
                                    long total = 0;
                                    int read;
                                    while ((read = await src.ReadAsync(buf, 0, buf.Length, downloadCts.Token)) > 0)
                                    {
                                        total += read;
                                        if (total > MaxDownloadBytes)
                                        {
                                            dst.Close();
                                            File.Delete(tempPath);
                                            LastError = "Installer download too large";
                                            return;
                                        }
                                        await dst.WriteAsync(buf, 0, read, downloadCts.Token);
                                    }
                                }
                            }
                            catch (Exception) when (downloadCts.IsCancellationRequested)
                            {
                                // The deadline ended the read. What the stream threw says how, not why.
                                throw new OperationCanceledException(downloadCts.Token);
                            }
                        }
                    }
                }

                string sigError = InstallerSignature.Refusal(tempPath, ExpectedCertThumbprint);
                if (sigError.Length != 0)
                {
                    File.Delete(tempPath);
                    LastError = sigError;
                    return;
                }

                // A hidden process waits for Outlook to close, runs the installer and deletes it. It lives until that is done, so the
                // check above starts no second one.
                var encoded = Convert.ToBase64String(Encoding.Unicode.GetBytes(UpdateInstaller.Script(tempPath)));
                _updateProcess = Process.Start(new ProcessStartInfo
                {
                    FileName = "powershell.exe",
                    Arguments = $"-WindowStyle Hidden -ExecutionPolicy Bypass -EncodedCommand {encoded}",
                    UseShellExecute = false,
                    CreateNoWindow = true
                });

                installerHandedOff = true;
                Status = $"close Outlook to install v{rv}";
            }
            catch (OperationCanceledException)
            {
                // Only a deadline of this class cancels anything here.
                _etag = null; // as below
                LastError = "Update check timed out.";
                Status = null;
            }
            catch (Exception ex)
            {
                // The installer did not arrive. With the ETag kept, the next check would hear "not modified", clear this error and never
                // try again while this Outlook runs. A file that arrived and was refused keeps it: the same 48 MB again would change
                // nothing.
                _etag = null;
                LastError = ex.InnerException?.Message ?? ex.Message;
                Status = null;
            }
            finally
            {
                if (!installerHandedOff && tempPath != null)
                {
                    try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
                }
                ReleaseCheck();
                // In the finally, so that every return above reaches it: one that does not would end the updater for the session.
                RecordCheckOutcome(reachedServer);
            }
        }

        /// <summary>
        /// Deletes what earlier downloads left in the temp folder: a Windows shutdown ends the hidden process before it has
        /// run and deleted its installer, and each is 48 MB. One that still runs cannot be deleted, and stays.
        /// </summary>
        private static void RemoveEarlierDownloads()
        {
            foreach (string file in Directory.GetFiles(Path.GetTempPath(), "OutlookAI-*.exe"))
            {
                if (!UpdateInstaller.IsName(Path.GetFileName(file)))
                    continue;
                try { File.Delete(file); }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { }
            }
        }

        /// <summary>
        /// An update that setup refused, because a program had OutlookAI's files open, left its installer behind. It is held
        /// to the same signature as a download, which takes its place when it is not whole or another release is out by now.
        /// </summary>
        private static bool CopyRefusedInstaller(Version release, string target)
        {
            try
            {
                if (!UpdateInstaller.Installs(UpdateInstaller.RefusedCopy, release))
                    return false;
                File.Copy(UpdateInstaller.RefusedCopy, target);
                return InstallerSignature.Refusal(target, ExpectedCertThumbprint).Length == 0;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                return false;
            }
        }

        // === The installer's signature ===
        // The check is OutlookAI.Core.AddIn's InstallerSignature, which Tools/Publish-Release.ps1 compiles too, so a release passes the very check
        // that every installed copy makes.
        //
        // OutlookAI.csproj has this thumbprint too, as ManifestCertificateThumbprint, and a new signing certificate changes both.
        // With only the other one changed, every installed copy would refuse every later installer.
        // Tools/Checks/check-pinned-constants.ps1 compares them.
        private const string ExpectedCertThumbprint = "2578F7B869383572E751DD6B61B5374C55C6E995";
    }
}
