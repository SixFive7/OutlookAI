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
    internal static class UpdateService
    {
        private const string GitHubOwner = "SixFive7";
        private const string GitHubRepo = "OutlookAI";

        /// <summary>
        /// How often a healthy machine polls. The number, the first-check delay and the
        /// failure backoff all live in <see cref="UpdatePollSchedule"/>, the only testable part of
        /// this class, which is OutlookAI.Core's so that T1 can pin it.
        /// </summary>
        private static readonly TimeSpan PollInterval = UpdatePollSchedule.BaseInterval;

        /// <summary>
        /// How long the GitHub API call may take. Generous for a JSON GET, and deliberately
        /// unchanged from the ambient <c>HttpClient.Timeout</c> it replaced - the client no
        /// longer carries one, because an ambient timeout said nothing useful about the
        /// installer download below (see <see cref="DownloadTimeout"/>).
        /// </summary>
        private static readonly TimeSpan ApiTimeout = TimeSpan.FromMinutes(5);

        /// <summary>
        /// Largest installer the updater will accept. Mirrored by the release script, which
        /// names this constant and fails the release rather than shipping an asset the whole
        /// installed base would silently refuse - see <c>$InstallerCapMB</c> in
        /// <c>Tools/Publish-Release.ps1</c>, and the drift check in
        /// <c>Tools/Checks/check-pinned-constants.ps1</c> that compares the two.
        /// </summary>
        private const long MaxDownloadBytes = 50L * 1024 * 1024; // 50 MB

        /// <summary>
        /// Slowest transfer the updater will sit through. Only ever used to derive
        /// <see cref="DownloadTimeout"/>; it is not enforced moment to moment.
        /// </summary>
        private const long MinDownloadBytesPerSecond = 64 * 1024; // 64 KB/s

        /// <summary>
        /// How long the installer download may take, DERIVED from the cap it guards rather
        /// than guessed at: at <see cref="MinDownloadBytesPerSecond"/> the largest asset
        /// <see cref="MaxDownloadBytes"/> allows still finishes inside it, so this can no
        /// longer be exceeded by the very operation it is supposed to bound. The old fixed
        /// five minutes demanded ~170 KB/s sustained of a 50 MB download or the update aborted.
        /// </summary>
        private static readonly TimeSpan DownloadTimeout =
            TimeSpan.FromSeconds(MaxDownloadBytes / MinDownloadBytesPerSecond);

        // Named because DescribeState has to tell "nothing to report" apart from every other
        // status, and a second spelling of the same words in a different file is a bug waiting.
        private const string StatusUpToDate = "up to date";
        private const string StatusDeveloperBuild = "developer build";
        private const string StatusChecking = "checking…";

        /// <summary>
        /// What a person does in an AI chat that an update found open: setup ends the mail servers, and whether the app
        /// starts one again is its own doing. Seen in the release rehearsal of 2026-12-29 (runbook section 4.19).
        /// </summary>
        internal const string OpenChats = "If an AI chat is open during an update: Claude Code in VS Code goes on by itself.\n"
            + "With Claude Code in a terminal, type /mcp reconnect outlookai; in Codex, start a new chat.";

        private static readonly HttpClient _httpClient = CreateHttpClient();

        /// <summary>
        /// THE CLOCK EVERY "HOW LONG AGO" HERE IS MEASURED AGAINST, and deliberately not the
        /// wall clock. Wall clock answers "at what time"; it does not answer "how long since",
        /// because it is free to move: a DST boundary, an NTP correction or somebody setting the
        /// clock by hand all shift it, forwards or backwards. Measured against it, "checked 4m
        /// ago" can read as an hour, as two days, or as a negative interval - which is what the
        /// old <c>if (ago &lt; TimeSpan.Zero) ago = TimeSpan.Zero</c> clamp in
        /// <see cref="DescribeState"/> was papering over.
        ///
        /// A <see cref="Stopwatch"/> only ever counts forwards, for exactly the lifetime this
        /// measurement has: nothing here survives an Outlook restart, so a process-scoped clock
        /// loses nothing. net48 has no <c>Environment.TickCount64</c>, and the 32-bit
        /// <c>Environment.TickCount</c> wraps every ~49.7 days, which would trade a visible
        /// wrong answer for a rare unreproducible one.
        /// </summary>
        private static readonly Stopwatch _sinceStart = Stopwatch.StartNew();

        /// <summary>No check has completed yet - see <see cref="_checkedAtMs"/>.</summary>
        private const long NeverChecked = -1;

        /// <summary>
        /// The <see cref="_sinceStart"/> reading at the moment the last check completed.
        /// Read and written through <see cref="Interlocked"/> rather than marked volatile,
        /// which C# does not allow on a 64-bit field and which would not stop a torn read in
        /// 32-bit Outlook anyway.
        /// </summary>
        private static long _checkedAtMs = NeverChecked;

        private static volatile string _etag;
        private static Timer _timer;
        private static Process _updateProcess;
        private static int _checking;

        /// <summary>
        /// How many checks in a row have failed to REACH GitHub, which is the only thing the
        /// backoff in <see cref="UpdatePollSchedule"/> reacts to. Reset by the first check that
        /// gets an answer - a 304 or a 2xx - and by the network coming back.
        ///
        /// <para>
        /// Deliberately NOT incremented by everything that sets <see cref="LastError"/>. A
        /// release with no installer asset, a download that failed its signature check or one
        /// that exceeded the size cap are all failures, and all of them prove the server was
        /// reachable; slowing the poll down for those would delay the recovery rather than the
        /// waste, because the recovery is a new release landing. What this counts is the shape
        /// the poll cannot fix by trying harder: DNS failure, refused connection, TLS failure,
        /// timeout, and any status GitHub answers with that is neither 304 nor success
        /// (a 5xx, or the rate-limit 403 that hammering it is what earns).
        /// </para>
        /// </summary>
        private static int _consecutiveFailures;

        /// <summary>
        /// Whether <see cref="Start"/> has hooked <see cref="NetworkChange"/>, so
        /// <see cref="Stop"/> detaches exactly what it attached and a second Start cannot
        /// subscribe twice. Guarded because subscribing is best-effort: the NLA service can be
        /// disabled or unreachable, and this feature is not worth failing add-in load over.
        /// </summary>
        private static bool _networkHooked;

        private static volatile string _lastChecked;
        private static volatile string _lastError;
        private static volatile string _status;

        /// <summary>
        /// WHEN the last check completed, in wall clock, which is the right tool for an absolute
        /// instant and the wrong one for an interval. How long AGO that was is measured from
        /// <see cref="_sinceStart"/> instead - see <see cref="DescribeState"/>.
        /// </summary>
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

        /// <summary>
        /// Records that a check has just completed: the wall-clock instant, for anyone who wants
        /// to say WHEN, and the monotonic reading that "checked 4m ago" is measured from. Both
        /// are taken here, one after the other, so the two can never describe different moments.
        /// </summary>
        private static void MarkChecked()
        {
            Interlocked.Exchange(ref _checkedAtMs, _sinceStart.ElapsedMilliseconds);
            // Last, because its setter is what announces the pair.
            LastChecked = DateTime.Now;
        }

        /// <summary>
        /// Whether a check is in flight right now - the <see cref="PollInterval"/> poll's, or
        /// one the user asked for. Both version indicators read it, so a check from the settings
        /// dialog shows up in the sidebar too.
        /// </summary>
        public static bool IsChecking
        {
            get { return Volatile.Read(ref _checking) != 0; }
        }

        /// <summary>
        /// Raised whenever anything a version indicator shows has moved: <see cref="Status"/>,
        /// <see cref="LastError"/>, <see cref="LastChecked"/> or <see cref="IsChecking"/>. It
        /// exists so the indicators can stop asking. They used to re-read <see cref="VersionLine"/>
        /// once a second, per open compose window plus the settings dialog, purely to notice a
        /// change that this class knew about the moment it happened.
        ///
        /// TWO THINGS A SUBSCRIBER MUST DO.
        ///
        /// It can arrive on ANY THREAD - the poll callback runs on a thread-pool thread, and
        /// <see cref="CheckNowAsync"/>'s work runs on another - so a WinForms subscriber has to
        /// marshal before it touches a control. <c>AITaskPane.OnUpdateStateChanged</c> and
        /// <c>SettingsDialog.OnUpdateStateChanged</c> do it the same fire-and-forget
        /// <c>BeginInvoke</c> way both already marshal a theme change.
        ///
        /// And it is STATIC, so every subscriber must detach on dispose. One <c>AITaskPane</c>
        /// exists per open compose window; a subscription left behind roots that pane, and the
        /// window behind it, for the life of the Outlook process.
        ///
        /// WHAT IT DOES NOT COVER is the passage of time. "checked 4m ago" becomes "5m ago"
        /// with nothing in this class changing at all, which is why <see cref="VersionLineTickMs"/>
        /// still exists.
        /// </summary>
        public static event EventHandler StateChanged;

        /// <summary>
        /// Fires <see cref="StateChanged"/>, isolating the subscribers from each other the same
        /// way <c>ThemeService</c> does: one that throws must not stop the rest being told, and
        /// must not escape into the poll timer's callback, where an unobserved exception on a
        /// thread-pool thread takes Outlook down with it.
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

        /// <summary>
        /// Claims the one-at-a-time guard and announces it, or answers false because a check is
        /// already running. The announcement is not optional: <see cref="IsChecking"/> is part of
        /// what an indicator shows - "checking…" on the line, and both "Check for updates"
        /// controls disabled - so a transition nobody is told about sits stale on screen until
        /// the slow rollover tick happens to notice it.
        /// </summary>
        private static bool TryClaimCheck()
        {
            if (Interlocked.CompareExchange(ref _checking, 1, 0) != 0)
                return false;
            RaiseStateChanged();
            return true;
        }

        /// <summary>Releases the guard claimed by <see cref="TryClaimCheck"/>, and announces that too.</summary>
        private static void ReleaseCheck()
        {
            if (Interlocked.Exchange(ref _checking, 0) != 0)
                RaiseStateChanged();
        }

        /// <summary>
        /// How often <see cref="Start"/> polls, spelled out for a human. Every sentence in the
        /// product that says how often OutlookAI looks for an update builds itself from this,
        /// rather than restating the number: the interval used to exist once in code and four
        /// times in English, one of those on screen in a tooltip.
        /// </summary>
        public static string PollIntervalDescription
        {
            get { return DescribeInterval(PollInterval); }
        }

        /// <summary>
        /// How often a version indicator has to re-read <see cref="VersionLine"/> WITH NOTHING
        /// HAVING HAPPENED. It lives here rather than in either piece of UI for the same reason
        /// the wording does: the sidebar and the settings dialog were ticking at the same rate
        /// by coincidence, in two files, and one of them could have been changed without the
        /// other.
        ///
        /// It has exactly one job left, and it is not state. Every state change - a check
        /// starting, finishing, failing, an update downloading - now arrives on
        /// <see cref="StateChanged"/> the instant it happens, from whichever indicator or poll
        /// caused it. What no event can announce is the passage of time: "checked 4m ago"
        /// becomes "5m ago" because a minute went by, not because anything changed. So this is
        /// the rollover tick, and nothing else.
        ///
        /// 30 seconds, which is the fast end of the 30-60s <c>TODO.md</c> asked for: the text it
        /// serves has one-minute resolution, so half that period bounds how long a stale minute
        /// can stay on screen, and a tick that finds nothing to say costs a string compare and
        /// no layout in both readers. It was 1000 ms when it also had to notice state, which is
        /// 60x the resolution of the only thing it now displays.
        /// </summary>
        public const int VersionLineTickMs = 30000;

        private static string DescribeInterval(TimeSpan span)
        {
            int minutes = (int)Math.Round(span.TotalMinutes);
            if (minutes >= 1)
                return minutes == 1 ? "1 minute" : minutes + " minutes";
            int seconds = (int)Math.Round(span.TotalSeconds);
            return seconds == 1 ? "1 second" : seconds + " seconds";
        }

        /// <summary>
        /// The single line both version indicators show: "v3.1.0.325 - checked 4m ago", or what
        /// the updater is busy with. It lives here rather than in either piece of UI so the
        /// sidebar and the settings dialog cannot word the same state two different ways.
        /// </summary>
        public static string VersionLine()
        {
            var version = "v" + Assembly.GetExecutingAssembly().GetName().Version;
            var state = DescribeState();
            return state != null ? version + " - " + state : version;
        }

        /// <summary>
        /// The part after the version: what the updater is doing, or how long ago it last
        /// managed to ask. Null when there is nothing worth saying — a first check that failed,
        /// where the error line carries it instead.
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

            // Two readings of ONE monotonic clock, so this cannot come out negative. That is why
            // the "if (ago < TimeSpan.Zero) ago = TimeSpan.Zero" clamp that used to sit here is
            // gone rather than kept: it was never a rule about elapsed time, it was a patch over
            // wall clock moving backwards underneath the subtraction.
            var ago = TimeSpan.FromMilliseconds(_sinceStart.ElapsedMilliseconds - checkedAtMs);
            if (ago.TotalSeconds < 60)
                return "checked just now";
            if (ago.TotalMinutes < 60)
                return $"checked {(int)ago.TotalMinutes}m ago";
            if (ago.TotalHours < 24)
                return $"checked {(int)ago.TotalHours}h ago";
            return $"checked {(int)ago.TotalDays}d ago";
        }

        // Q125 triage of CA5386, 2026-10-04: the analyser's fix - SecurityProtocolType.SystemDefault -
        // is the one that breaks here, so the line stays and the finding is suppressed on this method.
        // Measured with a .NET Framework 4.8 process in the add-in's legacy TLS state (default "Ssl3,
        // Tls", the state af2f4f2 found the add-in in): the default fails against api.github.com with
        // "Could not create SSL/TLS secure channel"; |= Tls12 gets 200; = SystemDefault fails with
        // "The specified value is not valid in the 'SslProtocolType' enumeration".
        [System.Diagnostics.CodeAnalysis.SuppressMessage("Security", "CA5386:Avoid hardcoding SecurityProtocolType value",
            Justification = "In the VSTO host the runtime starts on its legacy list (Ssl3, Tls), which GitHub refuses, and there it rejects SystemDefault outright; adding TLS 1.2 is the only setting measured to reach GitHub. The installer that comes down is Authenticode-verified and signer-pinned whatever the transport.")]
        private static HttpClient CreateHttpClient()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var client = new HttpClient();
            client.DefaultRequestHeaders.Add("User-Agent", "OutlookAI-Updater");
            // No ambient timeout: every request below carries its own deadline as a
            // CancellationToken instead. HttpClient.Timeout is the wrong tool for the installer
            // download - that one is fetched with HttpCompletionOption.ResponseHeadersRead and
            // the body is copied by hand, which is outside whatever the ambient timeout covers.
            // Rather than depend on exactly where net48 draws that line, nothing here relies on
            // it at all.
            client.Timeout = Timeout.InfiniteTimeSpan;
            return client;
        }

        /// <summary>
        /// Starts polling. The timer is ONE-SHOT and re-arms itself after every check, because
        /// the interval is no longer a constant: it is <see cref="UpdatePollSchedule.DelayAfter"/>
        /// of the current failure count. A periodic timer cannot express that without being
        /// re-armed anyway, and a periodic timer that is also re-armed has two schedules.
        ///
        /// <para>
        /// THE INVARIANT THAT KEEPS POLLING ALIVE: every path out of <see cref="RunCheckAsync"/>
        /// re-arms exactly once - the ones that answer without checking do it themselves, and
        /// the one that hands off to <see cref="CheckForUpdateAsync"/> does it in that method's
        /// finally. Miss it on one path and the updater stops for the session, silently, which
        /// is the one failure mode a one-shot timer has that a periodic one does not.
        /// </para>
        ///
        /// <para>
        /// The first check waits <see cref="UpdatePollSchedule.SettleDelay"/> rather than firing
        /// on a <c>TimeSpan.Zero</c> due time inside add-in load - see that constant for why.
        /// </para>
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

        /// <summary>
        /// Arms the one-shot timer for the next check, at whatever interval the current failure
        /// count earns. Called exactly once per <see cref="RunCheckAsync"/>.
        ///
        /// <para>
        /// Tolerates both shapes of "there is no timer": never started (the settings dialog can
        /// run a check in a host that never called <see cref="Start"/>), and stopped underneath
        /// us, where <see cref="Stop"/> may have disposed the instance between the read and the
        /// Change. Neither is an error, and neither may resurrect polling after a Stop.
        /// </para>
        /// </summary>
        private static void Reschedule()
        {
            var timer = _timer;
            if (timer == null)
                return;
            var delay = UpdatePollSchedule.DelayAfter(Volatile.Read(ref _consecutiveFailures));
            try { timer.Change(delay, Timeout.InfiniteTimeSpan); }
            catch (ObjectDisposedException) { }
        }

        /// <summary>
        /// Records what a completed check managed to do, then re-arms. <paramref name="reachedServer"/>
        /// is the ONLY input to the backoff: see <see cref="_consecutiveFailures"/> for why it is
        /// that and not "did anything go wrong".
        /// </summary>
        private static void RecordCheckOutcome(bool reachedServer)
        {
            if (reachedServer)
                Interlocked.Exchange(ref _consecutiveFailures, 0);
            else
                Interlocked.Increment(ref _consecutiveFailures);
            Reschedule();
        }

        /// <summary>
        /// THE FAST RECOVERY PATH. Without it, a machine that was offline overnight sits at the
        /// <see cref="UpdatePollSchedule.MaxInterval"/> ceiling and can take up to two hours to
        /// notice it is back; with it, a laptop that reconnects to Wi-Fi checks
        /// <see cref="UpdatePollSchedule.SettleDelay"/> later with the backoff already cleared.
        ///
        /// <para>
        /// Best-effort in both directions, and it has to be. <c>NetworkChange</c> is backed by
        /// the NLA service, which can be disabled or refuse to start, and subscribing throws a
        /// <c>NetworkInformationException</c> when it does - a failure that must cost nothing,
        /// because the ceiling above is a complete answer on its own and this is only the
        /// quicker one. The event also fires more than once for a single reconnect; that costs
        /// nothing either, because the check it schedules is behind the one-at-a-time guard and
        /// re-arming an already-armed timer just moves its due time.
        /// </para>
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
            // Losing the network is not news: the next check will fail and the backoff is what
            // that is for. Only the rising edge means anything here.
            if (!e.IsAvailable)
                return;

            Interlocked.Exchange(ref _consecutiveFailures, 0);
            var timer = _timer;
            if (timer == null)
                return;
            try { timer.Change(UpdatePollSchedule.SettleDelay, Timeout.InfiniteTimeSpan); }
            catch (ObjectDisposedException) { }
        }

        /// <summary>
        /// Runs the check now instead of waiting out the rest of the poll interval, and
        /// completes when that check is done. Safe to call from a UI click handler, and a
        /// no-op while a check is already running — so an impatient second click costs nothing.
        /// </summary>
        public static Task CheckNowAsync()
        {
            return RunCheckAsync();
        }

        /// <summary>
        /// Claims the one-at-a-time guard, then runs the check on a worker thread.
        ///
        /// The guard is claimed on the CALLING thread deliberately, which is why it moved out
        /// of <see cref="CheckForUpdateAsync"/>: "Check for updates" repaints the instant this
        /// returns, and a guard claimed only after the first await would leave that repaint
        /// saying "checked 4m ago" about a check the user had just started.
        ///
        /// The worker thread matters too. Nothing below uses ConfigureAwait(false), so a check
        /// started inline from a click handler would capture Outlook's message pump and resume
        /// every continuation of a 50 MB download on the UI thread.
        /// </summary>
        private static Task RunCheckAsync()
        {
            // Developer/from-source builds carry the 99.99.99.0 placeholder (the release stamps the real
            // version at release). Never auto-update such a build, and skip the network check.
            // Answered here, ahead of the guard: it is a return that never reaches the finally
            // below, so inside the guarded region it would leak the guard and wedge the updater.
            if (Assembly.GetExecutingAssembly().GetName().Version.Major == 99)
            {
                Status = StatusDeveloperBuild;
                // Re-armed anyway, even though the answer can never change inside one process:
                // "every path re-arms" is an invariant a reader can check by looking, and
                // "every path except this one, because…" is one they have to reason about.
                Reschedule();
                return Task.CompletedTask;
            }

            if (!TryClaimCheck())
            {
                // A check is already in flight and will re-arm in its own finally. Doing it here
                // as well is harmless - both compute the same delay from the same count - and it
                // is what keeps the invariant above true without a special case.
                Reschedule();
                return Task.CompletedTask;
            }

            try
            {
                return Task.Run((Func<Task>)CheckForUpdateAsync);
            }
            catch (Exception ex)
            {
                // Only reachable if the work could not even be queued, but releasing the guard
                // here is what stops that being permanent: claimed and never released, it wedges
                // the updater for the session and leaves both indicators stuck on "checking…".
                // The queue failing says nothing about the network, so the failure count is left
                // alone and the poll simply comes back at its current interval.
                ReleaseCheck();
                LastError = ex.Message;
                Reschedule();
                return Task.CompletedTask;
            }
        }

        // Entered with _checking already claimed by RunCheckAsync, and releases it in its
        // finally. Never call it directly.
        private static async Task CheckForUpdateAsync()
        {
            string tempPath = null;
            bool installerHandedOff = false;
            // Set at the two points GitHub has answered - 304, or a success whose body parsed.
            // It is what the backoff reads; nothing below it counts as unreachable.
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

                    // Default completion option, so the whole JSON body is buffered inside this
                    // call and the ReadAsStringAsync below is memory-only - which is what keeps
                    // the API half fully inside ApiTimeout.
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

                // Only cache the ETag once the body parsed into a well-formed release.
                // Caching it earlier means a garbled or non-release response would be
                // remembered and every later poll would get 304 Not Modified, wedging
                // the updater until the upstream release changes.
                _etag = newEtag;

                var remoteVersion = new Version(rv.Major, rv.Minor, rv.Build < 0 ? 0 : rv.Build, 0);
                var lv = Assembly.GetExecutingAssembly().GetName().Version;
                var localVersion = new Version(lv.Major, lv.Minor, lv.Build, 0);

                if (remoteVersion <= localVersion)
                {
                    Status = StatusUpToDate;
                    return;
                }

                // Skip while an update process is still waiting to install (Outlook open).
                // If a previous one already exited, dispose it and allow a fresh attempt —
                // we retry on every check/restart with no cross-restart state.
                if (_updateProcess != null)
                {
                    if (!_updateProcess.HasExited)
                        return;
                    _updateProcess.Dispose();
                    _updateProcess = null;
                }

                // The tag's own four parts, by which a person finds the release: the comparison above has a 0 for the last.
                Status = $"downloading v{rv}\u2026";

                // Find the installer asset, pinned to the expected name (OutlookAI-<tag>.exe);
                // fall back to any OutlookAI*.exe. The signature/thumbprint check is the real
                // anchor, but pinning the name avoids grabbing an unrelated .exe asset.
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
                        // Disposing the response tears down its content stream, which is what makes
                        // a read that has stopped delivering bytes actually fail instead of waiting
                        // forever. Without it a stalled socket hangs this copy loop, and because the
                        // one-at-a-time guard is only released in the finally below, both version
                        // indicators would sit on "checking..." for the rest of the session.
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
                                // The deadline fired and pulled the response out from under the
                                // read. Whatever the stream threw on the way out names the
                                // mechanism, not the problem - so report the problem.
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

                // Spawn a hidden process that waits for Outlook to exit, then runs the
                // installer and deletes it. It stays alive until the installer has finished,
                // so the guard above won't spawn another while one is still pending.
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
                // Only one thing cancels anything here: a deadline of ours expiring. Said
                // plainly, because "The operation was canceled." on the update line tells a
                // user nothing about which operation or why.
                _etag = null; // as below
                LastError = "Update check timed out.";
                Status = null;
            }
            catch (Exception ex)
            {
                // The release was read and its installer did not arrive. With the ETag kept, the next check would hear
                // "not modified", clear this error and never try again while this Outlook runs. A file that arrived
                // and was refused keeps the ETag: fetching the same 48 MB every ten minutes would not change it.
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
                // The one re-arm on this path, and the reason it is in the finally rather than
                // at the end of the try: every return above - and there are nine - has to reach
                // it, and a missed one stops the updater for the whole session.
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

        // === Installer signature verification ===
        // The check itself is Core's InstallerSignature, which Tools/Publish-Release.ps1 compiles too, so a
        // release is held to exactly the check every installed copy makes (Q171 (c)): the signature valid
        // and the signer this pin, fail-closed. Its comments say why CERT_E_UNTRUSTEDROOT is accepted.
        //
        // THE SAME 40 HEX CHARACTERS ARE IN OutlookAI.csproj AS ManifestCertificateThumbprint.
        // Rotating the signing certificate has to change BOTH. The csproj half fails loudly at
        // build time; this half fails closed and silently - every future installer is rejected
        // as "not signed by the expected OutlookAI certificate" and auto-update stops across the
        // entire installed base, with nothing to show for it but a line in the update-error
        // label. So the two are compared mechanically rather than by memory:
        // Tools/Checks/check-pinned-constants.ps1 fails the build (and the release) when they
        // drift, and the release script additionally checks both against the certificate it
        // is about to sign with.
        private const string ExpectedCertThumbprint = "2578F7B869383572E751DD6B61B5374C55C6E995";
    }
}
