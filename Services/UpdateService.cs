// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Net.NetworkInformation;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    /// <summary>
    /// Looks for a newer release on GitHub while Outlook runs, downloads its installer, and has it run once Outlook is closed. One
    /// look is <see cref="UpdateCheck"/>'s; this has the timer, the connection and the line a person reads.
    /// </summary>
    internal static class UpdateService
    {
        private static readonly TimeSpan PollInterval = UpdatePollSchedule.BaseInterval;

        private const string StatusDeveloperBuild = "developer build";
        private const string StatusChecking = "checking…";

        /// <summary>
        /// What a person does about an AI chat that is open during an update: setup ends the mail servers, and whether one starts
        /// again is the app's own doing.
        /// </summary>
        internal const string OpenChats = "If an AI chat is open during an update: Claude Code in VS Code goes on by itself.\n"
            + "With Claude Code in a terminal, type /mcp reconnect outlookai; in Codex, start a new chat.";

        private static readonly Version _version = Assembly.GetExecutingAssembly().GetName().Version;

        private static readonly UpdateCheck _check = new UpdateCheck(CreateHttpClient(), _version, ExpectedCertThumbprint, MarkChecked, RaiseStateChanged);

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

        private static Timer _timer;
        private static int _checking;

        /// <summary>
        /// How many checks in a row did not reach GitHub, which is what the poll slows down for (<see cref="UpdatePollSchedule"/>). A
        /// release without an installer, or with one that is refused, does not count: GitHub answered, and the next release puts it
        /// right.
        /// </summary>
        private static int _consecutiveFailures;

        /// <summary>Whether <see cref="Start"/> hooked <see cref="NetworkChange"/>, which fails where Windows' network service is off.</summary>
        private static bool _networkHooked;

        /// <summary>Why the last check brought nothing; null when nothing went wrong.</summary>
        public static string LastError
        {
            get { return _check.LastError; }
        }

        /// <summary>Notes that a check has just completed.</summary>
        private static void MarkChecked()
        {
            Interlocked.Exchange(ref _checkedAtMs, _sinceStart.ElapsedMilliseconds);
            RaiseStateChanged();
        }

        /// <summary>Whether a check runs now, the poll's or one the person asked for.</summary>
        public static bool IsChecking
        {
            get { return Volatile.Read(ref _checking) != 0; }
        }

        /// <summary>
        /// Raised when something a version indicator shows has changed: what the updater is at, <see cref="LastError"/>,
        /// <see cref="IsChecking"/> or when the last check completed. That time goes by is not announced; <see cref="VersionLineTickMs"/>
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
            var version = "v" + _version;
            var state = DescribeState();
            return state != null ? version + " - " + state : version;
        }

        /// <summary>
        /// What the updater does, or how long ago it last reached GitHub. Null when the first check failed, which the error line says.
        /// </summary>
        private static string DescribeState()
        {
            if (IsDeveloperBuild)
                return StatusDeveloperBuild;
            var error = LastError;
            var status = _check.Status;

            // An update being downloaded or waiting to install outranks everything below.
            if (status != null && status != UpdateCheck.UpToDate)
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

        /// <summary>A build that is no release has version 99.99.99.0 and never updates itself.</summary>
        private static bool IsDeveloperBuild
        {
            get { return Assembly.GetExecutingAssembly().GetName().Version.Major == 99; }
        }

        /// <summary>
        /// Takes the turn on the calling thread, so that a window that paints when this returns shows that a check runs. The check
        /// itself runs on a worker thread: started on the UI thread, every step of the download would come back to it.
        /// </summary>
        private static Task RunCheckAsync()
        {
            // Before the turn is taken, because this path does not give it back.
            if (IsDeveloperBuild)
            {
                Reschedule();
                return Task.CompletedTask;
            }

            if (!TryClaimCheck())
            {
                // The check that runs arms the timer too, for the same time.
                Reschedule();
                return Task.CompletedTask;
            }

            return Task.Run(async () =>
            {
                bool reachedServer = false;
                try
                {
                    reachedServer = await _check.RunAsync();
                }
                finally
                {
                    // In the finally, so that nothing keeps the turn or leaves the timer unarmed: either would end the updater for
                    // the session.
                    ReleaseCheck();
                    RecordCheckOutcome(reachedServer);
                }
            });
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
