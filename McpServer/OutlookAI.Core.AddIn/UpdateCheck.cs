// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// One look for a newer release: asks GitHub, downloads the installer, and hands it to the hidden Windows PowerShell that runs
    /// it once Outlook has closed, or at once where an earlier Outlook left it (<see cref="UpdateInstaller"/>). The add-in's
    /// <c>UpdateService</c> has the timer, the connection and the line a person reads. It is here, and not there, so that the tests
    /// run it: an updater that stopped updating could not be repaired by an update.
    /// <para>
    /// Every check goes through all of the decisions, also when GitHub answers that the release is still the one of the check
    /// before. So a download that failed is tried again, and a line that was true at the last check does not stay when it no longer
    /// is.
    /// </para>
    /// </summary>
    public sealed class UpdateCheck
    {
        /// <summary>Where GitHub says what the latest release is.</summary>
        public const string LatestRelease = "https://api.github.com/repos/SixFive7/OutlookAI/releases/latest";

        /// <summary>
        /// The largest installer this updater takes, with room for releases to grow: a version that is installed keeps the limit it
        /// was built with. Version 3.1.0.325 takes 50 MB, and <c>Tools/Publish-Release.ps1</c> releases no larger one.
        /// <c>Tools/Checks/check-pinned-constants.ps1</c> holds that the release script's limit is not over this one.
        /// </summary>
        public const long MaxDownloadBytes = 200L * 1024 * 1024; // 200 MB

        /// <summary>The slowest transfer worth waiting for. What a download may take follows from it and the installer's length.</summary>
        private const long MinDownloadBytesPerSecond = 64 * 1024; // 64 KB/s

        /// <summary>For GitHub's answer, and for a download to begin.</summary>
        private static readonly TimeSpan AnswerTimeout = TimeSpan.FromMinutes(5);

        /// <summary>A <see cref="Status"/> that the line a person reads leaves out.</summary>
        public const string UpToDate = "up to date";

        /// <summary>What an update meets on the PC. A test gives it others.</summary>
        public sealed class Surroundings
        {
            /// <summary>Where a download goes.</summary>
            public string Temp { get; set; } = Path.GetTempPath();

            /// <summary><see cref="UpdateInstaller.RefusedCopy"/>.</summary>
            public string RefusedCopy { get; set; } = UpdateInstaller.RefusedCopy;

            /// <summary>The name of Outlook's process, and that of the mail server an AI chat runs.</summary>
            public string Outlook { get; set; } = UpdateInstaller.OutlookProcess;

            public string MailServer { get; set; } = "OutlookAI.McpServer";

            /// <summary><see cref="UpdateInstaller.UninstallKey"/>.</summary>
            public string UninstallKey { get; set; } = UpdateInstaller.UninstallKey;

            public string SetupMutex { get; set; } = InstallerRunning.MutexName;
        }

        /// <summary>A release as GitHub gives it.</summary>
        private sealed class Release
        {
            public Release(Version version, string? installerUrl)
            {
                Version = version;
                InstallerUrl = installerUrl;
            }

            /// <summary>All four parts, by which a person finds the release.</summary>
            public Version Version { get; }

            public string? InstallerUrl { get; }

            /// <summary>
            /// Why this release's installer is not used, or null. It is not downloaded again while this Outlook runs: the same 48 MB
            /// once more would change nothing.
            /// </summary>
            public string? Refusal { get; set; }
        }

        private readonly HttpClient _http;
        private readonly Version _loaded;
        private readonly string _signer;
        private readonly Action _answered;
        private readonly Action _changed;
        private readonly Surroundings _pc;

        /// <summary>The release of the last answer, and GitHub's mark for it.</summary>
        private Release? _release;
        private EntityTagHeaderValue? _etag;

        /// <summary>The hidden process that waits for Outlook, or runs setup.</summary>
        private Process? _launcher;

        /// <summary>This Outlook has handed over an installer, so one that lies there is its own and no earlier Outlook's.</summary>
        private bool _handedOver;

        private volatile string? _lastError;
        private volatile string? _status;

        /// <param name="http">A client without a limit of its own: every request here has its deadline.</param>
        /// <param name="loaded">The version of the add-in that runs.</param>
        /// <param name="signer">The thumbprint of the one certificate an installer may be signed with.</param>
        /// <param name="answered">Called when GitHub has answered.</param>
        /// <param name="changed">Called when <see cref="Status"/> or <see cref="LastError"/> has changed, on any thread.</param>
        public UpdateCheck(HttpClient http, Version loaded, string signer, Action answered, Action changed, Surroundings? pc = null)
        {
            _http = http;
            _loaded = loaded;
            _signer = signer;
            _answered = answered;
            _changed = changed;
            _pc = pc ?? new Surroundings();
        }

        /// <summary>Why there is no update, for a person; null when nothing went wrong.</summary>
        public string? LastError
        {
            get { return _lastError; }
            private set
            {
                if (_lastError == value)
                    return;
                _lastError = value;
                _changed();
            }
        }

        /// <summary>What the updater is at, or waits for; null when there is nothing to say.</summary>
        public string? Status
        {
            get { return _status; }
            private set
            {
                if (_status == value)
                    return;
                _status = value;
                _changed();
            }
        }

        /// <summary>The hidden process, for a test.</summary>
        internal Process? Launcher => _launcher;

        /// <summary>One check. Never throws. One at a time: the caller sees to that.</summary>
        /// <returns>
        /// False when it has to be tried again soon: GitHub did not answer, or the installer did not arrive or could not be started.
        /// </returns>
        public async Task<bool> RunAsync()
        {
            try
            {
                Release? release = await AskAsync();
                return release != null && await BringAsync(release);
            }
            catch (OperationCanceledException)
            {
                // Only a deadline of this class cancels anything here.
                LastError = "Update check timed out.";
            }
            catch (Exception ex)
            {
                LastError = ex.InnerException?.Message ?? ex.Message;
            }

            return false;
        }

        /// <summary>The latest release; null, with the reason in <see cref="LastError"/>, when GitHub gives none.</summary>
        private async Task<Release?> AskAsync()
        {
            using (var request = new HttpRequestMessage(HttpMethod.Get, LatestRelease))
            using (var limit = new CancellationTokenSource(AnswerTimeout))
            {
                if (_etag != null)
                    request.Headers.IfNoneMatch.Add(_etag);

                // This reads the whole body too, so the limit covers it.
                using (HttpResponseMessage response = await _http.SendAsync(request, limit.Token))
                {
                    if (response.StatusCode == HttpStatusCode.NotModified && _release != null)
                    {
                        _answered();
                        return _release;
                    }

                    if (!response.IsSuccessStatusCode)
                    {
                        LastError = $"GitHub API returned {(int)response.StatusCode} {response.ReasonPhrase}";
                        return null;
                    }

                    _answered();
                    object? answer = JsonTree.Parse(await response.Content.ReadAsStringAsync());
                    string? tag = JsonTree.Text(answer, "tag_name");
                    if (tag == null)
                    {
                        LastError = "GitHub release response was missing a tag_name.";
                        return null;
                    }

                    if (!Version.TryParse(tag.TrimStart('v'), out Version? version))
                    {
                        LastError = $"Could not parse release version from tag '{tag}'.";
                        return null;
                    }

                    // The mark only together with a release that was read: with that of a garbled answer, every later check would hear
                    // "not modified" and know of none.
                    string? installerUrl = InstallerUrl(answer, "OutlookAI-" + tag + ".exe");
                    // GitHub's answer also counts the downloads, so the same release often comes back under another mark. It is still the
                    // one whose installer was refused.
                    if (_release == null || _release.Version != version || _release.InstallerUrl != installerUrl)
                        _release = new Release(version, installerUrl);
                    _etag = response.Headers.ETag;
                    return _release;
                }
            }
        }

        private static string? InstallerUrl(object? release, string name)
        {
            return (JsonTree.Member(release, "assets") as List<object?>)?
                .Where(asset => string.Equals(JsonTree.Text(asset, "name"), name, StringComparison.OrdinalIgnoreCase))
                .Select(asset => JsonTree.Text(asset, "browser_download_url"))
                .FirstOrDefault();
        }

        /// <summary>Does for a release what is still to be done.</summary>
        private async Task<bool> BringAsync(Release release)
        {
            LastError = release.Refusal;
            if (ThreeParts(release.Version) <= ThreeParts(_loaded))
            {
                Status = UpToDate;
                // Version 3.1.0.325 leaves the installer that it updated itself with.
                EarlierDownload(null);
                return true;
            }

            // The hidden process starts no setup then, so each check would download the installer for nothing.
            Version? installed = InstalledVersion();
            if (installed == null)
            {
                Status = null;
                LastError = "Windows' list of installed programs has no OutlookAI with a version, so there is nothing to update. Run the newest OutlookAI installer yourself.";
                return true;
            }

            // Installed by hand, or by this updater beside an open Outlook: this one goes on with the version it has loaded.
            if (installed >= release.Version)
            {
                Status = RestartFor(installed);
                return true;
            }

            if (_launcher != null)
            {
                if (!_launcher.HasExited)
                    return true;
                _launcher.Dispose();
                _launcher = null;
            }

            if (release.Refusal != null)
            {
                Status = null;
                return true;
            }

            bool handedOver = false;
            Status = $"downloading v{release.Version}\u2026";
            try
            {
                string? earlier = EarlierDownload(release.Version);
                string? installer = earlier ?? KeptBySetup(release.Version) ?? await DownloadAsync(release);
                if (installer != null)
                    handedOver = HandOver(installer, release, atOnce: earlier != null && !_handedOver && !IsRunning(_pc.MailServer));
                LastError = release.Refusal;
                return true;
            }
            finally
            {
                if (!handedOver)
                    Status = null;
            }
        }

        /// <summary>A release is newer by these. The fourth counts commits, and every release raises one of the first three.</summary>
        private static Version ThreeParts(Version version) => new Version(version.Major, version.Minor, Math.Max(version.Build, 0));

        private static string RestartFor(Version installed) => "restart Outlook to use v" + installed;

        /// <summary>
        /// The one way in which this class runs an installer: only with the pinned signature. Otherwise the file goes, and the release
        /// keeps the reason.
        /// </summary>
        /// <param name="atOnce">
        /// Beside this Outlook, and not once it has closed. Only for an installer that an earlier Outlook left: Windows ended the
        /// process that waited, together with Outlook, and would do so again on a PC that is always shut down with Outlook open. And
        /// not while an AI chat is open, which would lose its mail server in the middle of its work.
        /// </param>
        private bool HandOver(string installer, Release release, bool atOnce)
        {
            // Read before the signature: what the hidden process finds has to be the file that had it.
            string? sha256 = Sha256(installer);
            string refusal = InstallerSignature.Refusal(installer, _signer);
            if (refusal.Length != 0)
            {
                Delete(installer);
                release.Refusal = refusal;
                return false;
            }

            _handedOver = true;
            Process launcher = Process.Start(UpdateInstaller.Launcher(
                UpdateInstaller.Script(installer, sha256, atOnce, _pc.Outlook, _pc.UninstallKey, _pc.SetupMutex)))!;
            _launcher = launcher;
            Status = atOnce ? $"installing v{release.Version}\u2026" : $"close Outlook to install v{release.Version}";
            launcher.Exited += (sender, e) => LauncherEnded();
            launcher.EnableRaisingEvents = true;
            return true;
        }

        /// <summary>
        /// This Outlook still runs, so setup has run beside it, or somebody ended the process that waited. Then the next check hands
        /// the installer over again. On a thread of Windows', where an exception would end Outlook.
        /// </summary>
        private void LauncherEnded()
        {
            try
            {
                Version? installed = InstalledVersion();
                Status = installed != null && ThreeParts(installed) > ThreeParts(_loaded) ? RestartFor(installed) : null;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("UpdateCheck, the launcher's end: " + ex.Message);
            }
        }

        /// <summary>The version in Windows' list of programs; null when OutlookAI is not in it.</summary>
        private Version? InstalledVersion() =>
            Version.TryParse(WindowsRegistry.Live.TryReadText(_pc.UninstallKey, "DisplayVersion"), out Version? version) ? version : null;

        /// <summary>Whether a program of this name runs in this user's session. What another user of the PC runs does not count.</summary>
        private static bool IsRunning(string program)
        {
            using (Process self = Process.GetCurrentProcess())
            {
                bool runs = false;
                foreach (Process process in Process.GetProcessesByName(program))
                {
                    try { runs |= process.SessionId == self.SessionId; }
                    catch (InvalidOperationException) { } // It ended meanwhile.
                    process.Dispose();
                }

                return runs;
            }
        }

        /// <summary>
        /// The installer of this release that an earlier Outlook downloaded and that never ran, or null. Every other download that is
        /// left there goes, and with null for the release every one: each is 48 MB. One that runs cannot be deleted, and stays.
        /// </summary>
        private string? EarlierDownload(Version? release)
        {
            string? found = null;
            foreach (string file in Directory.GetFiles(_pc.Temp, "OutlookAI-*.exe"))
            {
                if (!UpdateInstaller.IsName(Path.GetFileName(file)))
                    continue;
                if (found == null && release != null && IsInstallerOf(file, release))
                    found = file;
                else
                    Delete(file);
            }

            return found;
        }

        /// <summary>
        /// A copy of the installer that setup left because a program had OutlookAI's files open, or null: it is another release's, or
        /// not whole.
        /// </summary>
        private string? KeptBySetup(Version release)
        {
            if (!IsInstallerOf(_pc.RefusedCopy, release))
                return null;
            string installer = Path.Combine(_pc.Temp, UpdateInstaller.NewName());
            try
            {
                File.Copy(_pc.RefusedCopy, installer);
                return installer;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Delete(installer);
                return null;
            }
        }

        private bool IsInstallerOf(string file, Version release)
        {
            try
            {
                return UpdateInstaller.Installs(file, release) && InstallerSignature.Refusal(file, _signer).Length == 0;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                return false;
            }
        }

        /// <summary>The release's installer, in a new file; null when the release has none to take, which it keeps as its refusal.</summary>
        private async Task<string?> DownloadAsync(Release release)
        {
            if (release.InstallerUrl == null)
            {
                release.Refusal = "The newest release has no installer.";
                return null;
            }

            string installer = Path.Combine(_pc.Temp, UpdateInstaller.NewName());
            bool whole = false;
            try
            {
                using (var limit = new CancellationTokenSource(AnswerTimeout))
                using (HttpResponseMessage response = await _http.GetAsync(release.InstallerUrl, HttpCompletionOption.ResponseHeadersRead, limit.Token))
                {
                    response.EnsureSuccessStatusCode();
                    long? length = response.Content.Headers.ContentLength;
                    limit.CancelAfter(AnswerTimeout + TimeSpan.FromSeconds(Math.Min(length ?? MaxDownloadBytes, MaxDownloadBytes) / MinDownloadBytesPerSecond));
                    // Disposing the response ends a read that gets no more bytes. Without it a stalled connection keeps the turn to check
                    // for the rest of the session.
                    using (limit.Token.Register(() => { try { response.Dispose(); } catch { } }))
                    {
                        long arrived = length > MaxDownloadBytes ? length.Value : await ReceiveAsync(response, installer, limit);
                        if (arrived > MaxDownloadBytes)
                        {
                            release.Refusal = "The newest release's installer is larger than OutlookAI accepts.";
                            return null;
                        }

                        // The .NET Framework ends the stream without an error when the connection closes before its time.
                        if (arrived < length)
                            throw new IOException("The download of the new version broke off.");
                    }
                }

                whole = true;
                return installer;
            }
            finally
            {
                if (!whole)
                    Delete(installer);
            }
        }

        /// <summary>Writes what arrives, and stops when it is more than <see cref="MaxDownloadBytes"/>.</summary>
        /// <returns>How many bytes arrived.</returns>
        private static async Task<long> ReceiveAsync(HttpResponseMessage response, string file, CancellationTokenSource limit)
        {
            try
            {
                using (Stream source = await response.Content.ReadAsStreamAsync())
                using (FileStream target = File.Create(file))
                {
                    // The .NET default CopyTo buffer size.
                    var buffer = new byte[81920];
                    long total = 0;
                    int read;
                    while (total <= MaxDownloadBytes && (read = await source.ReadAsync(buffer, 0, buffer.Length, limit.Token)) > 0)
                    {
                        await target.WriteAsync(buffer, 0, read, limit.Token);
                        total += read;
                    }

                    return total;
                }
            }
            catch (Exception) when (limit.IsCancellationRequested)
            {
                // The deadline ended the read. What the stream threw says how, not why.
                throw new OperationCanceledException(limit.Token);
            }
        }

        /// <summary>
        /// The file's SHA-256. Null where .NET may not make one, as under a policy for approved cryptography alone: the update then goes
        /// without that comparison, because its signature is what is required.
        /// </summary>
        private static string? Sha256(string file)
        {
            using (FileStream stream = File.OpenRead(file))
            {
                try
                {
                    using (SHA256 sha = SHA256.Create())
                        return Hex.Upper(sha.ComputeHash(stream));
                }
                catch (Exception ex) when (ex is InvalidOperationException || ex is System.Reflection.TargetInvocationException || ex is CryptographicException)
                {
                    return null;
                }
            }
        }

        private static void Delete(string file)
        {
            try { File.Delete(file); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { }
        }
    }
}
