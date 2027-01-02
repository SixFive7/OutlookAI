// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// One look for a newer release: asks GitHub, downloads the installer, holds it to its signature and hands it to the hidden
    /// Windows PowerShell that runs it once Outlook has closed (<see cref="UpdateInstaller"/>). The add-in's <c>UpdateService</c>
    /// has the timer, the connection and the line a person reads. It is here, and not there, so that the tests run it: an updater
    /// that stopped updating could not be repaired by an update.
    /// </summary>
    public sealed class UpdateCheck
    {
        /// <summary>Where GitHub says what the latest release is.</summary>
        public const string LatestRelease = "https://api.github.com/repos/SixFive7/OutlookAI/releases/latest";

        /// <summary>
        /// The largest installer the updater takes. <c>Tools/Publish-Release.ps1</c> refuses to release a larger one, which no
        /// installed copy would take, and <c>Tools/Checks/check-pinned-constants.ps1</c> holds the two to the same number.
        /// </summary>
        public const long MaxDownloadBytes = 50L * 1024 * 1024; // 50 MB

        /// <summary>The slowest transfer worth waiting for, from which <see cref="DownloadTimeout"/> follows.</summary>
        private const long MinDownloadBytesPerSecond = 64 * 1024; // 64 KB/s

        private static readonly TimeSpan ApiTimeout = TimeSpan.FromMinutes(5);

        /// <summary>Long enough for the largest installer at the slowest transfer.</summary>
        private static readonly TimeSpan DownloadTimeout = TimeSpan.FromSeconds(MaxDownloadBytes / MinDownloadBytesPerSecond);

        public const string UpToDate = "up to date";

        /// <summary>What an update meets on the PC. A test gives it others.</summary>
        public sealed class Surroundings
        {
            /// <summary>Where a download goes.</summary>
            public string Temp { get; set; } = Path.GetTempPath();

            /// <summary><see cref="UpdateInstaller.RefusedCopy"/>.</summary>
            public string RefusedCopy { get; set; } = UpdateInstaller.RefusedCopy;

            /// <summary>The name of Outlook's process.</summary>
            public string Outlook { get; set; } = UpdateInstaller.OutlookProcess;

            /// <summary><see cref="UpdateInstaller.UninstallKey"/>.</summary>
            public string UninstallKey { get; set; } = UpdateInstaller.UninstallKey;

            public string SetupMutex { get; set; } = InstallerRunning.MutexName;
        }

        private readonly HttpClient _http;
        private readonly Version _loaded;
        private readonly string _signer;
        private readonly Action _checked;
        private readonly Action _changed;
        private readonly Surroundings _pc;
        private volatile string? _etag;
        private Process? _updateProcess;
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
            _checked = answered;
            _changed = changed;
            _pc = pc ?? new Surroundings();
        }

        /// <summary>Why the last check brought nothing, for a person; null when nothing went wrong.</summary>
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

        /// <summary>One check. Never throws. One at a time: the caller sees to that.</summary>
        /// <returns>Whether GitHub answered.</returns>
        public async Task<bool> RunAsync()
        {
            string? tempPath = null;
            bool installerHandedOff = false;
            // GitHub answered: whatever fails after that does not slow the poll down.
            bool reachedServer = false;
            try
            {
                object? release;
                string? newEtag = null;
                using (var request = new HttpRequestMessage(HttpMethod.Get, LatestRelease))
                using (var apiCts = new CancellationTokenSource(ApiTimeout))
                {
                    if (_etag != null)
                        request.Headers.IfNoneMatch.Add(new EntityTagHeaderValue(_etag));

                    // This reads the whole body too, so ApiTimeout covers it.
                    using (var response = await _http.SendAsync(request, apiCts.Token))
                    {
                        if (response.StatusCode == HttpStatusCode.NotModified)
                        {
                            reachedServer = true;
                            _checked();
                            LastError = null;
                            return true;
                        }

                        if (!response.IsSuccessStatusCode)
                        {
                            LastError = $"GitHub API returned {(int)response.StatusCode} {response.ReasonPhrase}";
                            return false;
                        }

                        reachedServer = true;
                        _checked();
                        LastError = null;

                        newEtag = response.Headers.ETag?.Tag;

                        release = JsonTree.Parse(await response.Content.ReadAsStringAsync());
                    }
                }

                string? tagName = JsonTree.Text(release, "tag_name");
                if (tagName == null)
                {
                    LastError = "GitHub release response was missing a tag_name.";
                    return true;
                }
                if (!Version.TryParse(tagName.TrimStart('v'), out Version? rv))
                {
                    LastError = $"Could not parse release version from tag '{tagName}'.";
                    return true;
                }

                // Only for an answer that is a release: with the tag of a garbled one, every later check would hear "not modified".
                _etag = newEtag;

                var remoteVersion = new Version(rv.Major, rv.Minor, rv.Build < 0 ? 0 : rv.Build, 0);
                var localVersion = new Version(_loaded.Major, _loaded.Minor, _loaded.Build, 0);

                if (remoteVersion <= localVersion)
                {
                    Status = UpToDate;
                    return true;
                }

                // An update that waits for Outlook to close is left alone. Without its process, it can be tried again.
                if (_updateProcess != null)
                {
                    if (!_updateProcess.HasExited)
                        return true;
                    _updateProcess.Dispose();
                    _updateProcess = null;
                }

                // The tag's own four parts, by which a person finds the release: the comparison above has a 0 for the last.
                Status = $"downloading v{rv}\u2026";

                // The installer by its name, else any OutlookAI*.exe. What makes either safe is the signature, checked below.
                string? downloadUrl = null;
                string? fallbackUrl = null;
                var expectedName = "OutlookAI-" + tagName + ".exe";
                foreach (object? asset in (List<object?>)JsonTree.Member(release, "assets")!)
                {
                    string? name = JsonTree.Text(asset, "name");
                    if (name == null || !name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                        continue;
                    if (string.Equals(name, expectedName, StringComparison.OrdinalIgnoreCase))
                    {
                        downloadUrl = JsonTree.Text(asset, "browser_download_url");
                        break;
                    }
                    if (fallbackUrl == null && name.StartsWith("OutlookAI", StringComparison.OrdinalIgnoreCase))
                        fallbackUrl = JsonTree.Text(asset, "browser_download_url");
                }
                if (downloadUrl == null)
                    downloadUrl = fallbackUrl;

                if (downloadUrl == null)
                {
                    LastError = "No installer asset found in latest release";
                    return true;
                }

                RemoveEarlierDownloads();
                tempPath = Path.Combine(_pc.Temp, UpdateInstaller.NewName());
                if (!CopyRefusedInstaller(rv, tempPath))
                {
                    using (var downloadCts = new CancellationTokenSource(DownloadTimeout))
                    using (var response2 = await _http.GetAsync(
                        downloadUrl, HttpCompletionOption.ResponseHeadersRead, downloadCts.Token))
                    {
                        response2.EnsureSuccessStatusCode();
                        var contentLength = response2.Content.Headers.ContentLength;
                        if (contentLength.HasValue && contentLength.Value > MaxDownloadBytes)
                        {
                            LastError = "Installer download too large";
                            return true;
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
                                            return true;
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

                string sigError = InstallerSignature.Refusal(tempPath, _signer);
                if (sigError.Length != 0)
                {
                    File.Delete(tempPath);
                    LastError = sigError;
                    return true;
                }

                // A hidden process waits for Outlook to close, runs the installer and deletes it. It lives until that is done, so the
                // check above starts no second one.
                _updateProcess = Process.Start(UpdateInstaller.Launcher(UpdateInstaller.Script(tempPath, _pc.Outlook, _pc.UninstallKey, _pc.SetupMutex)));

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
            }

            return reachedServer;
        }

        /// <summary>
        /// Deletes what earlier downloads left in the temp folder: a Windows shutdown ends the hidden process before it has
        /// run and deleted its installer, and each is 48 MB. One that still runs cannot be deleted, and stays.
        /// </summary>
        private void RemoveEarlierDownloads()
        {
            foreach (string file in Directory.GetFiles(_pc.Temp, "OutlookAI-*.exe"))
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
        private bool CopyRefusedInstaller(Version release, string target)
        {
            try
            {
                if (!UpdateInstaller.Installs(_pc.RefusedCopy, release))
                    return false;
                File.Copy(_pc.RefusedCopy, target);
                return InstallerSignature.Refusal(target, _signer).Length == 0;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                return false;
            }
        }
    }
}
