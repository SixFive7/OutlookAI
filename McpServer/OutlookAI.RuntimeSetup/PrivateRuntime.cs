// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using OutlookAI.Core.AddIn;

namespace OutlookAI.RuntimeSetup
{
    /// <summary>
    /// THE ONE CLASS THAT FETCHES, CHECKS AND UNPACKS THE MAIL SERVER'S PRIVATE .NET RUNTIME (Q172,
    /// decided by the maintainer 2026-11-18). Every network call, file write, folder move and delete
    /// this helper makes is in here, so there is one place to vet them (stream S's rule that risky
    /// calls live in named classes).
    /// <list type="number">
    /// <item>The package: Microsoft's own win-x64 runtime zip for <see cref="ServerDotnetRuntime.Version"/>,
    /// from its fixed address (<see cref="PinnedUrl"/>) - or, when one lies beside the installer under
    /// Microsoft's own name, that file - copied into a work folder beside the runtime folder, never
    /// more than one byte past the pinned length.</item>
    /// <item>The check, before anything is unpacked: the length and the SHA-512 Microsoft's release
    /// metadata publishes for that file (<see cref="PinnedLength"/>, <see cref="PinnedSha512"/>).</item>
    /// <item>The unpack, into the work folder: every entry's place is worked out first, against the
    /// work folder's full path, and a package with one entry that would land outside it is refused
    /// whole, with nothing written (zip-slip). Then <see cref="ServerDotnetRuntime.IsInstalled(string)"/> must hold
    /// for what was unpacked.</item>
    /// <item>The swap: the old runtime folder, when there is one, is renamed into the work folder, and
    /// the new one renamed into its place, so the runtime folder is the old copy or the whole new one,
    /// never half of either. The work folder is deleted at the end, and a work folder an earlier run
    /// left behind at the start.</item>
    /// </list>
    /// It writes and deletes nowhere else: the runtime folder (%LOCALAPPDATA%\OutlookAI\dotnet), the work
    /// folders beside it (<c>dotnet.setup-&lt;time&gt;</c>), and its log beside them
    /// (<c>dotnet-setup.log</c>). It starts no program.
    /// </summary>
    public sealed class PrivateRuntime : IDisposable
    {
        /// <summary>
        /// Microsoft's runtime package for <see cref="ServerDotnetRuntime.Version"/>, as
        /// https://builds.dotnet.microsoft.com/dotnet/release-metadata/11.0/releases.json lists it: release
        /// 11.0.1 (2026-12-08, a security release), <c>runtime.files[]</c>, the entry named
        /// <c>dotnet-runtime-win-x64.zip</c>. Read 2026-12-28; its length is that address's Content-Length
        /// the same day. A new version is a deliberate edit of all three from that file, never a hash
        /// computed from a download.
        /// </summary>
        public const string PinnedUrl = "https://builds.dotnet.microsoft.com/dotnet/Runtime/" + ServerDotnetRuntime.Version
            + "/" + PackageFileName;

        /// <summary>The package's file name, as Microsoft publishes it - and as setup looks for it beside the installer.</summary>
        public const string PackageFileName = "dotnet-runtime-" + ServerDotnetRuntime.Version + "-win-x64.zip";

        /// <summary>The package's length in bytes (<see cref="PinnedUrl"/>).</summary>
        public const long PinnedLength = 39988260;

        /// <summary>The package's SHA-512, as the release metadata prints it (<see cref="PinnedUrl"/>).</summary>
        public const string PinnedSha512 = "4c7d4abf3ed22e536e88bdabe2e928eb1fce7ab42166eff8dae0e35634a13d6247a41493bb62cf85173c8ee0f380c28ee73545e976ab2e8373c70c82d362859d";

        /// <summary>
        /// How long the download waits: for the answer to begin, where a proxy that reads the whole file first takes its
        /// time, and then for each next byte. Setup waits on this helper and holds its mutex meanwhile, and the add-in
        /// starts nothing while that is held.
        /// </summary>
        private static readonly TimeSpan SilenceLimit = TimeSpan.FromMinutes(2);
        private static readonly TimeSpan NextByteLimit = TimeSpan.FromSeconds(30);

        /// <summary>
        /// How often the package is asked for while each download breaks off half-way: 4 waits for a next byte come to
        /// <see cref="SilenceLimit"/>. A try that brought nothing at all is the last.
        /// </summary>
        private const int Tries = 4;

        /// <summary>The longest the whole run may take.</summary>
        private static readonly TimeSpan RunTimeout = TimeSpan.FromMinutes(20);

        /// <summary>
        /// The claim a run takes, one at a time: setup, the add-in at an Outlook start, and the add-in of an Outlook that
        /// was closed and opened again while the first run still downloads. A second one waits, and finds the runtime there.
        /// </summary>
        public const string ClaimName = @"Local\OutlookAI.RuntimeSetup";

        /// <summary>How long a run waits for another one: longer than that one can take.</summary>
        private static readonly TimeSpan ClaimWait = RunTimeout + TimeSpan.FromMinutes(5);

        /// <summary>What setup, and the add-in's <see cref="RuntimeSetupTool.Sentence"/>, read from the exit code. The log says which of the two ways 0 came about.</summary>
        public enum ExitCode
        {
            Ready = 0,
            BadArguments = 2,
            DownloadFailed = 10,
            PackageRejected = 11,
            UnpackFailed = 12,
            SwapFailed = 13,
            Failed = 14,
            NoRoom = 15,
        }

        /// <summary>What <see cref="Ensure"/> did.</summary>
        public enum Outcome
        {
            AlreadyInstalled,
            Installed,

            /// <summary>An older copy is there and a server runs on it, so it cannot be replaced now, and nothing was fetched.</summary>
            OlderInUse,
            DownloadFailed,
            PackageRejected,
            UnpackFailed,
            SwapFailed,

            /// <summary>The disk was full, while the package arrived or while it was unpacked.</summary>
            NoRoom,
        }

        /// <summary>A package: where it comes from, and the length and SHA-512 it must have.</summary>
        public sealed class Package
        {
            public Package(Uri url, long length, string sha512)
            {
                Url = url;
                Length = length;
                Sha512 = sha512;
            }

            public Uri Url { get; }

            public long Length { get; }

            public string Sha512 { get; }

            /// <summary>The one setup installs.</summary>
            public static Package Pinned { get; } = new Package(new Uri(PinnedUrl), PinnedLength, PinnedSha512);
        }

        private readonly string _root;
        private readonly Package _package;
        private readonly Func<Uri, CancellationToken, Stream> _download;
        private readonly Action<string>? _say;
        private readonly TimeSpan _silenceLimit;
        private readonly TimeSpan _nextByteLimit;
        private readonly StreamWriter _log;
        private long _arrived;
        private bool _diskWasFull;

        /// <param name="root">The runtime folder: <see cref="ServerDotnetRuntime.DefaultRoot"/> in setup, a scratch folder in a test.</param>
        /// <param name="package">What to fetch, and what it must hash to.</param>
        /// <param name="download">Opens the package's bytes: an HTTP GET in setup (<see cref="HttpDownload"/>), a file in a test.
        /// A read under way on them has to end when the token it was given is cancelled.</param>
        /// <param name="say">Gets a sentence for the person who waits, whenever another one is true: setup shows it above its bar.</param>
        /// <param name="silenceLimit"><see cref="SilenceLimit"/> unless a test says less.</param>
        /// <param name="nextByteLimit"><see cref="NextByteLimit"/> unless a test says less.</param>
        public PrivateRuntime(string root, Package package, Func<Uri, CancellationToken, Stream> download, Action<string>? say = null, TimeSpan? silenceLimit = null, TimeSpan? nextByteLimit = null)
        {
            _root = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            _package = package;
            _download = download;
            _say = say;
            _silenceLimit = silenceLimit ?? SilenceLimit;
            _nextByteLimit = nextByteLimit ?? NextByteLimit;
            Directory.CreateDirectory(Path.GetDirectoryName(_root)!);
            _log = new StreamWriter(LogPath(_root), append: false, new UTF8Encoding(false)) { AutoFlush = true };
        }

        /// <summary>The log of the last run, beside the runtime folder: <c>dotnet-setup.log</c>.</summary>
        public static string LogPath(string root) => root + ServerDotnetRuntime.SetupLogSuffix;

        /// <summary>The prefix of a work folder's name, beside the runtime folder: <c>dotnet.setup-</c>.</summary>
        public static string WorkFolderPrefix(string root) => Path.GetFileName(root) + ".setup-";

        /// <summary>
        /// What setup runs: the runtime into <see cref="ServerDotnetRuntime.DefaultRoot"/>, from the package
        /// in <paramref name="from"/> (<see cref="PackageFileName"/>) when that file exists and from the
        /// network otherwise. Never throws: setup is waiting, and an unhandled exception could leave a
        /// crash dialog it waits on.
        /// </summary>
        /// <param name="say">As the constructor's.</param>
        public static ExitCode Run(string? from, Action<string> say) => Run(from, ServerDotnetRuntime.DefaultRoot(), say);

        /// <summary>
        /// <see cref="Run(string, Action{string})"/> into another runtime folder: the whole of what setup gets - the real
        /// download, the checks, the unpack and the swap - for a proof against a scratch folder (Q172
        /// phase 4). Setup's helper never names one: its only argument is <c>--from</c>.
        /// </summary>
        public static ExitCode Run(string? from, string root, Action<string>? say = null)
        {
            PrivateRuntime? runtime = null;
            IDisposable? claim = null;
            try
            {
                // Before the log is opened, which is the other run's while it goes: without the claim this one leaves no line.
                claim = ProcessClaim.Take(ClaimName, ClaimWait);
                if (claim == null)
                    return ExitCode.Failed;

                using var http = new HttpClient { Timeout = Timeout.InfiniteTimeSpan }; // Fetch holds the limits
                runtime = new PrivateRuntime(root, Package.Pinned, HttpDownload(http), say);
                using var cancel = new CancellationTokenSource(RunTimeout);
                string? staged = string.IsNullOrEmpty(from) ? null : Path.Combine(from, PackageFileName);
                Outcome outcome = runtime.Ensure(staged, cancel.Token);
                bool serverCanStart = ServerDotnetRuntime.IsAvailable(root);
                runtime.Log("outcome: " + outcome + (serverCanStart ? "; the mail server has a runtime to run on" : ""));
                return ToExitCode(outcome, serverCanStart);
            }
            catch (Exception ex)
            {
                runtime?.Log("failed: " + ex.GetType().Name + ": " + ex.Message);
                return ExitCode.Failed;
            }
            finally
            {
                runtime?.Dispose();
                claim?.Dispose();
            }
        }

        /// <summary>
        /// The exit code setup reads for an outcome. A server that can start all the same, on an older copy or on the
        /// machine's own .NET, is no failure to tell a person about: the add-in runs this again at every Outlook start.
        /// </summary>
        public static ExitCode ToExitCode(Outcome outcome, bool serverCanStart)
        {
            if (serverCanStart)
                return ExitCode.Ready;
            switch (outcome)
            {
                case Outcome.AlreadyInstalled:
                case Outcome.Installed:
                    return ExitCode.Ready;
                case Outcome.DownloadFailed:
                    return ExitCode.DownloadFailed;
                case Outcome.PackageRejected:
                    return ExitCode.PackageRejected;
                case Outcome.UnpackFailed:
                    return ExitCode.UnpackFailed;
                case Outcome.SwapFailed:
                    return ExitCode.SwapFailed;
                case Outcome.NoRoom:
                    return ExitCode.NoRoom;
                default:
                    return ExitCode.Failed;
            }
        }

        /// <summary>
        /// Leaves a complete runtime in the runtime folder, or the folder as it was. Does nothing more
        /// when the folder already holds <see cref="ServerDotnetRuntime.Version"/>.
        /// </summary>
        /// <param name="stagedPackage">A package on disk to use instead of the network, when it exists.</param>
        public Outcome Ensure(string? stagedPackage, CancellationToken cancel)
        {
            Log("OutlookAI.RuntimeSetup: .NET " + ServerDotnetRuntime.Version + " into " + _root);
            RemoveWorkFolders();
            if (ServerDotnetRuntime.IsInstalled(_root))
            {
                Log("already installed");
                return Outcome.AlreadyInstalled;
            }

            if (ServerDotnetRuntime.VersionsIn(_root).Any(v => IsHeld(ServerDotnetRuntime.HostResolver(_root, v))))
            {
                Log("a program runs on the older runtime there, so it cannot be replaced now; the next run tries again");
                return Outcome.OlderInUse;
            }

            string work = _root + ".setup-" + DateTime.UtcNow.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            string package = Path.Combine(work, "package.zip");
            string unpacked = Path.Combine(work, "runtime");
            string retired = Path.Combine(work, "retired");
            try
            {
                Directory.CreateDirectory(work);
                Outcome? failed = Fetch(stagedPackage, package, cancel) ?? Check(package) ?? Unpack(package, unpacked);
                return failed ?? Swap(unpacked, retired);
            }
            finally
            {
                DeleteTree(work);
            }
        }

        public void Dispose()
        {
            try
            {
                _log.Dispose();
            }
            catch (IOException)
            {
                // Its last line did not fit on the disk (Log).
            }
        }

        /// <summary>Whether something holds <paramref name="file"/>: Windows opens the file of loaded code to nobody for writing.</summary>
        private static bool IsHeld(string file)
        {
            try
            {
                using (new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite))
                    return false;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                return true;
            }
        }

        /// <summary>Windows' two codes for a full disk, ERROR_DISK_FULL and ERROR_HANDLE_DISK_FULL, as .NET hands them on.</summary>
        private static bool SaysDiskFull(Exception ex) => ex.HResult == unchecked((int)0x80070070) || ex.HResult == unchecked((int)0x80070027);

        /// <summary>
        /// Where an archive entry named <paramref name="entryName"/> lands under <paramref name="target"/>,
        /// or null when its name would put it anywhere else: outside the folder by <c>..</c> or a rooted
        /// name, on the folder itself, or into a stream of a file (a colon). Checked against the folder's
        /// full path, for every entry, before any is written.
        /// </summary>
        public static string? PlaceOf(string target, string entryName)
        {
            if (string.IsNullOrEmpty(entryName) || entryName.IndexOf(':') >= 0)
                return null;

            try
            {
                string targetFull = Path.GetFullPath(target).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                    + Path.DirectorySeparatorChar;
                string place = Path.GetFullPath(Path.Combine(targetFull, entryName));
                if (!place.StartsWith(targetFull, StringComparison.OrdinalIgnoreCase))
                    return null;
                return place.Length > targetFull.Length ? place : null;
            }
            catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException || ex is PathTooLongException)
            {
                return null;
            }
        }

        private Outcome? Fetch(string? stagedPackage, string package, CancellationToken cancel)
        {
            for (int attempt = 1; !TryFetch(stagedPackage, package, cancel); attempt++)
            {
                if (_diskWasFull)
                    return Outcome.NoRoom;
                if (_arrived == 0 || attempt == Tries || cancel.IsCancellationRequested)
                    return Outcome.DownloadFailed;
                _say?.Invoke("The download of the mail server's .NET runtime broke off. Asking for it again...");
            }

            return null;
        }

        private bool TryFetch(string? stagedPackage, string package, CancellationToken cancel)
        {
            _arrived = 0;
            using var quiet = CancellationTokenSource.CreateLinkedTokenSource(cancel);
            try
            {
                if (!string.IsNullOrEmpty(stagedPackage) && File.Exists(stagedPackage))
                {
                    Log("package from " + stagedPackage);
                    File.Copy(stagedPackage, package);
                    return true;
                }

                if (!string.IsNullOrEmpty(stagedPackage))
                    Log("no package at " + stagedPackage);
                Log("downloading " + _package.Url);
                quiet.CancelAfter(_silenceLimit);
                using (Stream source = _download(_package.Url, quiet.Token))
                using (var target = new FileStream(package, FileMode.Create, FileAccess.Write, FileShare.None))
                    Receive(source, target, quiet);
                return true;
            }
            catch (Exception ex) when (quiet.IsCancellationRequested)
            {
                // Whatever the read ended with: a connection that is closed under it gives another exception on each framework.
                Log("download failed: " + (cancel.IsCancellationRequested
                    ? "it was not done within the time for the whole run"
                    : "nothing arrived for " + (_arrived == 0 ? _silenceLimit : _nextByteLimit).TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " seconds")
                    + " (" + ex.GetType().Name + ")");
                return false;
            }
            catch (Exception ex) when (ex is IOException || ex is HttpRequestException || ex is OperationCanceledException
                                       || ex is UnauthorizedAccessException || ex is InvalidOperationException)
            {
                Log("download failed: " + ex.GetType().Name + ": " + ex.Message);
                _diskWasFull = SaysDiskFull(ex);
                return false;
            }
        }

        private Outcome? Check(string package)
        {
            long length = new FileInfo(package).Length;
            if (length != _package.Length)
            {
                Log("rejected: " + length.ToString(CultureInfo.InvariantCulture) + " bytes, where "
                    + _package.Length.ToString(CultureInfo.InvariantCulture) + " are pinned");
                return Outcome.PackageRejected;
            }

            string actual = Sha512Of(package);
            if (!string.Equals(actual, _package.Sha512, StringComparison.OrdinalIgnoreCase))
            {
                Log("rejected: SHA-512 " + actual + ", where " + _package.Sha512 + " is pinned");
                return Outcome.PackageRejected;
            }

            Log("package checked: " + length.ToString(CultureInfo.InvariantCulture) + " bytes, SHA-512 as pinned");
            return null;
        }

        private Outcome? Unpack(string package, string target)
        {
            try
            {
                using (ZipArchive zip = ZipFile.OpenRead(package))
                {
                    var places = new List<KeyValuePair<ZipArchiveEntry, string>>();
                    foreach (ZipArchiveEntry entry in zip.Entries)
                    {
                        string? place = PlaceOf(target, entry.FullName);
                        if (place == null)
                        {
                            Log("rejected: the entry '" + entry.FullName + "' would land outside " + target + "; nothing was unpacked");
                            return Outcome.PackageRejected;
                        }

                        places.Add(new KeyValuePair<ZipArchiveEntry, string>(entry, place));
                    }

                    foreach (KeyValuePair<ZipArchiveEntry, string> item in places)
                    {
                        if (item.Key.FullName.EndsWith("/", StringComparison.Ordinal) || item.Key.FullName.EndsWith("\\", StringComparison.Ordinal))
                        {
                            Directory.CreateDirectory(item.Value);
                            continue;
                        }

                        Directory.CreateDirectory(Path.GetDirectoryName(item.Value)!);
                        item.Key.ExtractToFile(item.Value, overwrite: false);
                    }

                    Log("unpacked " + places.Count.ToString(CultureInfo.InvariantCulture) + " entries");
                }
            }
            catch (Exception ex) when (ex is IOException || ex is InvalidDataException || ex is UnauthorizedAccessException
                                       || ex is NotSupportedException || ex is ArgumentException)
            {
                Log("unpack failed: " + ex.GetType().Name + ": " + ex.Message);
                return SaysDiskFull(ex) ? Outcome.NoRoom : Outcome.UnpackFailed;
            }

            if (!ServerDotnetRuntime.IsInstalled(target))
            {
                Log("unpack failed: the package holds no runtime " + ServerDotnetRuntime.Version);
                return Outcome.UnpackFailed;
            }

            return null;
        }

        private Outcome Swap(string unpacked, string retired)
        {
            bool movedAway = false;
            try
            {
                if (Directory.Exists(_root))
                {
                    Directory.Move(_root, retired);
                    movedAway = true;
                    Log("the earlier runtime folder is set aside");
                }

                Directory.Move(unpacked, _root);
                Log("installed");
                return Outcome.Installed;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log("swap failed: " + ex.GetType().Name + ": " + ex.Message);
                if (movedAway && !Directory.Exists(_root))
                {
                    try
                    {
                        Directory.Move(retired, _root);
                        Log("the earlier runtime folder is back");
                    }
                    catch (Exception back) when (back is IOException || back is UnauthorizedAccessException)
                    {
                        Log("the earlier runtime folder could not be put back: " + back.Message);
                    }
                }

                return Outcome.SwapFailed;
            }
        }

        private void RemoveWorkFolders()
        {
            string parent = Path.GetDirectoryName(_root)!;
            string prefix = WorkFolderPrefix(_root);
            if (!Directory.Exists(parent))
                return;

            foreach (string folder in Directory.GetDirectories(parent, prefix + "*"))
            {
                // The pattern also matches short 8.3 names; the folder's own name must carry the prefix.
                if (!Path.GetFileName(folder).StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    continue;
                DeleteTree(folder);
                Log("removed " + folder + ", which an earlier run left behind");
            }
        }

        private void DeleteTree(string folder)
        {
            try
            {
                if (Directory.Exists(folder))
                    Directory.Delete(folder, recursive: true);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log("could not delete " + folder + ": " + ex.Message + " - the next run tries again");
            }
        }

        /// <summary>A line in the log, or none where the disk is full: what the run did counts, and its exit code says that.</summary>
        private void Log(string line)
        {
            try
            {
                _log.WriteLine(DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture) + " " + line);
            }
            catch (IOException)
            {
            }
        }

        /// <summary>
        /// The package's bytes from <paramref name="http"/>. The response is disposed when the token is cancelled, because
        /// the .NET Framework, which this helper runs on, does not end a read under way for a token: a server that went
        /// quiet half-way held setup for ever (measured 2026-12-28: still waiting after 60 seconds with a limit of 6).
        /// </summary>
        public static Func<Uri, CancellationToken, Stream> HttpDownload(HttpClient http)
        {
            return (uri, cancel) =>
            {
                HttpResponseMessage response = http.GetAsync(uri, HttpCompletionOption.ResponseHeadersRead, cancel).GetAwaiter().GetResult();
                cancel.Register(response.Dispose);
                response.EnsureSuccessStatusCode();
                return response.Content.ReadAsStreamAsync().GetAwaiter().GetResult();
            };
        }

        /// <summary>
        /// Writes what arrives, up to one byte more than the pinned length - a longer package is refused by its length
        /// anyway - says at every megabyte how far it is, and gives each read its time before <paramref name="quiet"/> cancels it.
        /// </summary>
        private void Receive(Stream source, Stream target, CancellationTokenSource quiet)
        {
            const long Megabyte = 1000 * 1000;
            byte[] buffer = new byte[81920];
            int read;
            do
            {
                quiet.CancelAfter(_arrived == 0 ? _silenceLimit : _nextByteLimit);
                read = source.ReadAsync(buffer, 0, buffer.Length, quiet.Token).GetAwaiter().GetResult();
                read = (int)Math.Min(read, _package.Length + 1 - _arrived);
                target.Write(buffer, 0, read);
                if ((_arrived + read) / Megabyte > _arrived / Megabyte)
                {
                    _say?.Invoke("Downloading the mail server's .NET runtime: " + ((_arrived + read) / Megabyte).ToString(CultureInfo.InvariantCulture)
                        + " of " + ((_package.Length + Megabyte - 1) / Megabyte).ToString(CultureInfo.InvariantCulture) + " MB...");
                }

                _arrived += read;
            }
            while (read > 0 && _arrived <= _package.Length);
        }

        private static string Sha512Of(string path)
        {
            using (SHA512 sha = SHA512.Create())
            using (FileStream stream = File.OpenRead(path))
            {
                return Hex.Lower(sha.ComputeHash(stream));
            }
        }
    }
}
