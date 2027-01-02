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
    /// Fetches, checks and unpacks the mail server's own .NET runtime. Every network call, file write, folder move and delete of this
    /// helper is in this class; it starts no program.
    /// <list type="number">
    /// <item>The package: Microsoft's win-x64 runtime zip for <see cref="ServerDotnetRuntime.Version"/>, from its fixed address
    /// (<see cref="PinnedUrl"/>) or, when it lies beside the installer under Microsoft's name and passes the check, that file. It goes
    /// into a work folder beside the runtime folder.</item>
    /// <item>The check, before anything is unpacked: its length and its SHA-512.</item>
    /// <item>The unpacking, into the work folder. A package with one entry that would land outside that folder is refused before anything
    /// is written.</item>
    /// <item>The swap: the old runtime folder is renamed into the work folder, and the new one into its place, so the runtime folder is
    /// never half of either. The work folder is deleted at the end, and one that an earlier run left at the start, unless the only
    /// runtime there is stands in it.</item>
    /// </list>
    /// It writes and deletes only the runtime folder (%LOCALAPPDATA%\OutlookAI\dotnet), the work folders beside it
    /// (<c>dotnet.setup-&lt;time&gt;</c>) and its log (<c>dotnet-setup.log</c>).
    /// </summary>
    public sealed class PrivateRuntime : IDisposable
    {
        /// <summary>
        /// Microsoft's runtime package for <see cref="ServerDotnetRuntime.Version"/>, as
        /// https://builds.dotnet.microsoft.com/dotnet/release-metadata/11.0/releases.json lists it: <c>runtime.files[]</c>, the entry
        /// named <c>dotnet-runtime-win-x64.zip</c>. Its length is the Content-Length of this address. For a new version take the version,
        /// the SHA-512 and the length from there; never use a hash computed from a download.
        /// </summary>
        public const string PinnedUrl = "https://builds.dotnet.microsoft.com/dotnet/Runtime/" + ServerDotnetRuntime.Version
            + "/" + PackageFileName;

        /// <summary>The package's file name, as Microsoft publishes it, and as setup looks for it beside the installer.</summary>
        public const string PackageFileName = "dotnet-runtime-" + ServerDotnetRuntime.Version + "-win-x64.zip";

        public const long PinnedLength = 39988260;

        /// <summary>The package's SHA-512, as <see cref="PinnedUrl"/> says.</summary>
        public const string PinnedSha512 = "4c7d4abf3ed22e536e88bdabe2e928eb1fce7ab42166eff8dae0e35634a13d6247a41493bb62cf85173c8ee0f380c28ee73545e976ab2e8373c70c82d362859d";

        /// <summary>
        /// How long the download waits for the answer to begin, which takes a while where a proxy reads the whole file first;
        /// <see cref="NextByteLimit"/> is for each next byte. Setup waits for this helper and holds its mutex meanwhile, and the add-in
        /// starts nothing while that is held.
        /// </summary>
        private static readonly TimeSpan SilenceLimit = TimeSpan.FromMinutes(2);
        private static readonly TimeSpan NextByteLimit = TimeSpan.FromSeconds(30);

        /// <summary>
        /// How often the package is asked for when each download breaks off half-way: four times <see cref="NextByteLimit"/> is
        /// <see cref="SilenceLimit"/>. After a try that brought nothing at all there is no other.
        /// </summary>
        private const int Tries = 4;

        /// <summary>How long a run goes on fetching the package once it has its turn. What comes after that is a matter of seconds.</summary>
        private static readonly TimeSpan RunTimeout = TimeSpan.FromMinutes(20);

        /// <summary>
        /// The claim a run takes, because setup, the add-in at an Outlook start, and the add-in of an Outlook that was opened again can
        /// all run this. A second run waits, and finds the runtime there.
        /// </summary>
        public const string ClaimName = @"Local\OutlookAI.RuntimeSetup";

        /// <summary>How long a run waits for another one: as long as that one can be fetching, and then some.</summary>
        private static readonly TimeSpan ClaimWait = RunTimeout + TimeSpan.FromMinutes(5);

        /// <summary>
        /// What setup and the add-in (<see cref="RuntimeSetupTool.Sentence"/>) read from the exit code. The log says what was done.
        /// </summary>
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

            /// <summary>A copy is there that has to be replaced, and a server runs on it, so it cannot be now. Nothing was fetched.</summary>
            InUse,
            DownloadFailed,
            PackageRejected,
            UnpackFailed,
            SwapFailed,

            /// <summary>The disk was full, while the package arrived or while it was unpacked.</summary>
            NoRoom,
        }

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

        /// <param name="root">The runtime folder: <see cref="ServerDotnetRuntime.DefaultRoot"/> in setup, another folder in a test.</param>
        /// <param name="package">What to fetch.</param>
        /// <param name="download">Opens the package's bytes: an HTTP GET in setup (<see cref="HttpDownload"/>), a file in a test.
        /// A read under way on them has to end when the token it was given is cancelled.</param>
        /// <param name="say">Gets a sentence for the person who waits, which setup shows above its bar.</param>
        /// <param name="silenceLimit">Another <see cref="SilenceLimit"/>, for a test.</param>
        /// <param name="nextByteLimit">Another <see cref="NextByteLimit"/>, for a test.</param>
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

        /// <summary>The log of the last run, beside the runtime folder.</summary>
        public static string LogPath(string root) => root + ServerDotnetRuntime.SetupLogSuffix;

        /// <summary>The folder in a work folder that the earlier runtime is set aside in.</summary>
        private const string Retired = "retired";

        /// <summary>What the name of a work folder starts with.</summary>
        public static string WorkFolderPrefix(string root) => Path.GetFileName(root) + ".setup-";

        /// <summary>
        /// What setup runs: puts the runtime into <see cref="ServerDotnetRuntime.DefaultRoot"/>, from the package in
        /// <paramref name="from"/> when that file exists, and from the network otherwise. Never throws: setup waits for this, and would
        /// wait for the window of a crash too.
        /// </summary>
        /// <param name="say">As the constructor's.</param>
        public static ExitCode Run(string? from, Action<string> say) => Run(from, ServerDotnetRuntime.DefaultRoot(), say);

        /// <summary>
        /// The same into another runtime folder, to try the real download and the rest without touching the installed runtime.
        /// </summary>
        public static ExitCode Run(string? from, string root, Action<string>? say = null)
        {
            PrivateRuntime? runtime = null;
            IDisposable? claim = null;
            try
            {
                // Before the log is opened, which is the other run's while that goes: without the claim this one leaves no line.
                claim = ProcessClaim.Take(ClaimName, ClaimWait);
                if (claim == null)
                    return ExitCode.Failed;

                using HttpClient http = InternetClient.Create(); // TryFetch and Receive hold the limits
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
        /// The exit code for an outcome. A server that can start all the same, on an older copy or on the PC's own .NET, is no failure
        /// to tell a person about: the add-in runs this again at every Outlook start.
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
        /// Leaves a complete runtime in the runtime folder, or the folder as it was. Does nothing when it already has
        /// <see cref="ServerDotnetRuntime.Version"/>.
        /// </summary>
        /// <param name="stagedPackage">
        /// Where setup looks for a package on this PC, to use in place of the download; null when it is not setup that asks. Setup also
        /// has a runtime that lost a file unpacked anew. The add-in does not at an Outlook start: where a virus scanner takes the same
        /// file away each time, every start would fetch 40 MB.
        /// </param>
        public Outcome Ensure(string? stagedPackage, CancellationToken cancel)
        {
            Log("OutlookAI.RuntimeSetup: .NET " + ServerDotnetRuntime.Version + " into " + _root);
            RemoveWorkFolders();
            if (ServerDotnetRuntime.IsInstalled(_root))
            {
                if (stagedPackage == null || !ServerDotnetRuntime.HasLostAFile(_root))
                {
                    Log("already installed");
                    return Outcome.AlreadyInstalled;
                }

                Log("the runtime there has lost a file, so it is put there anew");
            }

            if (ServerDotnetRuntime.VersionsIn(_root).Any(v => IsHeld(ServerDotnetRuntime.HostResolver(_root, v))))
            {
                Log("a program runs on the runtime there, so it cannot be replaced now; the next run tries again");
                return Outcome.InUse;
            }

            // No server can start on it, nor look for the PC's own .NET while it is there. Without it every Outlook start tries again.
            if (ServerDotnetRuntime.HasLostAFile(_root))
                DeleteTree(_root);

            string work = _root + ".setup-" + DateTime.UtcNow.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture);
            string package = Path.Combine(work, "package.zip");
            string unpacked = Path.Combine(work, "runtime");
            string retired = Path.Combine(work, Retired);
            try
            {
                Directory.CreateDirectory(work);
                Outcome? failed = (IsStaged(stagedPackage, package) ? null : Fetch(package, cancel) ?? Check(package)) ?? Unpack(package, unpacked);
                return failed ?? Swap(unpacked, retired);
            }
            finally
            {
                RemoveWorkFolders();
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
                // Its last line did not fit on the disk.
            }
        }

        /// <summary>Whether something holds <paramref name="file"/>: Windows lets nobody open the file of loaded code for writing.</summary>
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

        /// <summary>Whether it is one of Windows' two codes for a full disk, ERROR_DISK_FULL and ERROR_HANDLE_DISK_FULL.</summary>
        private static bool SaysDiskFull(Exception ex) => ex.HResult == unchecked((int)0x80070070) || ex.HResult == unchecked((int)0x80070027);

        /// <summary>
        /// Where the archive's entry <paramref name="entryName"/> lands under <paramref name="target"/>; null when that is anywhere
        /// else: outside the folder by <c>..</c> or a rooted name, the folder itself, or a stream of a file (a colon).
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

        /// <summary>
        /// Takes the package from <paramref name="stagedPackage"/>. False when it is not there, or is not the one that is pinned, as a
        /// copy that broke off: the download can still bring it.
        /// </summary>
        private bool IsStaged(string? stagedPackage, string package)
        {
            if (string.IsNullOrEmpty(stagedPackage))
                return false;
            if (!File.Exists(stagedPackage))
            {
                Log("no package at " + stagedPackage);
                return false;
            }

            Log("package from " + stagedPackage);
            try
            {
                File.Copy(stagedPackage!, package);
                // A copy is read-only when its source is, and could then neither be written over by the download nor deleted.
                File.SetAttributes(package, FileAttributes.Normal);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log("it could not be copied: " + ex.Message);
                return false;
            }

            return Check(package) == null;
        }

        private Outcome? Fetch(string package, CancellationToken cancel)
        {
            for (int attempt = 1; !TryFetch(package, cancel); attempt++)
            {
                if (_diskWasFull)
                    return Outcome.NoRoom;
                if (_arrived == 0 || attempt == Tries || cancel.IsCancellationRequested)
                    return Outcome.DownloadFailed;
                _say?.Invoke("The download of the mail server's .NET runtime broke off. Asking for it again...");
            }

            return null;
        }

        private bool TryFetch(string package, CancellationToken cancel)
        {
            _arrived = 0;
            using var quiet = CancellationTokenSource.CreateLinkedTokenSource(cancel);
            try
            {
                Log("downloading " + _package.Url);
                quiet.CancelAfter(_silenceLimit);
                using (Stream source = _download(_package.Url, quiet.Token))
                using (var target = new FileStream(package, FileMode.Create, FileAccess.Write, FileShare.None))
                    Receive(source, target, quiet);
                return true;
            }
            catch (Exception ex) when (quiet.IsCancellationRequested)
            {
                // Whatever the read ended with: each framework gives another exception for a connection that is closed under it.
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
                    File.WriteAllText(Path.Combine(target, ServerDotnetRuntime.CountFile), ServerDotnetRuntime.FilesIn(target).ToString(CultureInfo.InvariantCulture));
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
            try
            {
                if (Directory.Exists(_root))
                {
                    Directory.Move(_root, retired);
                    Log("the earlier runtime folder is set aside");
                }

                Directory.Move(unpacked, _root);
                Log("installed");
                return Outcome.Installed;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                // The earlier one gets its place back with the work folder's end.
                Log("swap failed: " + ex.GetType().Name + ": " + ex.Message);
                return Outcome.SwapFailed;
            }
        }

        /// <summary>
        /// Deletes the work folders, this run's and those of earlier ones. Where the runtime that was set aside in one has no working one in
        /// its place and cannot go back there, its folder stays: without a network there is no other, and the next run tries again.
        /// </summary>
        private void RemoveWorkFolders()
        {
            string parent = Path.GetDirectoryName(_root)!;
            string prefix = WorkFolderPrefix(_root);
            if (!Directory.Exists(parent))
                return;

            foreach (string folder in Directory.GetDirectories(parent, prefix + "*"))
            {
                // The pattern matches short 8.3 names too.
                if (!Path.GetFileName(folder).StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    continue;
                string retired = Path.Combine(folder, Retired);
                TakeBack(retired);
                if ((!Directory.Exists(retired) || HasRuntime()) && DeleteTree(folder))
                    Log("removed " + folder);
            }
        }

        private bool HasRuntime() => ServerDotnetRuntime.VersionsIn(_root).Count > 0;

        /// <summary>
        /// Gives the earlier runtime its place again when the second rename of <see cref="Swap"/> failed, or a run was ended before it:
        /// setup ends this helper by force, and the server can start on that one until a new one has arrived. An empty folder in its
        /// place goes.
        /// </summary>
        private void TakeBack(string retired)
        {
            if (!Directory.Exists(retired) || HasRuntime())
                return;
            try
            {
                if (Directory.Exists(_root))
                    Directory.Delete(_root);
                Directory.Move(retired, _root);
                Log("the earlier runtime folder, which had been set aside, is back");
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log("the earlier runtime folder could not be put back: " + ex.Message);
            }
        }

        /// <summary>Whether the folder is gone.</summary>
        private bool DeleteTree(string folder)
        {
            try
            {
                if (Directory.Exists(folder))
                    Directory.Delete(folder, recursive: true);
                return true;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log("could not delete " + folder + ": " + ex.Message + " - the next run tries again");
                return false;
            }
        }

        /// <summary>A line in the log, or none where the disk is full: the exit code says what the run did.</summary>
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
        /// The package's bytes from <paramref name="http"/>. The response is disposed when the token is cancelled, because the .NET
        /// Framework, which this helper runs on, does not end a read for a token: without this a server that goes quiet half-way would
        /// hold setup for ever.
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
        /// Writes what arrives, at most one byte more than the pinned length, which is enough for a longer package to be refused. Says at
        /// every megabyte how far it is, gives each read its time, and throws when the connection ends too early.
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

            // The .NET Framework ends the stream without an error when the connection closes before its time.
            if (_arrived < _package.Length)
            {
                throw new IOException("the connection ended after " + _arrived.ToString(CultureInfo.InvariantCulture) + " of "
                    + _package.Length.ToString(CultureInfo.InvariantCulture) + " bytes");
            }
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
