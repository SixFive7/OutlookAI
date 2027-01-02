// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

using OutlookAI.Core.AddIn;
using OutlookAI.RuntimeSetup;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The helper setup runs to put the mail server's private .NET runtime in place: what it installs, what it refuses, and that
/// the runtime folder is the old copy or the whole new one and never half of either. Every package here is a small zip made by
/// the test, in the layout of Microsoft's, with its own length and SHA-512, and its "download" a file: nothing touches the
/// network or the real %LOCALAPPDATA%\OutlookAI. The real package is pinned in
/// <see cref="ThePinnedPackageIsMicrosoftsRuntimeZip"/> and fetched only by setup.
/// </summary>
public sealed class PrivateRuntimeTests : IDisposable
{
    private readonly string _scratch = Path.Combine(Path.GetTempPath(), "OutlookAI-PrivateRuntimeTests-" + Guid.NewGuid().ToString("N"));

    public PrivateRuntimeTests() => Directory.CreateDirectory(_scratch);

    public void Dispose() => ScratchFiles.TryDeleteTree(_scratch);

    private string Root => Path.Combine(_scratch, "OutlookAI", ServerDotnetRuntime.FolderName);

    /// <summary>The two files <see cref="ServerDotnetRuntime.IsInstalled(string)"/> looks for, and one more, as Microsoft's zip has them.</summary>
    private static readonly string[] RuntimeLayout =
    {
        "host/fxr/" + ServerDotnetRuntime.Version + "/hostfxr.dll",
        "shared/Microsoft.NETCore.App/" + ServerDotnetRuntime.Version + "/System.Private.CoreLib.dll",
        "dotnet.exe",
    };

    /// <summary>A zip of <paramref name="entries"/>, each holding its own name, written under the scratch folder.</summary>
    private string Zip(string name, params string[] entries)
    {
        string path = Path.Combine(_scratch, name);
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            foreach (string entry in entries)
            {
                using Stream s = zip.CreateEntry(entry).Open();
                byte[] bytes = Encoding.UTF8.GetBytes("content of " + entry);
                s.Write(bytes, 0, bytes.Length);
            }
        }

        return path;
    }

    /// <summary>The package a file is: its own length and SHA-512, at an address no test fetches.</summary>
    private static PrivateRuntime.Package PackageOf(string path)
    {
        byte[] bytes = File.ReadAllBytes(path);
        return new PrivateRuntime.Package(new Uri("https://example.invalid/" + Path.GetFileName(path)), bytes.Length, Convert.ToHexStringLower(SHA512.HashData(bytes)));
    }

    /// <summary>A "download" that opens <paramref name="path"/>, and counts how often it was asked.</summary>
    private sealed class FileDownload
    {
        private readonly string? _path;

        public FileDownload(string? path) => _path = path;

        public int Calls { get; private set; }

        /// <summary>How many of the first calls end half-way in a connection that breaks.</summary>
        public int BreaksOff { get; init; }

        /// <summary>What such a call ends with; null for an end like that of a whole download.</summary>
        public IOException? Ending { get; init; } = new IOException("the connection was closed");

        public Stream Open(Uri uri, CancellationToken cancel)
        {
            Calls++;
            if (_path == null)
                throw new HttpRequestException("no network in this test");
            return Calls > BreaksOff ? File.OpenRead(_path) : new BrokenStream(File.ReadAllBytes(_path), Ending);
        }
    }

    /// <summary>Half of the bytes, and then the exception of a connection that was cut, or nothing more.</summary>
    private sealed class BrokenStream : MemoryStream
    {
        private readonly IOException? _ending;

        public BrokenStream(byte[] bytes, IOException? ending)
            : base(bytes, 0, bytes.Length / 2)
        {
            _ending = ending;
        }

        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            Position < Length || _ending == null ? base.ReadAsync(buffer, offset, count, cancellationToken) : throw _ending;
    }

    private PrivateRuntime.Outcome Ensure(PrivateRuntime.Package package, FileDownload download, string? staged = null, List<string>? said = null)
    {
        using var runtime = new PrivateRuntime(Root, package, download.Open, said == null ? null : said.Add);
        return runtime.Ensure(staged, CancellationToken.None);
    }

    private string[] WorkFolders() =>
        Directory.GetDirectories(Path.GetDirectoryName(Root)!, PrivateRuntime.WorkFolderPrefix(Root) + "*");

    private string Log() => File.ReadAllText(PrivateRuntime.LogPath(Root));

    [Fact]
    public void ThePinnedPackageIsMicrosoftsRuntimeZip()
    {
        Assert.Equal("11.0.1", ServerDotnetRuntime.Version);
        Assert.Equal("dotnet-runtime-11.0.1-win-x64.zip", PrivateRuntime.PackageFileName);
        Assert.Equal("https://builds.dotnet.microsoft.com/dotnet/Runtime/11.0.1/dotnet-runtime-11.0.1-win-x64.zip", PrivateRuntime.PinnedUrl);
        Assert.Equal(39988260, PrivateRuntime.PinnedLength);
        Assert.Matches("^[0-9a-f]{128}$", PrivateRuntime.PinnedSha512);
        Assert.Equal(PrivateRuntime.PinnedUrl, PrivateRuntime.Package.Pinned.Url.AbsoluteUri);
        Assert.Equal(PrivateRuntime.PinnedLength, PrivateRuntime.Package.Pinned.Length);
        Assert.Equal(PrivateRuntime.PinnedSha512, PrivateRuntime.Package.Pinned.Sha512);
    }

    [Fact]
    public void AnEmptyFolderGetsTheRuntime_AndNoWorkFolderStays()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        var download = new FileDownload(zip);

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), download));

        Assert.True(ServerDotnetRuntime.IsInstalled(Root));
        Assert.Equal(1, download.Calls);
        Assert.Empty(WorkFolders());
        Assert.Contains("SHA-512 as pinned", Log(), StringComparison.Ordinal);
        Assert.Contains("installed", Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void ARuntimeAlreadyThereIsLeftAlone_AndNothingIsFetched()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip)));
        var second = new FileDownload(null);

        Assert.Equal(PrivateRuntime.Outcome.AlreadyInstalled, Ensure(PackageOf(zip), second));

        Assert.Equal(0, second.Calls);
        Assert.Contains("already installed", Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void APackageBesideTheInstallerIsUsedInsteadOfTheNetwork()
    {
        string zip = Zip("staged.zip", RuntimeLayout);
        var download = new FileDownload(null);

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), download, staged: zip));

        Assert.Equal(0, download.Calls);
        Assert.True(ServerDotnetRuntime.IsInstalled(Root));
        Assert.Contains("package from " + zip, Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void AStagedPathWithNoFileThereFallsBackToTheDownload()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        var download = new FileDownload(zip);

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), download, staged: Path.Combine(_scratch, "missing.zip")));

        Assert.Equal(1, download.Calls);
    }

    /// <summary>A copy or a download by hand that broke off, or a file that another program holds: the person has internet all the same.</summary>
    [Theory]
    [InlineData("too short")]
    [InlineData("another file of that length")]
    [InlineData("held")]
    [InlineData("read-only")]
    public void APackageBesideTheInstallerThatIsOfNoUseIsPassedOver(string fault)
    {
        string zip = Zip("good.zip", RuntimeLayout);
        byte[] bytes = File.ReadAllBytes(zip);
        string staged = Path.Combine(_scratch, "staged.zip");
        bytes[^1] ^= 1;
        File.WriteAllBytes(staged, fault == "too short" ? bytes[..^10] : bytes);
        if (fault == "read-only")
            File.SetAttributes(staged, FileAttributes.ReadOnly);
        using FileStream? held = fault == "held" ? new FileStream(staged, FileMode.Open, FileAccess.Read, FileShare.None) : null;
        var download = new FileDownload(zip);

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), download, staged));

        Assert.Equal(1, download.Calls);
        Assert.Contains(fault == "held" ? "it could not be copied" : "rejected: ", Log(), StringComparison.Ordinal);
        Assert.Empty(WorkFolders());
        Assert.Equal(fault == "read-only", File.GetAttributes(staged).HasFlag(FileAttributes.ReadOnly));
        File.SetAttributes(staged, FileAttributes.Normal); // for the end of the test
    }

    [Fact]
    public void APackageOfTheRightLengthAndAnotherHashIsRefused()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        PrivateRuntime.Package pinned = PackageOf(zip);
        var otherHash = new PrivateRuntime.Package(pinned.Url, pinned.Length, new string('0', 128));

        Assert.Equal(PrivateRuntime.Outcome.PackageRejected, Ensure(otherHash, new FileDownload(zip)));

        Assert.False(Directory.Exists(Root));
        Assert.Contains("rejected: SHA-512", Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void ADownloadLongerThanPinnedIsCutAtOneByteMore_AndRefused()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        PrivateRuntime.Package pinned = PackageOf(zip);
        var shorter = new PrivateRuntime.Package(pinned.Url, 10, pinned.Sha512);

        Assert.Equal(PrivateRuntime.Outcome.PackageRejected, Ensure(shorter, new FileDownload(zip)));

        Assert.Contains("rejected: 11 bytes, where 10 are pinned", Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void AnEntryThatWouldLandOutsideTheFolderRefusesThePackage_AndWritesNothing()
    {
        // Its hash is right, so the check of the paths in it is the one that has to hold.
        string zip = Zip("slip.zip", RuntimeLayout.Concat(new[] { "../../escaped.txt" }).ToArray());

        Assert.Equal(PrivateRuntime.Outcome.PackageRejected, Ensure(PackageOf(zip), new FileDownload(zip)));

        Assert.False(Directory.Exists(Root));
        Assert.Empty(Directory.GetFiles(_scratch, "escaped.txt", SearchOption.AllDirectories));
        Assert.Empty(WorkFolders());
        Assert.Contains("would land outside", Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void APackageWithoutTheRuntimeIsNotPutInPlace()
    {
        string zip = Zip("hollow.zip", "dotnet.exe", "LICENSE.txt");

        Assert.Equal(PrivateRuntime.Outcome.UnpackFailed, Ensure(PackageOf(zip), new FileDownload(zip)));

        Assert.False(Directory.Exists(Root));
        Assert.Contains("holds no runtime " + ServerDotnetRuntime.Version, Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void AnEarlierRuntimeIsReplacedWhole_AndRemoved()
    {
        Directory.CreateDirectory(Path.Combine(Root, "shared", "Microsoft.NETCore.App", "10.9.9"));
        File.WriteAllText(Path.Combine(Root, "shared", "Microsoft.NETCore.App", "10.9.9", "old.dll"), "old");
        string zip = Zip("good.zip", RuntimeLayout);

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip)));

        Assert.True(ServerDotnetRuntime.IsInstalled(Root));
        Assert.False(Directory.Exists(Path.Combine(Root, "shared", "Microsoft.NETCore.App", "10.9.9")));
        Assert.Empty(WorkFolders());
    }

    [Fact]
    public void AFailedDownloadLeavesTheEarlierFolderAsItWas()
    {
        string old = Path.Combine(Root, "old.txt");
        Directory.CreateDirectory(Root);
        File.WriteAllText(old, "old");

        Assert.Equal(PrivateRuntime.Outcome.DownloadFailed, Ensure(PackageOf(Zip("good.zip", RuntimeLayout)), new FileDownload(null)));

        Assert.Equal("old", File.ReadAllText(old));
        Assert.Empty(WorkFolders());
        Assert.Contains("download failed: HttpRequestException", Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void ARuntimeThatCannotBeMovedIntoPlace_LeavesTheEarlierOneThere()
    {
        string resolver = Older();
        string zip = Zip("good.zip", RuntimeLayout);
        FileStream? held = null;
        try
        {
            // Windows moves no folder in which a program has a file open, as a virus scanner can have: here one is open in the new
            // runtime's folder from before it is unpacked.
            using var runtime = new PrivateRuntime(Root, PackageOf(zip), (_, _) =>
            {
                string unpacked = Path.Combine(WorkFolders().Single(), "runtime");
                Directory.CreateDirectory(unpacked);
                held = new FileStream(Path.Combine(unpacked, "held.txt"), FileMode.Create);
                return File.OpenRead(zip);
            });

            Assert.Equal(PrivateRuntime.Outcome.SwapFailed, runtime.Ensure(null, CancellationToken.None));
        }
        finally
        {
            held?.Dispose();
        }

        Assert.Contains("is set aside", Log(), StringComparison.Ordinal);
        Assert.Equal("old", File.ReadAllText(resolver));
        Assert.Equal(new[] { "11.0.0" }, ServerDotnetRuntime.VersionsIn(Root));
    }

    /// <summary>Otherwise one broken connection leaves the PC without its mail server until the next Outlook start.</summary>
    [Fact]
    public void ADownloadThatBreaksOffHalfWayIsAskedForAgain_AndSaysSo()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        var download = new FileDownload(zip) { BreaksOff = 3 };
        var said = new List<string>();

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), download, said: said));

        Assert.Equal(4, download.Calls);
        Assert.Equal(3, said.Count(s => s.Contains("broke off", StringComparison.Ordinal)));
        Assert.True(ServerDotnetRuntime.IsInstalled(Root));
    }

    /// <summary>
    /// The .NET Framework can end a download that broke off as it ends a whole one. Taken for whole, it would be "not the file Microsoft
    /// publishes", and nobody would ask for it again.
    /// </summary>
    [Fact]
    public void ADownloadThatEndsTooEarlyWithoutAnErrorBrokeOffToo()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        var download = new FileDownload(zip) { BreaksOff = 1, Ending = null };

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), download));

        Assert.Equal(2, download.Calls);
        Assert.Contains("the connection ended after", Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void OneThatBreaksOffEveryTimeIsGivenUp()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        var download = new FileDownload(zip) { BreaksOff = int.MaxValue };

        Assert.Equal(PrivateRuntime.Outcome.DownloadFailed, Ensure(PackageOf(zip), download));

        Assert.Equal(4, download.Calls);
        Assert.Empty(WorkFolders());
    }

    /// <summary>A person who reads "could not be downloaded" looks at the network, and asking again brings no room.</summary>
    [Theory]
    [InlineData(0x80070070)]
    [InlineData(0x80070027)]
    public void AFullDiskIsNamed_AndNotAskedForAgain(uint windowsSays)
    {
        string zip = Zip("good.zip", RuntimeLayout);
        var download = new FileDownload(zip) { BreaksOff = int.MaxValue, Ending = new IOException("There is not enough space on the disk.", unchecked((int)windowsSays)) };

        Assert.Equal(PrivateRuntime.Outcome.NoRoom, Ensure(PackageOf(zip), download));

        Assert.Equal(1, download.Calls);
        Assert.Empty(WorkFolders());
    }

    /// <summary>Setup shows these lines above its bar, which would otherwise stand full without a word all the while.</summary>
    [Fact]
    public void TheDownloadSaysAtEveryMegabyteHowFarItIs()
    {
        string zip = Path.Combine(_scratch, "large.zip");
        using (ZipArchive archive = ZipFile.Open(zip, ZipArchiveMode.Create))
        {
            foreach (string entry in RuntimeLayout)
            {
                using Stream s = archive.CreateEntry(entry, CompressionLevel.NoCompression).Open();
                s.Write(new byte[1_100_000]);
            }
        }

        var said = new List<string>();

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip), said: said));

        Assert.Equal(new[] { 1, 2, 3 }.Select(m => "Downloading the mail server's .NET runtime: " + m + " of 4 MB..."), said);
    }

    /// <summary>A log on a full disk must not end the run, nor the clean-up after it.</summary>
    [Fact]
    public void ALogThatCannotBeWrittenKeepsTheRuntimeFromNobody()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        using (var runtime = new PrivateRuntime(Root, PackageOf(zip), new FileDownload(zip).Open))
        using (var other = new FileStream(PrivateRuntime.LogPath(Root), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        {
            // Windows gives a writer the same IOException for a locked part as for a full disk.
            other.Lock(0, 1_000_000);
            Assert.Equal(PrivateRuntime.Outcome.Installed, runtime.Ensure(null, CancellationToken.None));
            runtime.Dispose();
        }

        Assert.True(ServerDotnetRuntime.IsInstalled(Root));
    }

    /// <summary>Puts an older runtime in the folder, as a release with another pinned version leaves it.</summary>
    private string Older()
    {
        string resolver = ServerDotnetRuntime.HostResolver(Root, "11.0.0");
        string framework = Path.Combine(Root, "shared", "Microsoft.NETCore.App", "11.0.0", "System.Private.CoreLib.dll");
        foreach (string file in new[] { resolver, framework })
        {
            Directory.CreateDirectory(Path.GetDirectoryName(file)!);
            File.WriteAllText(file, "old");
        }

        return resolver;
    }

    /// <summary>An AI app's server runs all day, and its folder cannot be replaced: every Outlook start would fetch 40 MB for nothing.</summary>
    [Fact]
    public void AnOlderRuntimeAServerRunsOnIsLeft_AndNothingIsFetched()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        var download = new FileDownload(zip);
        string resolver = Older();

        // Opened as Windows holds the file of loaded code: to be read by all and written by none.
        using (new FileStream(resolver, FileMode.Open, FileAccess.Read, FileShare.Read))
            Assert.Equal(PrivateRuntime.Outcome.InUse, Ensure(PackageOf(zip), download));

        Assert.Equal(0, download.Calls);
        Assert.Equal("old", File.ReadAllText(resolver));

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), download));
        Assert.Equal(new[] { ServerDotnetRuntime.Version }, ServerDotnetRuntime.VersionsIn(Root));
    }

    [Fact]
    public void AWorkFolderAnEarlierRunLeftIsRemoved()
    {
        string left = Root + ".setup-20260101000000000";
        Directory.CreateDirectory(Path.Combine(left, "runtime"));
        string zip = Zip("good.zip", RuntimeLayout);

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip)));

        Assert.False(Directory.Exists(left));
        Assert.Contains("removed " + left, Log(), StringComparison.Ordinal);
    }

    [Fact]
    public void AWorkFolderThatCannotBeRemovedIsNotCalledRemoved()
    {
        string left = Root + ".setup-20260101000000000";
        Directory.CreateDirectory(left);
        string zip = Zip("good.zip", RuntimeLayout);
        using (var held = new FileStream(Path.Combine(left, "package.zip"), FileMode.Create, FileAccess.Write, FileShare.None))
            Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip)));

        Assert.Contains("could not delete " + left, Log(), StringComparison.Ordinal);
        Assert.DoesNotContain("removed " + left, Log(), StringComparison.Ordinal);
    }

    /// <summary>
    /// Setup ends this helper by force, which can be between the two renames. The server can start on the earlier runtime until the new
    /// one has arrived.
    /// </summary>
    [Fact]
    public void AnEarlierRuntimeThatAnEndedRunHadSetAsideIsPutBack()
    {
        Older();
        string left = Root + ".setup-20260101000000000";
        Directory.CreateDirectory(left);
        Directory.Move(Root, Path.Combine(left, "retired"));

        Assert.Equal(PrivateRuntime.Outcome.DownloadFailed, Ensure(PackageOf(Zip("good.zip", RuntimeLayout)), new FileDownload(null)));

        Assert.Equal(new[] { "11.0.0" }, ServerDotnetRuntime.VersionsIn(Root));
        Assert.Empty(WorkFolders());
    }

    /// <summary>
    /// What stands in the place of the earlier runtime can keep it from going back. An empty folder goes, and with anything else the
    /// work folder stays: without a network the runtime in it is the only one there is.
    /// </summary>
    [Theory]
    [InlineData("an empty folder")]
    [InlineData("a folder with something in it")]
    [InlineData("a file")]
    public void TheOnlyRuntimeThereIsIsNeverDeleted(string inItsPlace)
    {
        string zip = Zip("good.zip", RuntimeLayout);
        Older();
        string left = Root + ".setup-20260101000000000";
        Directory.CreateDirectory(left);
        Directory.Move(Root, Path.Combine(left, "retired"));
        if (inItsPlace == "a file")
            File.WriteAllText(Root, "x");
        else
            Directory.CreateDirectory(Root);
        if (inItsPlace == "a folder with something in it")
            File.WriteAllText(Path.Combine(Root, "x"), "x");

        Assert.Equal(PrivateRuntime.Outcome.DownloadFailed, Ensure(PackageOf(zip), new FileDownload(null)));

        if (inItsPlace != "an empty folder")
        {
            Assert.Equal(new[] { left }, WorkFolders());
            Assert.Equal(new[] { "11.0.0" }, ServerDotnetRuntime.VersionsIn(Path.Combine(left, "retired")));
            if (inItsPlace == "a file")
                File.Delete(Root);
            else
                File.Delete(Path.Combine(Root, "x"));
            Assert.Equal(PrivateRuntime.Outcome.DownloadFailed, Ensure(PackageOf(zip), new FileDownload(null)));
        }

        Assert.Equal(new[] { "11.0.0" }, ServerDotnetRuntime.VersionsIn(Root));
        Assert.Empty(WorkFolders());
        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip)));
        Assert.Empty(WorkFolders());
    }

    /// <summary>
    /// A virus scanner can take a file away, and then no AI app can start the server. Setup puts the runtime there anew. An Outlook
    /// start does not: where the scanner takes that file each time, every start would fetch 40 MB.
    /// </summary>
    [Fact]
    public void ARuntimeThatLostAFileIsPutThereAnewBySetup()
    {
        string zip = Zip("good.zip", RuntimeLayout);
        string notBesideTheInstaller = Path.Combine(_scratch, "missing.zip");
        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip)));
        Assert.Equal(PrivateRuntime.Outcome.AlreadyInstalled, Ensure(PackageOf(zip), new FileDownload(null), notBesideTheInstaller));
        string lost = Path.Combine(Root, "dotnet.exe");
        File.Delete(lost);

        Assert.Equal(PrivateRuntime.Outcome.AlreadyInstalled, Ensure(PackageOf(zip), new FileDownload(null)));
        Assert.False(ServerDotnetRuntime.IsAvailable(Root));

        // Setup without a network is a failure, and leaves nothing that an Outlook start would take for the runtime.
        Assert.Equal(PrivateRuntime.Outcome.DownloadFailed, Ensure(PackageOf(zip), new FileDownload(null), notBesideTheInstaller));
        Assert.False(ServerDotnetRuntime.IsInstalled(Root));

        Assert.Equal(PrivateRuntime.Outcome.Installed, Ensure(PackageOf(zip), new FileDownload(zip), notBesideTheInstaller));

        Assert.True(File.Exists(lost));
        Assert.Equal(PrivateRuntime.Outcome.AlreadyInstalled, Ensure(PackageOf(zip), new FileDownload(null), notBesideTheInstaller));
    }

    [Theory]
    [InlineData("host/fxr/11.0.0/hostfxr.dll", true)]
    [InlineData("dotnet.exe", true)]
    [InlineData("a/../b.txt", true)]
    [InlineData("../escaped.txt", false)]
    [InlineData("a/../../escaped.txt", false)]
    [InlineData("..\\escaped.txt", false)]
    [InlineData("C:\\escaped.txt", false)]
    [InlineData("\\escaped.txt", false)]
    [InlineData("/escaped.txt", false)]
    [InlineData("file.txt:stream", false)]
    [InlineData("", false)]
    [InlineData(".", false)]
    public void AnEntryLandsInsideTheFolderOrNowhere(string entryName, bool inside)
    {
        string target = Path.Combine(_scratch, "target");
        string? place = PrivateRuntime.PlaceOf(target, entryName);

        Assert.Equal(inside, place != null);
        if (place != null)
            Assert.StartsWith(Path.GetFullPath(target) + Path.DirectorySeparatorChar, place, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SetupReadsReadyForBothSuccessesAndACodeForEachFailure()
    {
        Assert.Equal(0, (int)PrivateRuntime.ExitCode.Ready);
        Assert.Equal(PrivateRuntime.ExitCode.Ready, PrivateRuntime.ToExitCode(PrivateRuntime.Outcome.Installed, serverCanStart: false));
        Assert.Equal(PrivateRuntime.ExitCode.Ready, PrivateRuntime.ToExitCode(PrivateRuntime.Outcome.AlreadyInstalled, serverCanStart: false));
        Assert.Equal(10, (int)PrivateRuntime.ToExitCode(PrivateRuntime.Outcome.DownloadFailed, serverCanStart: false));
        Assert.Equal(11, (int)PrivateRuntime.ToExitCode(PrivateRuntime.Outcome.PackageRejected, serverCanStart: false));
        Assert.Equal(12, (int)PrivateRuntime.ToExitCode(PrivateRuntime.Outcome.UnpackFailed, serverCanStart: false));
        Assert.Equal(13, (int)PrivateRuntime.ToExitCode(PrivateRuntime.Outcome.SwapFailed, serverCanStart: false));
        Assert.Equal(15, (int)PrivateRuntime.ToExitCode(PrivateRuntime.Outcome.NoRoom, serverCanStart: false));
    }

    /// <summary>Setup would tell a person that the mail server "will not start without it", while it starts on what is there.</summary>
    [Fact]
    public void NoFailureIsToldWhileTheServerHasAnotherRuntimeToStartOn()
    {
        foreach (PrivateRuntime.Outcome outcome in Enum.GetValues<PrivateRuntime.Outcome>())
            Assert.Equal(PrivateRuntime.ExitCode.Ready, PrivateRuntime.ToExitCode(outcome, serverCanStart: true));
    }
}
