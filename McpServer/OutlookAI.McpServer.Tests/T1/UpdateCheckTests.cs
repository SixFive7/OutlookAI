// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Net;
using System.Text.Json;

using Microsoft.Win32;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// One look for an update, from GitHub's answer to the installer that runs. GitHub is an object in this process and the
/// installer a small program that is signed for the test. The rest is real: the download, the check of the signature, the
/// hidden Windows PowerShell, a program that stands for Outlook, and a registry key, a folder and a mutex of the test's own.
/// An updater that stops updating can never be repaired by an update, so each way in which it could stop has a test here.
/// </summary>
public sealed class UpdateCheckTests : IClassFixture<UpdateCheckTests.Installers>, IDisposable
{
    private const string Tag = "v" + Installers.Version;
    private const string Waiting = "close Outlook to install " + Tag;
    private const string Restart = "restart Outlook to use " + Tag;

    /// <summary>Two installers of one release, signed by two certificates of one name.</summary>
    public sealed class Installers : IDisposable
    {
        public const string Version = "3.10.0.1900";

        private readonly string _folder = Path.Combine(Path.GetTempPath(), "OutlookAI-UpdateCheckTests-" + Guid.NewGuid().ToString("N"));

        public Installers()
        {
            Directory.CreateDirectory(_folder);
            string File(string name) => Path.Combine(_folder, name);
            string program = UpdateInstallerTests.Compile(_folder, "ours.exe", Version);
            System.IO.File.Copy(program, File("strangers.exe"));
            System.IO.File.WriteAllText(File("sign.ps1"), """
                $ErrorActionPreference = 'Stop'
                foreach ($file in $args) {
                    $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=OutlookAI test', [Security.Cryptography.RSA]::Create(2048), 'SHA256', [Security.Cryptography.RSASignaturePadding]::Pkcs1)
                    $codeSigning = [Security.Cryptography.OidCollection]::new()
                    [void]$codeSigning.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.3'))
                    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($codeSigning, $true))
                    $made = $request.CreateSelfSigned([DateTimeOffset]::UtcNow.AddDays(-1), [DateTimeOffset]::UtcNow.AddDays(1))
                    # By way of its exported form, because Windows does not sign with a key that is in memory alone.
                    $certificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new($made.Export('Pfx', 'x'), 'x')
                    [void](Set-AuthenticodeSignature -LiteralPath $file -Certificate $certificate -HashAlgorithm SHA256)
                    $certificate.Thumbprint
                }
                """);

            var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"))
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
            };
            // PowerShell 7's, where the test was started from it.
            start.Environment.Remove("PSModulePath");
            foreach (string argument in new[] { "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", File("sign.ps1"), program, File("strangers.exe") })
                start.ArgumentList.Add(argument);
            using Process signing = Process.Start(start)!;
            string[] signers = signing.StandardOutput.ReadToEnd().Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            string errors = signing.StandardError.ReadToEnd();
            signing.WaitForExit();
            Assert.True(signers.Length == 2, errors);

            Signer = signers[0];
            Ours = System.IO.File.ReadAllBytes(program);
            Strangers = System.IO.File.ReadAllBytes(File("strangers.exe"));
            Assert.Equal("", InstallerSignature.Refusal(program, Signer));
        }

        public string Signer { get; }

        public byte[] Ours { get; }

        public byte[] Strangers { get; }

        public void Dispose() => ScratchFiles.TryDeleteTree(_folder);
    }

    /// <summary>GitHub, which answers "not modified" to who already has the release, and hands the installer out.</summary>
    private sealed class GitHub : HttpMessageHandler
    {
        public string Tag { get; set; } = UpdateCheckTests.Tag;

        /// <summary>The names of the release's files.</summary>
        public string[] Assets { get; set; } = { "OutlookAI-" + UpdateCheckTests.Tag + ".exe" };

        /// <summary>What comes in place of the release, once: an answer, or an exception.</summary>
        public Func<HttpResponseMessage>? Instead { get; set; }

        public required Func<HttpResponseMessage> Installer { get; set; }

        public List<string> Downloads { get; } = [];

        public int NotModified { get; private set; }

        /// <summary>GitHub's answer holds how often each file was downloaded, so a download changes its mark.</summary>
        public bool CountsDownloads { get; set; }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            string url = request.RequestUri!.AbsoluteUri;
            if (url != UpdateCheck.LatestRelease)
            {
                Downloads.Add(url);
                return Task.FromResult(Installer());
            }

            if (Instead is { } instead)
            {
                Instead = null;
                return Task.FromResult(instead());
            }

            var mark = new System.Net.Http.Headers.EntityTagHeaderValue("\"" + Tag + (CountsDownloads ? " " + Downloads.Count : "") + "\"");
            if (request.Headers.IfNoneMatch.Contains(mark))
            {
                NotModified++;
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotModified));
            }

            var answer = new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(JsonSerializer.Serialize(new
                {
                    tag_name = Tag,
                    assets = Assets.Select(name => new { name, browser_download_url = "https://example.invalid/" + name }),
                })),
            };
            answer.Headers.ETag = mark;
            return Task.FromResult(answer);
        }
    }

    private readonly Installers _installers;
    private readonly GitHub _gitHub;
    private readonly UpdateCheck _check;
    private readonly string _id = Guid.NewGuid().ToString("N");
    private readonly string _temp;
    private readonly string _outlook;
    private readonly List<Process> _started = [];

    public UpdateCheckTests(Installers installers)
    {
        _installers = installers;
        _temp = Path.Combine(Path.GetTempPath(), "OutlookAI-UpdateCheckTests-" + _id);
        Directory.CreateDirectory(_temp);
        _outlook = UpdateInstallerTests.Compile(_temp, "o" + _id + ".exe", "1.0");
        File.WriteAllText(Path.Combine(_temp, "go"), "");
        // The installer writes its version there, as setup does.
        File.WriteAllText(Path.Combine(_temp, "key.txt"), Key);
        SetInstalled("3.9.0.2000");
        _gitHub = new GitHub { Installer = () => Bytes(installers.Ours) };
        _check = NewCheck();
    }

    public void Dispose()
    {
        foreach (Process process in _started.Append(_check.Launcher).OfType<Process>())
        {
            try
            {
                process.Kill();
                process.WaitForExit();
            }
            catch (InvalidOperationException)
            {
                // It has ended.
            }
        }

        _gitHub.Dispose();
        Registry.CurrentUser.DeleteSubKeyTree(Key, throwOnMissingSubKey: false);
        ScratchFiles.TryDeleteTree(_temp);
    }

    private string Key => @"Software\OutlookAI-UpdateCheckTests-" + _id;

    private string Ran => Path.Combine(_temp, "ran.txt");

    private string RefusedCopy => Path.Combine(_temp, "Setup.update.exe");

    /// <summary>The downloads that lie there.</summary>
    private string[] Files => Directory.GetFiles(_temp).Where(f => UpdateInstaller.IsName(Path.GetFileName(f))).ToArray();

    private UpdateCheck NewCheck(bool anAiChatRuns = false) =>
        new(new HttpClient(_gitHub, disposeHandler: false), new Version(3, 9, 0, 2000), _installers.Signer, () => { }, () => { }, new UpdateCheck.Surroundings
        {
            Temp = _temp,
            RefusedCopy = RefusedCopy,
            Outlook = Path.GetFileNameWithoutExtension(_outlook),
            MailServer = anAiChatRuns ? Path.GetFileNameWithoutExtension(_outlook) : "no-program-of-this-name-" + _id,
            UninstallKey = Key,
            SetupMutex = "OutlookAI-UpdateCheckTests-" + _id,
        });

    private static HttpResponseMessage Bytes(byte[] bytes, long? length = null)
    {
        var content = new StreamContent(new MemoryStream(bytes));
        content.Headers.ContentLength = length ?? bytes.Length;
        return new HttpResponseMessage(HttpStatusCode.OK) { Content = content };
    }

    private void SetInstalled(string version)
    {
        using RegistryKey key = Registry.CurrentUser.CreateSubKey(Key);
        key.SetValue("DisplayVersion", version);
    }

    private void StartOutlook() => _started.Add(Process.Start(new ProcessStartInfo(_outlook) { UseShellExecute = false, CreateNoWindow = true })!);

    private void CloseOutlook() => File.Delete(Path.Combine(_temp, "go"));

    /// <summary>Leaves an installer under the name of a download, as an Outlook before this one does.</summary>
    private string LeaveDownload(byte[] bytes)
    {
        string file = Path.Combine(_temp, UpdateInstaller.NewName());
        File.WriteAllBytes(file, bytes);
        return file;
    }

    private static void Await(Func<bool> condition, string otherwise) => Assert.True(SpinWait.SpinUntil(condition, 90_000), otherwise);

    [Fact]
    public async Task ANewerReleaseIsFetched_AndInstalledOnceOutlookHasClosed()
    {
        StartOutlook();

        Assert.True(await _check.RunAsync());

        Assert.Null(_check.LastError);
        Assert.Equal(Waiting, _check.Status);
        Assert.Single(Files);
        Assert.False(_check.Launcher!.HasExited);
        CloseOutlook();
        Await(() => _check.Launcher.HasExited, "the hidden process did not end");
        Assert.Equal("/SILENT /SP- /NOCANCEL /NORESTART /NORESTARTAPPLICATIONS", File.ReadAllText(Ran));
        Assert.Empty(Files);
    }

    [Theory]
    [InlineData("v3.9.0.2000")]
    [InlineData("v3.9.0.2100")]
    [InlineData("v3.8.9.2000")]
    public async Task AReleaseThatIsNotNewerIsNotFetched(string tag)
    {
        _gitHub.Tag = tag;

        Assert.True(await _check.RunAsync());

        Assert.Equal(UpdateCheck.UpToDate, _check.Status);
        Assert.Null(_check.LastError);
        Assert.Empty(_gitHub.Downloads);
    }

    /// <summary>
    /// Whoever gets into the account at GitHub can put any file there. And the reason has to stay on the screen, where the next check
    /// hears from GitHub that nothing changed.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task AnInstallerThatIsNotOurs_OrWasChanged_NeverRuns_AndTheReasonStays(bool strangers)
    {
        byte[] bytes = strangers ? _installers.Strangers : _installers.Ours.ToArray();
        if (!strangers)
            bytes[0x400] ^= 1;
        _gitHub.Installer = () => Bytes(bytes);

        for (int check = 0; check < 2; check++)
        {
            Assert.True(await _check.RunAsync());

            Assert.StartsWith(strangers ? "Installer was not signed by the expected OutlookAI certificate." : "Installer signature is invalid or missing", _check.LastError, StringComparison.Ordinal);
            Assert.Null(_check.Status);
            Assert.Null(_check.Launcher);
            Assert.Empty(Files);
        }

        Assert.Single(_gitHub.Downloads);
        Assert.Equal(1, _gitHub.NotModified);

        // The next release puts it right.
        _gitHub.Tag = "v3.11.0.2000";
        _gitHub.Assets = ["OutlookAI-v3.11.0.2000.exe"];
        _gitHub.Installer = () => Bytes(_installers.Ours);
        StartOutlook();
        Assert.True(await _check.RunAsync());
        Assert.Null(_check.LastError);
        Assert.Equal("close Outlook to install v3.11.0.2000", _check.Status);
    }

    /// <summary>Each download changes GitHub's answer, so the same release comes back as a new one. Every check would fetch 48 MB.</summary>
    [Fact]
    public async Task ARefusedInstallerIsNotFetchedAgain_WhenTheSameReleaseComesBackUnderAnotherMark()
    {
        _gitHub.CountsDownloads = true;
        _gitHub.Installer = () => Bytes(_installers.Strangers);

        for (int check = 0; check < 3; check++)
        {
            Assert.True(await _check.RunAsync());
            Assert.Equal("Installer was not signed by the expected OutlookAI certificate.", _check.LastError);
        }

        Assert.Single(_gitHub.Downloads);
        Assert.Equal(1, _gitHub.NotModified);
    }

    /// <summary>
    /// The hidden process installs nothing where Windows' list has no version of OutlookAI, and deletes the installer. Each check would
    /// fetch it again.
    /// </summary>
    [Theory]
    [InlineData(null)]
    [InlineData("damaged")]
    public async Task WithoutAnInstalledVersionNothingIsFetched_AndTheLineSaysWhatHelps(string? version)
    {
        if (version == null)
            Registry.CurrentUser.DeleteSubKeyTree(Key);
        else
            SetInstalled(version);

        Assert.True(await _check.RunAsync());

        Assert.Empty(_gitHub.Downloads);
        Assert.Null(_check.Launcher);
        Assert.Null(_check.Status);
        Assert.Contains("Run the newest OutlookAI installer yourself.", _check.LastError, StringComparison.Ordinal);

        SetInstalled("3.9.0.2000");
        StartOutlook();
        Assert.True(await _check.RunAsync());
        Assert.Null(_check.LastError);
        Assert.Equal(Waiting, _check.Status);
    }

    [Theory]
    [InlineData(new string[0], "The newest release has no installer.", 0)]
    [InlineData(new[] { "OutlookAI-tools.exe", "OutlookAI-v3.10.0.1900.zip" }, "The newest release has no installer.", 0)]
    [InlineData(new[] { "OutlookAI-v3.10.0.1900.exe" }, "The newest release's installer is larger than OutlookAI accepts.", 1)]
    public async Task AReleaseWithoutAnInstallerItTakesIsSaid_AtEveryCheck(string[] assets, string said, int downloads)
    {
        _gitHub.Assets = assets;
        _gitHub.Installer = () => Bytes([], UpdateCheck.MaxDownloadBytes + 1);

        for (int check = 0; check < 2; check++)
        {
            Assert.True(await _check.RunAsync());
            Assert.Equal(said, _check.LastError);
            Assert.Null(_check.Status);
        }

        Assert.Equal(downloads, _gitHub.Downloads.Count);
        Assert.Empty(Files);
    }

    /// <summary>A release can hold another program too, and GitHub puts a release's files in the order of their names.</summary>
    [Fact]
    public async Task OnlyTheFileThatBearsTheReleasesNameIsTheInstaller()
    {
        _gitHub.Assets = ["OutlookAI-tools.exe", "OutlookAI-v3.10.0.1900.exe"];
        StartOutlook();

        Assert.True(await _check.RunAsync());

        Assert.Equal(["https://example.invalid/OutlookAI-v3.10.0.1900.exe"], _gitHub.Downloads);
        Assert.Equal(Waiting, _check.Status);
    }

    /// <summary>
    /// Version 3.1.0.325 refuses an installer over 50 MB, and the release is nearly as large. A version that did so too could never be
    /// followed by a larger one. This one is no longer whole, so its signature is what refuses it.
    /// </summary>
    [Fact]
    public async Task AnInstallerMayBeLargerThan50MB()
    {
        byte[] large = new byte[60 * 1024 * 1024];
        _gitHub.Installer = () => Bytes(large);

        Assert.True(await _check.RunAsync());

        Assert.StartsWith("Installer signature is invalid or missing", _check.LastError, StringComparison.Ordinal);
        Assert.Empty(Files);
    }

    /// <summary>GitHub says at the next check that nothing changed, and the installer has to be fetched all the same.</summary>
    [Theory]
    [InlineData("it broke off")]
    [InlineData("GitHub had an error")]
    [InlineData("no connection")]
    public async Task ADownloadThatFailedIsMadeAgainAtTheNextCheck(string failure)
    {
        _gitHub.Installer = failure switch
        {
            "it broke off" => () => Bytes(_installers.Ours[..^1], _installers.Ours.Length),
            "GitHub had an error" => () => new HttpResponseMessage(HttpStatusCode.ServiceUnavailable),
            _ => () => throw new HttpRequestException("no network"),
        };

        Assert.False(await _check.RunAsync());

        Assert.NotNull(_check.LastError);
        Assert.Null(_check.Status);
        Assert.Empty(Files);

        _gitHub.Installer = () => Bytes(_installers.Ours);
        StartOutlook();
        Assert.True(await _check.RunAsync());
        Assert.Null(_check.LastError);
        Assert.Equal(Waiting, _check.Status);
        Assert.Equal(1, _gitHub.NotModified);
    }

    /// <summary>A program that cleans up can end the process that waits, and nobody would look at it again.</summary>
    [Fact]
    public async Task WhenTheWaitingProcessWasEnded_TheNextCheckStartsAnother_WithTheSameFile()
    {
        StartOutlook();
        Assert.True(await _check.RunAsync());
        Process first = _check.Launcher!;
        int id = first.Id;
        first.Kill();
        Await(() => _check.Status == null, "the line still says that the update waits");

        Assert.True(await _check.RunAsync());

        Assert.Equal(Waiting, _check.Status);
        Assert.NotEqual(id, _check.Launcher!.Id);
        Assert.Single(_gitHub.Downloads);
        // It waits for Outlook as the first one did, which a person may have open for a reason.
        Assert.False(_check.Launcher.WaitForExit(6_000));
        Assert.False(File.Exists(Ran));
        CloseOutlook();
        Await(() => _check.Launcher.HasExited, "the hidden process did not end");
        Assert.StartsWith("/SILENT ", File.ReadAllText(Ran), StringComparison.Ordinal);
    }

    /// <summary>A change of Wi-Fi is enough for the second. The line has to go on saying that an update waits, for weeks if need be.</summary>
    [Theory]
    [InlineData("GitHub API returned 403 Forbidden")]
    [InlineData("no network")]
    public async Task AnUpdateThatWaitsGoesOnWaiting_AlsoThroughACheckThatFails(string failure)
    {
        StartOutlook();
        Assert.True(await _check.RunAsync());
        int id = _check.Launcher!.Id;

        _gitHub.Instead = failure == "no network"
            ? () => throw new HttpRequestException(failure)
            : () => new HttpResponseMessage(HttpStatusCode.Forbidden);
        Assert.False(await _check.RunAsync());
        Assert.Equal(failure, _check.LastError);
        Assert.Equal(Waiting, _check.Status);

        Assert.True(await _check.RunAsync());
        Assert.Null(_check.LastError);
        Assert.Equal(Waiting, _check.Status);
        Assert.Equal(id, _check.Launcher.Id);
        Assert.Single(_gitHub.Downloads);
    }

    /// <summary>A person can install the release by hand with Outlook open. That Outlook goes on with what it has loaded.</summary>
    [Fact]
    public async Task WithTheReleaseInstalledByHand_NothingIsFetched_AndTheLineSaysToRestartOutlook()
    {
        SetInstalled(Installers.Version);

        Assert.True(await _check.RunAsync());

        Assert.Equal(Restart, _check.Status);
        Assert.Null(_check.LastError);
        Assert.Empty(_gitHub.Downloads);
        Assert.Null(_check.Launcher);
    }

    /// <summary>
    /// Who ends the day by shutting Windows down ends Outlook and the process that waits for it together. At the next start the
    /// installer still lies there. It would lie there every day, so it then runs beside Outlook.
    /// </summary>
    [Fact]
    public async Task WhatAnEarlierOutlookFetchedAndNeverInstalled_IsInstalledBesideThisOne()
    {
        StartOutlook();
        LeaveDownload(_installers.Ours);

        Assert.True(await _check.RunAsync());

        Await(() => _check.Status == Restart, "the line says '" + _check.Status + "'");
        Assert.Equal("/VERYSILENT /SP- /NOCANCEL /NORESTART /NORESTARTAPPLICATIONS", File.ReadAllText(Ran));
        Assert.False(_started[0].HasExited);
        Assert.Empty(_gitHub.Downloads);
        Assert.Empty(Files);
    }

    /// <summary>Setup ends the mail server, so an AI chat would lose its mail in the middle of its work.</summary>
    [Fact]
    public async Task ButWhileAnAiChatIsOpen_ItWaitsForOutlook()
    {
        StartOutlook();
        LeaveDownload(_installers.Ours);
        UpdateCheck check = NewCheck(anAiChatRuns: true);

        Assert.True(await check.RunAsync());
        _started.Add(check.Launcher!);

        Assert.Equal(Waiting, check.Status);
        Assert.False(check.Launcher!.WaitForExit(6_000));
        Assert.Empty(_gitHub.Downloads);
    }

    /// <summary>Each is 48 MB. What has another name is not the updater's.</summary>
    [Fact]
    public async Task DownloadsThatAreNotThisReleasesInstallerGo_AndOtherFilesStay()
    {
        string damaged = LeaveDownload(_installers.Ours[..^100]);
        string strangers = LeaveDownload(_installers.Strangers);
        string own = Path.Combine(_temp, "OutlookAI-v3.10.0.1900.exe");
        File.WriteAllBytes(own, _installers.Ours);
        StartOutlook();

        Assert.True(await _check.RunAsync());

        Assert.False(File.Exists(damaged));
        Assert.False(File.Exists(strangers));
        Assert.True(File.Exists(own));
        Assert.Single(_gitHub.Downloads);
        Assert.Equal(Waiting, _check.Status);
    }

    /// <summary>Version 3.1.0.325 leaves the installer that it updated itself with, and no later update takes it along.</summary>
    [Fact]
    public async Task ADownloadThatAnUpdateLeftGoesOnceThePcIsUpToDate()
    {
        string left = LeaveDownload(_installers.Ours);
        string own = Path.Combine(_temp, "OutlookAI-v3.9.0.2000.exe");
        File.WriteAllBytes(own, _installers.Ours);
        _gitHub.Tag = "v3.9.0.2000";

        Assert.True(await _check.RunAsync());

        Assert.Equal(UpdateCheck.UpToDate, _check.Status);
        Assert.Null(_check.LastError);
        Assert.False(File.Exists(left));
        Assert.True(File.Exists(own));
    }

    /// <summary>
    /// Setup keeps its installer when a program had OutlookAI's files open. Without that copy every start of Outlook would fetch 48 MB
    /// for as long as that program stays open.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task TheCopyThatSetupKeptIsUsed_WhenItIsWhole(bool whole)
    {
        File.WriteAllBytes(RefusedCopy, whole ? _installers.Ours : _installers.Ours[..^100]);
        StartOutlook();

        Assert.True(await _check.RunAsync());

        Assert.Equal(whole ? 0 : 1, _gitHub.Downloads.Count);
        Assert.Equal(Waiting, _check.Status);
        Assert.Single(Files);
        Assert.True(File.Exists(RefusedCopy));
    }

    /// <summary>A hotel's sign-in page, for one. With that answer's mark remembered, no later check would ever see the release.</summary>
    [Theory]
    [InlineData("<html>Sign in</html>")]
    [InlineData("{}")]
    [InlineData("""{"tag_name":"latest"}""")]
    public async Task AnAnswerThatIsNoReleaseIsNotRemembered(string answer)
    {
        var page = new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(answer) };
        page.Headers.ETag = new("\"" + Tag + "\"");
        _gitHub.Instead = () => page;

        Assert.False(await _check.RunAsync());
        Assert.NotNull(_check.LastError);

        StartOutlook();
        Assert.True(await _check.RunAsync());
        Assert.Null(_check.LastError);
        Assert.Equal(Waiting, _check.Status);
        Assert.Equal(0, _gitHub.NotModified);
    }
}
