// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;

using OutlookAI.Core.AddIn;
using OutlookAI.RuntimeSetup;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A download of the mail server's runtime that goes quiet ends, so setup does: it waits on the helper while it holds
/// the mutex that keeps the add-in from starting. Tested on the build of the helper that ships, run by Windows
/// PowerShell, which is the .NET Framework: there a cancelled token does not end a read under way, as it does on the
/// .NET 11 this suite runs on, so the same test in this process would prove nothing. The server is a socket on this
/// machine.
/// </summary>
public sealed class RuntimeDownloadTests : IDisposable
{
    private readonly string _scratch = Path.Combine(Path.GetTempPath(), "OutlookAI-RuntimeDownloadTests-" + Guid.NewGuid().ToString("N"));

    public RuntimeDownloadTests() => Directory.CreateDirectory(_scratch);

    public void Dispose() => ScratchFiles.TryDeleteTree(_scratch);

    private static readonly TimeSpan Ample = TimeSpan.FromMinutes(1);

    private string Root => Path.Combine(_scratch, "OutlookAI", ServerDotnetRuntime.FolderName);

    /// <summary>What the server does with the package after it has read the request.</summary>
    public enum Answer
    {
        /// <summary>The headers and every byte.</summary>
        Whole,

        /// <summary>Nothing at all: the request is taken, and no answer comes.</summary>
        NoAnswer,

        /// <summary>The headers with the full length, half of the bytes, and then nothing, the connection open.</summary>
        QuietHalfway,

        /// <summary>That, and to the next one who asks every byte.</summary>
        QuietHalfwayOnce,

        /// <summary>The headers with the full length, half of the bytes, and the connection closed; and to the next one every byte.</summary>
        ClosedHalfwayOnce,

        /// <summary>The headers with the full length, and one byte every 200 ms.</summary>
        Trickle,
    }

    /// <summary>One package on a loopback port, handed out as <see cref="Answer"/> says until it is disposed.</summary>
    private sealed class PackageServer : IDisposable
    {
        private readonly TcpListener _listener = new(IPAddress.Loopback, 0);
        private readonly ManualResetEventSlim _end = new();
        private readonly byte[] _package;
        private readonly Answer _answer;
        private readonly Thread _thread;

        public PackageServer(byte[] package, Answer answer)
        {
            _package = package;
            _answer = answer;
            _listener.Start();
            _thread = new Thread(Accept) { IsBackground = true };
            _thread.Start();
        }

        /// <summary>How often the package was asked for.</summary>
        public int Asked { get; private set; }

        public Uri Url => new("http://127.0.0.1:" + ((IPEndPoint)_listener.LocalEndpoint).Port.ToString(CultureInfo.InvariantCulture) + "/package.zip");

        public void Dispose()
        {
            _end.Set();
            _listener.Stop();
            _thread.Join(TimeSpan.FromSeconds(10));
            _end.Dispose();
        }

        private void Accept()
        {
            try
            {
                while (true)
                {
                    Socket client = _listener.AcceptSocket();
                    Answer answer = _answer is Answer.QuietHalfwayOnce or Answer.ClosedHalfwayOnce && Asked > 0 ? Answer.Whole : _answer;
                    Asked++;
                    new Thread(() => Serve(client, answer)) { IsBackground = true }.Start();
                }
            }
            catch (Exception ex) when (ex is SocketException or ObjectDisposedException)
            {
                // The test is over.
            }
        }

        private void Serve(Socket client, Answer answer)
        {
            try
            {
                using Socket ours = client;
                using var stream = new NetworkStream(client);
                string request = "";
                var buffer = new byte[4096];
                while (!request.Contains("\r\n\r\n", StringComparison.Ordinal))
                {
                    int read = stream.Read(buffer, 0, buffer.Length);
                    if (read == 0)
                        return;
                    request += Encoding.ASCII.GetString(buffer, 0, read);
                }

                if (answer != Answer.NoAnswer)
                {
                    stream.Write(Encoding.ASCII.GetBytes("HTTP/1.1 200 OK\r\nContent-Type: application/octet-stream\r\nContent-Length: "
                        + _package.Length.ToString(CultureInfo.InvariantCulture) + "\r\n\r\n"));
                }

                if (answer == Answer.Whole)
                    stream.Write(_package);
                else if (answer is Answer.QuietHalfway or Answer.QuietHalfwayOnce or Answer.ClosedHalfwayOnce)
                    stream.Write(_package, 0, _package.Length / 2);
                if (answer == Answer.ClosedHalfwayOnce)
                    return;

                for (int sent = 0; !_end.Wait(200); sent++)
                {
                    if (answer == Answer.Trickle && sent < _package.Length)
                        stream.WriteByte(_package[sent]);
                }
            }
            catch (Exception ex) when (ex is IOException or SocketException or ObjectDisposedException)
            {
                // The helper closed the connection, or the test is over.
            }
        }
    }

    /// <summary>A package the helper accepts, too long to arrive in one read or, a byte at a time, in this test's time.</summary>
    private byte[] Package()
    {
        string path = Path.Combine(_scratch, "package.zip");
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            foreach (string entry in new[]
            {
                "host/fxr/" + ServerDotnetRuntime.Version + "/hostfxr.dll",
                "shared/Microsoft.NETCore.App/" + ServerDotnetRuntime.Version + "/System.Private.CoreLib.dll",
            })
            {
                using Stream s = zip.CreateEntry(entry, CompressionLevel.NoCompression).Open();
                s.Write(new byte[300_000]);
            }
        }

        return File.ReadAllBytes(path);
    }

    /// <summary>
    /// The helper's net48 build, asked for the package at <paramref name="url"/> by Windows PowerShell. It goes on to print the
    /// outcome.
    /// </summary>
    /// <param name="nextByteSeconds">0 for as long as the answer may take.</param>
    /// <param name="download">"helper" for the helper's own download, "token" for one that hands the token on and does no more.</param>
    private Process Start(Uri url, byte[] package, int silenceSeconds, int runSeconds, string download, int nextByteSeconds = 0)
    {
        string helper = Path.Combine(
            typeof(RuntimeDownloadTests).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>().Single(a => a.Key == "RuntimeSetupBinDir").Value!,
            "net48", "OutlookAI.RuntimeSetup.exe");
        Assert.True(File.Exists(helper), helper + " is not there");
        string script = Path.Combine(_scratch, "host.ps1");
        File.WriteAllText(script, """
            param($Helper, $Root, $Url, [long]$Length, $Sha512, [double]$Silence, [double]$NextByte, [double]$Run, $Download)
            $ErrorActionPreference = 'Stop'
            Add-Type -AssemblyName System.Net.Http
            [void][Reflection.Assembly]::LoadFrom($Helper)
            [Console]::Out.WriteLine('framework ' + [Environment]::Version.Major)
            $http = [Net.Http.HttpClient]::new()
            $http.Timeout = [Threading.Timeout]::InfiniteTimeSpan
            if ($Download -eq 'helper') {
                $open = [OutlookAI.RuntimeSetup.PrivateRuntime]::HttpDownload($http)
            } else {
                $open = [Func[Uri, Threading.CancellationToken, IO.Stream]] {
                    param($uri, $cancel)
                    $response = $http.GetAsync($uri, [Net.Http.HttpCompletionOption]::ResponseHeadersRead, $cancel).GetAwaiter().GetResult()
                    return $response.Content.ReadAsStreamAsync().GetAwaiter().GetResult()
                }
            }
            $package = [OutlookAI.RuntimeSetup.PrivateRuntime+Package]::new([Uri]$Url, $Length, $Sha512)
            $say = [Action[string]] { param($line) [Console]::Out.WriteLine($line) }
            $runtime = [OutlookAI.RuntimeSetup.PrivateRuntime]::new($Root, $package, $open, $say, [TimeSpan]::FromSeconds($Silence), [TimeSpan]::FromSeconds($NextByte))
            $limit = [Threading.CancellationTokenSource]::new([TimeSpan]::FromSeconds($Run))
            [Console]::Out.WriteLine('started')
            [Console]::Out.WriteLine('outcome ' + $runtime.Ensure($null, $limit.Token))
            """, new UTF8Encoding(false));

        Process host = Programs.WindowsPowerShell(
            "-File", script, "-Helper", helper, "-Root", Root, "-Url", url.AbsoluteUri,
            "-Length", package.Length.ToString(CultureInfo.InvariantCulture), "-Sha512", Convert.ToHexStringLower(SHA512.HashData(package)),
            "-Silence", silenceSeconds.ToString(CultureInfo.InvariantCulture),
            "-NextByte", (nextByteSeconds == 0 ? silenceSeconds : nextByteSeconds).ToString(CultureInfo.InvariantCulture), "-Run", runSeconds.ToString(CultureInfo.InvariantCulture), "-Download", download);

        // It comes back when the helper is about to fetch, and proves that it runs on the .NET Framework.
        string? framework = Programs.NextLine(host, Ample);
        Assert.True(framework == "framework 4", "the host said '" + framework + "': " + (framework == null ? Programs.ToTheEnd(host, Ample).Errors : ""));
        Assert.Equal("started", Programs.NextLine(host, Ample));
        return host;
    }

    private string Log()
    {
        using var stream = new FileStream(PrivateRuntime.LogPath(Root), FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    [Theory]
    [InlineData(Answer.NoAnswer, 4, 300, "nothing arrived for 4 seconds")]
    [InlineData(Answer.QuietHalfway, 4, 300, "nothing arrived for 4 seconds")]
    [InlineData(Answer.QuietHalfway, 300, 4, "not done within the time for the whole run")]
    [InlineData(Answer.Trickle, 4, 8, "not done within the time for the whole run")]
    public void ADownloadThatGoesQuietEndsAtItsLimit(Answer answer, int silenceSeconds, int runSeconds, string said)
    {
        byte[] package = Package();
        using var server = new PackageServer(package, answer);
        using Process host = Start(server.Url, package, silenceSeconds, runSeconds, "helper");
        Stopwatch clock = Stopwatch.StartNew();
        string output = Programs.ToTheEnd(host, Ample).Output;
        Assert.True(clock.Elapsed > TimeSpan.FromSeconds(Math.Min(silenceSeconds, runSeconds) - 1), "it ended before its limit, after " + clock.Elapsed);

        Assert.EndsWith("outcome DownloadFailed", output.Trim(), StringComparison.Ordinal);
        Assert.Contains("download failed: ", Log(), StringComparison.Ordinal);
        Assert.Contains(said, Log(), StringComparison.Ordinal);
        Assert.False(Directory.Exists(Root));
        Assert.Empty(Directory.GetDirectories(Path.GetDirectoryName(Root)!));
    }

    /// <summary>
    /// The control: on the .NET Framework a download that only hands the token on is still waiting long after its limit,
    /// so the test above sees the difference.
    /// </summary>
    [Fact]
    public void WithoutTheResponseDisposed_TheSameDownloadStillWaitsAfterItsLimit()
    {
        byte[] package = Package();
        using var server = new PackageServer(package, Answer.QuietHalfway);
        using Process host = Start(server.Url, package, 4, 4, "token");
        try
        {
            bool ended = host.WaitForExit(8_000);
            Assert.False(ended, ended ? "it ended: " + Programs.ToTheEnd(host, Ample) : null);
            Assert.Contains("downloading ", Log(), StringComparison.Ordinal);
        }
        finally
        {
            Programs.End(host);
        }
    }

    /// <summary>
    /// A download that stands still half-way is asked for again after 30 seconds, 3 in this test, and one whose connection closes at
    /// once; and the person is told. Until it ends setup waits, and the add-in of an Outlook that is opened meanwhile starts nothing.
    /// </summary>
    [Theory]
    [InlineData(Answer.QuietHalfwayOnce, "nothing arrived for 3 seconds")]
    [InlineData(Answer.ClosedHalfwayOnce, "download failed: ")]
    public void ADownloadThatStopsHalfWayIsAskedForAgain_AndArrives(Answer answer, string said)
    {
        byte[] package = Package();
        using var server = new PackageServer(package, answer);
        using Process host = Start(server.Url, package, 60, 60, "helper", nextByteSeconds: 3);

        string output = Programs.ToTheEnd(host, TimeSpan.FromSeconds(50)).Output;
        Assert.EndsWith("outcome Installed", output.Trim(), StringComparison.Ordinal);
        Assert.Contains("The download of the mail server's .NET runtime broke off. Asking for it again...", output, StringComparison.Ordinal);
        Assert.Contains(said, Log(), StringComparison.Ordinal);
        Assert.Equal(2, server.Asked);
        Assert.True(ServerDotnetRuntime.IsInstalled(Root), Log());
    }

    [Fact]
    public void ADownloadThatArrivesIsInstalled()
    {
        byte[] package = Package();
        using var server = new PackageServer(package, Answer.Whole);
        using Process host = Start(server.Url, package, 60, 60, "helper");

        Assert.Equal("outcome Installed", Programs.ToTheEnd(host, TimeSpan.FromSeconds(90)).Output.Trim());
        Assert.True(ServerDotnetRuntime.IsInstalled(Root), Log());
    }
}
