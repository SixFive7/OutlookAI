// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The client behind the updates and the download of the .NET runtime, at a company's proxy that asks who it is. Tested on the
/// .NET Framework, which the add-in and setup's helper run on: Windows PowerShell loads the library that ships. The proxy is a
/// socket on this machine.
/// </summary>
public sealed class InternetClientTests : IDisposable
{
    private readonly TcpListener _proxy = new(IPAddress.Loopback, 0);
    private readonly List<string> _requests = [];

    public void Dispose() => _proxy.Stop();

    /// <summary>Without that answer a PC behind such a proxy gets no update and no runtime, and nobody would think of the proxy.</summary>
    [Fact]
    public async Task AProxyThatAsksWhoItIsGetsTheWindowsUsersAnswer()
    {
        _proxy.Start();
        new Thread(Accept) { IsBackground = true }.Start();
        string library = Path.Combine(
            typeof(InternetClientTests).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>().Single(a => a.Key == "RuntimeSetupBinDir").Value!,
            "net48", typeof(InternetClient).Assembly.GetName().Name + ".dll");
        string script = $"""
            $ErrorActionPreference = 'Stop'
            Add-Type -AssemblyName System.Net.Http
            [void][Reflection.Assembly]::LoadFrom('{library.Replace("'", "''", StringComparison.Ordinal)}')
            [Net.WebRequest]::DefaultWebProxy = [Net.WebProxy]::new('http://127.0.0.1:{((IPEndPoint)_proxy.LocalEndpoint).Port.ToString(CultureInfo.InvariantCulture)}')
            $client = [OutlookAI.Core.AddIn.InternetClient]::Create()
            'framework ' + [Environment]::Version.Major
            'status ' + [int]$client.GetAsync('http://example.invalid/').GetAwaiter().GetResult().StatusCode
            """;
        var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"))
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        foreach (string argument in new[] { "-NoProfile", "-NonInteractive", "-EncodedCommand", Convert.ToBase64String(Encoding.Unicode.GetBytes(script)) })
            start.ArgumentList.Add(argument);

        using Process host = Process.Start(start)!;
        Task<string> errors = host.StandardError.ReadToEndAsync();
        Task<string> output = host.StandardOutput.ReadToEndAsync();
        if (!host.WaitForExit(90_000))
            host.Kill();

        string said = await output;
        Assert.True(said.ReplaceLineEndings(" ") == "framework 4 status 200 ", said + await errors);
        Assert.Equal(2, _requests.Count);
        Assert.DoesNotContain("Proxy-Authorization:", _requests[0], StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Proxy-Authorization: Negotiate ", _requests[1], StringComparison.OrdinalIgnoreCase);
    }

    private void Accept()
    {
        try
        {
            while (true)
            {
                TcpClient client = _proxy.AcceptTcpClient();
                new Thread(() => Serve(client)) { IsBackground = true }.Start();
            }
        }
        catch (Exception ex) when (ex is SocketException or ObjectDisposedException)
        {
            // The test is over.
        }
    }

    /// <summary>Asks who it is, and lets a request with an answer through.</summary>
    private void Serve(TcpClient client)
    {
        try
        {
            using TcpClient ours = client;
            using NetworkStream stream = client.GetStream();
            var buffer = new byte[16384];
            string request = "";
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
            {
                request += Encoding.ASCII.GetString(buffer, 0, read);
                if (!request.EndsWith("\r\n\r\n", StringComparison.Ordinal))
                    continue;

                bool answered = request.Contains("Proxy-Authorization:", StringComparison.OrdinalIgnoreCase);
                lock (_requests)
                    _requests.Add(request);
                stream.Write(Encoding.ASCII.GetBytes(answered
                    ? "HTTP/1.1 200 OK\r\nContent-Length: 2\r\n\r\nok"
                    : "HTTP/1.1 407 Proxy Authentication Required\r\nProxy-Authenticate: Negotiate\r\nContent-Length: 0\r\n\r\n"));
                request = "";
            }
        }
        catch (Exception ex) when (ex is SocketException or IOException or ObjectDisposedException)
        {
            // The test is over.
        }
    }
}
