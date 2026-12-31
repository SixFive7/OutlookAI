// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The shipped server, started as setup starts it once after an install or an update: it ends by itself although its input
/// stays open, as a server whose files are loaded and that waits for nobody, and it says nothing.
/// <para>
/// CI-safe: nothing goes over the wire, so nothing here reaches Outlook.
/// </para>
/// </summary>
public sealed class ServerWarmUpCiTests
{
    [Fact]
    public async Task WithSetupsSwitchTheServerLoadsItsFilesAndEnds()
    {
        var start = new ProcessStartInfo(McpStdioClient.ServerExePath, AddInServerContract.WarmUpSwitch)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };

        using Process server = Process.Start(start)!;
        Task<string> output = server.StandardOutput.ReadToEndAsync();
        Task<string> errors = server.StandardError.ReadToEndAsync();
        using var limit = new CancellationTokenSource(TimeSpan.FromMinutes(2));
        try
        {
            await server.WaitForExitAsync(limit.Token);
        }
        catch (OperationCanceledException)
        {
            server.Kill(entireProcessTree: true);
            Assert.Fail("It had not ended after two minutes.");
        }

        Assert.Equal("", await errors);
        Assert.Equal("", await output);
        Assert.Equal(0, server.ExitCode);
    }
}
