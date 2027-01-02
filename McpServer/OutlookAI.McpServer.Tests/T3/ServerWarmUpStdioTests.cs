// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The server as setup starts it once after an install or an update, so that its files are loaded before the first chat needs
/// them: it ends by itself, although its input stays open, and it says nothing. Nothing is asked of it, so it never reaches
/// Outlook.
/// </summary>
public sealed class ServerWarmUpStdioTests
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
