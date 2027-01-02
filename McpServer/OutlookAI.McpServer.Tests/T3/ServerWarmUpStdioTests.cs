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
    public void WithSetupsSwitchTheServerLoadsItsFilesAndEnds()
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

        Assert.Equal((0, "", ""), Programs.ToTheEnd(server, TimeSpan.FromMinutes(2)));
    }
}
