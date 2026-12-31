// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.Core.Com;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Runs a live test's questions over a helper of its own, as the server asks them, and has that helper end as it ends with the server: by
/// itself and in order, with Outlook in the process it was in. A program that switched MAPI off at its end crashed there
/// (measured 2026-12-28).
/// </summary>
internal static class LiveHelperProcess
{
    internal static void Run(ITestOutputHelper output, Action<RemoteComGateway> work)
    {
        int[] before = Outlooks();
        Assert.NotEmpty(before); // the helper would start one
        Process helper;
        using (RemoteComGateway outlook = new())
        {
            _ = outlook.Run(s => s.GetStoreDetails());
            int process = outlook.ChildProcessId!.Value;
            helper = Process.GetProcessById(process);
            _ = helper.SafeHandle; // its exit code can be read only through a handle from before
            work(outlook);
            Assert.Equal(process, outlook.ChildProcessId);
        }

        using (helper)
        {
            Assert.True(helper.WaitForExit(30_000), "the helper did not end");
            output.WriteLine($"the helper ended with {helper.ExitCode}");
            Assert.Equal(0, helper.ExitCode);
        }

        Assert.Equal(before, Outlooks());
    }

    private static int[] Outlooks()
    {
        Process[] running = OutlookProcesses.InThisSession();
        try
        {
            return running.Select(p => p.Id).Order().ToArray();
        }
        finally
        {
            Array.ForEach(running, p => p.Dispose());
        }
    }
}
