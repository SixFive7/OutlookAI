// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.CompilerServices;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the live tests' helpers wait for each other's threads, on a COM object every Windows has: no Outlook is needed for it.
/// </summary>
public class OutlookThreadWaitTests
{
    [Fact]
    public void AThreadWithComObjects_GetsItsAnswer_WhenAGarbageCollectionFallsInItsWait()
    {
        bool answered = LiveOutlookTestMailer.RunSta(
            () =>
            {
                LeaveComObjects();
                return LiveOutlookTestMailer.RunSta(
                    () =>
                    {
                        GC.Collect();
                        return true;
                    },
                    TimeSpan.FromSeconds(20));
            },
            TimeSpan.FromSeconds(60));

        Assert.True(answered);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void LeaveComObjects()
    {
        Type dictionary = Type.GetTypeFromProgID("Scripting.Dictionary", throwOnError: true)!;
        for (int i = 0; i < 200; i++)
        {
            _ = Activator.CreateInstance(dictionary);
        }
    }
}
