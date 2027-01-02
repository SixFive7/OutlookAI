// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Supervision;
using OutlookAI.McpServer.Tools;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// An Outlook that does not answer gives a failure within a time limit, and the server goes on after it: that is what the COM
/// host, a process of its own, is for (McpServer/Docs/com-host.md). Without it a tool call would hang until the AI app gives
/// up, which takes Claude Code half an hour.
/// <para>
/// No Outlook is needed or asked. <see cref="ComHostFaultInjection"/> makes the COM host hang, crash or fail before a call
/// reaches Outlook. An Outlook that really hangs cannot be had on demand, and would be unsafe on a machine with real mail. What
/// only <c>outlook_health</c> shows is in <see cref="ComHostSupervisionLiveTests"/>, because that tool also asks Outlook and the
/// Windows Search index.
/// </para>
/// </summary>
public sealed class ComHostSupervisionCiTests
{
    /// <summary>Short, to keep the tests quick, and long enough for a busy machine.</summary>
    private const string DeadlineMs = "4000";

    /// <param name="spec">The <c>OUTLOOKAI_COMHOST_FAULT</c> specification.</param>
    /// <param name="childExitCostMilliseconds">
    /// How long the COM host takes to exit once its pipe closes, for the test of the shutdown.
    /// </param>
    private static Dictionary<string, string> Fault(string spec, int? childExitCostMilliseconds = null)
    {
        Dictionary<string, string> environment = new(StringComparer.Ordinal)
        {
            ["OUTLOOKAI_COMHOST_FAULT"] = spec,
            ["OUTLOOKAI_COMHOST_DEADLINE_MS"] = DeadlineMs,

            // The server asks first whether Outlook runs, and refuses at once when it does not. These tests are about what
            // comes after that, and the build VM has no Outlook.
            ["OUTLOOKAI_COMHOST_LIVENESS"] = "Responsive",
        };

        if (childExitCostMilliseconds is int cost)
        {
            environment[ComHostFaultInjection.ExitDelayVariable] =
                cost.ToString(CultureInfo.InvariantCulture);
        }

        return environment;
    }

    /// <summary>
    /// Starts a server with a fault in its COM host. It declares <see cref="McpStdioClient.OutlookReachingToolsAllowed"/>
    /// because the tests call <c>list_accounts</c>, which asks Outlook. Here it does not: the fault answers, hangs or crashes
    /// before a session is reached. <c>T1/LiveTierInventoryTests</c> accepts the declaration outside the live tests only
    /// beside such a fault.
    /// </summary>
    private static Task<McpStdioClient> StartAsync(TimeSpan timeout, string faultSpec)
    {
        return McpStdioClient.StartAndInitializeAsync(
            timeout, Fault(faultSpec), McpStdioClient.OutlookReachingToolsAllowed);
    }

    [Fact]
    public async Task WedgedCall_FailsWithinItsBudgetInsteadOfHangingForever()
    {
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "hang:GetAccounts");

        Stopwatch elapsed = Stopwatch.StartNew();
        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        elapsed.Stop();

        // It answers at all: a call without a limit holds the AI app until it gives up by itself.
        Assert.True(
            elapsed.Elapsed < TimeSpan.FromSeconds(60),
            $"the call must fail on its budget, not hang; took {elapsed.Elapsed.TotalSeconds:F1}s");

        Assert.True(result.GetProperty("isError").GetBoolean());

        JsonElement error = PayloadOf(result).GetProperty("error");
        Assert.Equal("Timeout", error.GetProperty("type").GetString());

        // With the operation and the limit, so that somebody who reads it knows what was slow.
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("GetAccounts", message, StringComparison.Ordinal);
        Assert.Contains(DeadlineMs, message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TimeoutIsReportedAsATimeout_NotAsALostConnection()
    {
        // Ending the host breaks its connection too, and that must not be what the caller is told: it would hide that the
        // server ended the host, and why.
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "hang:GetAccounts");

        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        JsonElement error = PayloadOf(result).GetProperty("error");

        Assert.Equal("Timeout", error.GetProperty("type").GetString());
        Assert.NotEqual("ComHostUnavailable", error.GetProperty("type").GetString());
    }

    [Fact]
    public async Task AWedgedHostDoesNotTakeDownToolsThatDoNotNeedOutlook()
    {
        // Only what needs Outlook may fail with it.
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "hang:GetAccounts");

        _ = await CallRawAsync(client, "list_accounts", new { });

        JsonElement result = await CallRawAsync(client, "list_signatures", new { });
        Assert.False(result.TryGetProperty("isError", out JsonElement isError) && isError.GetBoolean());
        Assert.True(PayloadOf(result).TryGetProperty("signatures", out _));
    }


    [Fact]
    public async Task AHostThatCrashes_ProducesAnErrorAndThenRecovers()
    {
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "crash:GetAccounts");

        JsonElement result = await CallRawAsync(client, "list_accounts", new { });

        // The caller must not wait for a process that is gone.
        Assert.True(result.GetProperty("isError").GetBoolean());
        string type = PayloadOf(result).GetProperty("error").GetProperty("type").GetString()!;
        Assert.Contains(type, new[] { "ComHostUnavailable", "Timeout" });

        // And the server goes on.
        JsonElement signatures = await CallRawAsync(client, "list_signatures", new { });
        Assert.True(PayloadOf(signatures).TryGetProperty("signatures", out _));
    }

    [Fact]
    public async Task RepeatedTimeouts_StopCostingTheFullBudget()
    {
        // A limit on each call is not enough: over an Outlook that hangs, every call would take its whole limit again to find
        // out what the first one found.
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(180), "hang:GetAccounts");

        // As many as it takes before the server answers at once.
        for (int i = 0; i < ComHostPolicy.UnresponsiveTimeoutThreshold; i++)
        {
            JsonElement timedOut = await CallRawAsync(client, "list_accounts", new { });
            Assert.True(timedOut.GetProperty("isError").GetBoolean());
        }

        Stopwatch elapsed = Stopwatch.StartNew();
        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        elapsed.Stop();

        Assert.True(result.GetProperty("isError").GetBoolean());
        Assert.Equal("OutlookUnresponsive", PayloadOf(result).GetProperty("error").GetProperty("type").GetString());

        // At once means milliseconds, and another whole limit would be 4 s. The 2 s leave room for a busy machine.
        Assert.True(
            elapsed.Elapsed < TimeSpan.FromSeconds(2),
            $"a known-unresponsive Outlook must be reported immediately, not re-discovered; took {elapsed.Elapsed.TotalSeconds:F1}s");
    }

    [Fact]
    public async Task AnErrorRaisedInsideTheHost_ReachesTheCallerWithItsOwnMessage()
    {
        // The session says what is wrong and what to do ("Use list_folders for paths"). On its way out the error passes two
        // calls by reflection, in the routing proxy and in the host, and each wraps it in an exception of its own ("Exception
        // has been thrown by the target of an invocation."). Both wrappers have to come off, or every error raised in the
        // session reads the same.
        await using McpStdioClient client = await StartAsync(
            TimeSpan.FromSeconds(120), $"{ComHostFaultInjection.SessionThrowKind}:folder:GetAccounts");

        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        Assert.True(result.GetProperty("isError").GetBoolean());

        JsonElement error = PayloadOf(result).GetProperty("error");
        string type = error.GetProperty("type").GetString()!;
        string message = error.GetProperty("message").GetString()!;

        // The message is all that the caller learns, so it is compared whole.
        Assert.Equal(ComHostFaultInjection.SessionFolderMessage, message);

        // And it is not the wrapper's.
        Assert.DoesNotContain("target of an invocation", message, StringComparison.OrdinalIgnoreCase);

        // The type too: the tool layer chooses the error it answers by it.
        Assert.Equal(nameof(InvalidOperationException), type);
        Assert.NotEqual("ComHostRemoteException", type);
        Assert.NotEqual("TargetInvocationException", type);
    }

    [Fact]
    public async Task AComFailureInsideTheHost_KeepsItsTypeAndHresult()
    {
        // The same for what the server goes by: ComGateway makes a new session on the HRESULT of a broken connection, and the
        // tool layer reports a COMException as ComFailure. The wrapper has neither.
        await using McpStdioClient client = await StartAsync(
            TimeSpan.FromSeconds(120), $"{ComHostFaultInjection.SessionThrowKind}:com:GetAccounts");

        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        Assert.True(result.GetProperty("isError").GetBoolean());

        JsonElement error = PayloadOf(result).GetProperty("error");
        Assert.Equal("ComFailure", error.GetProperty("type").GetString());

        // The message is "<TypeName> 0x<HRESULT>", so it shows both.
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains(nameof(System.Runtime.InteropServices.COMException), message, StringComparison.Ordinal);
        Assert.Contains(
            string.Format(CultureInfo.InvariantCulture, "0x{0:X8}", ComHostFaultInjection.SessionComHResult),
            message,
            StringComparison.Ordinal);
    }

    /// <summary>
    /// A call that the app gave up still has a deadline. Its COM host serves one request at a time, so a call that hangs in
    /// Outlook would otherwise hold it for good, and every later one with it.
    /// <para>
    /// The injected hang never returns, so nothing but the deadline can end the host. The call is cancelled as an MCP client
    /// does it, a few seconds after the host appeared, so that it is at work by then. The deadline of 15 s leaves room for
    /// that.
    /// </para>
    /// </summary>
    [Fact]
    public async Task ACancelledRequest_StillHasItsWedgedHostReclaimedAtTheDeadline()
    {
        Dictionary<string, string> environment = Fault("hang:GetAccounts");
        environment["OUTLOOKAI_COMHOST_DEADLINE_MS"] = "15000";
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(180), environment, McpStdioClient.OutlookReachingToolsAllowed);

        int requestId = await client.SendRequestAsync("tools/call", new { name = "list_accounts", arguments = new { } });
        int hostId = await ComHostOfAsync(client.ServerProcess.Id, TimeSpan.FromSeconds(60));
        using Process host = Process.GetProcessById(hostId);

        // The call reaches the host within a second of its start.
        await Task.Delay(TimeSpan.FromSeconds(5));
        Assert.False(host.HasExited, "the COM host ended before the request was cancelled - the deadline is too short for this test");
        await client.NotifyAsync("notifications/cancelled", new { requestId, reason = "the caller gave up" });

        bool reclaimed = host.WaitForExit(TimeSpan.FromSeconds(45));
        Assert.True(
            reclaimed,
            "the cancelled request's COM host is still alive 45 s after the cancel, past its 15 s deadline: the cancel "
            + "disarmed the deadline, and the wedged call holds the host for good (Q179 (b))");

        // And the server goes on answering.
        JsonElement signatures = await CallRawAsync(client, "list_signatures", new { });
        Assert.True(PayloadOf(signatures).TryGetProperty("signatures", out _));
    }

    /// <summary>
    /// A write that Outlook does not answer does not keep a server whose client has left. While the client is there, the server
    /// waits for a write to its deadline whoever gives up, so that the draft it makes is registered and logged. Here that
    /// deadline is two minutes, and the client closes the connection while the call is still open, or after the answer that it
    /// is still being worked on. The server then stays ten seconds more for it, and no longer.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AWriteInFlight_DoesNotHoldUpTheShutdown(bool answeredStillRunning)
    {
        Dictionary<string, string> environment = Fault("hang:TryCreateNewDraft");
        environment["OUTLOOKAI_COMHOST_DEADLINE_MS"] = "120000";
        environment[RunningCalls.AnswerWithinVariable] = "10000";
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(180), environment, McpStdioClient.OutlookReachingToolsAllowed);
        client.WaitsForSlowCalls = false;

        // The server refuses the first drafting call of every process, to hand over the writing rules.
        await client.PrimeWritingRulesGateAsync();
        object draft = new { name = "new_draft", arguments = new { account = "me@example.com", to = "you@example.com", subject = "A subject", body = "A body" } };
        if (answeredStillRunning)
        {
            Assert.NotNull(McpStdioClient.StillRunningCall(await client.RoundTripAsync("tools/call", draft)));
        }
        else
        {
            _ = await client.SendRequestAsync("tools/call", draft);
            _ = await ComHostOfAsync(client.ServerProcess.Id, TimeSpan.FromSeconds(60));
            await Task.Delay(TimeSpan.FromSeconds(3));
        }

        Stopwatch shutdown = Stopwatch.StartNew();
        Assert.True(
            await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(60)),
            "the server is still there 60 s after its client left: a write in flight holds it");

        // Up to 7 s until the open call has its answer, 10 for the write, 2 for the COM host, and 11 for a busy machine.
        Assert.InRange(shutdown.Elapsed.TotalSeconds, 9.5, 30);
    }

    /// <summary>The server's COM host child, found by its parent process id; waits for it to appear.</summary>
    private static async Task<int> ComHostOfAsync(int serverProcessId, TimeSpan timeout)
    {
        Stopwatch waited = Stopwatch.StartNew();
        while (waited.Elapsed < timeout)
        {
            foreach (Process candidate in Process.GetProcessesByName("OutlookAI.ComHost"))
            {
                using (candidate)
                {
                    if (ParentProcessId(candidate) == serverProcessId)
                    {
                        return candidate.Id;
                    }
                }
            }

            await Task.Delay(100);
        }

        throw new TimeoutException($"server process {serverProcessId} started no COM host within {timeout.TotalSeconds:F0} s");
    }

    private static int? ParentProcessId(Process process)
    {
        try
        {
            ProcessBasicInformation information = default;
            int status = NtQueryInformationProcess(
                process.Handle, 0, ref information, Marshal.SizeOf<ProcessBasicInformation>(), out _);
            return status == 0 ? (int)information.InheritedFromUniqueProcessId : null;
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception)
        {
            return null;
        }
    }

    [DllImport("ntdll.dll")]
    private static extern int NtQueryInformationProcess(
        IntPtr processHandle, int processInformationClass, ref ProcessBasicInformation processInformation, int length, out int returnLength);

    [StructLayout(LayoutKind.Sequential)]
    private struct ProcessBasicInformation
    {
        public IntPtr ExitStatus;
        public IntPtr PebBaseAddress;
        public IntPtr AffinityMask;
        public IntPtr BasePriority;
        public IntPtr UniqueProcessId;
        public IntPtr InheritedFromUniqueProcessId;
    }

    /// <summary>
    /// A server that shuts down asks its COM host to leave and waits for it. The host holds everything this server has of
    /// Outlook (the Application, the NameSpace, the hidden Explorer, the event connection) and releases it as it exits. Ended
    /// by force it releases nothing.
    /// <para>
    /// A host without Outlook exits at once, and then nobody could see whether it was waited for. So
    /// <c>OUTLOOKAI_COMHOST_EXIT_DELAY_MS</c> gives its exit a cost of 1,200 ms. That lies between the 250 ms the server gives
    /// a host that it replaces and the 2,000 ms it gives one at its own shutdown, so the test fails when the shutdown does not
    /// dispose the host, does not wait for it, or waits only as long as for a replaced one.
    /// </para>
    /// <para>
    /// That the host releases anything of a real Outlook is not shown here. The live tests are for that.
    /// </para>
    /// </summary>
    [Fact]
    public async Task OnAnOrderlyShutdown_TheComHostIsAskedToLeave_NotTerminated()
    {
        const int ChildExitCostMilliseconds = 1200;

        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(120),
            Fault($"{ComHostFaultInjection.SessionThrowKind}:folder:*", ChildExitCostMilliseconds),
            McpStdioClient.OutlookReachingToolsAllowed);

        // There has to be a COM host, or the shutdown below proves nothing. This fault answers from behind the routing proxy,
        // so an answer means that the host started, connected and served.
        JsonElement served = await CallRawAsync(client, "list_accounts", new { });
        Assert.True(served.GetProperty("isError").GetBoolean());
        Assert.Equal(
            ComHostFaultInjection.SessionFolderMessage,
            PayloadOf(served).GetProperty("error").GetProperty("message").GetString());

        Stopwatch shutdown = Stopwatch.StartNew();
        bool exited = await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30));
        shutdown.Stop();

        Assert.True(exited, "the server must still exit when its stdin closes");

        Assert.True(
            shutdown.Elapsed >= TimeSpan.FromMilliseconds(1000),
            "the server exited without giving its COM host a chance to release Outlook; shutdown took "
            + $"{shutdown.Elapsed.TotalMilliseconds:F0} ms and the child needed {ChildExitCostMilliseconds} ms");

        // The wait has an end: a host that never leaves must not keep the server. Five times the 2 s, so that a busy machine
        // does not reach it.
        Assert.True(
            shutdown.Elapsed < TimeSpan.FromSeconds(10),
            $"shutdown must stay bounded; took {shutdown.Elapsed.TotalSeconds:F1}s");
    }
}
