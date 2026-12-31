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
/// End-to-end proof that a wedged Outlook call becomes a bounded, structured failure and
/// that the server recovers - the whole point of the COM-host split (Docs/com-host.md).
/// <para>
/// CI-safe, and that is not an accident. Faults are injected in the COM host BEFORE the
/// call reaches Outlook - <c>ComHostServer</c> applies them above the routing proxy, so no
/// session is ever asked for - and the entire timeout / kill / respawn path therefore runs
/// on a machine with no Outlook installed. Reproducing this against a genuinely wedged
/// Outlook would be untestable in CI and unsafe on a machine holding real mail.
/// </para>
/// <para>
/// The four tests that could NOT keep that promise now live in
/// <see cref="ComHostSupervisionLiveTests"/>: everything they assert is published only by
/// <c>outlook_health</c>, which probes the store list over COM and queries the Windows
/// Search index, neither of which any fault specification can neutralise. They were running
/// in every <c>Category!=Live</c> pass against the maintainer's own mailbox.
/// </para>
/// <para>
/// This is the regression test for the 2026-08-15 incident, in which two search calls
/// each hung for the full 1800 s client timeout with no response of any kind.
/// </para>
/// </summary>
public sealed class ComHostSupervisionCiTests
{
    /// <summary>Short enough to keep the suite quick, long enough not to be flaky on a loaded CI box.</summary>
    private const string DeadlineMs = "4000";

    /// <param name="spec">The <c>OUTLOOKAI_COMHOST_FAULT</c> specification.</param>
    /// <param name="childExitCostMilliseconds">
    /// When given, how long the COM host child takes to exit once its pipe closes. Only the
    /// shutdown test needs it; see that test for what it stands in for.
    /// </param>
    private static Dictionary<string, string> Fault(string spec, int? childExitCostMilliseconds = null)
    {
        Dictionary<string, string> environment = new(StringComparer.Ordinal)
        {
            ["OUTLOOKAI_COMHOST_FAULT"] = spec,
            ["OUTLOOKAI_COMHOST_DEADLINE_MS"] = DeadlineMs,

            // These tests are about the machinery BELOW the liveness gate - deadlines, kills,
            // respawns, the breaker. The gate sits in front of all of it and, by design,
            // refuses instantly when Outlook is absent or hung, which is exactly the state of
            // a CI box and was the state of the dev machine these were written on. Forcing the
            // observed state keeps the tests deterministic and testing what they claim to.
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
    /// Starts a server whose faulted operation is neutralised in the COM host, and says so.
    /// <para>
    /// <see cref="McpStdioClient.OutlookReachingToolsAllowed"/> is passed because every test
    /// below calls <c>list_accounts</c>, which reaches Outlook for every argument shape. Here
    /// it does not: the fault is applied in <c>ComHostServer</c> ABOVE the routing proxy, so
    /// the call is answered - or hung, or crashed - before it can reach a session. That is
    /// the one legitimate way to name an Outlook-reaching tool outside the live tier, and
    /// T1 LiveTierInventoryTests recognises it by the injected fault rather than taking the
    /// declaration on trust.
    /// </para>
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

        // The defining property: it ANSWERS. Before this change the same call produced no
        // response of any kind until the client gave up 1800 s later.
        Assert.True(
            elapsed.Elapsed < TimeSpan.FromSeconds(60),
            $"the call must fail on its budget, not hang; took {elapsed.Elapsed.TotalSeconds:F1}s");

        Assert.True(result.GetProperty("isError").GetBoolean());

        JsonElement error = PayloadOf(result).GetProperty("error");
        Assert.Equal("Timeout", error.GetProperty("type").GetString());

        // The message must name the operation and the budget, so a human reading it knows
        // what was slow rather than merely that something was.
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("GetAccounts", message, StringComparison.Ordinal);
        Assert.Contains(DeadlineMs, message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TimeoutIsReportedAsATimeout_NotAsALostConnection()
    {
        // Regression guard for a real defect: killing the host tore down the connection,
        // and the teardown path failed everything outstanding with the vaguer "the host
        // stopped" cause, winning the race against the deadline watchdog and hiding both
        // that we ended it and why.
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "hang:GetAccounts");

        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        JsonElement error = PayloadOf(result).GetProperty("error");

        Assert.Equal("Timeout", error.GetProperty("type").GetString());
        Assert.NotEqual("ComHostUnavailable", error.GetProperty("type").GetString());
    }

    [Fact]
    public async Task AWedgedHostDoesNotTakeDownToolsThatDoNotNeedOutlook()
    {
        // Previously a single wedge disabled 19 of 21 tools for the life of the process.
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

        // A crashed host is a different failure from a wedged one, and must also answer
        // rather than leave the caller waiting on a process that no longer exists.
        Assert.True(result.GetProperty("isError").GetBoolean());
        string type = PayloadOf(result).GetProperty("error").GetProperty("type").GetString()!;
        Assert.Contains(type, new[] { "ComHostUnavailable", "Timeout" });

        // And the server itself stays usable.
        JsonElement signatures = await CallRawAsync(client, "list_signatures", new { });
        Assert.True(PayloadOf(signatures).TryGetProperty("signatures", out _));
    }

    [Fact]
    public async Task RepeatedTimeouts_StopCostingTheFullBudget()
    {
        // Bounding each call is necessary but not sufficient. Measured against a genuinely
        // wedged Outlook on 2026-08-16: search, list_accounts and list_folders each burned
        // their full 120 s budget, independently, every single time - so the tenth request
        // in a row still took two minutes to rediscover what the first had established.
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(180), "hang:GetAccounts");

        // Two timeouts to open the breaker.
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

        // The point of the whole mechanism: this must be effectively instant, not another
        // budget. Generous bound so a loaded CI box cannot make it flaky - the real
        // measurement is milliseconds against seconds.
        Assert.True(
            elapsed.Elapsed < TimeSpan.FromSeconds(2),
            $"a known-unresponsive Outlook must be reported immediately, not re-discovered; took {elapsed.Elapsed.TotalSeconds:F1}s");
    }

    [Fact]
    public async Task AnErrorRaisedInsideTheHost_ReachesTheCallerWithItsOwnMessage()
    {
        // The 2026-08-18 defect, end to end. A search naming a folder that does
        // not exist came back as ComHostRemoteException: "Exception has been thrown by the
        // target of an invocation." - the message of a reflection wrapper, not of the
        // failure. The good message the session builds ("Folder 'X' was not found in store
        // 'Y' ... Use list_folders for paths") was constructed, thrown, and then discarded
        // at the process boundary, on the primary store and on a delegate store alike.
        //
        // The wrapper was earned twice: the routing proxy calls the session by reflection,
        // and the host dispatches by reflection, so the host peeled one layer and shipped
        // the other. That means it was never one message that was lost - EVERY deliberate
        // error raised inside the session read the same, and the parent's whole
        // exception-type mapping was unreachable.
        await using McpStdioClient client = await StartAsync(
            TimeSpan.FromSeconds(120), $"{ComHostFaultInjection.SessionThrowKind}:folder:GetAccounts");

        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        Assert.True(result.GetProperty("isError").GetBoolean());

        JsonElement error = PayloadOf(result).GetProperty("error");
        string type = error.GetProperty("type").GetString()!;
        string message = error.GetProperty("message").GetString()!;

        // The message is the caller's whole diagnosis, so it is asserted first and in full.
        Assert.Equal(ComHostFaultInjection.SessionFolderMessage, message);

        // And the failure this replaces, named explicitly - a future reflective layer
        // anywhere on this path would silently reintroduce it.
        Assert.DoesNotContain("target of an invocation", message, StringComparison.OrdinalIgnoreCase);

        // The TYPE has to cross too, not only the text: the tool layer branches on it to
        // choose the error payload, so a flattened type downgrades every mapped failure to
        // an anonymous one even when the message happens to survive.
        Assert.Equal(nameof(InvalidOperationException), type);
        Assert.NotEqual("ComHostRemoteException", type);
        Assert.NotEqual("TargetInvocationException", type);
    }

    [Fact]
    public async Task AComFailureInsideTheHost_KeepsItsTypeAndHresult()
    {
        // The same crossing, for the payload the machinery reads rather than the human. A
        // COMException's HRESULT is what ComGateway keys its disconnect rebuild on and what
        // the tool layer reports as ComFailure; a TargetInvocationException carries neither,
        // so a genuine RPC_E_DISCONNECTED stopped being recognisable as one.
        await using McpStdioClient client = await StartAsync(
            TimeSpan.FromSeconds(120), $"{ComHostFaultInjection.SessionThrowKind}:com:GetAccounts");

        JsonElement result = await CallRawAsync(client, "list_accounts", new { });
        Assert.True(result.GetProperty("isError").GetBoolean());

        JsonElement error = PayloadOf(result).GetProperty("error");
        Assert.Equal("ComFailure", error.GetProperty("type").GetString());

        // Guard renders a COM failure as "<TypeName> 0x<HRESULT>", so both halves of the
        // reconstruction are visible in one string.
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains(nameof(System.Runtime.InteropServices.COMException), message, StringComparison.Ordinal);
        Assert.Contains(
            string.Format(CultureInfo.InvariantCulture, "0x{0:X8}", ComHostFaultInjection.SessionComHResult),
            message,
            StringComparison.Ordinal);
    }

    /// <summary>
    /// A request whose caller gives up still has its wedged COM host reclaimed at its deadline (Q179 (b),
    /// decided by the maintainer 2026-11-18).
    /// <para>
    /// THE DEFECT THIS PINS. The supervisor's own description said the deadline watchdog runs whoever is
    /// awaiting the result, and its cancel path disarmed it: a cancelled request was removed and its
    /// deadline disposed. A call wedged inside Outlook then held the host - which serves serially - for
    /// good. On 2026-11-15 a request the client had interrupted stayed stuck for twelve minutes, and when
    /// that Outlook was ended its one-shot retry started Outlook again.
    /// </para>
    /// <para>
    /// HOW. The injected hang never returns, so nothing but the deadline can end the host. The request is
    /// sent, the host found by its parent process, and the request cancelled the way an MCP client does,
    /// some seconds after the host appeared so it has been dispatched; the deadline is 15 s, long enough
    /// that the cancel lands well before it. Without the fix the host lives until the test gives up.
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

        // Dispatch follows the host's handshake within a second on any machine this runs on.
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
    /// A write that Outlook does not answer does not keep a server whose client has left. While the client is there,
    /// the server waits for a write to its deadline whoever gives up, so the draft it makes is registered and logged; here
    /// that deadline is two minutes, and the client closes the connection while the call is still open, or after the
    /// answer that it is still being worked on. The server then stays ten seconds more for it, and no longer.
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
    /// The other end of the kill path: when the server shuts down NORMALLY, the COM host is
    /// asked to leave rather than terminated.
    /// <para>
    /// THE DEFECT THIS PINS. The child holds every Outlook reference this product takes out -
    /// Application, NameSpace, the pin Explorer, an advise registration Outlook itself holds
    /// a pointer for - and releases them in exactly one place: the <c>using ComGateway</c> in
    /// its own <c>Main</c>. That runs when the child exits, and not when it is terminated.
    /// <c>ComHostSupervisor</c> gained a grace window for this on 2026-08-19 and it had no
    /// production caller: the only teardown that meets a live session is
    /// <c>ComHostSupervisor.Dispose</c>, reached only from <c>RemoteComGateway.Dispose</c>,
    /// and nothing in the shipped server disposed the gateway - a static <c>Lazy</c>, not a
    /// DI singleton, so no container disposed it either. Every exit was the terminate path
    /// while the code read as though one of them was not.
    /// </para>
    /// <para>
    /// HOW IT IS OBSERVED WITHOUT OUTLOOK. A child with no Outlook session exits instantly,
    /// so a grace of 250 ms, 2000 ms or none at all all look identical from outside.
    /// <c>OUTLOOKAI_COMHOST_EXIT_DELAY_MS</c> gives the child a measurable cost of exit,
    /// standing in for the time a real <c>OutlookComSession.Dispose</c> spends unadvising its
    /// sink and closing the pin Explorer. The server then either pays that cost - which is
    /// only possible if it asked the child to leave AND waited - or it does not.
    /// </para>
    /// <para>
    /// 1200 ms sits between the two graces on purpose: above
    /// <c>CleanExitGraceMilliseconds</c> (250) and below
    /// <c>ShutdownExitGraceMilliseconds</c> (2000). So one assertion fails three ways -
    /// removing the shutdown hook, disposing without waiting, and reverting the shutdown
    /// grace to the replacement grace.
    /// </para>
    /// <para>
    /// WHAT IT DOES NOT PROVE. That the child releases anything. It never connects to Outlook
    /// here and there is none to connect to. This pins that the release path is REACHED; what
    /// it does to a real Outlook belongs to the live tier.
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

        // Force a COM host child into existence, and prove it really served: the fault is
        // applied BEHIND the routing proxy, so answering at all means the child started,
        // connected, reported ready and dispatched - having never touched Outlook. Without
        // this the shutdown below would be measuring a server with no child, which is the
        // one state in which the assertion would pass for the wrong reason.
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

        // And the grace is a bound, not a wait: a child that never manages to leave must not
        // be able to hold the server open. Five times the shutdown grace, so only a genuine
        // regression in the bound can reach it.
        Assert.True(
            shutdown.Elapsed < TimeSpan.FromSeconds(10),
            $"shutdown must stay bounded; took {shutdown.Elapsed.TotalSeconds:F1}s");
    }
}
