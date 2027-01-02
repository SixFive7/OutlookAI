// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.ComHost.Supervision;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tools;
using System.Text.Json;
using Xunit;
using Xunit.Abstractions;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The tests of a COM host that fails which need <c>outlook_health</c>, and so reach the machine's own Outlook.
/// <para>
/// Only <c>outlook_health</c> gives the restart count, the last failure, the sizes of the messages and the host's process id,
/// and it asks Outlook for the mailboxes and the Windows Search index for its newest mail. An injected fault cannot stand in for
/// the index, so these tests are live, and the others are in <see cref="ComHostSupervisionCiTests"/>. Any Outlook profile
/// does: they read nothing of the mail in it.
/// </para>
/// </summary>
[Collection(LiveCollections.McpToolShape)]
[Trait("Category", "Live")]
public sealed class ComHostSupervisionLiveTests
{
    /// <summary>What <see cref="NoComHostSurvivesTheServer"/> needs on the machine, as the refusal without it names it.</summary>
    internal const string ComHostPopulation =
        "a COM host process started by the server under test (outlook_health reports its processId)";

    /// <summary>What to do about it, for the line that says that the test proved nothing.</summary>
    internal const string ComHostRemedy =
        "outlook_health starts the COM host only when Outlook is running - its liveness probe asks Windows first and "
        + "spends nothing on COM when Outlook is closed - so start Outlook before the run to exercise the branch that "
        + "matters: that no host outlives the server that started it.";

    /// <summary>Short, to keep the tests quick, and long enough for a busy machine.</summary>
    private const string DeadlineMs = "4000";

    private readonly LiveMcpToolShapeFixture _fixture;
    private readonly ITestOutputHelper _output;

    public ComHostSupervisionLiveTests(LiveMcpToolShapeFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private static Dictionary<string, string> Fault(string spec) => new(StringComparer.Ordinal)
    {
        ["OUTLOOKAI_COMHOST_FAULT"] = spec,
        ["OUTLOOKAI_COMHOST_DEADLINE_MS"] = DeadlineMs,

        // The server asks first whether Outlook runs, and refuses at once when it does not. These tests are about what comes
        // after that.
        ["OUTLOOKAI_COMHOST_LIVENESS"] = "Responsive",
    };

    private static Task<McpStdioClient> StartAsync(TimeSpan timeout, string faultSpec)
    {
        return McpStdioClient.StartAndInitializeAsync(
            timeout, Fault(faultSpec), McpStdioClient.OutlookReachingToolsAllowed);
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task AfterAWedge_TheHostIsReplacedAndHealthSaysSo()
    {
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "hang:GetAccounts");

        _ = await CallRawAsync(client, "list_accounts", new { });

        // Health is asked just when something failed, so it has to answer over a host that was ended a moment ago.
        JsonElement health = PayloadOf(await CallRawAsync(client, "outlook_health", new { }));
        JsonElement comHost = health.GetProperty("outlook").GetProperty("comHost");
        string reported = comHost.GetRawText();

        Assert.Equal("child-process", comHost.GetProperty("mode").GetString());
        Assert.True(
            comHost.GetProperty("restartCount").GetInt32() >= 1,
            $"a reclaimed wedge must be visible as a restart, not vanish silently. comHost={reported}");

        // And the reason stays after the recovery: a count alone tells nobody what hung.
        Assert.True(
            comHost.TryGetProperty("lastFailure", out JsonElement lastFailure),
            $"a restart must carry its explanation. comHost={reported}");
        Assert.False(
            string.IsNullOrWhiteSpace(lastFailure.GetString()),
            $"the explanation must not be blank. comHost={reported}");

        // Which operation it names is not asserted here. It is the last failure, and health asks Outlook for the mailboxes
        // itself: where that Outlook does not answer, this call is the last one that failed. That the caller is told the
        // operation is held by ComHostSupervisionCiTests.WedgedCall_FailsWithinItsBudgetInsteadOfHangingForever.

        // An injected fault must not be taken for a real one by somebody who reads the report.
        Assert.Contains("hang:GetAccounts", comHost.GetProperty("injectedFault").GetString()!, StringComparison.Ordinal);

        // The sizes of the messages, which are real only here: a server process that talks to a COM host over its pipe. They
        // say whether the limit on one message is high enough.
        long limit = comHost.GetProperty("frameLimitBytes").GetInt64();
        long largest = comHost.GetProperty("largestFrameBytes").GetInt64();

        Assert.True(limit > 0, $"health must publish the ceiling a single message must fit under. comHost={reported}");
        Assert.True(largest > 0, $"frames have crossed by now; the high-water mark must show it. comHost={reported}");
        Assert.True(largest < limit, $"a frame at or over the limit could not have crossed. comHost={reported}");

        // Nothing was refused: this test makes a call hang and sends no message that is too large.
        Assert.Equal(0, comHost.GetProperty("framesRefusedTooLarge").GetInt32());
    }

    /// <summary>
    /// An Outlook that is at work for another call of this server is not a problem, so health must not say "degraded" over it.
    /// </summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task WhileOutlookIsAtWorkForAnotherCall_HealthNamesThatCall_AndCountsItAsNoProblem()
    {
        // The stand-in answers for the accounts only, after 25 s; everything else is the machine's own Outlook.
        Dictionary<string, string> environment = Fault("sessionanswer:25000:GetAccounts");
        environment["OUTLOOKAI_COMHOST_DEADLINE_MS"] = "60000";
        environment[RunningCalls.AnswerWithinVariable] = "1000";
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(180), environment, McpStdioClient.OutlookReachingToolsAllowed);
        client.WaitsForSlowCalls = false;
        JsonElement accounts = await client.RoundTripAsync("tools/call", new { name = "list_accounts", arguments = new { } });
        Assert.NotNull(McpStdioClient.StillRunningCall(accounts));

        client.WaitsForSlowCalls = true;
        JsonElement health = PayloadOf(await CallRawAsync(client, "outlook_health", new { }));
        JsonElement outlook = health.GetProperty("outlook");
        _output.WriteLine($"status {health.GetProperty("status").GetString()}, outlook {outlook.GetRawText()}");
        // Health's own note on the stand-in names it, operation and all; that one is this test's doing.
        IEnumerable<string> problems = health.TryGetProperty("problems", out JsonElement listed)
            ? listed.EnumerateArray().Select(p => p.GetString()!)
            : Enumerable.Empty<string>();
        Assert.DoesNotContain(
            problems.Where(p => !p.StartsWith("A TEST FAULT is injected", StringComparison.Ordinal)),
            p => p.Contains("GetAccounts", StringComparison.Ordinal));
        if (outlook.GetProperty("state").GetString() == "responsive")
        {
            Assert.Contains("'GetAccounts'", outlook.GetProperty("busy").GetString(), StringComparison.Ordinal);
            Assert.False(outlook.TryGetProperty("comConnected", out _), "Outlook was not asked, so nothing is known of its connection");
        }
        else
        {
            Assert.False(outlook.TryGetProperty("busy", out _), "nothing can be at work in an Outlook that is not up");
        }
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task TheWedgedHostProcessIsEnded_NotReused()
    {
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "hang:GetAccounts");

        int restartsBefore = await RestartCountAsync(client);

        _ = await CallRawAsync(client, "list_accounts", new { });

        int restartsAfter = await RestartCountAsync(client);

        // A COM call that hangs is ended with the process that made it; its thread and its Outlook objects cannot be had back
        // in another way. The count says so. The process ids do not: Windows uses an id again, and the new host can have the
        // one that was just free.
        Assert.True(
            restartsAfter > restartsBefore,
            $"the wedged host must be replaced; restarts went {restartsBefore} -> {restartsAfter}");
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task NoComHostSurvivesTheServer()
    {
        // A host that outlives its server holds Outlook, and one that hangs holds it for good. A server that is ended by force
        // cannot clean up, so a job object and the host's own watch on its parent end it.
        // There is a host only when Outlook runs: outlook_health asks Windows first and starts none for a closed Outlook.
        // The branch without one says that it proved nothing.
        int? childPid;
        await using (McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(120), "delay:1:GetAccounts"))
        {
            childPid = await ComHostPidAsync(client);

            bool exited = await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30));
            Assert.True(exited, "the server must exit when its stdin closes");
        }

        // Without a host the run has shown only that the server exits when its stdin closes. Whether that is a refusal or a
        // line in the output depends on the machine's profile.
        IReadOnlyList<int> hosts = LivePopulationCoverage.Require(
            _fixture.Settings,
            childPid is int spawned ? new[] { spawned } : Array.Empty<int>(),
            ComHostPopulation,
            "the check that the COM host dies with its server",
            ComHostRemedy,
            _output.WriteLine);
        if (hosts.Count == 0)
        {
            return;
        }

        // Windows needs a moment to end the job's processes.
        int hostPid = hosts[0];
        for (int attempt = 0; attempt < 50 && IsAlive(hostPid); attempt++)
        {
            await Task.Delay(100);
        }

        Assert.False(IsAlive(hostPid), $"COM host pid {hostPid} outlived its server");
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task WithTheBreakerOpen_HealthStillReportsAndSaysWhy()
    {
        await using McpStdioClient client = await StartAsync(TimeSpan.FromSeconds(180), "hang:GetAccounts");

        for (int i = 0; i < ComHostPolicy.UnresponsiveTimeoutThreshold; i++)
        {
            _ = await CallRawAsync(client, "list_accounts", new { });
        }

        JsonElement health = PayloadOf(await CallRawAsync(client, "outlook_health", new { }));
        JsonElement comHost = health.GetProperty("outlook").GetProperty("comHost");

        // Health may not hide that requests are refused, and why.
        Assert.True(
            comHost.GetProperty("unresponsive").GetBoolean(),
            $"health must disclose that COM requests are being refused. comHost={comHost.GetRawText()}");
        Assert.True(comHost.GetProperty("consecutiveTimeouts").GetInt32() >= ComHostPolicy.UnresponsiveTimeoutThreshold);
    }

    private static async Task<int> RestartCountAsync(McpStdioClient client)
    {
        JsonElement health = PayloadOf(await CallRawAsync(client, "outlook_health", new { }));
        return health.GetProperty("outlook").GetProperty("comHost").GetProperty("restartCount").GetInt32();
    }

    private static async Task<int?> ComHostPidAsync(McpStdioClient client)
    {
        // outlook_health starts the host, because it asks Outlook for the mailboxes, and it does not call the operation that
        // has the fault, so it does not end the host whose id is read. list_accounts does call it, and list_folders walks
        // every folder, which can take longer than the 4 s of these tests.
        JsonElement health = PayloadOf(await CallRawAsync(client, "outlook_health", new { }));
        JsonElement comHost = health.GetProperty("outlook").GetProperty("comHost");
        return comHost.TryGetProperty("processId", out JsonElement pid) && pid.ValueKind == JsonValueKind.Number
            ? pid.GetInt32()
            : null;
    }

    private static bool IsAlive(int pid)
    {
        try
        {
            using Process process = Process.GetProcessById(pid);
            return !process.HasExited;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }
}
