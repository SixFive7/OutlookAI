// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text.Json;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// A slow call over the wire: it answers still_running in time, and wait_for_result gives what it came to. The limit is 2 s here,
/// and a stand-in for Outlook takes as long as the test says (<c>ComHostFaultInjection</c>), so no Outlook is needed.
/// <c>T1/RunningCallsTests</c> has the rules one by one.
/// </summary>
public sealed class SlowCallTests
{
    private static async Task<McpStdioClient> StartAsync(string outlook, int deadlineMilliseconds)
    {
        McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(180),
            new Dictionary<string, string>(StringComparer.Ordinal)
            {
                [RunningCalls.AnswerWithinVariable] = "2000",
                ["OUTLOOKAI_COMHOST_FAULT"] = outlook,
                ["OUTLOOKAI_COMHOST_DEADLINE_MS"] = deadlineMilliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ["OUTLOOKAI_COMHOST_LIVENESS"] = "Responsive",
            },
            McpStdioClient.OutlookReachingToolsAllowed);
        client.WaitsForSlowCalls = false;
        return client;
    }

    [Fact]
    public async Task ASlowCall_AnswersInTime_AndItsValueGivesItsOwnResult()
    {
        await using McpStdioClient client = await StartAsync("sessionanswer:8000:GetAccounts;sessionanswer:0:*", 60_000);

        Stopwatch took = Stopwatch.StartNew();
        (JsonElement answer, bool isError) = await client.CallToolWithIsErrorAsync("list_accounts", new { });
        Assert.InRange(took.Elapsed.TotalSeconds, 1.9, 7.5);
        Assert.False(isError);
        Assert.Equal("still_running", answer.GetProperty("status").GetString());
        Assert.Equal("list_accounts", answer.GetProperty("tool").GetString());
        string value = answer.GetProperty("call").GetString()!;

        // The same call again joins the one at work, with a value of its own: it says how long that one runs, which is more than
        // the 2 s it waited itself. A call that needs no Outlook is answered meanwhile.
        (answer, _) = await client.CallToolWithIsErrorAsync("list_accounts", new { });
        int running = answer.GetProperty("runningSeconds").GetInt32();
        Assert.True(running >= 3, "the second answer says that the call runs for " + running + " s");
        string second = answer.GetProperty("call").GetString()!;
        Assert.NotEqual(value, second);
        (answer, _) = await client.CallToolWithIsErrorAsync("list_signatures", new { });
        Assert.True(answer.TryGetProperty("signatures", out _));

        // Each caller gets the result, also the second, after the first has it.
        foreach (string asked in new[] { value, second })
        {
            do
            {
                (answer, isError) = await client.CallToolWithIsErrorAsync(RunningCalls.WaitTool, new { call = asked });
            }
            while (answer.TryGetProperty("status", out _));

            Assert.False(isError);
            Assert.Equal(0, answer.GetProperty("accounts").GetArrayLength());
        }

        Assert.InRange(took.Elapsed.TotalSeconds, 7.9, 20);
    }

    [Fact]
    public async Task ACallThatHangs_AnswersStillRunning_AndItsValueGivesTheTimeout()
    {
        await using McpStdioClient client = await StartAsync("hang:GetAccounts", 8_000);

        (JsonElement answer, bool isError) = await client.CallToolWithIsErrorAsync("list_accounts", new { });
        Assert.False(isError);
        string value = answer.GetProperty("call").GetString()!;
        do
        {
            (answer, isError) = await client.CallToolWithIsErrorAsync(RunningCalls.WaitTool, new { call = value });
        }
        while (answer.TryGetProperty("status", out _));

        Assert.True(isError);
        Assert.Equal("Timeout", answer.GetProperty("error").GetProperty("type").GetString());
    }

    [Fact]
    public async Task AResult_CanBeFetchedOnce_AndNoAnswerRepeatsItsValue()
    {
        await using McpStdioClient client = await StartAsync("sessionanswer:5000:GetAccounts;sessionanswer:0:*", 60_000);
        (JsonElement answer, _) = await client.CallToolWithIsErrorAsync("list_accounts", new { });
        string value = answer.GetProperty("call").GetString()!;
        do
        {
            (answer, _) = await client.CallToolWithIsErrorAsync(RunningCalls.WaitTool, new { call = value });
        }
        while (answer.TryGetProperty("status", out _));

        Assert.True(answer.TryGetProperty("accounts", out _));

        (answer, bool isError) = await client.CallToolWithIsErrorAsync(RunningCalls.WaitTool, new { call = value });
        Assert.True(isError);
        Assert.Equal("InvalidArgument", answer.GetProperty("error").GetProperty("type").GetString());
        Assert.DoesNotContain(value, answer.GetRawText(), StringComparison.Ordinal);

        // Nor does the server's log, which is its stderr.
        Assert.DoesNotContain(value, await client.DrainStderrAsync(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task WorkThatStillRuns_DoesNotHoldUpTheShutdown()
    {
        await using McpStdioClient client = await StartAsync("hang:GetAccounts", 120_000);
        (JsonElement answer, _) = await client.CallToolWithIsErrorAsync("list_accounts", new { });
        Assert.Equal("still_running", answer.GetProperty("status").GetString());

        Stopwatch shutdown = Stopwatch.StartNew();
        Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(60)), "the server is still there 60 s after its client left");
        Assert.True(shutdown.Elapsed < TimeSpan.FromSeconds(20), $"shutdown took {shutdown.Elapsed.TotalSeconds:F1} s");
    }

    [Fact]
    public async Task TheTestClient_WaitsForASlowCall_AsAnAgentIsToldTo()
    {
        await using McpStdioClient client = await StartAsync("sessionanswer:7000:GetAccounts;sessionanswer:0:*", 60_000);
        client.WaitsForSlowCalls = true;

        Assert.Equal(0, (await client.CallToolAsync("list_accounts", new { })).GetProperty("accounts").GetArrayLength());
    }
}
