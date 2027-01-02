// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Text.Json;

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;

using Xunit;
using Xunit.Abstractions;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// What the server promises whatever state Outlook is in: healthy, hung, starting or closed. Each test holds on every machine, so
/// that none goes red over a state that is no fault.
/// <para>
/// They are live, because <c>list_accounts</c>, <c>search</c> and <c>outlook_health</c> reach the machine's own Outlook with any
/// arguments, and <c>list_accounts</c> starts one that is closed. Any Outlook profile does. They read no mail and write nothing.
/// </para>
/// <para>
/// No test may pass without having checked something. Where the machine has nothing to check, <see cref="LivePopulationCoverage"/>
/// refuses or prints a <c>PROVED NOTHING:</c> line, by the machine's profile, and <c>T1/LiveEarlyReturnGuardTests</c> holds that.
/// </para>
/// </summary>
[Collection(LiveCollections.McpToolShape)]
[Trait("Category", "Live")]
public sealed class OutlookAvailabilityLiveTests
{
    /// <summary>
    /// What the check of the advice reads, as the refusal without it names it. A healthy Outlook answers <c>list_accounts</c>
    /// without an error.
    /// </summary>
    internal const string TransientStatePopulation =
        "a transient Outlook state (starting, not responding or unavailable) for list_accounts to report";

    /// <summary>What to do about it, for the line that says that the test proved nothing.</summary>
    internal const string TransientStateRemedy =
        "The check reads the error list_accounts returns while Outlook is hung or cannot be started, and a healthy or "
        + "a starting Outlook returns none - so it runs only on a machine whose Outlook is in that state when the test "
        + "calls: while it is not responding, or while setup keeps it closed.";

    /// <summary>The errors that mean "not now".</summary>
    private static readonly string[] TransientTypes =
    {
        "OutlookStarting", "OutlookUnresponsive", "Timeout", "ComHostUnavailable", "OutlookUnavailable",
    };

    private readonly LiveMcpToolShapeFixture _fixture;
    private readonly ITestOutputHelper _output;

    public OutlookAvailabilityLiveTests(LiveMcpToolShapeFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private static async Task<(JsonElement Result, TimeSpan Elapsed)> CallAsync(
        McpStdioClient client, string tool, object arguments)
    {
        Stopwatch clock = Stopwatch.StartNew();
        JsonElement envelope = await client.RoundTripAsync("tools/call", new { name = tool, arguments });
        clock.Stop();
        return (envelope.GetProperty("result"), clock.Elapsed);
    }

    private static bool IsError(JsonElement result) =>
        result.TryGetProperty("isError", out JsonElement flag) && flag.GetBoolean();

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task ATransientOutlookState_AnswersFastAndCarriesRetryGuidance()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(180), environment: null, McpStdioClient.OutlookReachingToolsAllowed);

        (JsonElement result, TimeSpan elapsed) = await CallAsync(client, "list_accounts", new { });

        // In any state, a tool that needs Outlook answers in time.
        Assert.True(elapsed < TimeSpan.FromSeconds(100), $"took {elapsed.TotalSeconds:F1}s");

        // A healthy Outlook answers without an error, and then there is no advice to check.
        IReadOnlyList<JsonElement> transient = LivePopulationCoverage.Require(
            _fixture.Settings,
            IsError(result) ? new[] { result } : Array.Empty<JsonElement>(),
            TransientStatePopulation,
            "the retry-guidance check",
            TransientStateRemedy,
            _output.WriteLine);
        if (transient.Count == 0)
        {
            return;
        }

        JsonElement error = PayloadOf(result).GetProperty("error");
        string type = error.GetProperty("type").GetString()!;
        Assert.Contains(type, TransientTypes);

        // It says what has to change first, so that the AI can act on it.
        Assert.False(string.IsNullOrWhiteSpace(error.GetProperty("advice").GetString()), error.GetRawText());
    }

    /// <summary>
    /// A search answers, or it is refused and says why, whatever state Outlook, Windows Search and the index are in. There is no
    /// answer that calls itself incomplete.
    /// <para>
    /// How long it takes is not asserted, because that depends on the machine's Outlook; <c>T1/BudgetCompositionTests</c> holds
    /// the limits. The client waits as long as a search may take, so that a slow one is not cut off here.
    /// </para>
    /// </summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task SearchAnswersOrIsRefused_AndNeverAnythingElse()
    {
        // The most a search may take, and the handshake before it.
        TimeSpan clientBudget = TimeSpan.FromMilliseconds(
            MailService.SearchBudgetMs + ComOperationBudgets.HandshakeBudgetMs);

        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            clientBudget, environment: null, McpStdioClient.OutlookReachingToolsAllowed);

        (JsonElement result, TimeSpan _) = await CallAsync(
            client, "search", new { query = "invoice", top = 3 });

        JsonElement payload = PayloadOf(result);
        if (payload.TryGetProperty("error", out JsonElement error))
        {
            Assert.True(IsError(result), "a refusal is an error to the client");
            Assert.Equal("SearchRefused", error.GetProperty("type").GetString());
            JsonElement refused = payload.GetProperty("refused");
            string? reason = refused.GetProperty("reason").GetString();
            _output.WriteLine("refused: " + reason);
            Assert.False(string.IsNullOrEmpty(reason));
            Assert.Equal(reason, error.GetProperty("reason").GetString());
            Assert.StartsWith(SearchRefusalTexts.Opening, error.GetProperty("message").GetString(), StringComparison.Ordinal);
            Assert.False(payload.TryGetProperty("hits", out _), "a refusal carries no hits");
        }
        else
        {
            Assert.False(IsError(result), "an answer is no error to the client");
            _output.WriteLine("answered: " + payload.GetProperty("hits").GetArrayLength().ToString(CultureInfo.InvariantCulture) + " hit(s)");
            Assert.True(payload.GetProperty("sweep").GetProperty("performed").GetBoolean(), "an answer rests on Outlook's newest mail");
            foreach (string old in new[] { "degraded", "freshness", "staleness" })
            {
                Assert.False(payload.TryGetProperty(old, out _), "an answer that calls itself incomplete: " + old);
            }
        }
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task RepeatedCalls_NeverEachPayAFullBudget()
    {
        // Without a memory of what the first call found, every call would spend its whole limit on an Outlook that does not
        // answer.
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(240), environment: null, McpStdioClient.OutlookReachingToolsAllowed);

        TimeSpan worstAfterFirst = TimeSpan.Zero;
        for (int i = 0; i < 5; i++)
        {
            (_, TimeSpan elapsed) = await CallAsync(client, "list_accounts", new { });
            if (i > 0 && elapsed > worstAfterFirst)
            {
                worstAfterFirst = elapsed;
            }
        }

        Assert.True(
            worstAfterFirst < TimeSpan.FromSeconds(30),
            $"repeat calls must be cheap once the state is known; worst was {worstAfterFirst.TotalSeconds:F1}s");
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task HealthAlwaysAnswersQuickly_AndStatesOutlooksCondition()
    {
        // It is asked just when something is wrong, so it may not fail with it.
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(180), environment: null, McpStdioClient.OutlookReachingToolsAllowed);

        (JsonElement result, TimeSpan elapsed) = await CallAsync(client, "outlook_health", new { });

        Assert.False(IsError(result), "health must always produce a report");
        Assert.True(elapsed < TimeSpan.FromSeconds(60), $"health took {elapsed.TotalSeconds:F1}s");

        JsonElement outlook = PayloadOf(result).GetProperty("outlook");

        // The state comes from Windows, not from what failed in this server.
        Assert.True(outlook.TryGetProperty("state", out JsonElement state), "health must report outlook.state");
        Assert.Contains(
            state.GetString(),
            new[] { "not running", "starting", "responsive", "not responding" });

        if (outlook.GetProperty("running").GetBoolean())
        {
            Assert.True(outlook.TryGetProperty("responding", out _), "a running Outlook must report whether it responds");
        }
    }
}
