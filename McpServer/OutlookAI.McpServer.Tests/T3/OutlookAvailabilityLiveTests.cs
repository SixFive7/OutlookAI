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
/// End-to-end guarantees about what happens when Outlook is not simply available.
/// <para>
/// Written as invariants rather than as assertions about one machine state, on purpose.
/// These hold on a machine with no Outlook at all, on a developer box (Outlook healthy),
/// and were developed against a genuinely wedged Outlook. A test that only holds in one of
/// those would be worse than no test: it would go red for reasons that are not defects,
/// which is how a suite stops being believed.
/// </para>
/// <para>
/// <b>Why this is Category=Live, despite the file having been called ...CiTests.</b> Every
/// test here calls a tool that reaches Outlook for every argument shape - <c>list_accounts</c>,
/// <c>search</c>, <c>outlook_health</c> - and there is no way to write the invariant without
/// one. On a machine that HAS Outlook, that is an attach to a real profile: the store list is
/// enumerated over COM, the freshness sweep walks folders, and health queries the Windows
/// Search index per store. Worse, <c>list_accounts</c> has no liveness escape: a machine with
/// Outlook installed but closed gets it STARTED, because the supervisor's verdict for
/// NotRunning is MayStart. None of that was declared while the tier ran under
/// <c>Category!=Live</c>.
/// </para>
/// <para>
/// Any Outlook profile satisfies these, the dedicated test VM included. They read no mail and
/// write nothing - what they need is an Outlook, which is what <c>Requires=OutlookInstance</c>
/// says, and it is the whole of what they say.
/// </para>
/// <para>
/// <b>Neither may pass having checked nothing (Q101, 2026-10-03).</b> Each used to return GREEN
/// on the machine state it could not check - a healthy Outlook, with no line at all; and ANY
/// error from <c>search</c>. The first goes through <see cref="LivePopulationCoverage"/>: a refusal
/// on a Production profile, a <c>PROVED NOTHING:</c> line on a Portable one. The search test has
/// something to check on every machine since question 260: an answer, or the refusal that says why
/// there is none. Pinned by <c>T1/LiveEarlyReturnGuardTests</c>.
/// </para>
/// </summary>
[Collection(LiveCollections.McpToolShape)]
[Trait("Category", "Live")]
public sealed class OutlookAvailabilityLiveTests
{
    /// <summary>
    /// What the retry-guidance check reads, named as the Production refusal wraps it. A healthy
    /// Outlook answers <c>list_accounts</c> without an error, so there is no state to check.
    /// </summary>
    internal const string TransientStatePopulation =
        "a transient Outlook state (starting, not responding or unavailable) for list_accounts to report";

    /// <summary>What a reader of a PROVED NOTHING line about that check is to do about it.</summary>
    internal const string TransientStateRemedy =
        "The check reads the error list_accounts returns while Outlook is starting, hung or unavailable, and a "
        + "healthy Outlook returns none - so it runs only on a machine whose Outlook is in that state when the test "
        + "calls: straight after Outlook was closed, while it is still starting, or while it is not responding.";

    /// <summary>Error types that mean "not now, try again" rather than "this went wrong".</summary>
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

        // Whatever the machine's state, a COM-needing tool must not sit on the caller.
        Assert.True(elapsed < TimeSpan.FromSeconds(100), $"took {elapsed.TotalSeconds:F1}s");

        // A healthy Outlook answers without an error, which leaves the retry-guidance check below
        // nothing to read. That used to return GREEN with no line at all; it is the Q57 pattern now
        // (Q101): a refusal on a Production profile, a PROVED NOTHING line on a Portable one.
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

        // The states we can do something about must say WHEN to come back. Guidance
        // without a number is not guidance - an agent cannot act on "later".
        if (type is "OutlookStarting" or "OutlookUnresponsive")
        {
            Assert.True(
                error.TryGetProperty("retryAfterSeconds", out JsonElement retry),
                $"a retryable state must carry retryAfterSeconds; got {error.GetRawText()}");
            Assert.InRange(retry.GetInt32(), 1, 300);
        }
    }

    /// <summary>
    /// What this test is FOR, and what it deliberately stopped asserting.
    /// <para>
    /// It is a correctness test about one contract (question 260): a <c>search</c> answers, or it is
    /// refused and says why - whatever state Outlook, Windows Search and the index are in - and there
    /// is nothing in between. No answer says of itself that it is incomplete any more.
    /// </para>
    /// <para>
    /// It used to carry a wall-clock assertion as well - the search must return inside 100 s - and
    /// that half was measuring the developer's Outlook rather than the product. It passed for months
    /// and then failed 4 of 4 at 139 s against an Outlook that had been up for 40 hours, including
    /// against a mutation of a constant the server process cannot even see. A test that goes red for
    /// reasons that are not defects is how a suite stops being believed, which is the rule
    /// this file's own header states.
    /// </para>
    /// <para>
    /// The timing contract has a better home and already lives there:
    /// <see cref="ATransientOutlookState_AnswersFastAndCarriesRetryGuidance"/> asserts that a
    /// COM-needing tool does not sit on the caller, and the budget composition itself is
    /// pinned arithmetically in T1 <c>BudgetCompositionTests</c> where no mailbox can move it.
    /// </para>
    /// <para>
    /// The client budget is DERIVED rather than left at the old flat 180 s: that number was
    /// below the budget a slow search is entitled to spend, so dropping the assertion without
    /// raising it would have replaced a failed assertion with a cancelled round trip and
    /// proved nothing at all.
    /// </para>
    /// </summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task SearchAnswersOrIsRefused_AndNeverAnythingElse()
    {
        // What a search may legitimately cost end to end: its own composed budget plus the
        // handshake that precedes it on this client.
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
        // The regression this guards: before the liveness gate and the breaker, every
        // request independently rediscovered an unavailable Outlook - measured at 120 s
        // EACH against a wedged one. Whatever the machine state, the fifth call must not
        // cost what the first did.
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
        // outlook_health is asked precisely when things are wrong, so it is the one tool
        // that must never join the failure it is reporting on.
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromSeconds(180), environment: null, McpStdioClient.OutlookReachingToolsAllowed);

        (JsonElement result, TimeSpan elapsed) = await CallAsync(client, "outlook_health", new { });

        Assert.False(IsError(result), "health must always produce a report");
        Assert.True(elapsed < TimeSpan.FromSeconds(60), $"health took {elapsed.TotalSeconds:F1}s");

        JsonElement outlook = PayloadOf(result).GetProperty("outlook");

        // It must state Outlook's condition in words, from Windows' own view rather than
        // inferred from our own failures.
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
