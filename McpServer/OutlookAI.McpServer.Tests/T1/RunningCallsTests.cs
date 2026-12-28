using System.Diagnostics;
using System.Reflection;
using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T3;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A call that takes long answers in time, with a value to ask for its result by (questions 265 and 269):
/// <see cref="RunningCalls"/>, on a clock these tests move, with work they let finish.
/// </summary>
public sealed class RunningCallsTests
{
    private static readonly TimeSpan AnswerWithin = TimeSpan.FromMilliseconds(ComOperationBudgets.AnswerWithinMs);

    private readonly ManualTime _time = new();
    private readonly RunningCalls _calls;

    public RunningCallsTests()
    {
        _calls = new RunningCalls(AnswerWithin, RunningCalls.KeptFor, _time);
    }

    // ------------------------------------------------------------------ the numbers and the words

    [Fact]
    public void EveryAnswer_ComesFifteenSecondsBeforeTheStrictestAppGivesUp()
    {
        Assert.Equal(60_000, ComOperationBudgets.StrictestClientLimitMs);
        Assert.Equal(45_000, ComOperationBudgets.AnswerWithinMs);

        // The two numbers the texts spell out.
        string description = typeof(OutlookTools).GetMethod(nameof(OutlookTools.WaitForResult))!
            .GetCustomAttribute<DescriptionAttribute>()!.Description;
        Assert.Equal(
            "Gets the result of a call that answered still_running. Give the 'call' value from that answer. It returns the call's own "
            + "result as soon as it is ready, or still_running again after 45 seconds. A result can be fetched once, within an hour "
            + "after it is ready.",
            description);
        Assert.Equal(TimeSpan.FromHours(1), RunningCalls.KeptFor);
    }

    [Fact]
    public void TheStillRunningAnswer_IsWhatBrowserAiSaysToo()
    {
        // Agreed word for word on 2026-12-28; a change here is a change in both programs.
        CallToolResult answer = OutlookTools.StillRunning("5f0c2a9be1d34786a0b1c2d3e4f50617", "move_mail", 45);

        Assert.NotEqual(true, answer.IsError);
        using JsonDocument json = JsonDocument.Parse(Text(answer));
        Assert.Equal(
            new[]
            {
                ("status", "still_running"), ("call", "5f0c2a9be1d34786a0b1c2d3e4f50617"), ("tool", "move_mail"), ("runningSeconds", "45"),
                ("advice", "Nothing went wrong: move_mail is still running. Call wait_for_result with this 'call' to get its result, "
                    + "which can be fetched once. It answers within 45 seconds too, so call it again while it says still_running. Do not call move_mail again."),
            },
            json.RootElement.EnumerateObject().Select(field => (field.Name, field.Value.ToString())));
    }

    [Fact]
    public void AValueNothingIsHeldUnder_IsAnError_ThatRepeatsNoValue()
    {
        CallToolResult answer = OutlookTools.UnknownCall();

        Assert.True(answer.IsError);
        using JsonDocument json = JsonDocument.Parse(Text(answer));
        JsonElement error = json.RootElement.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Equal(
            "There is no result under that 'call'. A result can be fetched once, within an hour after it is ready, and OutlookAI "
            + "forgets all of them when it closes.",
            error.GetProperty("message").GetString());
        Assert.Contains("audit_log", error.GetProperty("advice").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheToolsThatRunAgain_AreTheOnesThatChangeNothing()
    {
        Assert.Equal(
            McpToolWriteClassification.Tools
                .Where(tool => tool.Value.Effect == McpToolEffect.ReadOnly && tool.Key != RunningCalls.WaitTool)
                .Select(tool => tool.Key)
                .Order(StringComparer.Ordinal),
            RunningCalls.Reads.Order(StringComparer.Ordinal));
    }

    // ------------------------------------------------------------------ one call

    [Theory]
    [InlineData("search")]
    [InlineData("new_draft")]
    public async Task AFastCall_GivesItsOwnResult_AndNothingIsKept(string tool)
    {
        CallToolResult result = Result("the result");

        Assert.Same(result, await Ends(_calls.AnswerAsync(tool, null, _ => ValueTask.FromResult(result), default).AsTask()));
        Assert.Equal((0, 0), _calls.Held);
    }

    [Theory]
    [InlineData("search")]
    [InlineData("move_mail")]
    public async Task ASlowCall_AnswersWithAValue_ThatGivesItsResultOnce(string tool)
    {
        var work = new Work();
        Task<CallToolResult> call = Ask(tool, work);
        await work.Started;
        _time.Advance(AnswerWithin - TimeSpan.FromMilliseconds(1));
        Assert.False(call.IsCompleted);
        _time.Advance(TimeSpan.FromMilliseconds(1));
        string value = ValueIn(await Ends(call), tool, 45);

        Task<CallToolResult?> waiting = _calls.WaitAsync(value, default);
        _time.Advance(AnswerWithin);
        Assert.Equal(value, ValueIn((await Ends(waiting))!, tool, 90));

        CallToolResult result = Result("the result");
        waiting = _calls.WaitAsync(value, default);
        work.Finish(result);
        Assert.Same(result, await Ends(waiting));
        Assert.Equal(1, work.Runs);
        Assert.False(work.ToldToStop);

        // Handed over, and with that let go: nothing holds it for the rest of its hour.
        Assert.Null(await _calls.WaitAsync(value, default));
        Assert.Equal((0, 0), _calls.Held);
        await Until(() => !_time.Counts(RunningCalls.KeptFor));
    }

    [Fact]
    public async Task EverybodyWhoWaitsOnOneValueWhenTheResultIsReady_GetsIt()
    {
        (string value, Work work) = await SlowCall("search");
        Task<CallToolResult?> one = _calls.WaitAsync(value, default);
        Task<CallToolResult?> two = _calls.WaitAsync(value, default);
        CallToolResult result = Result("the result");
        work.Finish(result);

        Assert.Same(result, await Ends(one));
        Assert.Same(result, await Ends(two));
        Assert.Null(await _calls.WaitAsync(value, default));
    }

    [Theory]
    [InlineData("list_folders")]
    [InlineData("move_mail")]
    public async Task TwoCallersOfOneCall_EachFetchTheResult_OneAfterTheOther(string tool)
    {
        // Two agents of one chat ask the same: the first to fetch the result left the second with nothing.
        var work = new Work();
        Task<CallToolResult> first = Ask(tool, work);
        Task<CallToolResult> second = Ask(tool, work);
        await work.Started;
        _time.Advance(AnswerWithin);
        string one = ValueIn(await Ends(first), tool, 45);
        string two = ValueIn(await Ends(second), tool, 45);
        Assert.NotEqual(one, two);

        CallToolResult result = Result("the result");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));
        Assert.Same(result, await Ends(_calls.WaitAsync(one, default)));
        Assert.Null(await _calls.WaitAsync(one, default));
        Assert.True(_time.Counts(RunningCalls.KeptFor));

        Assert.Same(result, await Ends(_calls.WaitAsync(two, default)));
        Assert.Null(await _calls.WaitAsync(two, default));
        Assert.Equal((0, 0), _calls.Held);
        Assert.False(_time.Counts(RunningCalls.KeptFor));
        Assert.Equal(1, work.Runs);
    }

    [Theory]
    [InlineData("list_folders")]
    [InlineData("move_mail")]
    public async Task AResultNobodyFetches_GoesByItself_AnHourAfterItWasReady(string tool)
    {
        (string value, Work work) = await SlowCall(tool);
        Task<CallToolResult> another = Ask(tool, work);
        _time.Advance(AnswerWithin);
        string second = ValueIn(await Ends(another), tool, 90);
        _time.Advance(TimeSpan.FromMinutes(20));
        work.Finish(Result("the result"));
        await Until(() => _time.Counts(RunningCalls.KeptFor));

        _time.Advance(RunningCalls.KeptFor - TimeSpan.FromMilliseconds(1));
        Assert.Equal(2, _calls.Held.ByValue);
        _time.Advance(TimeSpan.FromMilliseconds(1));
        Assert.Equal((0, 0), _calls.Held);
        Assert.Null(await _calls.WaitAsync(value, default));
        Assert.Null(await _calls.WaitAsync(second, default));
    }

    [Fact]
    public async Task AFetchThatWasCancelled_HasFetchedNothing()
    {
        (string value, Work work) = await SlowCall("search");
        CallToolResult result = Result("the result");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(_calls.WaitAsync(value, new CancellationToken(true))));
        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
    }

    [Fact]
    public async Task AFailure_IsKeptAndGivenLikeAResult()
    {
        (string value, Work work) = await SlowCall("move_mail");
        var failure = new CallToolResult { IsError = true, Content = [new TextContentBlock { Text = "{\"error\":{\"type\":\"Timeout\"}}" }] };
        work.Finish(failure);
        Assert.Same(failure, await Ends(_calls.WaitAsync(value, default)));

        (value, work) = await SlowCall("move_mail");
        work.Fail(new InvalidOperationException("the reason"));
        Assert.Equal("the reason", (await Assert.ThrowsAsync<InvalidOperationException>(() => Ends(_calls.WaitAsync(value, default)))).Message);
    }

    [Fact]
    public async Task AValue_Is128RandomBits_AndTellsNothing()
    {
        (string one, _) = await SlowCall("search");
        (string two, _) = await SlowCall("read");
        Assert.Matches("^[0-9a-f]{32}$", one);
        Assert.Matches("^[0-9a-f]{32}$", two);
        Assert.NotEqual(one[..8], two[..8]);

        Assert.Null(await _calls.WaitAsync(one[..31], default));
        Assert.Null(await _calls.WaitAsync(string.Empty, default));
    }

    // ------------------------------------------------------------------ the same call again

    [Theory]
    [InlineData("search")]
    [InlineData("new_draft")]
    public async Task TheSameCallWhileTheFirstRuns_JoinsIt(string tool)
    {
        var work = new Work();
        Task<CallToolResult> first = Ask(tool, work, new { subject = "one", top = 5 });
        Task<CallToolResult> second = Ask(tool, work, new { top = 5, subject = "one", cc = (string?)null });
        await work.Started;
        _time.Advance(AnswerWithin);
        ValueIn(await Ends(first), tool, 45);
        ValueIn(await Ends(second), tool, 45);

        Task<CallToolResult> third = Ask(tool, work, new { subject = "one", top = 5 });
        CallToolResult result = Result("the result");
        work.Finish(result);
        Assert.Same(result, await Ends(third));
        Assert.Equal(1, work.Runs);
    }

    [Fact]
    public void OnlyTheSameToolWithTheSameArguments_IsTheSameCall()
    {
        string one = RunningCalls.KeyOf("new_draft", Arguments(new { subject = "one", to = new[] { "a", "b" } }));

        Assert.Equal(one, RunningCalls.KeyOf("new_draft", Arguments(new { to = new[] { "a", "b" }, bcc = (string?)null, subject = "one" })));
        Assert.Equal(RunningCalls.KeyOf("list_accounts", null), RunningCalls.KeyOf("list_accounts", Arguments(new { })));
        foreach (string other in new[]
                 {
                     RunningCalls.KeyOf("reply_draft", Arguments(new { subject = "one", to = new[] { "a", "b" } })),
                     RunningCalls.KeyOf("new_draft", Arguments(new { subject = "One", to = new[] { "a", "b" } })),
                     RunningCalls.KeyOf("new_draft", Arguments(new { subject = "one", to = new[] { "b", "a" } })),
                     RunningCalls.KeyOf("new_draft", Arguments(new { subject = "one\nto=[\"a\",\"b\"]" })),
                 })
        {
            Assert.NotEqual(one, other);
        }
    }

    [Fact]
    public async Task AReadThatFinished_RunsAgain_AndItsValueStillGivesTheFirstResult()
    {
        (string value, Work work) = await SlowCall("search");
        CallToolResult result = Result("before the new mail");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));

        CallToolResult later = Result("with the new mail");
        Assert.Same(later, await Ends(_calls.AnswerAsync("search", null, _ => ValueTask.FromResult(later), default).AsTask()));
        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
    }

    [Fact]
    public async Task AReadThatBeganBeforeAChange_IsNotJoinedAfterIt()
    {
        // The search ran when the mail was moved: its answer may still have the mail where it was.
        var before = new Work();
        Task<CallToolResult> first = Ask("search", before);
        await before.Started;
        await Ends(_calls.AnswerAsync("move_mail", null, _ => ValueTask.FromResult(Result("moved")), default).AsTask());

        CallToolResult after = Result("after the move");
        Assert.Same(after, await Ends(_calls.AnswerAsync("search", null, _ => ValueTask.FromResult(after), default).AsTask()));

        CallToolResult result = Result("before the move");
        before.Finish(result);
        Assert.Same(result, await Ends(first));
        Assert.Equal((0, 0), _calls.Held);
    }

    [Theory]
    [InlineData("new_draft")]
    [InlineData("open_in_outlook")]
    public async Task AChangeThatFinishedUnseen_GivesTheRepeatItsResultOnce_AndSaysItIsOld_AndThenRunsAgain(string tool)
    {
        // Between the two the user may have deleted the draft or closed the window: "done" alone would be untrue.
        (string value, Work work) = await SlowCall(tool);
        CallToolResult result = Result("{\"status\":\"done\",\"id\":\"1\"}");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));
        _time.Advance(TimeSpan.FromSeconds(200));

        Assert.Equal(
            "{\"earlierCall\":\"Nothing was done just now. This is the result of the same call made earlier, which finished 3 minutes "
            + "ago. If what it did was changed or undone since, or is wanted once more, make the call again: it then runs.\","
            + "\"status\":\"done\",\"id\":\"1\"}",
            Text(await Ends(Ask(tool, work))));
        Assert.Equal(1, work.Runs);

        // Given. A second identical draft may well be wanted now. The value is the first caller's, who may be another one.
        Assert.Same(result, await Ends(Ask(tool, work)));
        Assert.Equal(2, work.Runs);
        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
        Assert.Equal((0, 0), _calls.Held);
        Assert.False(_time.Counts(RunningCalls.KeptFor));
    }

    [Theory]
    [InlineData(0, "less than a minute")]
    [InlineData(59, "less than a minute")]
    [InlineData(60, "a minute")]
    [InlineData(120, "2 minutes")]
    [InlineData(3599, "59 minutes")]
    public void AnOldResult_SaysHowOldItIs_WhateverItsShape(int seconds, string age)
    {
        // A failure has a structured copy as well, which an app may show in place of the text.
        const string Text = "{\"error\":{\"type\":\"Timeout\"}}";
        CallToolResult failure = OutlookTools.OfAnEarlierCall(
            new CallToolResult
            {
                IsError = true,
                Content = [new TextContentBlock { Text = Text }],
                StructuredContent = JsonSerializer.Deserialize<JsonElement>(Text),
            },
            TimeSpan.FromSeconds(seconds));
        Assert.True(failure.IsError);
        using JsonDocument text = JsonDocument.Parse(RunningCallsTests.Text(failure));
        foreach (JsonElement answer in new[] { text.RootElement, failure.StructuredContent!.Value })
        {
            Assert.Contains($"which finished {age} ago", answer.GetProperty("earlierCall").GetString(), StringComparison.Ordinal);
            Assert.Equal("Timeout", answer.GetProperty("error").GetProperty("type").GetString());
        }

        // No tool answers with anything but one JSON object. One that ever does is given the sentence before it.
        CallToolResult plain = OutlookTools.OfAnEarlierCall(Result("[]"), TimeSpan.FromSeconds(seconds));
        Assert.Equal(2, plain.Content.Count);
        Assert.Contains($"which finished {age} ago", ((TextContentBlock)plain.Content[0]).Text, StringComparison.Ordinal);
        Assert.Equal("[]", ((TextContentBlock)plain.Content[1]).Text);
    }

    // ------------------------------------------------------------------ a caller that goes away

    [Fact]
    public async Task AReadNobodyWaitsForAnyMore_IsStopped_AndLeavesNothing()
    {
        var work = new Work();
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> call = Ask("search", work, cancellationToken: gaveUp.Token);
        await work.Started;

        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(call));
        await Until(() => work.ToldToStop);
        Assert.Equal((0, 0), _calls.Held);

        CallToolResult result = Result("the result");
        Assert.Same(result, await Ends(_calls.AnswerAsync("search", null, _ => ValueTask.FromResult(result), default).AsTask()));
    }

    [Fact]
    public async Task AChangeItsCallerLeft_GivesTheRepeatItsResult_AndIsNotDoneTwice()
    {
        // The work goes on, as Outlook does with what it already has.
        var work = new Work { GoesOnWhenStopped = true };
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> call = Ask("new_draft", work, cancellationToken: gaveUp.Token);
        await work.Started;
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(call));
        await Until(() => work.ToldToStop);

        work.Finish(Result("{\"status\":\"created\"}"));
        await Until(() => _time.Counts(RunningCalls.KeptFor));
        string repeated = Text(await Ends(Ask("new_draft", work)));
        Assert.StartsWith("{\"earlierCall\":\"Nothing was done just now.", repeated, StringComparison.Ordinal);
        Assert.EndsWith(",\"status\":\"created\"}", repeated, StringComparison.Ordinal);
        Assert.Equal(1, work.Runs);
    }

    [Fact]
    public async Task AChangeStoppedBeforeOutlookHadIt_StartsAgainForTheOneThatJoinedIt()
    {
        var stopped = new Work { GoesOnWhenStopped = true };
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> call = Ask("new_draft", stopped, cancellationToken: gaveUp.Token);
        await stopped.Started;
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(call));
        await Until(() => stopped.ToldToStop);

        CallToolResult result = Result("the draft");
        Task<CallToolResult> joined = _calls.AnswerAsync("new_draft", null, _ => ValueTask.FromResult(result), default).AsTask();
        Assert.False(joined.IsCompleted);
        stopped.Fail(new OperationCanceledException());

        Assert.Same(result, await Ends(joined));
        await Until(() => _calls.Held == (0, 0));
    }

    [Fact]
    public async Task AStoppedChange_SaysSo_ToOneThatJoinedItAndWasGivenAValue()
    {
        // A batch of moves whose first caller left: it ends at its next step, 45 s after the second caller came.
        var work = new Work { GoesOnWhenStopped = true };
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> first = Ask("move_mail", work, cancellationToken: gaveUp.Token);
        await work.Started;
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(first));
        Task<CallToolResult> second = Ask("move_mail", work);
        _time.Advance(AnswerWithin);
        string value = ValueIn(await Ends(second), "move_mail", 45);
        work.Fail(new OperationCanceledException());
        await Until(() => _time.Counts(RunningCalls.KeptFor));

        CallToolResult answer = (await Ends(_calls.WaitAsync(value, default)))!;
        Assert.True(answer.IsError);
        using JsonDocument json = JsonDocument.Parse(Text(answer));
        JsonElement error = json.RootElement.GetProperty("error");
        Assert.Equal("Cancelled", error.GetProperty("type").GetString());
        Assert.Equal("unknown", error.GetProperty("outcome").GetString());
        Assert.Equal(
            "The call was stopped before it was done, because the request that started it was cancelled. What it had done by then stays done.",
            error.GetProperty("message").GetString());
        Assert.Contains("audit_log", error.GetProperty("advice").GetString(), StringComparison.Ordinal);

        Assert.Null(await _calls.WaitAsync(value, default));
        Assert.Equal((0, 0), _calls.Held);
        Assert.False(_time.Counts(RunningCalls.KeptFor));
    }

    [Fact]
    public async Task ACallIsNotStopped_WhileSomebodyElseWaitsForIt()
    {
        var work = new Work();
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> first = Ask("search", work, cancellationToken: gaveUp.Token);
        Task<CallToolResult> second = Ask("search", work);
        await work.Started;

        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(first));
        CallToolResult result = Result("the result");
        work.Finish(result);

        Assert.Same(result, await Ends(second));
        Assert.False(work.ToldToStop);
    }

    [Fact]
    public async Task GivingUpOnTheWait_LeavesTheWorkAndItsValueAlone()
    {
        (string value, Work work) = await SlowCall("search");
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult?> waiting = _calls.WaitAsync(value, gaveUp.Token);
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(waiting));
        Assert.False(work.ToldToStop);

        CallToolResult result = Result("the result");
        work.Finish(result);
        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task TheEndOfTheServer_StopsEveryCall_AndWaitsTenSecondsForAChange(bool ends)
    {
        Assert.Equal(TimeSpan.FromSeconds(10), RunningCalls.EndsWithin);
        await _calls.EndAsync(RunningCalls.EndsWithin);

        (_, Work read) = await SlowCall("search");
        var change = new Work { GoesOnWhenStopped = true };
        Task<CallToolResult> asked = Ask("new_draft", change);
        await change.Started;
        _time.Advance(AnswerWithin);
        ValueIn(await Ends(asked), "new_draft", 45);

        Task end = _calls.EndAsync(RunningCalls.EndsWithin);
        await Until(() => read.ToldToStop && change.ToldToStop);
        _time.Advance(RunningCalls.EndsWithin - TimeSpan.FromMilliseconds(1));
        Assert.False(end.IsCompleted);
        if (ends)
        {
            change.Finish(Result("the draft"));
        }
        else
        {
            _time.Advance(TimeSpan.FromMilliseconds(1));
        }

        await end.WaitAsync(TimeSpan.FromSeconds(30));
    }

    [Fact]
    public async Task ACallCancelledBeforeItBegan_NeverRuns()
    {
        var work = new Work();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(Ask("new_draft", work, cancellationToken: new CancellationToken(true))));
        Assert.Equal((0, 0), _calls.Held);
        Assert.Equal(0, work.Runs);
    }

    // ------------------------------------------------------------------ helpers

    // ------------------------------------------------------------------ a call held back once (HeldBackOnce)

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ACallSentBesideOneThatIsHeldBack_IsHeldBackToo_UntilThatAnswerHasGoneOut(bool afterStillRunning)
    {
        var held = new HeldBackOnce();
        var firstAsks = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var secondAsks = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);

        Task<CallToolResult> first = Draft("a", held, firstAsks.Task);
        if (afterStillRunning)
        {
            // still_running is not the answer that says why it was held back: that one goes out when it is fetched.
            await Until(() => _time.Counts(AnswerWithin));
            _time.Advance(AnswerWithin);
            string value = ValueIn(await Ends(first), "new_draft", 45);
            firstAsks.SetResult();
            await Until(() => _time.Counts(RunningCalls.KeptFor));
            Assert.Equal("held back", Text(await Ends(Draft("b", held, Task.CompletedTask))));
            Assert.Equal("held back", Text((await Ends(_calls.WaitAsync(value, default)))!));
        }
        else
        {
            Task<CallToolResult> second = Draft("b", held, secondAsks.Task);
            firstAsks.SetResult();
            Assert.Equal("held back", Text(await Ends(first)));
            secondAsks.SetResult();
            Assert.Equal("held back", Text(await Ends(second)));
        }

        Assert.Equal("done", Text(await Ends(Draft("c", held, Task.CompletedTask))));
    }

    private Task<CallToolResult> Draft(string body, HeldBackOnce held, Task asks)
    {
        return _calls.AnswerAsync(
            "new_draft",
            Arguments(new { body }),
            async _ =>
            {
                await asks;
                return Result(held.WasTold("the rules") ? "done" : "held back");
            },
            default).AsTask();
    }

    private async Task<(string Value, Work Work)> SlowCall(string tool)
    {
        var work = new Work();
        Task<CallToolResult> call = Ask(tool, work);
        await work.Started;
        _time.Advance(AnswerWithin);
        return (ValueIn(await Ends(call), tool, 45), work);
    }

    private Task<CallToolResult> Ask(string tool, Work work, object? arguments = null, CancellationToken cancellationToken = default)
    {
        return _calls.AnswerAsync(tool, arguments == null ? null : Arguments(arguments), work.RunAsync, cancellationToken).AsTask();
    }

    private static Dictionary<string, JsonElement> Arguments(object arguments)
    {
        return JsonSerializer.SerializeToElement(arguments).EnumerateObject().ToDictionary(one => one.Name, one => one.Value);
    }

    private static CallToolResult Result(string text) => new() { Content = [new TextContentBlock { Text = text }] };

    private static string Text(CallToolResult result) => Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;

    private static string ValueIn(CallToolResult answer, string tool, int seconds)
    {
        using JsonDocument json = JsonDocument.Parse(Text(answer));
        Assert.Equal("still_running", json.RootElement.GetProperty("status").GetString());
        Assert.Equal(tool, json.RootElement.GetProperty("tool").GetString());
        Assert.Equal(seconds, json.RootElement.GetProperty("runningSeconds").GetInt32());
        return json.RootElement.GetProperty("call").GetString()!;
    }

    /// <summary>Real time, and ample: these waits end at once unless something is broken.</summary>
    private static Task<T> Ends<T>(Task<T> task) => task.WaitAsync(TimeSpan.FromSeconds(30));

    private static async Task Until(Func<bool> condition)
    {
        Stopwatch waited = Stopwatch.StartNew();
        while (!condition())
        {
            Assert.True(waited.Elapsed < TimeSpan.FromSeconds(30), "it did not happen within 30 s");
            await Task.Delay(5);
        }
    }

    /// <summary>A tool's work, which ends when the test says so.</summary>
    private sealed class Work
    {
        private readonly TaskCompletionSource _started = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<CallToolResult> _done = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private CancellationToken _stop;
        private int _runs;

        internal bool GoesOnWhenStopped { get; init; }

        internal Task Started => _started.Task.WaitAsync(TimeSpan.FromSeconds(30));

        internal int Runs => Volatile.Read(ref _runs);

        internal bool ToldToStop => _stop.IsCancellationRequested;

        internal void Finish(CallToolResult result) => _done.SetResult(result);

        internal void Fail(Exception reason) => _done.SetException(reason);

        internal async ValueTask<CallToolResult> RunAsync(CancellationToken stop)
        {
            _stop = stop;
            Interlocked.Increment(ref _runs);
            _started.TrySetResult();
            return await _done.Task.WaitAsync(GoesOnWhenStopped ? CancellationToken.None : stop);
        }
    }

    /// <summary>A clock that stands still until a test moves it.</summary>
    private sealed class ManualTime : TimeProvider
    {
        private readonly Lock _lock = new();
        private readonly List<Timer> _timers = [];
        private long _now;

        public override long TimestampFrequency => TimeSpan.TicksPerSecond;

        public override long GetTimestamp() => Interlocked.Read(ref _now);

        public override ITimer CreateTimer(TimerCallback callback, object? state, TimeSpan dueTime, TimeSpan period)
        {
            var timer = new Timer(this, () => callback(state));
            timer.Change(dueTime, period);
            return timer;
        }

        internal void Advance(TimeSpan by)
        {
            List<Timer> due;
            lock (_lock)
            {
                long now = Interlocked.Add(ref _now, by.Ticks);
                due = _timers.Where(timer => timer.Due <= now).ToList();
                _timers.RemoveAll(due.Contains);
            }

            due.ForEach(timer => timer.Ring());
        }

        /// <summary>Whether something counts down the given time.</summary>
        internal bool Counts(TimeSpan length)
        {
            lock (_lock)
            {
                return _timers.Any(timer => timer.Length == length);
            }
        }

        private sealed class Timer(ManualTime time, Action ring) : ITimer
        {
            internal long Due { get; private set; }

            internal TimeSpan Length { get; private set; }

            internal void Ring() => ring();

            public bool Change(TimeSpan dueTime, TimeSpan period)
            {
                lock (time._lock)
                {
                    time._timers.Remove(this);
                    if (dueTime != Timeout.InfiniteTimeSpan)
                    {
                        Due = time.GetTimestamp() + dueTime.Ticks;
                        Length = dueTime;
                        time._timers.Add(this);
                    }
                }

                return true;
            }

            public void Dispose()
            {
                lock (time._lock)
                {
                    time._timers.Remove(this);
                }
            }

            public ValueTask DisposeAsync()
            {
                Dispose();
                return ValueTask.CompletedTask;
            }
        }
    }
}
