// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections;
using System.Diagnostics;
using System.Reflection;
using System.ComponentModel;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Protocol;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T3;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A call that takes long answers in time, with a value to ask for its result by: <see cref="RunningCalls"/>, on a clock
/// these tests move, with work they let finish.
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
    public void TheStillRunningAnswer_IsWordForWordThis()
    {
        // BrowserAI uses the same words, so a change here is a change in both programs.
        CallToolResult answer = OutlookTools.StillRunning("5f0c2a9be1d34786a0b1c2d3e4f50617", "move_mail", 45);

        Assert.NotEqual(true, answer.IsError);
        using JsonDocument json = JsonDocument.Parse(Text(answer));
        Assert.Equal(
            new[]
            {
                ("status", "still_running"), ("call", "5f0c2a9be1d34786a0b1c2d3e4f50617"), ("tool", "move_mail"), ("runningSeconds", "45"),
                ("advice", "Nothing went wrong: move_mail is still running. Call wait_for_result with this 'call' to get its result, "
                    + "which can be fetched once. It answers usually within 45 seconds, so call it again while it says still_running. Do not call move_mail again."),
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
        // Two agents of one chat can ask the same. With one value for both, the first to fetch the result would leave the second with nothing.
        (string one, Work work) = await SlowCall(tool);
        Task<CallToolResult> second = Ask(tool, work);
        _time.Advance(AnswerWithin);
        string two = ValueIn(await Ends(second), tool, 90);
        Assert.NotEqual(one, two);

        CallToolResult result = Result("the result");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));
        Assert.Same(result, await Ends(_calls.WaitAsync(one, default)));
        Assert.Null(await _calls.WaitAsync(one, default));
        Assert.True(_time.Counts(RunningCalls.KeptFor));

        Assert.Same(result.Content[0], (await Ends(_calls.WaitAsync(two, default)))!.Content[^1]);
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
        Assert.Equal(2, _calls.Held.Values);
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
    public async Task TheSameCallAfterStillRunning_JoinsTheFirst_AndSaysSo(string tool)
    {
        var work = new Work();
        Task<CallToolResult> first = Ask(tool, work, new { subject = "one", top = 5 });
        await work.Started;
        _time.Advance(AnswerWithin);
        string value = ValueIn(await Ends(first), tool, 45);

        // Another call in between resets nothing while the first runs.
        await Ends(Ask("list_accounts", Done(Result("others"))));
        Task<CallToolResult> second = Ask(tool, work, new { top = 5, subject = "one", cc = (string?)null });
        _time.Advance(AnswerWithin);
        string its = ValueIn(await Ends(second), tool, 90);
        Task<CallToolResult> third = Ask(tool, work, new { subject = "one", top = 5 });
        work.Finish(Result("{\"status\":\"done\"}"));

        // Whoever sent it again is told so, however the result reaches it.
        Assert.Equal(ItIsTheEarlierCall("00:01:30", tool) + "\"status\":\"done\"}", Text(await Ends(third)));
        Assert.Equal(ItIsTheEarlierCall("00:01:30", tool) + "\"status\":\"done\"}", Text((await Ends(_calls.WaitAsync(its, default)))!));
        Assert.Equal("{\"status\":\"done\"}", Text((await Ends(_calls.WaitAsync(value, default)))!));
        Assert.Equal(1, work.Runs);
        Assert.Equal((0, 0), _calls.Held);
    }

    [Theory]
    [InlineData("search")]
    [InlineData("new_draft")]
    public async Task TwoEqualCallsSideBySide_BothRun(string tool)
    {
        // Nothing says that the second is a mistake: two equal drafts can both be meant.
        CallToolResult one = Result("{\"id\":1}"), two = Result("{\"id\":2}");
        var first = new Work();
        Task<CallToolResult> firstCall = Ask(tool, first);
        await first.Started;
        Task<CallToolResult> secondCall = Ask(tool, Done(two));
        if (tool == "search")
        {
            Assert.Same(two, await Ends(secondCall));
        }

        first.Finish(one);
        Assert.Same(one, await Ends(firstCall));
        Assert.Same(two, await Ends(secondCall));
        Assert.Equal((0, 0), _calls.Held);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ACancelThatComesInAfterTheRepeat_StillMakesOneDraft(bool outlookHadIt)
    {
        // An app that gave up cancels the call and sends it again, and the server may take the two in either order.
        var first = new Work { GoesOnWhenStopped = true };
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> given = Ask("new_draft", first, cancellationToken: gaveUp.Token);
        await first.Started;
        var second = new Work();
        Task<CallToolResult> repeat = Ask("new_draft", second);
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(given));

        if (outlookHadIt)
        {
            first.Finish(Result("{\"id\":1}"));
            Assert.Equal(ItIsTheEarlierCall("00:00:00", "new_draft") + "\"id\":1}", Text(await Ends(repeat)));
            Assert.Equal(0, second.Runs);
        }
        else
        {
            first.Fail(new OperationCanceledException());
            second.Finish(Result("{\"id\":2}"));
            Assert.Equal("{\"id\":2}", Text(await Ends(repeat)));
        }

        await Until(() => _calls.Held == (0, 0) && !_time.Counts(RunningCalls.KeptFor));
    }

    /// <summary>A change can be done and its app gone before the server has seen that it is gone.</summary>
    [Fact]
    public async Task ARepeatThatComesInBeforeTheCancelIsSeen_StillMakesOneDraft()
    {
        var first = new Work { GoesOnWhenStopped = true };
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> given = Ask("new_draft", first, cancellationToken: gaveUp.Token);
        await first.Started;
        Work second = Done(Result("{\"id\":2}"));
        Task<CallToolResult> repeat;
        Task cancelled;
        lock (Private<Lock>(_calls, "_lock"))
        {
            // While this holds the lock, the first request cannot say that it was cancelled.
            cancelled = gaveUp.CancelAsync();
            first.Finish(Result("{\"id\":1}"));
            object call = Private<IEnumerable>(_calls, "_calls").Cast<object>().Single();
            var work = (Task)call.GetType().GetProperty("Work", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(call)!;
            Assert.True(SpinWait.SpinUntil(() => work.IsCompleted, TimeSpan.FromSeconds(30)));
            repeat = Ask("new_draft", second);
        }

        await cancelled;
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(given));
        Assert.Equal(ItIsTheEarlierCall("00:00:00", "new_draft") + "\"id\":1}", Text(await Ends(repeat)));
        Assert.Equal(0, second.Runs);
        await Until(() => _calls.Held == (0, 0) && !_time.Counts(RunningCalls.KeptFor));
    }

    /// <summary>One repeat waits for the change, and another joins it after its app left. Each has a value, and there is one draft.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task TwoRepeatsOfAChangeWhoseAppLeft_BothFetchItsResult_InEitherOrder(bool theOneThatWaitedFirst)
    {
        var work = new Work { GoesOnWhenStopped = true };
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> given = Ask("new_draft", work, cancellationToken: gaveUp.Token);
        await work.Started;
        var again = new Work();
        Task<CallToolResult> waited = Ask("new_draft", again);
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(given));
        Task<CallToolResult> joined = Ask("new_draft", again);
        _time.Advance(AnswerWithin);
        string[] values = { ValueIn(await Ends(waited), "new_draft", 45), ValueIn(await Ends(joined), "new_draft", 45) };
        work.Finish(Result("{\"id\":1}"));

        foreach (string value in theOneThatWaitedFirst ? values : values.Reverse())
        {
            CallToolResult? fetched = await Ends(_calls.WaitAsync(value, default));
            Assert.NotNull(fetched);
            Assert.Equal(ItIsTheEarlierCall("00:00:45", "new_draft") + "\"id\":1}", Text(fetched));
            Assert.Null(await _calls.WaitAsync(value, default));
        }

        Assert.Equal((1, 0), (work.Runs, again.Runs));
        await Until(() => _calls.Held == (0, 0) && !_time.Counts(RunningCalls.KeptFor));
    }

    [Fact]
    public async Task AChange_WaitsForEveryEqualOneBeforeIt_AlsoWhenTheOneInBetweenIsStopped()
    {
        var first = new Work { GoesOnWhenStopped = true };
        using var firstGaveUp = new CancellationTokenSource();
        Task<CallToolResult> firstGiven = Ask("new_draft", first, cancellationToken: firstGaveUp.Token);
        await first.Started;
        using var secondGaveUp = new CancellationTokenSource();
        Task<CallToolResult> secondGiven = Ask("new_draft", new Work(), cancellationToken: secondGaveUp.Token);
        Work third = Done(Result("{\"id\":3}"));
        Task<CallToolResult> repeat = Ask("new_draft", third);
        await secondGaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(secondGiven));
        await firstGaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(firstGiven));
        first.Finish(Result("{\"id\":1}"));

        Assert.Equal(ItIsTheEarlierCall("00:00:00", "new_draft") + "\"id\":1}", Text(await Ends(repeat)));
        Assert.Equal(0, third.Runs);
        await Until(() => _calls.Held == (0, 0) && !_time.Counts(RunningCalls.KeptFor));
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

        // No tool goes by the order of the members of an object in an argument, at any depth.
        Assert.Equal(
            RunningCalls.KeyOf("change_contacts", Arguments(new { changes = new[] { new { action = "create", fields = new { FirstName = "Ann", LastName = "Adams" } } } })),
            RunningCalls.KeyOf("change_contacts", Arguments(new { changes = new[] { new { fields = new { LastName = "Adams", FirstName = "Ann" }, action = "create" } } })));
        Assert.NotEqual(
            RunningCalls.KeyOf("change_contacts", Arguments(new { changes = new[] { new { FirstName = "Ann", LastName = "Adams" } } })),
            RunningCalls.KeyOf("change_contacts", Arguments(new { changes = new[] { new { FirstName = "Adams", LastName = "Ann" } } })));

        // The next page of a mail is another answer.
        Assert.NotEqual(
            RunningCalls.KeyOf("read", Arguments(new { id = "h1", body_offset = 0 })),
            RunningCalls.KeyOf("read", Arguments(new { id = "h1", body_offset = 20_000 })));
    }

    [Theory]
    [InlineData("search")]
    [InlineData("new_draft")]
    public async Task ACallThatEndedUnseen_GivesTheRepeatItsResultOnce_AndThenRunsAgain(string tool)
    {
        (string value, Work work) = await SlowCall(tool);
        CallToolResult result = Result("{\"status\":\"done\",\"id\":\"1\"}");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));

        // It is kept for an hour, so it says from when it is, and a search also that new mail is not in it.
        _time.Advance(TimeSpan.FromMinutes(50));
        Assert.Equal(ItIsTheEarlierCall("00:00:45", tool) + "\"status\":\"done\",\"id\":\"1\"}", Text(await Ends(Ask(tool, work))));
        Assert.Equal(1, work.Runs);

        // Given. A second identical draft may well be wanted now. The value is the first caller's, who may be another one.
        Assert.Same(result, await Ends(Ask(tool, work)));
        Assert.Equal(2, work.Runs);
        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
        Assert.Equal((0, 0), _calls.Held);
        Assert.False(_time.Counts(RunningCalls.KeptFor));
    }

    [Theory]
    [InlineData("search")]
    [InlineData("new_draft")]
    public async Task ACallThatEnded_RunsAnew_OnceTheCallerWentOnToAnother(string tool)
    {
        (string value, Work work) = await SlowCall(tool);
        CallToolResult result = Result("before the new mail");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));
        await Ends(Ask("list_accounts", Done(Result("others"))));

        CallToolResult later = Result("with the new mail");
        Assert.Same(later, await Ends(Ask(tool, Done(later))));
        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
        Assert.Equal((0, 0), _calls.Held);
    }

    [Theory]
    [InlineData("search")]
    [InlineData("new_draft")]
    public async Task ACallThatEnded_RunsAnew_WhenAnotherCameInBeforeItsStillRunning(string tool)
    {
        // Sent side by side: a search, and a move that ends while the search still reads.
        var work = new Work();
        Task<CallToolResult> first = Ask(tool, work);
        await work.Started;
        await Ends(Ask("move_mail", Done(Result("moved"))));
        _time.Advance(AnswerWithin);
        string value = ValueIn(await Ends(first), tool, 45);
        CallToolResult result = Result("before the move");
        work.Finish(result);
        await Until(() => _time.Counts(RunningCalls.KeptFor));

        CallToolResult later = Result("after the move");
        Assert.Same(later, await Ends(Ask(tool, Done(later))));
        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
        Assert.Equal((0, 0), _calls.Held);
    }

    /// <summary>
    /// The window it opened may be closed by now, and what the second call wants is that it stands there. Told only that the first
    /// had shown it, the caller would have nothing on the screen.
    /// </summary>
    [Theory]
    [InlineData("open_in_outlook")]
    [InlineData("goto_folder")]
    [InlineData("show_search_results")]
    public async Task ACallThatOnlyShowsSomething_JoinsOneThatRuns_AndShowsItAgainWhenThatHasEnded(string tool)
    {
        (string value, Work work) = await SlowCall(tool);
        Task<CallToolResult> joined = Ask(tool, work);
        CallToolResult first = Result("{\"status\":\"shown\"}");
        work.Finish(first);
        Assert.Equal(ItIsTheEarlierCall("00:00:45", tool) + "\"status\":\"shown\"}", Text(await Ends(joined)));
        Assert.Equal(1, work.Runs);

        // Its result is still there for whoever has the value, and for nobody else.
        CallToolResult again = Result("shown again");
        Assert.Same(again, await Ends(Ask(tool, Done(again))));
        Assert.Same(first, await Ends(_calls.WaitAsync(value, default)));
        Assert.Equal((0, 0), _calls.Held);
    }

    [Fact]
    public async Task ACallThatOnlyShowsSomething_IsDoneAgain_WhenItsCallerHadLeft()
    {
        var work = new Work { GoesOnWhenStopped = true };
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> call = Ask("open_in_outlook", work, cancellationToken: gaveUp.Token);
        await work.Started;
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(call));
        work.Finish(Result("{\"status\":\"shown\"}"));
        await Until(() => _calls.Held == (0, 0));

        CallToolResult again = Result("shown again");
        Assert.Same(again, await Ends(Ask("open_in_outlook", Done(again))));
    }

    [Fact]
    public async Task ACallWhoseResultWasFetched_RunsAnew()
    {
        (string value, Work work) = await SlowCall("new_draft");
        work.Finish(Result("the first"));
        Assert.Equal("the first", Text((await Ends(_calls.WaitAsync(value, default)))!));

        CallToolResult second = Result("the second");
        Assert.Same(second, await Ends(Ask("new_draft", Done(second))));
    }

    [Fact]
    public void AnEarlierResult_SaysSo_WhateverItsShape_AndOnce()
    {
        // A failure has a structured copy as well, which an app may show in place of the text.
        const string Failed = "{\"error\":{\"type\":\"Timeout\"}}";
        CallToolResult failure = OutlookTools.OfAnEarlierCall(
            new CallToolResult
            {
                IsError = true,
                Content = [new TextContentBlock { Text = Failed }],
                StructuredContent = JsonSerializer.Deserialize<JsonElement>(Failed),
            },
            ManualTime.Start,
            isRead: true);
        Assert.True(failure.IsError);
        Assert.Equal(ItIsTheEarlierCall("00:00:00", "search") + Failed[1..], Text(failure));
        Assert.Equal(Text(failure), failure.StructuredContent!.Value.GetRawText());
        Assert.Same(failure, OutlookTools.OfAnEarlierCall(failure, ManualTime.Start.AddHours(1), isRead: true));

        // No tool answers with anything but one JSON object. One that ever does is given the sentence before it.
        CallToolResult plain = OutlookTools.OfAnEarlierCall(Result("[]"), ManualTime.Start, isRead: true);
        Assert.Equal(2, plain.Content.Count);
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

        // Whatever the caller did meanwhile: nobody ever told it that this call was still at work.
        await Ends(Ask("list_accounts", Done(Result("others"))));
        string repeated = Text(await Ends(Ask("new_draft", work)));
        Assert.Equal(ItIsTheEarlierCall("00:00:00", "new_draft") + "\"status\":\"created\"}", repeated);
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
    public async Task ARepeatThatGoesAway_LeavesTheCallToTheOneWhoHasItsValue()
    {
        (string value, Work work) = await SlowCall("search");
        using var gaveUp = new CancellationTokenSource();
        Task<CallToolResult> repeat = Ask("search", work, cancellationToken: gaveUp.Token);
        await gaveUp.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(repeat));
        CallToolResult result = Result("the result");
        work.Finish(result);

        Assert.Same(result, await Ends(_calls.WaitAsync(value, default)));
        Assert.False(work.ToldToStop);
        Assert.Equal(1, work.Runs);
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

    // ------------------------------------------------------------------ a call held back once, and its code (HeldBackOnce)

    /// <summary>The warning is the result of the first call, and its repeat has an argument more, so that it never gets that warning as a result.</summary>
    [Theory]
    [InlineData("search")]
    [InlineData("send")]
    public async Task ASlowCallThatWasHeldBack_GivesItsCodeWhenItIsFetched_AndTheRepeatWithTheCodeRuns(string tool)
    {
        var calls = new HeldBackOnce();
        var work = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task<CallToolResult> first = Once(tool, calls, work: work.Task);
        string value = await StillRunning(first, tool);
        work.SetResult();
        string held = Text((await Ends(_calls.WaitAsync(value, default)))!);

        Assert.Equal("done", Text(await Ends(Once(tool, calls, HeldBackAnswer.CodeIn(held)))));
    }

    [Theory]
    [InlineData("search")]
    [InlineData("send")]
    public async Task ASlowCallThatWasHeldBack_AndIsSentAgainInsteadOfFetched_GivesItsCodeThen(string tool)
    {
        var calls = new HeldBackOnce();
        var work = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        await StillRunning(Once(tool, calls, work: work.Task), tool);
        work.SetResult();
        await Until(() => _time.Counts(RunningCalls.KeptFor));

        string again = string.Concat((await Ends(Once(tool, calls))).Content.Select(part => Assert.IsType<TextContentBlock>(part).Text));
        Assert.Equal("done", Text(await Ends(Once(tool, calls, CodeAtTheEndOf(again)))));
    }

    /// <summary>The work of a slow repeat takes the code once: whoever sends the repeat again gets the result of the one that runs.</summary>
    [Theory]
    [InlineData("search", false)]
    [InlineData("search", true)]
    [InlineData("send", false)]
    [InlineData("send", true)]
    public async Task ASlowRepeatWithTheCode_ThatIsSentAgain_RunsOnce_AndGivesItsOwnResult(string tool, bool ended)
    {
        var calls = new HeldBackOnce();
        string code = HeldBackAnswer.CodeIn(Text(await Ends(Once(tool, calls))));
        var work = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        await StillRunning(Once(tool, calls, code, work.Task), tool);
        if (ended)
        {
            work.SetResult();
            await Until(() => _time.Counts(RunningCalls.KeptFor));
        }

        Task<CallToolResult> again = Once(tool, calls, code);
        work.TrySetResult();
        Assert.Contains((await Ends(again)).Content, part => Assert.IsType<TextContentBlock>(part).Text.Contains("done", StringComparison.Ordinal));
        Assert.Equal(1, _wentThrough);

        // And now it is used up.
        Assert.NotEqual(code, HeldBackAnswer.CodeIn(Text(await Ends(Once(tool, calls, code)))));
    }

    /// <summary>
    /// The same one sent again waits for it. It gets the result of a change that Outlook had already, and does one itself that was stopped
    /// before that, with the code it gave back.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ARepeatedChangeWhoseAppLeft_IsDoneOnce_WhenItIsSentAgain(bool goesOn)
    {
        var calls = new HeldBackOnce();
        string code = HeldBackAnswer.CodeIn(Text(await Ends(Once("send", calls))));
        using var left = new CancellationTokenSource();
        var work = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task<CallToolResult> repeat = Once("send", calls, code, work.Task, left.Token, goesOn);
        await Until(() => Volatile.Read(ref _atWork) == 2);
        await left.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(repeat));

        Task<CallToolResult> again = Once("send", calls, code);
        work.SetResult();
        Assert.Contains((await Ends(again)).Content, part => Assert.IsType<TextContentBlock>(part).Text.Contains("done", StringComparison.Ordinal));
        Assert.Equal(1, _wentThrough);
        Assert.NotEqual(code, HeldBackAnswer.CodeIn(Text(await Ends(Once("send", calls, code)))));
    }

    /// <summary>A read whose app left is stopped, and leaves the code to the same one sent again, also while it has not ended yet.</summary>
    [Fact]
    public async Task ARepeatedSearchWhoseAppLeft_LeavesTheCodeToTheSameOneSentAgain()
    {
        var calls = new HeldBackOnce();
        string code = HeldBackAnswer.CodeIn(Text(await Ends(Once("search", calls))));
        using var left = new CancellationTokenSource();
        var work = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task<CallToolResult> repeat = Once("search", calls, code, work.Task, left.Token);
        await Until(() => Volatile.Read(ref _atWork) == 2);
        await left.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Ends(repeat));

        Assert.Equal("done", Text(await Ends(Once("search", calls, code))));
        work.SetResult();
    }

    private int _atWork;
    private int _wentThrough;

    /// <summary>A call as the tools that hold back work: it looks, then the work itself, and then it has gone through.</summary>
    private Task<CallToolResult> Once(
        string tool, HeldBackOnce calls, string? code = null, Task? work = null, CancellationToken cancellationToken = default, bool goesOn = false)
    {
        object arguments = code == null ? new { id = "1" } : new { id = "1", held_back_code = code };
        return _calls.AnswerAsync(
            tool,
            Arguments(arguments),
            async stop =>
            {
                using HeldBackOnce.Attempt attempt = calls.Begin(code, RunningCalls.Reads.Contains(tool) ? stop : default);
                string? needed = attempt.HoldBack("the call");
                Interlocked.Increment(ref _atWork);
                await (work ?? Task.CompletedTask);
                if (needed != null)
                {
                    return Result(HeldBackException.Say("it was not done.", needed));
                }

                if (!goesOn)
                {
                    stop.ThrowIfCancellationRequested();
                }

                attempt.WentThrough("the call");
                Interlocked.Increment(ref _wentThrough);
                return Result("done");
            },
            cancellationToken).AsTask();
    }

    private async Task<string> StillRunning(Task<CallToolResult> call, string tool)
    {
        _time.Advance(AnswerWithin);
        return ValueIn(await Ends(call), tool, 45);
    }

    private static string CodeAtTheEndOf(string text) => Regex.Match(text, "[0-9a-f]{32}", RegexOptions.RightToLeft | RegexOptions.CultureInvariant).Value;

    // ------------------------------------------------------------------ a text an app has to read before its call is done (HandedOutOnce)

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ACallSentBesideOneThatGetsAText_GetsItToo_UntilThatAnswerHasGoneOut(bool afterStillRunning)
    {
        var held = new HandedOutOnce();
        var firstAsks = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var secondAsks = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);

        Task<CallToolResult> first = Draft("a", held, firstAsks.Task);
        if (afterStillRunning)
        {
            // still_running is not the answer with the text: that one goes out when it is fetched.
            await Until(() => _time.Counts(AnswerWithin));
            _time.Advance(AnswerWithin);
            string value = ValueIn(await Ends(first), "new_draft", 45);
            firstAsks.SetResult();
            await Until(() => _time.Counts(RunningCalls.KeptFor));
            Assert.Equal("the text", Text(await Ends(Draft("b", held, Task.CompletedTask))));
            Assert.Equal("the text", Text((await Ends(_calls.WaitAsync(value, default)))!));
        }
        else
        {
            Task<CallToolResult> second = Draft("b", held, secondAsks.Task);
            firstAsks.SetResult();
            Assert.Equal("the text", Text(await Ends(first)));
            secondAsks.SetResult();
            Assert.Equal("the text", Text(await Ends(second)));
        }

        Assert.Equal("done", Text(await Ends(Draft("c", held, Task.CompletedTask))));
    }

    private Task<CallToolResult> Draft(string body, HandedOutOnce held, Task asks)
    {
        return _calls.AnswerAsync(
            "new_draft",
            Arguments(new { body }),
            async _ =>
            {
                await asks;
                return Result(held.BeforeThisCall("the rules") ? "done" : "the text");
            },
            default).AsTask();
    }

    // ------------------------------------------------------------------ helpers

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

    /// <summary>
    /// How the answer to a repeat begins: word for word what BrowserAI says too, and then when the result was made, by the time since
    /// <see cref="ManualTime.Start"/>.
    /// </summary>
    private static string ItIsTheEarlierCall(string madeAfter, string tool) =>
        "{\"earlierCall\":\"The same call was still running from before: this is its result, and nothing ran twice. Send it once more to run it anew. "
        + "It was made at 2026-07-01T" + madeAfter + "Z" + (tool == "search" ? ", and what came in or changed after that is not in it." : ".") + "\",";

    private static Work Done(CallToolResult result)
    {
        var work = new Work();
        work.Finish(result);
        return work;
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

    private static T Private<T>(object owner, string field) =>
        (T)owner.GetType().GetField(field, BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(owner)!;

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

        internal static DateTimeOffset Start { get; } = new(2026, 7, 1, 0, 0, 0, TimeSpan.Zero);

        public override long TimestampFrequency => TimeSpan.TicksPerSecond;

        public override DateTimeOffset GetUtcNow() => Start.AddTicks(GetTimestamp());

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
