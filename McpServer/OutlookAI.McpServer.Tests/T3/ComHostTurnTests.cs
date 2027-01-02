// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using ModelContextProtocol.Protocol;
using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The COM host serves one request at a time, and the others wait for their turn in the server.
/// <para>
/// The wait is in the server and not in the pipe, because a request that waits there has its deadline running, and at a deadline
/// the host is ended. A short request behind a long one, such as the 5 s of outlook_health behind a move, would then end the
/// host in the middle of that move.
/// </para>
/// <para>
/// No Outlook is involved. The real host process is started, and an injected stand-in answers in the session's place
/// (<see cref="ComHostFaultInjection"/>), for every operation these tests send.
/// </para>
/// </summary>
public sealed class ComHostTurnTests
{
    private const string AnswersTheRest = ";" + ComHostFaultInjection.SessionAnswerKind + ":0:*";
    private const int Ample = 60_000;

    /// <summary>An answer of the stand-in that comes when the test lets it, and not after a time that may be too short or too long.</summary>
    private sealed class HeldAnswer : IDisposable
    {
        private readonly string _name = "OutlookAI-T3-" + Guid.NewGuid().ToString("N");
        private readonly EventWaitHandle _asked;
        private readonly EventWaitHandle _answer;

        internal HeldAnswer()
        {
            _asked = new EventWaitHandle(false, EventResetMode.ManualReset, _name + ComHostFaultInjection.AskedSuffix);
            _answer = new EventWaitHandle(false, EventResetMode.ManualReset, _name + ComHostFaultInjection.AnswerSuffix);
        }

        /// <summary>What to inject, so that the answer to <paramref name="operation"/> is held.</summary>
        internal string To(string operation) => ComHostFaultInjection.SessionAnswerKind + ":" + _name + ":" + operation;

        /// <summary>Comes back once the stand-in has the request.</summary>
        internal void AwaitAsked() => Assert.True(_asked.WaitOne(Ample), "the stand-in was not asked");

        internal void Answer() => _answer.Set();

        /// <summary>Lets an answer go that a failed test still holds.</summary>
        public void Dispose()
        {
            Answer();
            _asked.Dispose();
            _answer.Dispose();
        }
    }

    private static ComHostSupervisor Supervisor(string faults, OutlookLivenessState outlook = OutlookLivenessState.Responsive)
    {
        return new ComHostSupervisor(
            new Dictionary<string, string>(StringComparer.Ordinal) { [ComHostFaultInjection.Variable] = faults },
            outlook);
    }

    private static Task<ComHostInvocationResult> Ask(
        ComHostSupervisor supervisor, string operation, int budgetMilliseconds, CancellationToken cancellationToken = default)
    {
        return supervisor.InvokeAsync(
            operation, null, ComOperationClasses.ClassOf(operation), budgetMilliseconds, allowConnectFloor: false, cancellationToken);
    }

    [Fact]
    public async Task AShortRequest_GivesUpOnItsOwnWait_AndTheLongerOneAnswers()
    {
        using ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":6000:" + nameof(IOutlookSession.GetAccounts) + AnswersTheRest);

        Task<ComHostInvocationResult> longer = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);
        Stopwatch waited = Stopwatch.StartNew();
        OutlookBusyException busy = await Assert.ThrowsAsync<OutlookBusyException>(
            () => Ask(supervisor, nameof(IOutlookSession.GetProfileName), 1_000));

        Assert.True(waited.Elapsed < TimeSpan.FromSeconds(5), $"it may wait 1 s and took {waited.Elapsed.TotalSeconds:F1} s");
        Assert.Contains(nameof(IOutlookSession.GetAccounts), busy.Message, StringComparison.Ordinal);
        Assert.False(longer.IsCompleted, "the longer request should still be running; without that this test proves nothing");

        Assert.NotNull((await longer).Result);
        Assert.Equal(0, supervisor.RestartCount);
        Assert.Equal(0, supervisor.ConsecutiveTimeouts);
    }

    /// <summary>"Starting" is also what an Outlook on its way out looks like: it has no window any more.</summary>
    [Theory]
    [InlineData(OutlookLivenessState.NotRunning)]
    [InlineData(OutlookLivenessState.Starting)]
    public async Task AStepOfALookAtAFolder_WithNoOutlookToAsk_StartsNone(OutlookLivenessState outlook)
    {
        // The look at a folder goes on beside the tools for a minute or more, and the user can close Outlook in that time.
        using ComHostSupervisor supervisor = Supervisor(ComHostFaultInjection.SessionAnswerKind + ":0:*", outlook);
        OutlookUnavailableException closed = await Assert.ThrowsAsync<OutlookUnavailableException>(
            () => Ask(supervisor, nameof(IOutlookSession.ReadFolderRows), Ample));
        Assert.Contains("closed", closed.Message, StringComparison.Ordinal);
        Assert.Null(supervisor.ChildProcessId);

        // Any other request is told that Outlook is being started, because it is.
        await Assert.ThrowsAsync<ComHostStartingException>(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample));
    }

    [Fact]
    public async Task AnOutlookThatCouldNotBeStarted_IsSaidWithTheReason_AndNotThatItIsStillStarting()
    {
        using ComHostSupervisor supervisor = Supervisor("throw:" + nameof(IOutlookSession.GetProfileName), OutlookLivenessState.NotRunning);
        await Assert.ThrowsAsync<ComHostStartingException>(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample));

        // The start goes on in the background, and a new one is made 20 s after this one at the earliest.
        Stopwatch waited = Stopwatch.StartNew();
        Exception? told;
        do
        {
            await Task.Delay(100);
            told = await Record.ExceptionAsync(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample));
            if (told is ComHostStartingException starting)
            {
                Assert.InRange(starting.RetryAfterSeconds, 1, ComHostPolicy.AutostartCooldownMilliseconds / 1000);
            }
        }
        while (told is ComHostStartingException && waited.Elapsed < TimeSpan.FromSeconds(15));

        OutlookUnavailableException failed = Assert.IsType<OutlookUnavailableException>(told);
        Assert.Contains("Injected COM failure", failed.Message, StringComparison.Ordinal);
        Assert.Equal((OutlookNextSteps.StartIt, null), (failed.NextStep, failed.RetryAfterSeconds));
    }

    [Fact]
    public async Task WhileAnEarlierRequestHasOutlook_TheLivenessProbeSaysNeitherYesNorNo()
    {
        // "No" would say that Outlook is not connected, while it is at work for this very server.
        ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":8000:" + nameof(IOutlookSession.GetAccounts) + AnswersTheRest);
        using RemoteComGateway gateway = new(supervisor);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        Assert.True(gateway.ProbeConnected());

        Task<ComHostInvocationResult> longer = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);
        Assert.Null(gateway.ProbeConnected());
        Assert.False(longer.IsCompleted, "the longer request should still be running; without that this test proves nothing");

        _ = await longer;
        Assert.True(gateway.ProbeConnected());
    }

    /// <summary>
    /// Outlook's windows answer and the list of its mailboxes does not come. outlook_health needs that list too, and must not
    /// wait for minutes behind the tool that asked first.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public async Task WhileATool_WaitsForTheMailboxes_OutlookHealthAnswersInItsOwnTime_AndNamesWhatItWaitedFor()
    {
        ComHostSupervisor supervisor = Supervisor("hang:" + nameof(IOutlookSession.GetStoreDetails) + AnswersTheRest);
        using MailService service = new(
            new RemoteComGateway(supervisor), null, new StubIndexClient(Array.Empty<string>(), DateTime.UtcNow))
        {
            OutlookRuns = () => true,
            LookAtOutlook = () => new OutlookStartObservation(
                DateTime.UtcNow, new OutlookLivenessSnapshot(OutlookLivenessState.Responsive, "what a test saw", null, null, IntPtr.Zero, true), null,
                AddInStartupStamp.Evaluate(null, null, null, null, null, null), connectLockHeldElsewhere: false, connectLockAbandoned: false, connect: null),
        };
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        Task tool = Task.Run(() => service.MailboxToRepair(TestFolders.StoreId("Work")));
        await Task.Delay(1_000);

        Stopwatch took = Stopwatch.StartNew();
        HealthOutcome health = await Task.Run(service.Health).WaitAsync(TimeSpan.FromSeconds(30));

        Assert.True(took.Elapsed < TimeSpan.FromSeconds(15), $"its limit is 5 s and it took {took.Elapsed.TotalSeconds:F1} s");
        Assert.False(tool.IsCompleted, "the tool should still wait for the mailboxes; without that this test proves nothing");
        Assert.Contains(nameof(IOutlookSession.GetStoreDetails), health.Outlook.Busy, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ARequestThatHangs_IsEndedAtItsOwnDeadline_AndTheOneBehindItGetsANewHost()
    {
        using ComHostSupervisor supervisor = Supervisor("hang:" + nameof(IOutlookSession.GetAccounts) + AnswersTheRest);

        Task<ComHostInvocationResult> hung = Ask(supervisor, nameof(IOutlookSession.GetAccounts), 4_000);
        Task<ComHostInvocationResult> behind = Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);

        ComHostTimeoutException timeout = await Assert.ThrowsAsync<ComHostTimeoutException>(() => hung);
        Assert.Equal(nameof(IOutlookSession.GetAccounts), timeout.Operation);
        Assert.Equal("InjectedProfile", (await behind).Result?.GetString());
        Assert.Equal(1, supervisor.RestartCount);
    }

    [Fact]
    public async Task AReadThatGetsItsTurnLate_GivesUpWithinItsBudget_AndLeavesTheHostRunning()
    {
        using ComHostSupervisor supervisor = Supervisor(ComHostFaultInjection.SessionAnswerKind + ":4000:*");
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        int? host = supervisor.ChildProcessId;

        // Its turn comes after 4 s of its 5, and it needs 4 more: it gives up at 5, and what it asked ends by itself.
        Task<ComHostInvocationResult> first = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);
        Stopwatch waited = Stopwatch.StartNew();
        _ = await Assert.ThrowsAsync<OutlookBusyException>(() => Ask(supervisor, nameof(IOutlookSession.GetProfileName), 5_000));
        Assert.True(waited.Elapsed < TimeSpan.FromSeconds(7.5), $"it may take 5 s, would have its answer at 8 and took {waited.Elapsed.TotalSeconds:F1} s");
        _ = await first;

        Assert.Equal("InjectedProfile", (await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample)).Result?.GetString());
        Assert.Equal(host, supervisor.ChildProcessId);
        Assert.Equal(0, supervisor.RestartCount);
    }

    [Fact]
    public async Task AChangeThatWaitedLongForItsTurn_IsNotEndedOnWhatIsLeftOfItsTime()
    {
        // update_draft with a new subject: a read and then the change, on one budget. The read's turn comes after 3 s of its 5,
        // and the change takes 4. Held to the 2 s that are left, it would be ended in the middle, over an Outlook with nothing
        // wrong.
        ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":3000:" + nameof(IOutlookSession.GetAccounts) + ";"
            + ComHostFaultInjection.SessionAnswerKind + ":4000:" + nameof(IOutlookSession.TryDiscardDraft) + AnswersTheRest);
        using RemoteComGateway gateway = new(supervisor);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        int? host = supervisor.ChildProcessId;

        Task<ComHostInvocationResult> front = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);
        Stopwatch took = Stopwatch.StartNew();
        gateway.Run(
            session =>
            {
                _ = session.GetProfileName();
                return session.TryDiscardDraft("draft", "store", out _);
            },
            budgetMilliseconds: 5_000);

        Assert.True(took.Elapsed > TimeSpan.FromSeconds(6), $"it ended after {took.Elapsed.TotalSeconds:F1} s, within its budget; this proves nothing");
        _ = await front;
        Assert.Equal(host, supervisor.ChildProcessId);
        Assert.Equal(0, supervisor.RestartCount);
    }

    [Fact]
    public async Task AChange_WaitsForItsTurnNoLongerThanItsBudget()
    {
        using ComHostSupervisor supervisor = Supervisor(
            "crash:" + nameof(IOutlookSession.TryDiscardDraft) + ";" + ComHostFaultInjection.SessionAnswerKind + ":5000:"
            + nameof(IOutlookSession.GetAccounts) + AnswersTheRest);
        Task<ComHostInvocationResult> front = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);
        _ = await Assert.ThrowsAsync<OutlookBusyException>(() => Ask(supervisor, nameof(IOutlookSession.TryDiscardDraft), 1_000));
        Assert.False(front.IsCompleted, "the request in front should still be running; without that this test proves nothing");
        _ = await front;
        Assert.Equal(0, supervisor.RestartCount);
    }

    [Fact]
    public async Task ARequestCancelledBeforeItsTurn_IsNeverSent()
    {
        // The host would crash on it, so the same host answering afterwards proves it never arrived.
        using ComHostSupervisor supervisor = Supervisor(
            "crash:" + nameof(IOutlookSession.TryCreateNewDraft) + ";" + ComHostFaultInjection.SessionAnswerKind + ":3000:"
            + nameof(IOutlookSession.GetAccounts) + AnswersTheRest);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        int? host = supervisor.ChildProcessId;

        Task<ComHostInvocationResult> first = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);
        using CancellationTokenSource gaveUp = new(500);
        _ = await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => Ask(supervisor, nameof(IOutlookSession.TryCreateNewDraft), Ample, gaveUp.Token));
        Assert.False(first.IsCompleted, "the request in front should still be running; without that this test proves nothing");
        _ = await first;

        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        Assert.Equal(host, supervisor.ChildProcessId);
    }

    [Fact]
    public async Task ARequestCancelledWhileTheHostStarts_IsNeverSent_AndTheNextOneFindsTheHostReady()
    {
        // A start that somebody gave up on has not failed, so the repeat of the call must not be told that it has.
        using ComHostSupervisor supervisor = Supervisor("crash:" + nameof(IOutlookSession.TryCreateNewDraft) + AnswersTheRest);
        using CancellationTokenSource gaveUp = new();
        Task<ComHostInvocationResult> first = Ask(supervisor, nameof(IOutlookSession.TryCreateNewDraft), Ample, gaveUp.Token);
        Assert.Equal(ComHostState.Starting, supervisor.State);
        await gaveUp.CancelAsync();
        _ = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => first);

        Assert.Null(supervisor.LastFailureMessage);
        int? host = supervisor.ChildProcessId;
        Assert.NotNull(host);
        Assert.Equal("InjectedProfile", (await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample)).Result?.GetString());
        Assert.Equal(host, supervisor.ChildProcessId);
        Assert.Equal(0, supervisor.RestartCount);
    }

    /// <summary>
    /// A draft whose app gave up while Outlook was making it is still this server's: registered, so that discard_draft can
    /// reach it, and in the audit log. Otherwise it would stand in Drafts with nobody knowing of it.
    /// </summary>
    [Theory]
    [InlineData("new_draft", nameof(IOutlookSession.TryCreateNewDraft))]
    [InlineData("reply_draft", nameof(IOutlookSession.TryCreateDerivedDraft))]
    [InlineData("forward_draft", nameof(IOutlookSession.TryCreateDerivedDraft))]
    public async Task ADraftTheAppGaveUpOn_IsStillRegisteredAndLogged(string tool, string operation)
    {
        using HeldAnswer held = new();
        ComHostSupervisor supervisor = Supervisor(held.To(operation) + AnswersTheRest);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        using MailService service = new(new RemoteComGateway(supervisor));
        string source = new('A', 96);
        int before = DraftLines(tool);

        using CancellationTokenSource gaveUp = new();
        Task<CallToolResult> call = OutlookTools.GuardAsync(gaveUp.Token, () => tool switch
        {
            "new_draft" => service.NewDraft("me@example.com", to: "you@example.com", cc: null, bcc: null, subject: "A subject", body: "A body"),
            "reply_draft" => service.ReplyDraft(source, "A body"),
            _ => service.ForwardDraft(source, "A body", "you@example.com"),
        });
        held.AwaitAsked();
        gaveUp.Cancel();
        Assert.Equal(before, DraftLines(tool));
        held.Answer();
        _ = await call;

        Assert.Equal(before + 1, DraftLines(tool));

        // A draft of another server would be refused for that reason. This one is asked of the stand-in, which has none.
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(
            () => service.DiscardDraft(ComHostFaultInjection.AnsweredDraftEntryId));
        Assert.NotEqual("not_created_by_this_server", refusal.Reason);
    }

    /// <summary>And the same call again gets that draft, instead of making a second one.</summary>
    [Fact]
    public async Task TheSameCallAfterTheAppGaveUp_GetsTheDraftThatWasMade()
    {
        using HeldAnswer held = new();
        ComHostSupervisor supervisor = Supervisor(held.To(nameof(IOutlookSession.TryCreateNewDraft)) + AnswersTheRest);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        using MailService service = new(new RemoteComGateway(supervisor));
        RunningCalls calls = new(TimeSpan.FromSeconds(45), RunningCalls.KeptFor, TimeProvider.System);
        int made = 0;
        int before = DraftLines("new_draft");
        ValueTask<CallToolResult> NewDraft(CancellationToken cancellationToken) => calls.AnswerAsync(
            "new_draft",
            null,
            async stop => await OutlookTools.GuardAsync(stop, () =>
            {
                Interlocked.Increment(ref made);
                return service.NewDraft("me@example.com", to: "you@example.com", cc: null, bcc: null, subject: "A subject", body: "A body");
            }),
            cancellationToken);

        using CancellationTokenSource gaveUp = new();
        Task<CallToolResult> first = NewDraft(gaveUp.Token).AsTask();
        held.AwaitAsked();
        gaveUp.Cancel();
        _ = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => first);

        ValueTask<CallToolResult> repeat = NewDraft(CancellationToken.None);
        held.Answer();
        CallToolResult repeated = await repeat;
        Assert.NotEqual(true, repeated.IsError);
        string answer = Assert.IsType<TextContentBlock>(Assert.Single(repeated.Content)).Text;
        Assert.Contains(ComHostFaultInjection.AnsweredDraftEntryId, answer, StringComparison.Ordinal);
        Assert.Contains("earlierCall", answer, StringComparison.Ordinal);
        Assert.Equal(1, made);
        Assert.Equal(before + 1, DraftLines("new_draft"));
    }

    /// <summary>A chat that closes while Outlook makes a draft: the draft is registered and logged first.</summary>
    [Fact]
    public async Task ADraftAtWorkWhenTheServerEnds_IsStillLogged()
    {
        using HeldAnswer held = new();
        ComHostSupervisor supervisor = Supervisor(held.To(nameof(IOutlookSession.TryCreateNewDraft)) + AnswersTheRest);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        MailService service = new(new RemoteComGateway(supervisor));
        RunningCalls calls = new(TimeSpan.FromSeconds(1), RunningCalls.KeptFor, TimeProvider.System);
        int before = DraftLines("new_draft");
        CallToolResult answer = await calls.AnswerAsync(
            "new_draft",
            null,
            async stop => await OutlookTools.GuardAsync(
                stop,
                () => service.NewDraft("me@example.com", to: "you@example.com", cc: null, bcc: null, subject: "A subject", body: "A body")),
            CancellationToken.None);
        Assert.Contains("still_running", Assert.IsType<TextContentBlock>(Assert.Single(answer.Content)).Text, StringComparison.Ordinal);
        Assert.Equal(before, DraftLines("new_draft"));

        held.AwaitAsked();
        Task end = calls.EndAsync(TimeSpan.FromSeconds(30));
        held.Answer();
        await end;
        service.Dispose();
        Assert.Equal(before + 1, DraftLines("new_draft"));
    }

    // ------------------------------------------------------------------ what comes by itself is waited for

    /// <summary>A call waits for an Outlook that is starting, so that the AI does not have to make it again.</summary>
    [Theory]
    [InlineData(OutlookLivenessState.NotRunning)]
    [InlineData(OutlookLivenessState.Starting)]
    public async Task ACall_WaitsForAnOutlookThatIsStarting_AndIsAnswered(OutlookLivenessState before)
    {
        ComHostSupervisor supervisor = Supervisor(ComHostFaultInjection.SessionAnswerKind + ":0:*", before);
        using RemoteComGateway gateway = new(supervisor);

        Task<string> call = Task.Run(() => gateway.Run(session => session.GetProfileName()));
        await Task.Delay(TimeSpan.FromSeconds(3));
        Assert.False(call.IsCompleted, "Outlook is not up yet, so the call should still wait");

        supervisor.ForcedLiveness = OutlookLivenessState.Responsive;
        Assert.Equal("InjectedProfile", await call);
    }

    [Fact]
    public void ACallThatHasToAnswerWithinItsLimit_IsToldThatOutlookStarts()
    {
        // As outlook_health, which has 5 s and says in its report that Outlook starts.
        ComHostSupervisor supervisor = Supervisor(ComHostFaultInjection.SessionAnswerKind + ":0:*", OutlookLivenessState.Starting);
        using RemoteComGateway gateway = new(supervisor);
        Stopwatch waited = Stopwatch.StartNew();
        _ = Assert.Throws<ComHostStartingException>(() => gateway.Run(session => session.GetProfileName(), 5_000));
        Assert.True(waited.Elapsed < TimeSpan.FromSeconds(5), $"it may take 5 s and waited {waited.Elapsed.TotalSeconds:F1} s for the start");
    }

    [Fact]
    public async Task AnOutlookThatDoesNotStart_IsSaid_WithTheReason()
    {
        // "Is being started" would be said for as long as anybody asks.
        ComHostSupervisor supervisor = Supervisor(
            "throw:" + nameof(IOutlookSession.GetProfileName) + AnswersTheRest, OutlookLivenessState.NotRunning);
        using RemoteComGateway gateway = new(supervisor);
        CallToolResult result = await OutlookTools.GuardAsync(CancellationToken.None, () => gateway.Run(session => session.GetAccounts()));

        Assert.Equal(true, result.IsError);
        string answer = Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;
        Assert.Contains("\"type\":\"OutlookUnavailable\"", answer, StringComparison.Ordinal);
        Assert.Contains("could not: Injected COM failure", answer, StringComparison.Ordinal);
        Assert.Contains(OutlookNextSteps.StartIt, answer, StringComparison.Ordinal);
        Assert.Contains("\"outcome\":\"" + MutationOutcome.Unchanged + "\"", answer, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ACallThatIsCancelledWhileOutlookStarts_WaitsNoLonger()
    {
        ComHostSupervisor supervisor = Supervisor(ComHostFaultInjection.SessionAnswerKind + ":0:*", OutlookLivenessState.Starting);
        using RemoteComGateway gateway = new(supervisor);
        using CancellationTokenSource gaveUp = new(1_500);
        _ = await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => OutlookTools.GuardAsync(gaveUp.Token, () => gateway.Run(session => session.GetProfileName())));
    }

    [Fact]
    public async Task ACall_WaitsForItsTurn_LongerThanItMayTakeItself()
    {
        // The one in front takes 8 s, and this one may take 5 once it has its turn. The time it waits for that does not count.
        ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":8000:" + nameof(IOutlookSession.GetAccounts) + AnswersTheRest);
        using RemoteComGateway gateway = new(supervisor);
        Task<ComHostInvocationResult> front = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);

        Assert.Equal("InjectedProfile", await Task.Run(() => gateway.Run(session => session.GetProfileName(), 5_000, allowConnectFloor: true)));
        Assert.True(front.IsCompleted, "the call in front should have been answered first; without that this test proves nothing");
        _ = await front;
        Assert.Equal(0, supervisor.RestartCount);
    }

    private static int DraftLines(string tool) =>
        AuditLines.Of(ComHostFaultInjection.AnsweredDraftEntryId).Count(line => line.Contains(" op=" + tool + " ", StringComparison.Ordinal));
}
