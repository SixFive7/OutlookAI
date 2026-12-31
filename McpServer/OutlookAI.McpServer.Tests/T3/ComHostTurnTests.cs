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
/// THE DEFECT THIS PINS. Requests used to be sent at once and wait in the pipe with their deadlines
/// running. A short one, sent behind a long one, came to its deadline while the long one was still being
/// served, and at a deadline the host is ended: outlook_health's 5 s probe could end a move or a draft in
/// the middle.
/// </para>
/// <para>
/// No Outlook is involved. The real host process is started, and an injected stand-in answers in the
/// session's place (<see cref="ComHostFaultInjection"/>), for every operation these tests send.
/// </para>
/// </summary>
public sealed class ComHostTurnTests
{
    private const string AnswersTheRest = ";" + ComHostFaultInjection.SessionAnswerKind + ":0:*";
    private const int Ample = 60_000;

    private static ComHostSupervisor Supervisor(string faults, OutlookLivenessState outlook = OutlookLivenessState.Responsive)
    {
        return new ComHostSupervisor(
            allowStartingOutlook: true,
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

    /// <summary>An Outlook that is on its way out has no window any more either, and counts as starting.</summary>
    [Theory]
    [InlineData(OutlookLivenessState.NotRunning)]
    [InlineData(OutlookLivenessState.Starting)]
    public async Task AStepOfALookAtAFolder_WithNoOutlookToAsk_StartsNone(OutlookLivenessState outlook)
    {
        // It goes on beside the tools for a minute or more, and the user can close Outlook in that time.
        using ComHostSupervisor supervisor = new(
            allowStartingOutlook: true,
            new Dictionary<string, string>(StringComparer.Ordinal) { [ComHostFaultInjection.Variable] = ComHostFaultInjection.SessionAnswerKind + ":0:*" },
            outlook);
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
        using ComHostSupervisor supervisor = new(
            allowStartingOutlook: true,
            new Dictionary<string, string>(StringComparer.Ordinal) { [ComHostFaultInjection.Variable] = "throw:" + nameof(IOutlookSession.GetProfileName) },
            OutlookLivenessState.NotRunning);
        await Assert.ThrowsAsync<ComHostStartingException>(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample));

        // The start goes on in the background, and a new one is made 20 s after this one at the earliest.
        Stopwatch waited = Stopwatch.StartNew();
        Exception? told;
        do
        {
            await Task.Delay(100);
            told = await Record.ExceptionAsync(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample));
        }
        while (told is ComHostStartingException && waited.Elapsed < TimeSpan.FromSeconds(15));

        OutlookUnavailableException failed = Assert.IsType<OutlookUnavailableException>(told);
        Assert.Contains("Injected COM failure", failed.Message, StringComparison.Ordinal);
        Assert.Equal((OutlookNextSteps.StartIt, null), (failed.NextStep, failed.RetryAfterSeconds));
    }

    [Fact]
    public async Task WhileAnEarlierRequestHasOutlook_TheLivenessProbeSaysNeitherYesNorNo()
    {
        // "Not connected" was the answer here, over an Outlook that was at work for this very server.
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
    /// The same Outlook, whose windows answer and whose mailboxes do not come. A tool that waited for them held the lock on
    /// the list of mailboxes, which outlook_health needs too, so health stood behind it for minutes.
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
        using ComHostSupervisor supervisor = Supervisor(ComHostFaultInjection.SessionAnswerKind + ":3000:*");
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        int? host = supervisor.ChildProcessId;

        // Its turn comes after 3 s of its 5, and it needs 3 more: it leaves at 5, and what it asked ends by itself.
        Task<ComHostInvocationResult> first = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);
        Stopwatch waited = Stopwatch.StartNew();
        _ = await Assert.ThrowsAsync<OutlookBusyException>(() => Ask(supervisor, nameof(IOutlookSession.GetProfileName), 5_000));
        Assert.True(waited.Elapsed < TimeSpan.FromMilliseconds(5_900), $"it may take 5 s and took {waited.Elapsed.TotalSeconds:F1} s");
        _ = await first;

        Assert.Equal("InjectedProfile", (await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample)).Result?.GetString());
        Assert.Equal(host, supervisor.ChildProcessId);
        Assert.Equal(0, supervisor.RestartCount);
    }

    [Fact]
    public async Task AChangeThatWaitedLongForItsTurn_IsNotEndedOnWhatIsLeftOfItsTime()
    {
        // update_draft with a new subject: a read and then the change, on one budget. The read's turn comes after 3 s
        // of its 5, and the change takes 4: it was ended after 2, in the middle, over an Outlook with nothing wrong.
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
        // Until 2026-12-28 this was a start that had failed, and the repeat of the call was told so.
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
    /// A draft whose app gave up while Outlook was making it is still this server's: registered, so
    /// discard_draft can reach it, and in the audit log. Until 2026-12-28 the cancel ended the service's own
    /// wait, and the draft stood in Drafts with nobody knowing it.
    /// </summary>
    [Theory]
    [InlineData("new_draft", nameof(IOutlookSession.TryCreateNewDraft))]
    [InlineData("reply_draft", nameof(IOutlookSession.TryCreateDerivedDraft))]
    [InlineData("forward_draft", nameof(IOutlookSession.TryCreateDerivedDraft))]
    public async Task ADraftTheAppGaveUpOn_IsStillRegisteredAndLogged(string tool, string operation)
    {
        ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":4000:" + operation + AnswersTheRest);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName), Ample);
        using MailService service = new(new RemoteComGateway(supervisor));
        string source = new('A', 96);
        int before = DraftLines(tool);

        using CancellationTokenSource gaveUp = new(1_500);
        Stopwatch took = Stopwatch.StartNew();
        _ = await OutlookTools.GuardAsync(gaveUp.Token, () => tool switch
        {
            "new_draft" => service.NewDraft("me@example.com", to: "you@example.com", cc: null, bcc: null, subject: "A subject", body: "A body"),
            "reply_draft" => service.ReplyDraft(source, "A body"),
            _ => service.ForwardDraft(source, "A body", "you@example.com"),
        });
        Assert.True(took.Elapsed > TimeSpan.FromSeconds(3), "the draft was made before the app gave up; this proves nothing");

        Assert.Equal(before + 1, DraftLines(tool));

        // Not this server's draft would be refused by name; this one is asked of the stand-in, which has none.
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(
            () => service.DiscardDraft(ComHostFaultInjection.AnsweredDraftEntryId));
        Assert.NotEqual("not_created_by_this_server", refusal.Reason);
    }

    /// <summary>And the same call again gets that draft, instead of making a second one (question 265).</summary>
    [Fact]
    public async Task TheSameCallAfterTheAppGaveUp_GetsTheDraftThatWasMade()
    {
        ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":4000:" + nameof(IOutlookSession.TryCreateNewDraft) + AnswersTheRest);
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

        using CancellationTokenSource gaveUp = new(1_500);
        _ = await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => await NewDraft(gaveUp.Token));

        CallToolResult repeated = await NewDraft(CancellationToken.None);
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
        ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":5000:" + nameof(IOutlookSession.TryCreateNewDraft) + AnswersTheRest);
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

        await calls.EndAsync(TimeSpan.FromSeconds(30));
        service.Dispose();
        Assert.Equal(before + 1, DraftLines("new_draft"));
    }

    // ------------------------------------------------------------------ what comes by itself is waited for (question 267)

    /// <summary>
    /// Until 2026-12-28 a tool answered "Outlook is starting up, retry in about 25 seconds", also of an Outlook that was
    /// up a moment later, and the agent had to make the call again.
    /// </summary>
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
        // outlook_health, which says so in its report.
        ComHostSupervisor supervisor = Supervisor(ComHostFaultInjection.SessionAnswerKind + ":0:*", OutlookLivenessState.Starting);
        using RemoteComGateway gateway = new(supervisor);
        Stopwatch waited = Stopwatch.StartNew();
        _ = Assert.Throws<ComHostStartingException>(() => gateway.Run(session => session.GetProfileName(), 5_000));
        Assert.True(waited.Elapsed < TimeSpan.FromSeconds(4), $"it may take 5 s and waited {waited.Elapsed.TotalSeconds:F1} s for the start");
    }

    [Fact]
    public async Task AnOutlookThatDoesNotStart_IsSaid_WithTheReason()
    {
        // "Is being started" was the answer for as long as anybody asked.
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
        // The one in front takes 8 s, and this one may take 5 once it is asked. It was told to come back later.
        ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":8000:" + nameof(IOutlookSession.GetAccounts) + AnswersTheRest);
        using RemoteComGateway gateway = new(supervisor);
        Task<ComHostInvocationResult> front = Ask(supervisor, nameof(IOutlookSession.GetAccounts), Ample);

        Assert.Equal("InjectedProfile", await Task.Run(() => gateway.Run(session => session.GetProfileName())));
        Assert.True(front.IsCompleted, "the call in front should have been answered first; without that this test proves nothing");
        _ = await front;
        Assert.Equal(0, supervisor.RestartCount);
    }

    private static int DraftLines(string tool)
    {
        string log = Path.Combine(AuditIsolation.ThrowawayDirectory, "audit.log");
        return File.Exists(log)
            ? File.ReadAllLines(log).Count(line => line.Contains(" op=" + tool + " ", StringComparison.Ordinal)
                && line.Contains(ComHostFaultInjection.AnsweredDraftEntryId, StringComparison.Ordinal))
            : 0;
    }
}
