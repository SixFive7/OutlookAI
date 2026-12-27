using System.Diagnostics;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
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

    private static ComHostSupervisor Supervisor(string faults)
    {
        return new ComHostSupervisor(
            allowStartingOutlook: true,
            new Dictionary<string, string>(StringComparer.Ordinal) { [ComHostFaultInjection.Variable] = faults },
            OutlookLivenessState.Responsive);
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
}
