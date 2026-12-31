// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// What becomes of the helper process that drives Outlook when it has to let go of Outlook, and when it ends by itself.
/// <para>
/// No Outlook is involved. The real helper is started and an injected stand-in answers in the session's place
/// (<see cref="ComHostFaultInjection"/>); what the server sees of Outlook is handed to it.
/// </para>
/// </summary>
public sealed class ComHostEndTests
{
    private const string Answers = ComHostFaultInjection.SessionAnswerKind + ":0:*";
    private const int Ample = 60_000;

    private static ComHostSupervisor Supervisor(string faults, Func<OutlookStartObservation>? look = null)
    {
        return new ComHostSupervisor(
            allowStartingOutlook: true,
            new Dictionary<string, string>(StringComparer.Ordinal) { [ComHostFaultInjection.Variable] = faults },
            look == null ? OutlookLivenessState.Responsive : null,
            setupIsRunning: () => false,
            look);
    }

    private static Task<ComHostInvocationResult> Ask(ComHostSupervisor supervisor, string operation, int budgetMilliseconds = Ample)
    {
        return supervisor.InvokeAsync(
            operation, null, ComOperationClasses.ClassOf(operation), budgetMilliseconds, allowConnectFloor: false, CancellationToken.None);
    }

    /// <summary>An Outlook that has run for an hour, with its windows or without them.</summary>
    private static OutlookStartObservation Look(bool withWindows, long closingMilliseconds = 0)
    {
        DateTime now = DateTime.UtcNow;
        const int processId = 4_000_001; // No process has it: ids are multiples of four.
        OutlookLivenessSnapshot windows = new(
            withWindows ? OutlookLivenessState.Responsive : OutlookLivenessState.Starting, "what a test saw", processId, 1, IntPtr.Zero, false);
        return new OutlookStartObservation(
            now, windows, now.AddHours(-1), AddInStartupStamp.Evaluate(processId, now.AddHours(-1), null, null, null, null),
            connectLockHeldElsewhere: false, connectLockAbandoned: false, connect: null,
            new OutlookProcessNote(processId, now.AddHours(-1), now, null))
        {
            Seen = new OutlookSeenFor(1_000_000, withWindows ? null : closingMilliseconds, null),
        };
    }

    private static async Task Until(Func<bool> itIsSo)
    {
        using CancellationTokenSource tooLong = new(TimeSpan.FromSeconds(30));
        while (!itIsSo())
        {
            await Task.Delay(50, tooLong.Token);
        }
    }

    /// <summary>
    /// An Outlook that another program told to quit does not end before the last one that uses it has let go. The helper did
    /// not, and every call waited for that Outlook as if it only took a moment.
    /// </summary>
    [Fact]
    public async Task AnOutlookThatCloses_IsLetGoOf_AndTheNextCallFindsAnotherHelper()
    {
        OutlookStartObservation outlook = Look(withWindows: true);
        using ComHostSupervisor supervisor = Supervisor(Answers, () => outlook);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        int? held = supervisor.ChildProcessId;
        Assert.NotNull(held);

        outlook = Look(withWindows: false);
        _ = await Assert.ThrowsAsync<ComHostStartingException>(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts)));
        await Until(() => supervisor.ChildProcessId == null);

        // It was told to go, so nothing failed, and none is started for an Outlook on its way out.
        _ = await Assert.ThrowsAsync<ComHostStartingException>(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts)));
        Assert.Null(supervisor.ChildProcessId);
        Assert.Equal((ComHostState.None, 0, null), (supervisor.State, supervisor.RestartCount, supervisor.LastFailureMessage));

        outlook = Look(withWindows: true);
        Assert.Equal("InjectedProfile", (await Ask(supervisor, nameof(IOutlookSession.GetProfileName))).Result?.GetString());
        Assert.NotEqual(held, supervisor.ChildProcessId);
    }

    /// <summary>The request that has the helper is not cut off: Outlook closes, and what it is at work on ends by itself.</summary>
    [Fact]
    public async Task AnOutlookThatCloses_IsLetGoOf_OnlyWhenNoRequestIsWithIt()
    {
        OutlookStartObservation outlook = Look(withWindows: true);
        using ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionAnswerKind + ":4000:" + nameof(IOutlookSession.GetAccounts) + ";" + Answers, () => outlook);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));

        Task<ComHostInvocationResult> atWork = Ask(supervisor, nameof(IOutlookSession.GetAccounts));
        outlook = Look(withWindows: false);
        _ = await Assert.ThrowsAsync<ComHostStartingException>(() => Ask(supervisor, nameof(IOutlookSession.GetProfileName)));
        Assert.False(atWork.IsCompleted, "the first request should still be at work; without that this test proves nothing");
        Assert.NotNull((await atWork).Result);

        _ = await Assert.ThrowsAsync<ComHostStartingException>(() => Ask(supervisor, nameof(IOutlookSession.GetProfileName)));
        await Until(() => supervisor.ChildProcessId == null);
    }

    [Fact]
    public async Task AnOutlookThatClosedAndDoesNotEnd_IsReportedWithItsProcess_ToACallThatWaitsForIt()
    {
        OutlookStartObservation outlook = Look(withWindows: false);
        using RemoteComGateway gateway = new(Supervisor(Answers, () => outlook));
        Task<string> call = Task.Run(() => gateway.Run(session => session.GetProfileName()));
        await Task.Delay(TimeSpan.FromSeconds(2));
        Assert.False(call.IsCompleted, "a moment ago it closed, so the call should still wait");

        outlook = Look(withWindows: false, closingMilliseconds: OutlookStartPolicy.StartingLimitMilliseconds);
        OutlookNotRespondingException stuck = await Assert.ThrowsAsync<OutlookNotRespondingException>(() => call);
        Assert.Equal(outlook.Windows.ProcessId, stuck.ProcessId);
        Assert.Contains("PID 4000001", stuck.Message, StringComparison.Ordinal);
        Assert.StartsWith("Outlook was closed and has not ended", stuck.Message, StringComparison.Ordinal);
    }

    /// <summary>A connection that gave up on Outlook holds objects of it that only the end of its process lets go of.</summary>
    [Fact]
    public async Task AHelperThatGaveUpOnOutlook_EndsAfterItsAnswer()
    {
        using ComHostSupervisor supervisor = Supervisor(
            ComHostFaultInjection.SessionThrowKind + ":stuck:" + nameof(IOutlookSession.GetAccounts) + ";" + Answers);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        int? held = supervisor.ChildProcessId;

        OutlookNotRespondingException stuck = await Assert.ThrowsAsync<OutlookNotRespondingException>(
            () => Ask(supervisor, nameof(IOutlookSession.GetAccounts)));
        Assert.Equal(ComHostFaultInjection.SessionStuckMessage, stuck.Message);

        // The request behind it waits for that end, so it is never sent to the one that goes.
        Assert.Equal("InjectedProfile", (await Ask(supervisor, nameof(IOutlookSession.GetProfileName))).Result?.GetString());
        Assert.NotEqual(held, supervisor.ChildProcessId);
        Assert.Equal((0, null), (supervisor.RestartCount, supervisor.LastFailureMessage));
    }

    /// <summary>
    /// A crash left nothing in outlook_health and nothing in the start log, and the request it broke off was told the failure
    /// before it, however long ago that was.
    /// </summary>
    [Fact]
    public async Task AHelperThatCrashes_IsCountedAndLogged_AndItsRequestIsToldThat()
    {
        using ComHostSupervisor supervisor = Supervisor(
            "hang:" + nameof(IOutlookSession.CountStores) + ";crash:" + nameof(IOutlookSession.GetAccounts) + ";" + Answers);
        _ = await Assert.ThrowsAsync<ComHostTimeoutException>(() => Ask(supervisor, nameof(IOutlookSession.CountStores), 2_000));
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        int? crashes = supervisor.ChildProcessId;
        Assert.Equal(1, supervisor.RestartCount);

        ComHostUnavailableException told = await Assert.ThrowsAsync<ComHostUnavailableException>(
            () => Ask(supervisor, nameof(IOutlookSession.GetAccounts)));

        const string what = "It ended by itself while 'GetAccounts' ran, with exit code 0x80131623."; // COR_E_FAILFAST
        Assert.Contains(what, told.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(nameof(IOutlookSession.CountStores), told.Message, StringComparison.Ordinal);
        Assert.Equal((2, what), (supervisor.RestartCount, supervisor.LastFailureMessage));
        Assert.Contains(
            File.ReadAllLines(OutlookStartLog.EffectivePath),
            line => line.Contains(" host.ended ", StringComparison.Ordinal)
                && line.Contains("operation=GetAccounts", StringComparison.Ordinal)
                && line.Contains("exitCode=0x80131623", StringComparison.Ordinal)
                && line.Contains("comHost=" + crashes, StringComparison.Ordinal));

        Assert.Equal("InjectedProfile", (await Ask(supervisor, nameof(IOutlookSession.GetProfileName))).Result?.GetString());
    }

    [Fact]
    public async Task AHelperThatIsGone_IsSaid_SoThatNothingItReadIsTakenForTheNextOutlook()
    {
        using ComHostSupervisor supervisor = Supervisor("crash:" + nameof(IOutlookSession.GetAccounts) + ";" + Answers);
        int said = 0;
        supervisor.OutlookGone += () => Interlocked.Increment(ref said);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        Assert.Equal(0, said);
        _ = await Assert.ThrowsAsync<ComHostUnavailableException>(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts)));
        await Until(() => Volatile.Read(ref said) == 1);
    }
}
