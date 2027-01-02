// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.IO.Pipes;
using ModelContextProtocol.Protocol;
using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Protocol;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tools;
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
    /// An Outlook that was told to quit does not end before the last program that uses it has let go. So the helper lets go:
    /// otherwise it keeps that Outlook there, and every call waits for an end that never comes.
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

    /// <summary>
    /// Nobody asked anything in the two minutes after Outlook was closed, so the first look finds one that should have ended
    /// long ago. What may keep it there is this helper, so it lets go then too; the caller is told what it sees.
    /// </summary>
    [Fact]
    public async Task AnOutlookThatClosedLongAgo_IsLetGoOfAsWell()
    {
        OutlookStartObservation outlook = Look(withWindows: true);
        using ComHostSupervisor supervisor = Supervisor(Answers, () => outlook);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        Assert.NotNull(supervisor.ChildProcessId);

        outlook = Look(withWindows: false, closingMilliseconds: OutlookStartPolicy.StartingLimitMilliseconds);
        _ = await Assert.ThrowsAsync<OutlookNotRespondingException>(() => Ask(supervisor, nameof(IOutlookSession.GetAccounts)));
        await Until(() => supervisor.ChildProcessId == null);
        Assert.Equal(0, supervisor.RestartCount);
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
    /// A crash has to show in outlook_health and in the start log, and the request it broke off is told of that crash, not of
    /// an earlier failure.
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

        // The request has its answer first, and the line follows.
        await Until(() => AuditLines.Read(OutlookStartLog.EffectivePath).Any(
            line => line.Contains(" host.ended ", StringComparison.Ordinal)
                && line.Contains("operation=GetAccounts", StringComparison.Ordinal)
                && line.Contains("exitCode=0x80131623", StringComparison.Ordinal)
                && line.Contains("comHost=" + crashes, StringComparison.Ordinal)));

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

    /// <summary>
    /// The deadline fires and the answer was there first, so the request is over. Ending the helper then would end the next
    /// request, which has its turn by now.
    /// </summary>
    [Fact]
    public async Task AnAnswerAtTheLastMoment_Counts_AndTheHelperLivesOn()
    {
        using ComHostSupervisor supervisor = Supervisor(Answers);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        int? helper = supervisor.ChildProcessId;
        using PendingRequest answered = new(nameof(IOutlookSession.GetAccounts), 1_000, supervisor.CurrentGeneration(), countsTowardUnresponsive: true);
        answered.Answer(new ComHostResponse { Ok = true });

        supervisor.DeadlinePassed(answered);

        Assert.Equal((helper, 0, 0), (supervisor.ChildProcessId, supervisor.RestartCount, supervisor.ConsecutiveTimeouts));
    }

    /// <summary>
    /// What a helper that ended leaves to be counted is counted a moment later, and by then the next one may be starting. That
    /// one is not taken for broken.
    /// </summary>
    [Fact]
    public async Task TheEndOfAnEarlierHelper_LeavesTheNextOneReady()
    {
        using ComHostSupervisor supervisor = Supervisor(Answers);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));

        supervisor.BeginReplacement(supervisor.CurrentGeneration() - 1, "the one before it ended");
        Assert.Equal((ComHostState.Ready, 1, "the one before it ended"), (supervisor.State, supervisor.RestartCount, supervisor.LastFailureMessage));

        supervisor.BeginReplacement(supervisor.CurrentGeneration(), "it ended");
        Assert.Equal((ComHostState.Faulted, 2), (supervisor.State, supervisor.RestartCount));
    }

    /// <summary>
    /// A helper says "ready", and is ended before that was read. It is the word of that helper: taken for the next one's, it
    /// would have a request sent to a helper that has not connected.
    /// </summary>
    [Fact]
    public async Task TheReadyOfAnEarlierHelper_IsNotTakenForTheNextOnes()
    {
        using ComHostSupervisor supervisor = Supervisor(Answers);
        byte[] frame = ComHostProtocol.EncodeFrame(new ComHostResponse { Id = 0, Event = ComHostEvents.Ready, Ok = true });
        TaskCompletionSource<bool> itsOwn = new(TaskCreationOptions.RunContinuationsAsynchronously);
        Task<ComHostInvocationResult> next = Ask(supervisor, nameof(IOutlookSession.GetProfileName));

        await supervisor.ReadLoopAsync(new MemoryStream(frame), supervisor.CurrentGeneration() - 1, itsOwn, CancellationToken.None);

        Assert.True(itsOwn.Task.IsCompletedSuccessfully);
        Assert.Equal("InjectedProfile", (await next).Result?.GetString());
        Assert.Equal(0, supervisor.RestartCount);
    }

    /// <summary>A draft can be made larger than what goes over the pipe. It never left, so it cannot have taken effect.</summary>
    [Fact]
    public async Task ARequestThatIsTooLarge_IsSaidToBe_AndThatNothingWasSent()
    {
        using ComHostSupervisor supervisor = Supervisor("crash:" + nameof(IOutlookSession.TryDiscardDraft) + ";" + Answers);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        int? helper = supervisor.ChildProcessId;
        Dictionary<string, object?> arguments = new(StringComparer.Ordinal) { ["entryIdHex"] = new string('A', ComHostProtocol.MaxFrameBytes) };

        ArgumentException told = await Assert.ThrowsAsync<ArgumentException>(() => supervisor.InvokeAsync(
            nameof(IOutlookSession.TryDiscardDraft), arguments, ComHostOperationClass.Operation, Ample, allowConnectFloor: false, CancellationToken.None));
        Assert.Contains("64 MB", told.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was sent", told.Message, StringComparison.Ordinal);

        // So does the answer of a tool, which goes by what was sent. A change that the same call sent before it is not forgotten.
        RemoteComGateway gateway = new(supervisor);
        string tooLong = (string)arguments["entryIdHex"]!;
        foreach ((bool changedBefore, string outcome) in new[] { (false, MutationOutcome.Unchanged), (true, MutationOutcome.Unknown) })
        {
            CallToolResult answer = await OutlookTools.GuardAsync(CancellationToken.None, () => gateway.Run(session =>
            {
                _ = changedBefore ? session.TryMoveItemToFolder("AA", null, "BB", out _) : null;
                return session.TryDiscardDraft(tooLong, null, out _);
            }));
            System.Text.Json.JsonElement error = answer.StructuredContent!.Value.GetProperty("error");
            Assert.Equal(("InvalidArgument", outcome), (error.GetProperty("type").GetString(), error.GetProperty("outcome").GetString()));
        }

        _ = await Ask(supervisor, nameof(IOutlookSession.GetProfileName));
        Assert.Equal((helper, 0), (supervisor.ChildProcessId, supervisor.RestartCount));
    }

    /// <summary>The chat closes while its helper starts: that helper ends too, and not only when the whole server does.</summary>
    [Fact]
    public async Task AServerThatEndsWhileItsHelperStarts_LeavesNoHelper()
    {
        ComHostSupervisor? supervisor = null;
        EnvironmentOfTheHelper readAtItsStart = new(() => supervisor!.Dispose()) { [ComHostFaultInjection.Variable] = Answers };
        supervisor = new ComHostSupervisor(readAtItsStart, OutlookLivenessState.Responsive);

        _ = await Assert.ThrowsAsync<ObjectDisposedException>(() => Ask(supervisor, nameof(IOutlookSession.GetProfileName)));
        Assert.Null(supervisor.ChildProcessId);
    }

    /// <summary>
    /// Windows ends the helper with its server by a job object. Where none could be made the helper watches its server, and a
    /// call that hangs must not keep it there, with what it holds of Outlook.
    /// </summary>
    [Fact]
    public async Task AHelperThatHangs_EndsWhenItsServerIsGone()
    {
        using Process server = Process.Start(
            new ProcessStartInfo("ping.exe", "-n 120 127.0.0.1") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true })!;
        string pipeName = ComHostProtocol.NewPipeName();
        using NamedPipeServerStream pipe = ComHostProtocol.ListenOn(pipeName);
        ProcessStartInfo start = new(Path.Combine(AppContext.BaseDirectory, "OutlookAI.ComHost.exe")) { UseShellExecute = false, CreateNoWindow = true };
        foreach (KeyValuePair<string, string> variable in ComHostSupervisor.OwnRuntimeVariables())
        {
            start.Environment[variable.Key] = variable.Value;
        }

        start.Environment[ComHostProtocol.PipeNameVariable] = pipeName;
        start.Environment[ComHostProtocol.ParentPidVariable] = server.Id.ToString(CultureInfo.InvariantCulture);
        start.Environment[ComHostFaultInjection.Variable] = "hang:*";
        using Process helper = Process.Start(start)!;
        try
        {
            using CancellationTokenSource tooLong = new(TimeSpan.FromSeconds(60));
            await pipe.WaitForConnectionAsync(tooLong.Token);
            Assert.Equal(ComHostEvents.Ready, (await ComHostProtocol.ReadFrameAsync<ComHostResponse>(pipe, tooLong.Token))?.Event);
            await pipe.WriteAsync(ComHostProtocol.EncodeFrame(new ComHostRequest { Id = 1, Operation = nameof(IOutlookSession.GetProfileName) }), tooLong.Token);
            await Task.Delay(1_000, tooLong.Token);
            Assert.False(helper.HasExited, "it should hang in the call; without that this test proves nothing");

            server.Kill();
            await helper.WaitForExitAsync(tooLong.Token);
        }
        finally
        {
            foreach (Process left in new[] { server, helper })
            {
                if (!left.HasExited)
                {
                    left.Kill();
                }
            }
        }
    }

    /// <summary>Variables for the helper that say when they are read, which is right before it is started.</summary>
    private sealed class EnvironmentOfTheHelper(Action read) : Dictionary<string, string>(StringComparer.Ordinal), IEnumerable<KeyValuePair<string, string>>
    {
        IEnumerator<KeyValuePair<string, string>> IEnumerable<KeyValuePair<string, string>>.GetEnumerator()
        {
            read();
            return GetEnumerator();
        }
    }
}
