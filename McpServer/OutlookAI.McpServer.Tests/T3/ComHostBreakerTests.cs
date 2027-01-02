// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// How a chat comes back to an Outlook that did not answer twice in a row. Calls are refused at once then, and at the end of
/// that pause Outlook is asked one cheap question.
/// <para>
/// No Outlook is involved: the real helper process is started, and an injected stand-in answers in the session's place
/// (<see cref="ComHostFaultInjection"/>). The two deadlines are counted by hand, in a past that puts the end of the pause at now.
/// </para>
/// </summary>
public sealed class ComHostBreakerTests
{
    private const string TheQuestion = nameof(IOutlookSession.GetProfileName);
    private const int Ample = 60_000;

    private static ComHostSupervisor Supervisor(int questionTakesMilliseconds)
    {
        string answers = ComHostFaultInjection.SessionAnswerKind + ":" + questionTakesMilliseconds + ":" + TheQuestion + ";"
            + ComHostFaultInjection.SessionAnswerKind + ":0:*";
        return new ComHostSupervisor(
            new Dictionary<string, string>(StringComparer.Ordinal) { [ComHostFaultInjection.Variable] = answers },
            OutlookLivenessState.Responsive);
    }

    private static void TwoDeadlinesPassed(ComHostSupervisor supervisor)
    {
        long longAgo = Stopwatch.GetTimestamp() - ((ComHostPolicy.UnresponsiveCooldownMilliseconds / 1000) * Stopwatch.Frequency);
        supervisor.CountTimeout(longAgo);
        supervisor.CountTimeout(longAgo);
        Assert.True(supervisor.IsUnresponsive);
    }

    private static Task<ComHostInvocationResult> Ask(ComHostSupervisor supervisor, string operation)
    {
        return supervisor.InvokeAsync(
            operation, null, ComOperationClasses.ClassOf(operation), Ample, allowConnectFloor: false, CancellationToken.None);
    }

    /// <summary>
    /// The deadlines ended the helper, so the question goes to a new one, which has to connect to Outlook first. That may take
    /// longer than a caller waits for the question.
    /// </summary>
    [Fact]
    public async Task AHelperThatTakesLongToConnect_IsNotEndedForIt_AndTheChatIsServedAgain()
    {
        using ComHostSupervisor supervisor = Supervisor(questionTakesMilliseconds: 7_000);
        TwoDeadlinesPassed(supervisor);

        Stopwatch waited = Stopwatch.StartNew();
        ComHostUnresponsiveException told = await Assert.ThrowsAsync<ComHostUnresponsiveException>(
            () => Ask(supervisor, nameof(IOutlookSession.GetAccounts)));
        Assert.True(waited.Elapsed < TimeSpan.FromSeconds(7), $"it may wait 5 s for the question and took {waited.Elapsed.TotalSeconds:F1} s");
        Assert.Equal(2, told.ConsecutiveTimeouts);
        int? helper = supervisor.ChildProcessId;
        Assert.NotNull(helper);

        using CancellationTokenSource tooLong = new(TimeSpan.FromSeconds(30));
        while (supervisor.IsUnresponsive)
        {
            await Task.Delay(100, tooLong.Token);
        }

        Assert.NotNull((await Ask(supervisor, nameof(IOutlookSession.GetAccounts))).Result);
        Assert.Equal((helper, 0), (supervisor.ChildProcessId, supervisor.RestartCount));
    }

    /// <summary>A question of its own for each would have the second wait for the first one's, on the same 5 s.</summary>
    [Fact]
    public async Task CallsThatComeTogether_ShareTheOneQuestion()
    {
        using ComHostSupervisor supervisor = Supervisor(questionTakesMilliseconds: 3_000);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetAccounts));
        TwoDeadlinesPassed(supervisor);

        Task<ComHostInvocationResult> first = Ask(supervisor, nameof(IOutlookSession.GetAccounts));
        Task<ComHostInvocationResult> second = Ask(supervisor, nameof(IOutlookSession.GetStoreDetails));
        Assert.NotNull((await first).Result);
        Assert.NotNull((await second).Result);
        Assert.Equal((0, 0), (supervisor.ConsecutiveTimeouts, supervisor.RestartCount));
    }

    /// <summary>
    /// A search asks for the profile's name too. The 5 s are outlook_health's, which brings them along, and not those of whoever
    /// asks this.
    /// </summary>
    [Fact]
    public async Task ACallWithoutALimit_MayWaitLongerForTheProfilesName_ThanOutlookHealthDoes()
    {
        ComHostSupervisor supervisor = Supervisor(questionTakesMilliseconds: 7_000);
        using RemoteComGateway gateway = new(supervisor);
        _ = await Ask(supervisor, nameof(IOutlookSession.GetAccounts));

        Assert.Equal("InjectedProfile", await Task.Run(() => gateway.Run(session => session.GetProfileName())));
        Assert.Equal((0, 0), (supervisor.ConsecutiveTimeouts, supervisor.RestartCount));
    }
}
