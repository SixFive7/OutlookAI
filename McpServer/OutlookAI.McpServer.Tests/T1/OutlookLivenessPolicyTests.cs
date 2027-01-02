// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What Windows tells of Outlook's processes and windows. It says in microseconds whether Outlook answers its messages; a COM
/// call finds out only at its deadline, minutes later.
/// </summary>
public sealed class OutlookLivenessPolicyTests
{
    private static OutlookUiWindow Window(int process, bool hung = false, bool hiddenMain = false, int handle = 0)
    {
        return new OutlookUiWindow((IntPtr)(handle == 0 ? process : handle), process, threadId: process + 1, hiddenMain, hung, isVisible: !hiddenMain);
    }

    /// <summary>
    /// "Not running" would start an Outlook, and a process without windows that had them counts as closing, which lets go of it.
    /// A look that failed says neither: it counts as starting, which the caller looks at again.
    /// </summary>
    [Fact]
    public void ALookThatFailed_SaysNothingOfAnyOutlook_AndIsTakenAgain()
    {
        Assert.Equal(
            (OutlookLivenessState.Starting, null),
            (OutlookLiveness.Judge(null, null).State, OutlookLiveness.Judge(null, null).ProcessId));
        Assert.Equal(
            (OutlookLivenessState.Starting, null),
            (OutlookLiveness.Judge([8], null).State, OutlookLiveness.Judge([8], null).ProcessId));
        Assert.Equal(OutlookLivenessState.NotRunning, OutlookLiveness.Judge([], null).State);
        Assert.Equal((OutlookLivenessState.Starting, 8), (OutlookLiveness.Judge([8], []).State, OutlookLiveness.Judge([8], []).ProcessId));
    }

    /// <summary>One Outlook ends while the next one starts, so two processes are there for a moment.</summary>
    [Fact]
    public void OfTwoOutlooks_TheOneThatHasTheWindowsIsReported_AndOneThatAnswersBeforeOneThatHangs()
    {
        OutlookLivenessSnapshot ending = OutlookLiveness.Judge([8, 12], [Window(12), Window(12, hiddenMain: true, handle: 99)]);
        Assert.Equal((OutlookLivenessState.Responsive, 12, 13, (IntPtr)99, true), (ending.State, ending.ProcessId, ending.MainThreadId, ending.MainWindow, ending.HasVisibleWindow));

        OutlookLivenessSnapshot answers = OutlookLiveness.Judge([8, 12], [Window(8, hung: true), Window(12)]);
        Assert.Equal((OutlookLivenessState.Responsive, 12, 13), (answers.State, answers.ProcessId, answers.MainThreadId));

        OutlookLivenessSnapshot hangs = OutlookLiveness.Judge([8, 12], [Window(12, hung: true), Window(12, hung: true)]);
        Assert.Equal((OutlookLivenessState.Hung, 12, "2 of 2 UI windows hung"), (hangs.State, hangs.ProcessId, hangs.Detail));

        // One window of a working Outlook is busy for a while now and then.
        Assert.Equal(OutlookLivenessState.Responsive, OutlookLiveness.Judge([8], [Window(8, hung: true), Window(8)]).State);
    }

    // -------------------------------------------------------------- the probe itself

    [Fact]
    public void Probe_IsTotalAndFastRegardlessOfMachineState()
    {
        // On the build VM there is no Outlook; on another machine it can be running, starting or stuck. The look has to answer
        // everywhere and never block: every request that needs Outlook takes it first.
        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        OutlookLivenessState state = OutlookLiveness.Probe(out string detail);
        clock.Stop();

        Assert.Contains(state, new[]
        {
            OutlookLivenessState.NotRunning,
            OutlookLivenessState.Starting,
            OutlookLivenessState.Responsive,
            OutlookLivenessState.Hung,
        });
        Assert.False(string.IsNullOrWhiteSpace(detail), "the probe must always explain what it saw");
        Assert.True(clock.Elapsed < System.TimeSpan.FromSeconds(5), $"probe took {clock.ElapsedMilliseconds} ms");
    }

    [Fact]
    public void Describe_CoversEveryState()
    {
        foreach (OutlookLivenessState state in System.Enum.GetValues<OutlookLivenessState>())
        {
            string described = OutlookLiveness.Describe(state);
            Assert.False(string.IsNullOrWhiteSpace(described));
            Assert.NotEqual("unknown", described);
        }
    }
}
