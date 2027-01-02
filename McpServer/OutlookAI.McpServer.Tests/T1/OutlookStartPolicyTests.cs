// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When OutlookAI may open a mailbox in an Outlook that has just started, and when "starting" has become "stuck". An Outlook
/// that OutlookAI started, with no window, can deadlock when a mailbox is opened while its add-ins are still loading.
/// <para>
/// Every branch of <see cref="OutlookStartPolicy.Decide"/> with plain values: the waits themselves run on a real Outlook only,
/// in the live tests.
/// </para>
/// </summary>
public sealed class OutlookStartPolicyTests
{
    private const long Young = 5_000;
    private const long Settled = OutlookStartPolicy.MinimumAgeMilliseconds;
    private const long Old = OutlookStartPolicy.StartingLimitMilliseconds;

    private static OutlookStartVerdict Decide(
        OutlookLivenessState liveness = OutlookLivenessState.Responsive,
        long? age = Settled,
        bool? stamped = true,
        bool? idle = null,
        bool lockElsewhere = false,
        long? stepMs = null,
        bool finishedBefore = false,
        long? closing = null)
    {
        return OutlookStartPolicy.Decide(Facts(liveness, age, stamped, idle, lockElsewhere, stepMs, finishedBefore, closing));
    }

    private static OutlookStartFacts Facts(
        OutlookLivenessState liveness, long? age, bool? stamped, bool? idle, bool lockElsewhere, long? stepMs, bool finishedBefore, long? closing)
    {
        return new OutlookStartFacts
        {
            Liveness = liveness,
            AgeMilliseconds = age,
            AddInStamped = stamped,
            MainThreadIdle = idle,
            ConnectLockHeldElsewhere = lockElsewhere,
            ConnectStepMilliseconds = stepMs,
            FinishedStartingBefore = finishedBefore,
            ClosingMilliseconds = closing,
        };
    }

    // ------------------------------------------------------------------ the numbers

    [Fact]
    public void OutlookSettlesAfterTwentySeconds_AndIsStuckAfterTwoMinutes()
    {
        Assert.Equal(20_000, OutlookStartPolicy.MinimumAgeMilliseconds);
        Assert.Equal(120_000, OutlookStartPolicy.StartingLimitMilliseconds);
    }

    [Fact]
    public void EveryWait_EndsInsideTheConnectBudget_SoTheCallerGetsAReportNotATimeout()
    {
        // A connection that gives up at a limit answers with the report. Past the connect budget of 180 s the server would have
        // ended it as a timeout, which says nothing.
        Assert.True(OutlookStartPolicy.StartingLimitMilliseconds < ComOperationBudgets.ConnectDeadlineMs);
        Assert.True(OutlookStartPolicy.ConnectLockWaitMilliseconds < ComOperationBudgets.ConnectDeadlineMs);

        // ...and a waiting connection outlasts a holder that is settling for as long as it may.
        Assert.True(OutlookStartPolicy.ConnectLockWaitMilliseconds > OutlookStartPolicy.StartingLimitMilliseconds);
    }

    [Fact]
    public void TheIdleThreshold_IsAFractionOfItsSample()
    {
        Assert.InRange(OutlookStartPolicy.IdleCpuMilliseconds, 1, OutlookStartPolicy.IdleSampleMilliseconds / 4);
    }

    [Fact]
    public void OnlyAnOutlookThatAnswersWindows_IsEverReady()
    {
        // outlook_health asks an Outlook that is ready for its mailboxes, and names one that hangs or starts as such.
        foreach (OutlookLivenessState liveness in Enum.GetValues<OutlookLivenessState>().Where(l => l != OutlookLivenessState.Responsive))
        {
            foreach (long? age in new long?[] { null, Young, Settled, Old })
            {
                foreach (bool finishedBefore in new[] { false, true })
                {
                    Assert.NotEqual(OutlookStartState.Ready, Decide(liveness, age, stamped: true, idle: true, finishedBefore: finishedBefore).State);
                    Assert.NotEqual(OutlookStartState.Ready, Decide(liveness, age, stamped: null, finishedBefore: finishedBefore).State);
                }
            }
        }
    }

    // ------------------------------------------------------------------ not running

    [Fact]
    public void NotRunning_WithNobodyStartingIt_IsNotRunning()
    {
        OutlookStartVerdict verdict = Decide(OutlookLivenessState.NotRunning, age: null, stamped: null);
        Assert.Equal(OutlookStartState.NotRunning, verdict.State);
    }

    [Fact]
    public void NotRunning_WhileAnotherConnectionStartsIt_Settles_RatherThanStartingASecond()
    {
        // One starter at a time, the others wait.
        OutlookStartVerdict verdict = Decide(OutlookLivenessState.NotRunning, age: null, stamped: null, lockElsewhere: true, stepMs: 1_000);
        Assert.Equal(OutlookStartState.Settling, verdict.State);
        Assert.Equal(OutlookStartPolicy.StartRetryAfterSeconds, verdict.RetryAfterSeconds);
    }

    [Fact]
    public void NotRunning_WhileAnotherConnectionHasTriedToStartItPastTheLimit_IsStuck()
    {
        OutlookStartVerdict verdict = Decide(
            OutlookLivenessState.NotRunning, age: null, stamped: null, lockElsewhere: true, stepMs: OutlookStartPolicy.StartingLimitMilliseconds);
        Assert.Equal(OutlookStartState.NotResponding, verdict.State);
        Assert.Equal(OutlookStuckKind.ConnectStuck, verdict.Stuck);
    }

    // ------------------------------------------------------------------ hung and stuck

    [Theory]
    [InlineData(Old)]
    [InlineData(Old * 100)]
    [InlineData(null)]
    public void Hung_PastTheTimeAStartMayTake_IsNotResponding(long? age)
    {
        OutlookStartVerdict verdict = Decide(OutlookLivenessState.Hung, age: age);
        Assert.Equal(OutlookStartState.NotResponding, verdict.State);
        Assert.Equal(OutlookStuckKind.Hung, verdict.Stuck);
        Assert.Equal(OutlookStartPolicy.NotRespondingRetryAfterSeconds, verdict.RetryAfterSeconds);
    }

    [Theory]
    [InlineData(7_000, false, false)]
    [InlineData(7_000, true, true)]
    [InlineData(Settled, true, true)]
    [InlineData(Old - 1, true, true)]
    public void Hung_WhileOutlookMayStillBeStarting_IsWaitedFor(long age, bool stamped, bool finishedBefore)
    {
        // The add-in's stamp says that the add-in is done, not that Outlook is: the other add-ins can hold its main thread for
        // some time yet, and it answers by itself after that. Nobody is told to end it.
        OutlookStartVerdict verdict = Decide(
            OutlookLivenessState.Hung, age: age, stamped: stamped, finishedBefore: finishedBefore, lockElsewhere: true, stepMs: age);
        Assert.Equal((OutlookStartState.Settling, "not-answering-yet"), (verdict.State, verdict.ReasonCode));
        Assert.Equal(OutlookStartPolicy.SettlingRetryAfterSeconds(age), verdict.RetryAfterSeconds);
    }

    [Fact]
    public void Hung_WithAConnectionPastTheLimit_IsStillReported_HoweverYoungOutlookIs()
    {
        OutlookStartVerdict verdict = Decide(OutlookLivenessState.Hung, age: Young, lockElsewhere: true, stepMs: Old);
        Assert.Equal((OutlookStartState.NotResponding, OutlookStuckKind.ConnectStuck), (verdict.State, verdict.Stuck));
    }

    [Fact]
    public void NoWindows_IsStartingWhileYoung_AndStuckPastTheLimit()
    {
        // One that hangs before it has made its windows must not read as "starting" for ever.
        Assert.Equal(OutlookStartState.Settling, Decide(OutlookLivenessState.Starting, age: Old - 1).State);

        OutlookStartVerdict stuck = Decide(OutlookLivenessState.Starting, age: Old);
        Assert.Equal(OutlookStartState.NotResponding, stuck.State);
        Assert.Equal(OutlookStuckKind.NoWindows, stuck.Stuck);
    }

    [Theory]
    [InlineData(Young)]
    [InlineData(Old)]
    [InlineData(Old * 100)]
    public void NoWindows_InAnOutlookThatHadThem_IsClosing_NotStuckStarting(long age)
    {
        // The user closed Outlook and it is shutting down: no windows, an old process. Called a start that never finished, it
        // would send the user to Task Manager over a normal exit.
        OutlookStartVerdict verdict = Decide(OutlookLivenessState.Starting, age: age, finishedBefore: true);
        Assert.Equal(OutlookStartState.Settling, verdict.State);
        Assert.Equal("closing", verdict.ReasonCode);
    }

    [Fact]
    public void AnOutlookThatIsClosing_IsStuck_OnceThatHasTakenAsLongAsAStartMay()
    {
        // One that hangs on its way out must not read as "closing" for ever: it keeps a new Outlook from starting, and the user
        // has to hear which process it is.
        Assert.Equal("closing", Decide(OutlookLivenessState.Starting, age: Old * 10, finishedBefore: true, closing: Old - 1).ReasonCode);

        OutlookStartVerdict stuck = Decide(OutlookLivenessState.Starting, age: Old * 10, finishedBefore: true, closing: Old);
        Assert.Equal((OutlookStartState.NotResponding, OutlookStuckKind.NotClosed), (stuck.State, stuck.Stuck));
        Assert.Contains("120 s ago", stuck.Reason, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OutlookStartSteps.Namespace, true)]
    [InlineData(OutlookStartSteps.Logon, true)]
    [InlineData(OutlookStartSteps.QuitSink, true)]
    [InlineData(OutlookStartSteps.Connected, true)]
    [InlineData(OutlookStartSteps.CreateApplication, false)]
    [InlineData(OutlookStartSteps.Settle, false)]
    [InlineData(OutlookStartSteps.Failed, false)]
    public void OnlyAStepAfterTheSettleWait_SaysOutlookHadFinishedStarting(string step, bool pastSettle)
    {
        Assert.Equal(pastSettle, OutlookStartSteps.IsPastSettle(step));
    }

    [Fact]
    public void AConnectionWaitingInOneStepPastTheLimit_IsStuck_HoweverOldOutlookIs()
    {
        foreach (long age in new[] { Young, Settled, Old * 10 })
        {
            OutlookStartVerdict verdict = Decide(age: age, lockElsewhere: true, stepMs: OutlookStartPolicy.StartingLimitMilliseconds);
            Assert.Equal(OutlookStartState.NotResponding, verdict.State);
            Assert.Equal(OutlookStuckKind.ConnectStuck, verdict.Stuck);
        }
    }

    [Fact]
    public void AConnectionInItsStep_IsNotStuck_JustBelowTheLimit()
    {
        OutlookStartVerdict verdict = Decide(age: Old * 10, lockElsewhere: true, stepMs: OutlookStartPolicy.StartingLimitMilliseconds - 1);
        Assert.Equal(OutlookStartState.Ready, verdict.State);
    }

    // ------------------------------------------------------------------ a clock that is set back

    private static readonly DateTime Now = new(2026, 12, 29, 9, 0, 0, DateTimeKind.Utc);

    /// <summary>A look at an Outlook that started at <paramref name="started"/> by the clock of the PC, which says <see cref="Now"/>.</summary>
    private static OutlookStartObservation Look(
        OutlookSeenClock clock,
        DateTime? started,
        OutlookLivenessState liveness = OutlookLivenessState.Responsive,
        int processId = 4711,
        bool hadWindows = false,
        OutlookConnectRecord? elsewhere = null)
    {
        OutlookStartObservation look = new(
            Now,
            new OutlookLivenessSnapshot(liveness, "what a test saw", processId, 1, IntPtr.Zero, false),
            started,
            AddInStartupStamp.Evaluate(processId, started, null, null, null, null),
            connectLockHeldElsewhere: elsewhere != null,
            connectLockAbandoned: false,
            elsewhere,
            hadWindows ? new OutlookProcessNote(processId, started, Now, null) : null);
        look.Seen = clock.Count(look);
        return look;
    }

    [Fact]
    public void AnOutlookThatRanWhenTheClockWasSetBack_IsOldEnough_OnceItWasSeenForTwentySeconds()
    {
        // By the clock it starts in an hour from now. Its age is counted from when it was first seen, so it does not stay "0 s
        // old" for that hour, in which no tool would reach it.
        DateTime time = Now;
        OutlookSeenClock clock = new(() => time);
        Assert.Equal("young", OutlookStartPolicy.Decide(Look(clock, Now.AddHours(1)).ToFacts()).ReasonCode);

        time += TimeSpan.FromMilliseconds(Settled);
        Assert.Equal(OutlookStartState.Ready, OutlookStartPolicy.Decide(Look(clock, Now.AddHours(1)).ToFacts()).State);

        // Another Outlook counts anew, and one that is older by the clock than it was seen is as old as the clock says.
        Assert.Equal(0, Look(clock, Now.AddHours(1), processId: 4712).AgeMilliseconds);
        Assert.Equal(60_000, Look(clock, Now.AddMinutes(-1)).AgeMilliseconds);
    }

    [Fact]
    public void AnOutlookWhoseStartCannotBeRead_IsAsOldAsItWasSeen()
    {
        DateTime time = Now;
        OutlookSeenClock clock = new(() => time);
        Assert.Equal(OutlookStartState.Settling, OutlookStartPolicy.Decide(Look(clock, null, OutlookLivenessState.Starting).ToFacts()).State);

        time += TimeSpan.FromMilliseconds(Old);
        Assert.Equal(OutlookStuckKind.NoWindows, OutlookStartPolicy.Decide(Look(clock, null, OutlookLivenessState.Starting).ToFacts()).Stuck);
    }

    [Fact]
    public void AnOutlookThatCloses_CountsFromTheFirstLookThatSawIt_AndAnewWhenItWasNotSo()
    {
        DateTime time = Now;
        OutlookSeenClock clock = new(() => time);
        OutlookStartVerdict Closing() => OutlookStartPolicy.Decide(
            Look(clock, Now.AddHours(-1), OutlookLivenessState.Starting, hadWindows: true).ToFacts());
        Assert.Equal(OutlookStartPolicy.ClosingCode, Closing().ReasonCode);
        time += TimeSpan.FromMilliseconds(Old);
        Assert.Equal(OutlookStuckKind.NotClosed, Closing().Stuck);

        _ = Look(clock, Now.AddHours(-1), hadWindows: true);
        Assert.Equal(OutlookStartPolicy.ClosingCode, Closing().ReasonCode);
    }

    [Fact]
    public void AConnectionElsewhereThatStandsInOneStep_IsStuckPastTheLimit_AlsoWhenTheClockWasSetBack()
    {
        DateTime time = Now;
        OutlookSeenClock clock = new(() => time);
        OutlookConnectRecord In(string step) => new(4711, null, false, 1, 2, step, Now.AddHours(1), Now.AddHours(1));
        OutlookStuckKind Stuck(string step) =>
            OutlookStartPolicy.Decide(Look(clock, Now.AddHours(1), elsewhere: In(step)).ToFacts()).Stuck;
        Assert.Equal(OutlookStuckKind.None, Stuck(OutlookStartSteps.Settle));
        time += TimeSpan.FromMilliseconds(Old - 1);
        Assert.Equal(OutlookStuckKind.None, Stuck(OutlookStartSteps.Logon));
        time += TimeSpan.FromMilliseconds(Old);
        Assert.Equal(OutlookStuckKind.ConnectStuck, Stuck(OutlookStartSteps.Logon));
    }

    /// <summary>
    /// A helper that was ended while it connected leaves its step in the record. The next connection takes the lock a moment
    /// before it writes its own, and a look in between must not add the two up to an Outlook that hangs.
    /// </summary>
    [Fact]
    public void WhatAConnectionThatDiedLeftBehind_IsNotTheStepOfTheOneThatHasTheLock()
    {
        DateTime longAgo = DateTime.UtcNow.AddMinutes(-15);
        OutlookStuckKind Stuck(int host) => OutlookStartPolicy.Decide(OutlookStartObserver.Observe(
            connectLockHeldElsewhere: true, () => new OutlookConnectRecord(null, null, false, 1, host, OutlookStartSteps.Logon, longAgo, longAgo)).ToFacts()).Stuck;

        Assert.Equal(OutlookStuckKind.ConnectStuck, Stuck(Environment.ProcessId));
        Assert.Equal(OutlookStuckKind.None, Stuck(4_000_001)); // No process has it: ids are multiples of four.
    }

    /// <summary>
    /// It waited its whole time and the one that has the lock was never seen in a step for too long: other chats connect one
    /// after the other. So Outlook works, and nobody has to end it or start it.
    /// </summary>
    [Fact]
    public void AConnectionThatNeverGotTheLock_IsToldThatOthersConnect_AndNotThatOutlookHangs()
    {
        OutlookUnavailableException told = OutlookStartGuard.WaitedOut(OutlookStartPolicy.ConnectLockWaitMilliseconds);
        Assert.Equal(OutlookNextSteps.AskAgain, told.NextStep);
        Assert.NotNull(told.RetryAfterSeconds);
        Assert.Contains("ther OutlookAI sessions", told.Message, StringComparison.Ordinal);
    }

    /// <summary>The message says that the next call starts it again, so that is what is asked first, and not that the user starts it.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AfterAnOutlookThatExitedWhileItStarted_TheSameCallIsAskedAgain(bool inTheBackground)
    {
        OutlookUnavailableException told = OutlookUnavailableException.ForThisOnce(OutlookStartGuard.OutlookExitedMessage);
        told = inTheBackground ? OutlookUnavailableException.StartFailed(told) : told;
        Assert.Contains(OutlookStartGuard.OutlookExitedMessage, told.Message, StringComparison.Ordinal);
        Assert.Equal(OutlookNextSteps.AskAgain, told.NextStep);
        Assert.NotNull(told.RetryAfterSeconds);
    }

    /// <summary>
    /// While a connection waits for Outlook to settle, that one can end and the next one start between two looks. The time the
    /// first one had says nothing about how far the second one is, so the wait ends as it does when Outlook exits.
    /// </summary>
    [Fact]
    public void AnOutlookThatTookThePlaceOfTheOneWaitedFor_IsAnother()
    {
        DateTime start = new(2026, 11, 18, 9, 0, 0, DateTimeKind.Utc);

        Assert.False(OutlookStartGuard.IsAnother(8, start, 8, start));
        Assert.True(OutlookStartGuard.IsAnother(8, start, 12, start));
        Assert.True(OutlookStartGuard.IsAnother(8, start, 8, start.AddSeconds(1))); // Windows gives an id out again.

        // Nothing was seen yet, nothing is seen now, or Windows does not say when it started.
        Assert.False(OutlookStartGuard.IsAnother(null, null, 12, start));
        Assert.False(OutlookStartGuard.IsAnother(8, start, null, null));
        Assert.False(OutlookStartGuard.IsAnother(8, null, 8, start));
    }

    // ------------------------------------------------------------------ settling

    [Fact]
    public void AYoungOutlook_Settles_EvenWithEveryOtherConditionMet()
    {
        OutlookStartVerdict verdict = Decide(age: Settled - 1, stamped: true, idle: true);
        Assert.Equal(OutlookStartState.Settling, verdict.State);
        Assert.Equal("young", verdict.ReasonCode);
    }

    [Fact]
    public void AnOutlookOfTwentySeconds_WithItsStampAndAnIdleThread_IsReady()
    {
        OutlookStartVerdict verdict = Decide(age: Settled, stamped: true, idle: true);
        Assert.Equal(OutlookStartState.Ready, verdict.State);
        Assert.Equal(OutlookStartPolicy.SettledCode, verdict.ReasonCode);
        Assert.False(verdict.SettledByAge);
    }

    [Fact]
    public void AMissingStamp_IsWaitedFor_OnlyWhenTheAddInIsSetToLoad()
    {
        Assert.Equal(OutlookStartState.Settling, Decide(stamped: false).State);
        Assert.Equal("add-in-starting", Decide(stamped: false).ReasonCode);

        // No add-in set to load: no stamp is coming, and none is waited for.
        Assert.Equal(OutlookStartState.Ready, Decide(stamped: null).State);
    }

    [Fact]
    public void ABusyMainThread_IsWaitedFor_AndAnUnmeasuredOne_IsLeftToTheConnection()
    {
        Assert.Equal(OutlookStartState.Settling, Decide(idle: false).State);
        Assert.Equal("main-thread-busy", Decide(idle: false).ReasonCode);
        Assert.Equal(OutlookStartState.Ready, Decide(idle: true).State);

        // The gate in front of each request does not take the sample; the connection does, before it opens a mailbox.
        Assert.Equal(OutlookStartState.Ready, Decide(idle: null).State);
    }

    [Fact]
    public void AnotherConnectionInProgress_IsWaitedFor_WhileOutlookIsYoung()
    {
        OutlookStartVerdict verdict = Decide(age: Settled, lockElsewhere: true, stepMs: 2_000);
        Assert.Equal(OutlookStartState.Settling, verdict.State);
        Assert.Equal("connect-elsewhere", verdict.ReasonCode);
    }

    [Fact]
    public void AnOutlookPastTheStartingLimit_IsReady_WhateverIsStillUnmet()
    {
        // Past the limit there is no start-up left to wait for, and an Outlook whose add-in is disabled must not be refused for
        // ever.
        OutlookStartVerdict verdict = Decide(age: Old, stamped: false, idle: false, lockElsewhere: true, stepMs: 1_000);
        Assert.Equal(OutlookStartState.Ready, verdict.State);
        Assert.True(verdict.SettledByAge);
    }

    [Fact]
    public void AnUnknownAge_DecidesOnTheOtherConditions()
    {
        Assert.Equal(OutlookStartState.Ready, Decide(age: null, stamped: null, idle: true).State);
        Assert.Equal(OutlookStartState.Settling, Decide(age: null, stamped: false).State);
        Assert.Equal(OutlookStartState.Settling, Decide(OutlookLivenessState.Starting, age: null).State);
    }

    // ------------------------------------------------------------------ retry guidance

    [Theory]
    [InlineData(0L)]
    [InlineData(1_000L)]
    [InlineData(19_999L)]
    [InlineData(20_000L)]
    [InlineData(500_000L)]
    public void SettlingRetryGuidance_IsAlwaysANumberAnAgentWillWaitOut(long age)
    {
        Assert.InRange(OutlookStartPolicy.SettlingRetryAfterSeconds(age), 5, 30);
    }

    [Fact]
    public void SettlingRetryGuidance_CountsDownTheMinimumAge()
    {
        Assert.Equal(20, OutlookStartPolicy.SettlingRetryAfterSeconds(5_000));
        Assert.Equal(6, OutlookStartPolicy.SettlingRetryAfterSeconds(19_500));
        Assert.Equal(10, OutlookStartPolicy.SettlingRetryAfterSeconds(null));
    }

    [Fact]
    public void AStartRequest_IsToldToComeBackAfterTheSettleWait()
    {
        // A caller that comes back sooner only finds the settle wait still going.
        Assert.True(OutlookStartPolicy.StartRetryAfterSeconds * 1000 > OutlookStartPolicy.MinimumAgeMilliseconds);
    }

    // ------------------------------------------------------------------ every verdict explains itself

    [Fact]
    public void EveryVerdict_HasAReasonInWords_AndACodeTheLogCanCarry()
    {
        OutlookLivenessState[] states =
        {
            OutlookLivenessState.NotRunning, OutlookLivenessState.Starting, OutlookLivenessState.Responsive, OutlookLivenessState.Hung,
        };
        IEnumerable<OutlookStartFacts> everyCombination =
            from liveness in states
            from age in new long?[] { null, 0, Young, Settled, Old }
            from stamped in new bool?[] { null, false, true }
            from idle in new bool?[] { null, false, true }
            from lockElsewhere in new[] { false, true }
            from step in new long?[] { null, 0, Old }
            from finishedBefore in new[] { false, true }
            from closing in new long?[] { null, 0, Old }
            select Facts(liveness, age, stamped, idle, lockElsewhere, step, finishedBefore, closing);

        int decided = 0;
        foreach (OutlookStartFacts facts in everyCombination)
        {
            OutlookStartVerdict verdict = OutlookStartPolicy.Decide(facts);
            Assert.False(string.IsNullOrWhiteSpace(verdict.Reason));
            Assert.Equal(OutlookStartLog.Token(verdict.ReasonCode), verdict.ReasonCode);
            Assert.Equal(verdict.State == OutlookStartState.NotResponding, verdict.Stuck != OutlookStuckKind.None);
            bool comeBack = verdict.State == OutlookStartState.Settling || verdict.State == OutlookStartState.NotResponding;
            Assert.Equal(comeBack, verdict.RetryAfterSeconds > 0);
            decided++;
        }

        Assert.Equal(4 * 5 * 3 * 3 * 2 * 3 * 2 * 3, decided);
    }

    // ------------------------------------------------------------------ the look itself

    [Fact]
    public void TheLookAtOutlook_AnswersOnAnyMachine()
    {
        // The build VM has no Outlook. Every request takes the look first, so it has to answer there too.
        OutlookStartObservation observation = OutlookStartObserver.Observe();
        OutlookStartVerdict verdict = OutlookStartPolicy.Decide(observation.ToFacts());

        Assert.False(string.IsNullOrWhiteSpace(observation.Describe()));
        Assert.False(string.IsNullOrWhiteSpace(verdict.Reason));
        Assert.Equal(observation.Windows.State == OutlookLivenessState.NotRunning, observation.Windows.ProcessId == null);
    }
}
