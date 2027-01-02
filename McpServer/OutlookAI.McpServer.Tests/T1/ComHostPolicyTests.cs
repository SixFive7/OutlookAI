// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every branch of the decisions that keep an Outlook that hangs from hanging the server. They are pure functions,
/// because an Outlook that hangs cannot be had on demand, and not safely on a machine with real mail.
/// </summary>
public sealed class ComHostPolicyTests
{
    // ---------------------------------------------------------------- DecideDispatch

    [Fact]
    public void Dispatch_ReadyHost_IsUsedDirectly()
    {
        DispatchVerdict verdict = ComHostPolicy.DecideDispatch(
            new DispatchInput(ComHostState.Ready, 0, long.MaxValue));

        Assert.Equal(DispatchVerdict.Dispatch, verdict);
    }

    // The state comes as an int: ComHostState is internal, and a parameter of a public test method may not be less
    // accessible than the method.
    [Theory]
    [InlineData((int)ComHostState.None)]
    [InlineData((int)ComHostState.Starting)]
    [InlineData((int)ComHostState.Faulted)]
    public void Dispatch_WithoutReadyHost_StartsOne(int state)
    {
        DispatchVerdict verdict = ComHostPolicy.DecideDispatch(
            new DispatchInput((ComHostState)state, 0, long.MaxValue));

        Assert.Equal(DispatchVerdict.StartThenDispatch, verdict);
    }

    [Fact]
    public void Dispatch_AfterRepeatedStartFailures_BacksOffInsteadOfThrashing()
    {
        DispatchVerdict verdict = ComHostPolicy.DecideDispatch(new DispatchInput(
            ComHostState.Faulted,
            ComHostPolicy.StartFailureBackoffThreshold,
            MillisecondsSinceLastStartFailure: 0));

        Assert.Equal(DispatchVerdict.RefuseBackoff, verdict);
    }

    [Fact]
    public void Dispatch_OnceTheBackoffWindowHasPassed_TriesAgain()
    {
        DispatchVerdict verdict = ComHostPolicy.DecideDispatch(new DispatchInput(
            ComHostState.Faulted,
            ComHostPolicy.StartFailureBackoffThreshold,
            ComHostPolicy.StartBackoffMilliseconds));

        Assert.Equal(DispatchVerdict.StartThenDispatch, verdict);
    }

    [Fact]
    public void Dispatch_BelowTheFailureThreshold_KeepsTrying()
    {
        DispatchVerdict verdict = ComHostPolicy.DecideDispatch(new DispatchInput(
            ComHostState.Faulted,
            ComHostPolicy.StartFailureBackoffThreshold - 1,
            MillisecondsSinceLastStartFailure: 0));

        Assert.Equal(DispatchVerdict.StartThenDispatch, verdict);
    }

    [Theory]
    [InlineData(0, 0, false)]
    [InlineData(2, 0, false)]
    [InlineData(3, 0, true)]
    [InlineData(3, 29_999, true)]
    [InlineData(3, 30_000, false)]
    [InlineData(9, 30_001, false)]
    public void StartBackoff_WindowBoundaries(int failures, long sinceMs, bool expected)
    {
        Assert.Equal(expected, ComHostPolicy.IsInStartBackoff(failures, sinceMs));
    }

    // ------------------------------------------------------------------ DecideBreaker

    [Fact]
    public void Breaker_StartsClosed()
    {
        Assert.Equal(BreakerVerdict.Closed, ComHostPolicy.DecideBreaker(new BreakerInput(0, long.MaxValue)));
    }

    [Fact]
    public void Breaker_ToleratesASingleTimeout()
    {
        // One timeout can be a single slow operation, or the start of an Outlook with a large mailbox. Refusing after
        // the first would refuse work that Outlook can do.
        Assert.Equal(BreakerVerdict.Closed, ComHostPolicy.DecideBreaker(new BreakerInput(1, 0)));
    }

    [Fact]
    public void Breaker_OpensOnRepeatedTimeouts()
    {
        BreakerVerdict verdict = ComHostPolicy.DecideBreaker(
            new BreakerInput(ComHostPolicy.UnresponsiveTimeoutThreshold, 0));

        // Without this every call to an Outlook that hangs would wait out its own full deadline.
        Assert.Equal(BreakerVerdict.Open, verdict);
    }

    [Fact]
    public void Breaker_StaysOpenForTheWholeCooldown()
    {
        Assert.Equal(
            BreakerVerdict.Open,
            ComHostPolicy.DecideBreaker(new BreakerInput(5, ComHostPolicy.UnresponsiveCooldownMilliseconds - 1)));
    }

    [Fact]
    public void Breaker_GoesHalfOpenWhenTheCooldownElapses()
    {
        // Outlook is asked again after the pause, so that one the user restarted is found without a restart of the
        // server.
        Assert.Equal(
            BreakerVerdict.HalfOpen,
            ComHostPolicy.DecideBreaker(new BreakerInput(5, ComHostPolicy.UnresponsiveCooldownMilliseconds)));
    }

    [Fact]
    public void Breaker_StaysHalfOpenIndefinitelyUntilSomethingSucceeds()
    {
        // Time alone never closes the gate again. A success sets the count to zero, and another timeout starts a new
        // pause.
        Assert.Equal(
            BreakerVerdict.HalfOpen,
            ComHostPolicy.DecideBreaker(new BreakerInput(99, ComHostPolicy.UnresponsiveCooldownMilliseconds * 100)));
    }

    [Fact]
    public void Breaker_CooldownIsShortEnoughToBeUnnoticeable()
    {
        // This is how long a user who has repaired Outlook can still be refused, so it stays under a minute and far
        // below the deadline it saves.
        Assert.True(ComHostPolicy.UnresponsiveCooldownMilliseconds <= 60_000);
        Assert.True(ComHostPolicy.UnresponsiveCooldownMilliseconds < ComHostPolicy.DefaultOperationDeadlineMilliseconds);
    }

    // ---------------------------------------------------------------- DeadlineFor

    [Fact]
    public void Deadline_ExplicitOverride_Wins()
    {
        Assert.Equal(1_234, ComHostPolicy.DeadlineFor(ComHostOperationClass.Operation, 1_234));
    }

    [Theory]
    [InlineData(0L)]
    [InlineData(-1L)]
    public void Deadline_NonPositiveOverride_FallsBackToTheDefault(long invalid)
    {
        // A deadline of zero would fail every call before it starts.
        Assert.Equal(
            ComHostPolicy.DefaultOperationDeadlineMilliseconds,
            ComHostPolicy.DeadlineFor(ComHostOperationClass.Operation, invalid));
    }

    [Fact]
    public void Deadline_HealthProbe_IsMuchShorterThanAnOperation()
    {
        long health = ComHostPolicy.DeadlineFor(ComHostOperationClass.HealthProbe, null);
        long operation = ComHostPolicy.DeadlineFor(ComHostOperationClass.Operation, null);

        // outlook_health is asked when Outlook does not respond. With the ordinary deadline it would hang along with
        // it.
        Assert.True(health < operation, $"health probe {health} ms must be shorter than an operation {operation} ms");
        Assert.Equal(ComHostPolicy.HealthProbeDeadlineMilliseconds, health);
    }

    [Fact]
    public void Deadline_Connect_AllowsForAColdOutlookStart()
    {
        long connect = ComHostPolicy.DeadlineFor(ComHostOperationClass.Connect, null);

        Assert.Equal(ComHostPolicy.ConnectDeadlineMilliseconds, connect);
        Assert.True(connect > ComHostPolicy.HealthProbeDeadlineMilliseconds);
    }

    [Fact]
    public void Budgets_AreFiniteAndOrdered()
    {
        // A deadline that is missing anywhere here lets one call hang the server.
        Assert.True(ComHostPolicy.HealthProbeDeadlineMilliseconds > 0);
        Assert.True(ComHostPolicy.ConnectDeadlineMilliseconds > 0);
        Assert.True(ComHostPolicy.DefaultOperationDeadlineMilliseconds > 0);
        Assert.True(ComHostPolicy.StartBackoffMilliseconds > 0);
        Assert.True(ComHostPolicy.StartFailureBackoffThreshold > 0);
    }

    // ---------------------------------------------------------------- what comes by itself

    [Fact]
    public void ACall_WaitsAsLongAsTheLongestCallMayTake_AndNoLonger()
    {
        Assert.Equal(ComHostPolicy.FreshnessSweepDeadlineMilliseconds, ComHostPolicy.LongestWaitFor(ComHostPolicy.HealthProbeDeadlineMilliseconds));
        Assert.Equal(900_000, ComHostPolicy.LongestWaitFor(900_000));
        foreach (ComHostOperationClass each in Enum.GetValues<ComHostOperationClass>())
        {
            Assert.True(ComHostPolicy.LongestWaitFor(1) >= ComHostPolicy.DeadlineFor(each, null), each + " may take longer than a call behind it waits");
        }

        // An Outlook that hangs in its start is reported as one, long before the wait for it ends.
        Assert.True(ComHostPolicy.LongestWaitFor(1) > OutlookStartPolicy.StartingLimitMilliseconds);
    }

    [Fact]
    public void TimeSpentWaiting_IsNotTimeTheOperationUsed()
    {
        using (ComHostRequestContext.Enter(CancellationToken.None, aggregateBudgetMilliseconds: 100_000))
        {
            ComHostRequestContext.DoNotCount(400_000);
            Assert.InRange(ComHostRequestContext.RemainingAggregateMilliseconds!.Value, 450_000, 500_000);
        }

        ComHostRequestContext.DoNotCount(1_000);
        Assert.Null(ComHostRequestContext.RemainingAggregateMilliseconds);
    }

    // ---------------------------------------------------------------- once a request has its turn

    [Theory]
    [InlineData(false, 1_000, ComHostPolicy.DefaultOperationDeadlineMilliseconds)]     // a second left does not end a move half way
    [InlineData(false, 290_000, ComHostPolicy.DefaultOperationDeadlineMilliseconds)]
    [InlineData(false, 900_000, 900_000)]                                             // more than that, asked for, stands
    [InlineData(true, 1_000, 1_000)]                                                  // a read has what it was given
    public void AChange_AlwaysGetsItsWholeDeadline_OnceItHasItsTurn(bool readsOnly, long left, long expected)
    {
        Assert.Equal(expected, ComHostPolicy.DeadlineAfterQueue(readsOnly, ComHostOperationClass.Operation, left));
    }

    [Theory]
    [InlineData(true, 5_000, 0, 5_000)]        // no wait for the turn: the whole budget
    [InlineData(true, 500, 0, 500)]            // also a budget under the dispatch floor
    [InlineData(true, 5_000, 2_000, 3_000)]    // the wait counts
    [InlineData(true, 5_000, 2_400, 3_000)]    // in whole seconds, rounded up, as every budget here
    [InlineData(true, 5_000, 4_500, 0)]        // under a second left: not sent at all
    [InlineData(false, 5_000, 4_500, 5_000)]   // one that changes something is waited for once it is sent
    public void Patience_CountsTheWaitForTheTurn_OnlyForARead(bool readsOnly, long deadline, long queued, long expected)
    {
        Assert.Equal(expected, ComHostPolicy.PatienceAfterQueue(readsOnly, deadline, queued));
    }
}
