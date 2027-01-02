// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;

using OutlookAI.ComHost.Host;
using OutlookAI.Core.Com;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The time budget of a session in this process (<see cref="BudgetedSessionProxy"/>), which is what the live tests have.
/// Without it a live run that hangs has nothing to stop it. A COM call that blocks cannot be ended from here, so what the
/// budget does is start no further call once it is spent.
/// </summary>
public sealed class InProcessBudgetTests
{
    [Theory]
    // Nothing spent, and the ordinary case.
    [InlineData(180_000L, 0L, 180_000L)]
    [InlineData(180_000L, 20_000L, 160_000L)]
    // Spent to the last millisecond and past it: never below zero.
    [InlineData(180_000L, 180_000L, 0L)]
    [InlineData(180_000L, 200_000L, 0L)]
    public void RemainingBudget_ShrinksWithElapsedAndNeverGoesNegative(long budget, long elapsed, long expected)
    {
        Assert.Equal(expected, BudgetedSessionProxy.RemainingMilliseconds(budget, elapsed));
    }

    [Theory]
    // Comfortably inside.
    [InlineData(180_000L, 0L, true)]
    // Exactly the least that has to be left: still started.
    [InlineData(180_000L, 180_000L - BudgetedSessionProxy.MinimumRemainingMilliseconds, true)]
    // One millisecond less: refused, because nothing finishes in that time and the refusal says more than a timeout.
    [InlineData(180_000L, 180_000L - BudgetedSessionProxy.MinimumRemainingMilliseconds + 1, false)]
    [InlineData(180_000L, 180_000L, false)]
    public void DispatchFloor_RefusesARemainderTooSmallToFinishAnything(long budget, long elapsed, bool expected)
    {
        Assert.Equal(expected, BudgetedSessionProxy.CanDispatch(budget, elapsed));
    }

    [Fact]
    public void NoBudget_IsNotWrapped_BecauseNoBudgetMustNeverMeanNoCalls()
    {
        IOutlookSession inner = ComHostFaultInjection.FaultingSession.Create("com");
        Assert.Same(inner, BudgetedSessionProxy.Wrap(inner, 0));
        Assert.Same(inner, BudgetedSessionProxy.Wrap(inner, -1));
    }

    [Fact]
    public void AnUnspentBudget_LetsTheCallThrough_AndKeepsTheFailuresTypeAndMessage()
    {
        // The call goes through reflection, which would wrap a failure in "Exception has been thrown by the target of an
        // invocation". The tools' advice goes by the type of the exception, and ComGateway's new connection by the number of a
        // COMException, so both have to come through.
        IOutlookSession budgeted = BudgetedSessionProxy.Wrap(
            ComHostFaultInjection.FaultingSession.Create("com"), 180_000);

        COMException failure = Assert.Throws<COMException>(() => budgeted.GetProfileName());
        Assert.Equal(ComHostFaultInjection.SessionComMessage, failure.Message);
        Assert.Equal(ComHostFaultInjection.SessionComHResult, failure.HResult);
        Assert.DoesNotContain("target of an invocation", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ASpentBudget_RefusesTheCallInsteadOfStartingIt()
    {
        // A budget below the least is spent from the start, so no clock decides this. The session behind it throws on every call:
        // a TimeoutException proves that the call was not started.
        IOutlookSession budgeted = BudgetedSessionProxy.Wrap(
            ComHostFaultInjection.FaultingSession.Create("com"), 1);

        TimeoutException expired = Assert.Throws<TimeoutException>(() => budgeted.GetProfileName());

        // The message names the operation and the budget, because the way out is to ask for less, not to try again.
        Assert.Contains(nameof(IOutlookSession.GetProfileName), expired.Message, StringComparison.Ordinal);
        Assert.Contains("0.001 s", expired.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheRefusalMessage_IsBuiltFromItsInputs()
    {
        Assert.Equal(
            BudgetedSessionProxy.BudgetExhaustedMessage("SweepFoldersNewerThan", 165_000),
            BudgetedSessionProxy.BudgetExhaustedMessage("SweepFoldersNewerThan", 165_000));
        Assert.Contains(
            "SweepFoldersNewerThan",
            BudgetedSessionProxy.BudgetExhaustedMessage("SweepFoldersNewerThan", 165_000),
            StringComparison.Ordinal);
    }
}
