// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When the time for the check of new mail is up, the check stops and gives back what it read. Without a limit of its
/// own it would run into the time limit of the whole call: the supervisor would then replace the COM host, and
/// everything read so far would be lost.
/// <para>
/// Held here is the rule by which it stops, because the reading itself needs the folders of a running Outlook. A folder
/// it did not come to is judged by the numbers of mails like any other: a search refuses where mail is missing, and
/// only there (<see cref="SearchAnswerOrRefusalTests"/>).
/// </para>
/// </summary>
public sealed class SweepBudgetExpiryTests
{
    [Theory]
    // At the limit itself there is still time.
    [InlineData(165_000, 0L, false)]
    [InlineData(165_000, 165_000L, false)]
    [InlineData(165_000, 165_001L, true)]
    // No limit means that everything is read, and not that nothing is. A caller with a limit of its own rests on it.
    [InlineData(0, 999_999L, false)]
    [InlineData(-1, 999_999L, false)]
    public void TheSweepBudget_IsSpentOnlyOnceElapsedHasPassedIt(int budgetMs, long elapsedMs, bool expected)
    {
        Assert.Equal(expected, OutlookComSession.SweepBudgetSpent(budgetMs, elapsedMs));
    }

    [Fact]
    public void TheInnerSweepBudget_IsDerivedFromTheOuterOne_WithTheReturnTripReserved()
    {
        // With two equal limits the check could never stop by itself: the outer one would end the host while the answer
        // is still on its way back.
        Assert.Equal(MailService.SweepBudgetMs - ComOperationBudgets.ResultReturnHeadroomMs, MailService.SweepWorkBudgetMs);
        Assert.True(
            MailService.SweepWorkBudgetMs < MailService.SweepBudgetMs,
            $"the sweep's inner budget ({MailService.SweepWorkBudgetMs} ms) must be strictly inside the gateway budget it "
            + $"runs under ({MailService.SweepBudgetMs} ms)");
        Assert.True(MailService.SweepWorkBudgetMs > 0);
    }

    /// <summary>
    /// A healthy check has to come to its end. Over one store with 20,000 mails in the four folders, a data file on this PC that
    /// Outlook did not sort, it took up to 13.6 s, so five of them take about a minute, and Exchange is slower. Below three minutes
    /// the time would be up in ordinary use, and a search would be refused for new mail that was not read.
    /// </summary>
    [Fact]
    public void TheSweepBudget_LastsForAProfileOfSeveralLargeMailboxes()
    {
        Assert.True(MailService.SweepWorkBudgetMs >= 180_000, "the check stops after " + MailService.SweepWorkBudgetMs + " ms");
    }
}
