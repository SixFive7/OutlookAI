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
    /// How long the check of one store took, rounded up: 10.7 to 13.6 s in four runs over one PST outside the index,
    /// with 20,000 mails in the four folders, 1,612 of them inside the seven days that are read. Outlook did not sort
    /// the folders in those runs, so this is a lower bound and not what the check takes now.
    /// </summary>
    private const int MeasuredSweepPerStoreMs = 12_000;

    /// <summary>The stores of a profile the budget has to serve.</summary>
    private const int MeasuredProfileStores = 5;

    /// <summary>
    /// Room above that number. The measured mailbox is a data file on this PC, and the same work against Exchange is
    /// slower.
    /// </summary>
    private const int MeasuredSweepHeadroomFactor = 3;

    /// <summary>
    /// The budget stays above the one measurement there is. It does not say how large the budget should be: that is a
    /// ceiling of 600 s, chosen without a measured need. It keeps somebody from lowering it to where a healthy check
    /// runs out of time.
    /// </summary>
    [Fact]
    public void TheSweepBudget_HoldsTheMeasuredWholeProfileSweep_WithHeadroom()
    {
        int extrapolated = MeasuredSweepPerStoreMs * MeasuredProfileStores;

        Assert.True(
            MailService.SweepBudgetMs >= MeasuredSweepHeadroomFactor * extrapolated,
            $"the sweep budget ({MailService.SweepBudgetMs} ms) must hold at least {MeasuredSweepHeadroomFactor}x the "
            + $"measured whole-profile sweep ({extrapolated} ms = {MeasuredProfileStores} stores x "
            + $"{MeasuredSweepPerStoreMs} ms). Below that the budget expires during ordinary use, which is not a bound - "
            + "it is new mail left unread on every search, and before 2026-08-19 it was a killed COM host as well.");

        // The limit the check itself stops by is above the measurement too, or folders would stay unread in every
        // search.
        Assert.True(
            MailService.SweepWorkBudgetMs > extrapolated,
            $"the sweep's own soft budget ({MailService.SweepWorkBudgetMs} ms) must exceed the measured whole-profile "
            + $"sweep ({extrapolated} ms), or every search leaves folders unread");
    }
}
