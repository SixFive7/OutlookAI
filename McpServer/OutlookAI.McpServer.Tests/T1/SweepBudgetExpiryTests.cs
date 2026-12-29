using System;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The check of new mail runs out of time GRACEFULLY.
/// <para>
/// THE BEHAVIOUR THIS REPLACES, observed on the maintainer's real profile. The whole-profile
/// sweep had no budget of its own - only the gateway deadline above it - so a sweep that ran
/// long produced a <c>TimeoutException</c>, the supervisor concluded the COM host was wedged,
/// killed and replaced it, and every folder the sweep HAD already covered was thrown away.
/// It cost a host restart and two strikes toward the breaker each time.
/// </para>
/// <para>
/// It now stops at the next store or folder boundary and returns what it covered. Pinned here is the BOUNDARY the COM walk
/// stops on (pure, because the walk itself only exists over live folders). What it did not come to is judged by the numbers of
/// mails like any other folder: a search refuses where one is missing, and only there
/// (<see cref="SearchAnswerOrRefusalTests"/>).
/// </para>
/// </summary>
public sealed class SweepBudgetExpiryTests
{
    [Theory]
    // Inside the budget, and exactly AT it: not spent. The comparison matches
    // DecideSweepWalk, so "budget" means one thing.
    [InlineData(165_000, 0L, false)]
    [InlineData(165_000, 165_000L, false)]
    [InlineData(165_000, 165_001L, true)]
    // No budget means unbounded. "No budget" must never become "no folders", which is what
    // an in-process caller carrying its own bound relies on.
    [InlineData(0, 999_999L, false)]
    [InlineData(-1, 999_999L, false)]
    public void TheSweepBudget_IsSpentOnlyOnceElapsedHasPassedIt(int budgetMs, long elapsedMs, bool expected)
    {
        Assert.Equal(expected, OutlookComSession.SweepBudgetSpent(budgetMs, elapsedMs));
    }

    [Fact]
    public void TheInnerSweepBudget_IsDerivedFromTheOuterOne_WithTheReturnTripReserved()
    {
        // Equality is a defect this product once paid for: an inner budget equal
        // to its outer one can never degrade, because the watchdog fires while the walk is
        // still serializing its answer.
        Assert.Equal(MailService.SweepBudgetMs - ComOperationBudgets.ResultReturnHeadroomMs, MailService.SweepWorkBudgetMs);
        Assert.True(
            MailService.SweepWorkBudgetMs < MailService.SweepBudgetMs,
            $"the sweep's inner budget ({MailService.SweepWorkBudgetMs} ms) must be strictly inside the gateway budget it "
            + $"runs under ({MailService.SweepBudgetMs} ms)");
        Assert.True(MailService.SweepWorkBudgetMs > 0);
    }

    /// <summary>
    /// One store's sweep, MEASURED 2026-08-19 with the per-folder cap engaged: 13.6 s,
    /// 11.8 s, 10.7 s and 11.9 s over four runs against a purpose-built corpus (one PST
    /// outside the local index, 20 000 items across the four arrival-path folders, 1 612 of
    /// them inside the seven-day fallback window). Rounded up to 12 s.
    /// </summary>
    private const int MeasuredSweepPerStoreMs = 12_000;

    /// <summary>
    /// Stores on the profile this budget has to serve. The maintainer's mounts five, and the
    /// sweep covers four arrival-path folders in each - so the measured extrapolation is
    /// ~60 s, against a budget that used to be 30 s. That is the direct explanation for the
    /// sweep timeout observed there, which then killed and replaced the COM host.
    /// </summary>
    private const int MeasuredProfileStores = 5;

    /// <summary>
    /// Headroom demanded over that extrapolation. Three times, and it is headroom rather
    /// than luxury: the corpus is a fast LOCAL PST and the same per-item work against
    /// Exchange is slower.
    /// </summary>
    private const int MeasuredSweepHeadroomFactor = 3;

    /// <summary>
    /// A FLOOR, and since 2026-08-24 only a floor - read the three constants above with that
    /// in mind. The ~12 s-per-store figure they encode was measured while the sweep's sort
    /// was silently failing (fixed in <c>03a0857</c>), so it describes broken behaviour doing
    /// different work and no longer SIZES anything: the budget is now a maintainer-set
    /// ceiling of 600 s awaiting a re-measurement with the sort working. What this still
    /// buys is the direction that has actually gone wrong twice - a budget quietly narrowed
    /// back under the only whole-profile number anybody has ever taken fails here, and says
    /// which number it fell under.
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

        // And the INNER budget - the one the walk actually stops on - still clears the
        // measurement itself with room, so an ordinary whole-profile sweep finishes rather
        // than leaving folders unread every time.
        Assert.True(
            MailService.SweepWorkBudgetMs > extrapolated,
            $"the sweep's own soft budget ({MailService.SweepWorkBudgetMs} ms) must exceed the measured whole-profile "
            + $"sweep ({extrapolated} ms), or every search leaves folders unread");
    }
}
