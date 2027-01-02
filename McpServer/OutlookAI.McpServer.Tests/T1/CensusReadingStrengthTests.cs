// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The count guard says why it only counted a folder, and what its verdict is worth when one of the two readings was the
/// weaker.
/// <para>
/// A folder that was listed before a run can be only counted after it: the time was used up, the folder grew, or its table
/// did not read twice (<see cref="CensusFolderReadTwiceTests"/>). A count cannot tell a mail that was filed elsewhere from
/// one that was lost, so the same mailbox gives "filed" on one reading and "items lost" on another.
/// </para>
/// <para>
/// Somebody reads that message who thinks that mail was just deleted, so it names the reason that holds and the reading that
/// was weak.
/// </para>
/// </summary>
public sealed class CensusReadingStrengthTests
{
    private const string Hub = "hub@example.test";
    private const string Watched = "watched@example.test";

    // ------------------------------------------------------------------ the reason goes along

    [Fact]
    public void AWalkedFolderSaysItWasWalked()
    {
        FolderCensus walked = FolderCensus.WithItems(new[] { Item("a"), Item("b") });

        Assert.True(walked.HasIdentities);
        Assert.Equal(CensusCountReason.Walked, walked.CountReason);
    }

    [Fact]
    public void ACountedFolderCannotClaimItWasWalked()
    {
        // The reason is why a folder was not listed, so "it was listed" cannot be one.
        Assert.Throws<ArgumentOutOfRangeException>(
            () => FolderCensus.CountOnly(9, CensusCountReason.Walked));
    }

    [Theory]
    [InlineData(CensusCountReason.PlanIsCountOnly)]
    [InlineData(CensusCountReason.SelfPruningFolder)]
    [InlineData(CensusCountReason.AbovePerFolderLimit)]
    [InlineData(CensusCountReason.StoreItemBudgetSpent)]
    [InlineData(CensusCountReason.NotIdentifiedAtBaseline)]
    [InlineData(CensusCountReason.IdentityClockExpired)]
    [InlineData(CensusCountReason.TableUnusable)]
    public void EveryReasonSurvivesOntoTheFolderAndHasWordsOfItsOwn(CensusCountReason reason)
    {
        FolderCensus counted = FolderCensus.CountOnly(9, reason);

        Assert.False(counted.HasIdentities);
        Assert.Equal(reason, counted.CountReason);

        // Two reasons with the same words would send a reader to the wrong remedy.
        string described = CensusReadingStrength.Describe(reason);
        Assert.False(string.IsNullOrWhiteSpace(described));
        Assert.DoesNotContain("not recorded", described, StringComparison.Ordinal);
        Assert.Equal(
            1,
            Enum.GetValues<CensusCountReason>()
                .Count(r => string.Equals(CensusReadingStrength.Describe(r), described, StringComparison.Ordinal)));
    }

    // ------------------------------------------------------------------ what the plan answers

    [Fact]
    public void ACountOnlyPlanSaysSoRatherThanBlamingTheFolderSize()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.CountOnly();

        Assert.False(plan.TryIdentify("Inbox", isVolatile: false, itemCount: 1, out CensusCountReason reason));
        Assert.Equal(CensusCountReason.PlanIsCountOnly, reason);
    }

    [Fact]
    public void ASelfPruningFolderIsNotBlamedOnTheBudgetEither()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();

        Assert.False(plan.TryIdentify(
            StoreCountTripwire.VolatilePrefix + "Deleted Items", isVolatile: true, itemCount: 3,
            out CensusCountReason reason));
        Assert.Equal(CensusCountReason.SelfPruningFolder, reason);
    }

    [Fact]
    public void AFolderAboveThePerFolderLimitIsTheOneCaseTheOldTextWasRIGHTAbout()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();

        Assert.False(plan.TryIdentify(
            "Archive", isVolatile: false, itemCount: CensusIdentityPlan.DefaultPerFolderLimit + 1,
            out CensusCountReason reason));
        Assert.Equal(CensusCountReason.AbovePerFolderLimit, reason);
    }

    [Fact]
    public void TheSTOREBudgetRunningOutIsADifferentAnswerFromTheFolderBeingTooBig()
    {
        // The two point at different limits: DefaultPerStoreItemBudget and DefaultPerFolderLimit. The folder's own is asked
        // first: a folder that is too large is too large whatever the store has left.
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline(perFolderLimit: 500, perStoreItemBudget: 600);
        Assert.True(plan.TryIdentify("Inbox", false, 400, out _));
        plan.Spend(400);

        Assert.False(plan.TryIdentify("Sent Items", false, 300, out CensusCountReason reason));
        Assert.Equal(CensusCountReason.StoreItemBudgetSpent, reason);

        Assert.False(plan.TryIdentify("Archive", false, 900, out CensusCountReason tooBig));
        Assert.Equal(CensusCountReason.AbovePerFolderLimit, tooBig);
    }

    [Fact]
    public void ARepeatPassNamesTheBaselineRatherThanABudget()
    {
        Dictionary<string, FolderCensus> baseline = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Inbox"] = FolderCensus.WithItems(new[] { Item("a") }),
            ["Archive"] = FolderCensus.CountOnly(6200, CensusCountReason.AbovePerFolderLimit),
        };
        CensusIdentityPlan plan = CensusIdentityPlan.Repeating(baseline);

        Assert.True(plan.TryIdentify("Inbox", false, 1, out _));

        Assert.False(plan.TryIdentify("Archive", false, 6200, out CensusCountReason reason));
        Assert.Equal(CensusCountReason.NotIdentifiedAtBaseline, reason);

        // A folder that the baseline did list and that grew past four times the limit is too large; the baseline is not the
        // reason.
        Assert.False(plan.TryIdentify(
            "Inbox", false, (CensusIdentityPlan.DefaultPerFolderLimit * CensusIdentityPlan.RepeatGrowthHeadroom) + 1,
            out CensusCountReason grown));
        Assert.Equal(CensusCountReason.AbovePerFolderLimit, grown);
    }

    [Fact]
    public void TheCLOCKIsNamedAsTheClockAndCountedSeparately()
    {
        // A folder well inside every limit on size, counted because the time was used up. Blaming its size would point at a
        // number that nobody needs to change.
        TimeSpan elapsed = TimeSpan.Zero;
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => elapsed, identityTimeBudgetMs: 1_000);

        Assert.True(plan.TryIdentify("Inbox", false, 3, out CensusCountReason walked));
        Assert.Equal(CensusCountReason.Walked, walked);

        elapsed = TimeSpan.FromMilliseconds(1_000);
        Assert.False(plan.TryIdentify("Sent Items", false, 3, out CensusCountReason reason));
        Assert.Equal(CensusCountReason.IdentityClockExpired, reason);
        Assert.Equal(1, plan.FoldersDeniedByClock);
        Assert.True(plan.IdentityClockExpired);
    }

    [Fact]
    public void ShouldIdentifyStillAnswersExactlyWhatTryIdentifyDoes()
    {
        // ShouldIdentify is TryIdentify without the reason.
        foreach ((int limit, int budget, bool isVolatile, int count) in new[]
                 {
                     (500, 3_000, false, 10),
                     (500, 3_000, true, 10),
                     (500, 3_000, false, 501),
                     (0, 0, false, 0),
                 })
        {
            CensusIdentityPlan a = CensusIdentityPlan.Baseline(limit, budget);
            CensusIdentityPlan b = CensusIdentityPlan.Baseline(limit, budget);
            Assert.Equal(
                a.ShouldIdentify("Inbox", isVolatile, count),
                b.TryIdentify("Inbox", isVolatile, count, out CensusCountReason reason));
            Assert.Equal(b.ShouldIdentify("Inbox", isVolatile, count), reason == CensusCountReason.Walked);
        }
    }

    // ------------------------------------------------------------------ two readings together

    [Fact]
    public void DegradedIsExactlyIdentifiedThenCounted()
    {
        FolderCensus identified = FolderCensus.WithItems(new[] { Item("a") });
        FolderCensus counted = FolderCensus.CountOnly(1, CensusCountReason.IdentityClockExpired);

        Assert.True(CensusReadingStrength.Degraded(identified, counted));
        Assert.False(CensusReadingStrength.Degraded(counted, identified));
        Assert.False(CensusReadingStrength.Degraded(identified, identified));
        Assert.False(CensusReadingStrength.Degraded(counted, counted));
    }

    [Fact]
    public void ADegradedPairSaysTheAFTERReadingWasTheWeakOne_AndWhy()
    {
        string explained = CensusReadingStrength.Explain(
            FolderCensus.WithItems(new[] { Item("a") }),
            FolderCensus.CountOnly(1, CensusCountReason.TableUnusable));

        Assert.Contains("POST-RUN reading", explained, StringComparison.Ordinal);
        Assert.Contains("WEAKER", explained, StringComparison.Ordinal);
        Assert.Contains(
            CensusReadingStrength.Describe(CensusCountReason.TableUnusable), explained, StringComparison.Ordinal);

        // What the reader can do about it.
        Assert.Contains("re-read this folder", explained, StringComparison.Ordinal);
        Assert.DoesNotContain("BASELINE reading was the weaker", explained, StringComparison.Ordinal);
    }

    [Fact]
    public void AnUPGRADEDPairSaysTheBaselineWasTheWeakOneAndDoesNotAskForARereRead()
    {
        // Nothing can be done about a weak baseline after the run, so no advice is given. It is said, because "both readings
        // were counts" would not be true of this pair.
        string explained = CensusReadingStrength.Explain(
            FolderCensus.CountOnly(1, CensusCountReason.StoreItemBudgetSpent),
            FolderCensus.WithItems(new[] { Item("a") }));

        Assert.Contains("BASELINE reading was the weaker", explained, StringComparison.Ordinal);
        Assert.DoesNotContain("re-read this folder", explained, StringComparison.Ordinal);
    }

    [Fact]
    public void TwoCOUNTSWithTheSameReasonSayItOnce_AndWithDifferentReasonsSayBoth()
    {
        Assert.Contains(
            "Both readings were counts (" + CensusReadingStrength.Describe(CensusCountReason.AbovePerFolderLimit) + ")",
            CensusReadingStrength.Explain(
                FolderCensus.CountOnly(9, CensusCountReason.AbovePerFolderLimit),
                FolderCensus.CountOnly(8, CensusCountReason.AbovePerFolderLimit)),
            StringComparison.Ordinal);

        string mixed = CensusReadingStrength.Explain(
            FolderCensus.CountOnly(9, CensusCountReason.AbovePerFolderLimit),
            FolderCensus.CountOnly(8, CensusCountReason.IdentityClockExpired));
        Assert.Contains("baseline: ", mixed, StringComparison.Ordinal);
        Assert.Contains("after the run: ", mixed, StringComparison.Ordinal);
        Assert.Contains(
            CensusReadingStrength.Describe(CensusCountReason.IdentityClockExpired), mixed, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ what a run prints

    [Fact]
    public void TheLostItemsVerdictNoLongerBlamesABudgetItCannotKnowWasTheCause()
    {
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(
            Census((Watched, "Inbox", FolderCensus.WithItems(new[] { Item("a"), Item("b"), Item("c") }))),
            Census((Watched, "Inbox", FolderCensus.CountOnly(1, CensusCountReason.IdentityClockExpired))),
            Hub);

        string failure = Assert.Single(verdict.Failures);
        Assert.Contains("ITEMS LOST", failure, StringComparison.Ordinal);
        Assert.Contains("WEAKER", failure, StringComparison.Ordinal);
        Assert.Contains(
            CensusReadingStrength.Describe(CensusCountReason.IdentityClockExpired), failure, StringComparison.Ordinal);

        // That names a cause, and here it is not the one.
        Assert.DoesNotContain("folder above the identity budget", failure, StringComparison.Ordinal);
    }

    [Fact]
    public void ADegradedPairWithNOChangeInCountIsNOTED_BecauseTheGuardGotWeakerAndNothingSaidSo()
    {
        // The baseline could tell a mail that was filed from one that was deleted, and the second reading cannot: a mail that
        // went while another came is not seen here. It is a note and no failure, because nothing was seen to go.
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(
            Census((Watched, "Inbox", FolderCensus.WithItems(new[] { Item("a"), Item("b") }))),
            Census((Watched, "Inbox", FolderCensus.CountOnly(2, CensusCountReason.TableUnusable))),
            Hub);

        Assert.False(verdict.Failed);
        Assert.Contains(verdict.Notes, n => n.Contains("weaker reading", StringComparison.Ordinal));
    }

    [Fact]
    public void TheHubIsStillExemptFromAllOfIt()
    {
        // The hub is where the suite writes, and the sweep for tagged items watches it. A note there would come in every run.
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(
            Census((Hub, "Inbox", FolderCensus.WithItems(new[] { Item("a"), Item("b") }))),
            Census((Hub, "Inbox", FolderCensus.CountOnly(2, CensusCountReason.TableUnusable))),
            Hub);

        Assert.False(verdict.Failed);
        Assert.DoesNotContain(verdict.Notes, n => n.Contains("weaker reading", StringComparison.Ordinal));
    }

    [Fact]
    public void AnEqualPairOfCountsStillSaysNothingAtAll()
    {
        // The census reads every mail folder of every store, and most do not change. A line for each would bury the ones that
        // did.
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(
            Census((Watched, "Inbox", FolderCensus.CountOnly(2, CensusCountReason.AbovePerFolderLimit))),
            Census((Watched, "Inbox", FolderCensus.CountOnly(2, CensusCountReason.AbovePerFolderLimit))),
            Hub);

        Assert.False(verdict.Failed);
        Assert.Empty(verdict.Notes);
    }

    // ------------------------------------------------------------------ where the census asks

    [Fact]
    public void TheLiveCensusStillRecordsTheReasonItWasGiven()
    {
        // The census itself needs an Outlook, so this reads its source: without the reason there, the message would be a
        // guess again.
        string source = SourceText.LiveSource("LiveOutlookTestMailer.cs");

        Assert.Contains(
            "plan.TryIdentify(key, isVolatile, count, out CensusCountReason refused)",
            source, StringComparison.Ordinal);
        Assert.Contains("FolderCensus.CountOnly(count, refused)", source, StringComparison.Ordinal);

        // Here the plan said to list the folder, and its table did not read. The plan's reason would be "it was listed".
        Assert.Contains(
            "FolderCensus.CountOnly(count, CensusCountReason.TableUnusable)", source, StringComparison.Ordinal);
        Assert.DoesNotContain("plan.ShouldIdentify(", source, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ helpers

    private static CensusItem Item(string id)
    {
        return new CensusItem(id, "fp-" + id, tagged: false);
    }

    private static Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Census(
        params (string Store, string Folder, FolderCensus Census)[] entries)
    {
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> census =
            new(StringComparer.OrdinalIgnoreCase);
        foreach ((string store, string folder, FolderCensus folderCensus) in entries)
        {
            if (!census.TryGetValue(store, out IReadOnlyDictionary<string, FolderCensus>? byFolder))
            {
                byFolder = new Dictionary<string, FolderCensus>(StringComparer.OrdinalIgnoreCase);
                census[store] = byFolder;
            }

            ((Dictionary<string, FolderCensus>)byFolder)[folder] = folderCensus;
        }

        return census;
    }
}
