// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which folders the census of a mailbox reads mail by mail, and which it only counts. The pass after a run repeats the
/// choices of the one before it: a folder that was read at one end and counted at the other cannot be compared mail by mail.
/// </summary>
public sealed class CensusIdentityPlanTests
{
    private static FolderCensus Walked(int items)
    {
        List<CensusItem> list = new(items);
        for (int i = 0; i < items; i++)
        {
            list.Add(new CensusItem("id-" + i, "fp-" + i, false));
        }

        return FolderCensus.WithItems(list);
    }

    [Fact]
    public void ABaselinePlan_WalksSmallOrdinaryFoldersAndCountsTheRest()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();

        Assert.True(plan.TryIdentify("Inbox", isVolatile: false, itemCount: 170, out _));
        Assert.False(
            plan.TryIdentify("Archive", isVolatile: false, itemCount: CensusIdentityPlan.DefaultPerFolderLimit + 1, out _));
    }

    [Fact]
    public void ABaselinePlan_WalksAFolderOfFiveThousandItems_AndCountsOneOfFiveThousandAndOne()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();

        Assert.True(plan.TryIdentify("Sent Items", isVolatile: false, itemCount: 5_000, out CensusCountReason walked));
        Assert.Equal(CensusCountReason.Walked, walked);
        Assert.False(plan.TryIdentify("Archive", isVolatile: false, itemCount: 5_001, out CensusCountReason counted));
        Assert.Equal(CensusCountReason.AbovePerFolderLimit, counted);
    }

    [Fact]
    public void ABaselinePlan_SpendsTwentyFiveThousandItemsInAStore_AndCountsTheNextFolder()
    {
        // Five full folders use up the store's 25,000. The next folder is counted for that reason and not for its size. An
        // empty one is still read: that costs nothing.
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();
        for (int i = 0; i < 5; i++)
        {
            Assert.True(plan.TryIdentify("Folder " + i, isVolatile: false, itemCount: 5_000, out _));
            plan.Spend(5_000);
        }

        Assert.False(plan.TryIdentify("Folder 5", isVolatile: false, itemCount: 1, out CensusCountReason reason));
        Assert.Equal(CensusCountReason.StoreItemBudgetSpent, reason);
        Assert.True(plan.TryIdentify("Outbox", isVolatile: false, itemCount: 0, out _));
        Assert.Equal(25_000, plan.IdentifiedItems);
        Assert.Contains("25000 item(s) identified", plan.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ARepeatPlan_WalksAFolderThatGrewToTwentyThousand_AndCountsOneThatGrewPastIt()
    {
        // The second pass does not look at the store's limit. What bounds it is four times the limit of a folder.
        Dictionary<string, FolderCensus> baseline = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Sent Items"] = Walked(3),
        };

        CensusIdentityPlan plan = CensusIdentityPlan.Repeating(baseline);

        Assert.True(plan.TryIdentify("Sent Items", false, 20_000, out _));
        Assert.False(plan.TryIdentify("Sent Items", false, 20_001, out CensusCountReason reason));
        Assert.Equal(CensusCountReason.AbovePerFolderLimit, reason);
    }

    [Fact]
    public void ABaselinePlan_NeverWalksASelfPruningFolder()
    {
        // Deleted Items is the largest folder of most mailboxes, and Outlook empties it by itself, so a loss there proves
        // nothing.
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();

        Assert.False(plan.TryIdentify(StoreCountTripwire.VolatilePrefix + "Deleted Items", true, 12, out _));
    }

    [Fact]
    public void ABaselinePlan_StopsWhenTheStoreBudgetIsSpent()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline(perFolderLimit: 100, perStoreItemBudget: 150);

        Assert.True(plan.TryIdentify("A", false, 100, out _));
        plan.Spend(100);
        Assert.True(plan.TryIdentify("B", false, 50, out _));
        plan.Spend(50);
        Assert.False(plan.TryIdentify("C", false, 1, out _));

        Assert.Equal(2, plan.IdentifiedFolders);
        Assert.Equal(150, plan.IdentifiedItems);
        Assert.Contains("150 item(s)", plan.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ARepeatPlan_WalksExactlyWhatTheBaselineWalked()
    {
        Dictionary<string, FolderCensus> baseline = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Inbox"] = Walked(3),
            ["Archive"] = FolderCensus.CountOnly(6200, CensusCountReason.AbovePerFolderLimit),
        };

        CensusIdentityPlan plan = CensusIdentityPlan.Repeating(baseline);

        Assert.True(plan.TryIdentify("Inbox", false, 3, out _));
        Assert.False(plan.TryIdentify("Archive", false, 6200, out _));
        Assert.False(plan.TryIdentify("A folder that did not exist before", false, 1, out _));
    }

    [Fact]
    public void ARepeatPlan_IgnoresTheBudgetButNotUnboundedGrowth()
    {
        // A folder that got mail during the run is still read, or the two passes could not be compared. Past four times the
        // limit it is counted, which says less and nothing wrong.
        Dictionary<string, FolderCensus> baseline = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Inbox"] = Walked(2),
        };

        CensusIdentityPlan plan = CensusIdentityPlan.Repeating(baseline, perFolderLimit: 100);

        Assert.True(plan.TryIdentify("Inbox", false, 400, out _));
        Assert.False(plan.TryIdentify("Inbox", false, 401, out _));
    }

    [Fact]
    public void ThePlanRecordsHowFarACensusGot_SoATimeoutCanSayWhereItStopped()
    {
        // When the census does not come back in time, these counters are all that can still be read. They tell a slow folder
        // tree from a slow walk over the mails.
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();

        plan.NoteFolderMeasured();
        plan.NoteFolderMeasured();
        plan.NoteFolderMeasured();
        plan.Spend(12);
        plan.NoteDegradedToCount();

        Assert.Equal(3, plan.MeasuredFolders);
        Assert.Equal(1, plan.FoldersDegradedToCount);
        Assert.Contains("3 folder(s) measured", plan.Describe(), StringComparison.Ordinal);
        Assert.Contains("12 item(s) identified", plan.Describe(), StringComparison.Ordinal);
        Assert.Contains("1 folder(s) fell back to counting", plan.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void APlanThatWalkedEverythingItWantedTo_SaysNothingAboutFallbacks()
    {
        // A table without its columns would end the reading mail by mail in every folder. That is said when it happens,
        // because nobody notices a line that is missing.
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();
        plan.NoteFolderMeasured();
        plan.Spend(4);

        Assert.DoesNotContain("fell back", plan.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ACountOnlyPlan_WalksNothing()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.CountOnly();

        Assert.False(plan.TryIdentify("Inbox", false, 1, out _));

        // Not even an empty folder, which a baseline plan does read: reading it marks it as compared mail by mail.
        Assert.False(plan.TryIdentify("Outbox", false, 0, out _));
        Assert.Equal(0, plan.IdentifiedFolders);
        Assert.Equal(0, plan.IdentifiedItems);
    }
}
