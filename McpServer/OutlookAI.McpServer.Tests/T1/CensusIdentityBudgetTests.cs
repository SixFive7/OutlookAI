// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How long the census of one mailbox may read mails one by one before it only counts the rest. Every folder is still
/// counted, so the guard against lost mail watches all of them. Without a limit of its own, a slow walk would run until the
/// limit of the whole call ended the census, and the live tests would refuse to start.
/// <para>
/// 120 s is a ceiling: a pass over a real profile of five mailboxes took 16.9 s. One that is too low ends work that goes
/// well; one that is too high costs nothing.
/// </para>
/// </summary>
public sealed class CensusIdentityBudgetTests
{
    [Fact]
    public void TheIdentityTimeBudgetIsAHundredAndTwentySeconds()
    {
        Assert.Equal(120_000, CensusIdentityPlan.DefaultIdentityTimeBudgetMs);
    }

    [Fact]
    public void TheSizeBudgets_AreFiveThousandAFolderAndTwentyFiveThousandAStore()
    {
        // They decide which folders can be compared mail by mail, and so what the guard can prove.
        Assert.Equal(5_000, CensusIdentityPlan.DefaultPerFolderLimit);
        Assert.Equal(25_000, CensusIdentityPlan.DefaultPerStoreItemBudget);
        Assert.Equal(4, CensusIdentityPlan.RepeatGrowthHeadroom);
    }

    [Fact]
    public void WhileTheBudgetHasTimeLeft_FoldersAreStillWalked()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.FromMilliseconds(119_999));

        Assert.True(plan.TryIdentify("Inbox", isVolatile: false, itemCount: 170, out _));
        Assert.Equal(0, plan.FoldersDeniedByClock);
        Assert.False(plan.IdentityClockExpired);
    }

    [Fact]
    public void OnceTheBudgetIsSpent_TheFolderIsCountedRatherThanWalked()
    {
        // Counted and not skipped: the folder is still watched, with a weaker reading.
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.FromMilliseconds(120_000));

        Assert.False(plan.TryIdentify("Inbox", isVolatile: false, itemCount: 170, out _));
        Assert.False(plan.TryIdentify("Postvak IN", isVolatile: false, itemCount: 50, out _));
        Assert.Equal(2, plan.FoldersDeniedByClock);
        Assert.True(plan.IdentityClockExpired);
    }

    [Fact]
    public void ACensusThatRanOutOfTime_SaysSoInItsOwnLine()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.FromMilliseconds(120_000));
        plan.NoteFolderMeasured();
        plan.TryIdentify("Inbox", false, 170, out _);

        Assert.Contains("IDENTITY TIME BUDGET EXPIRED (120 s)", plan.Describe(), StringComparison.Ordinal);
        Assert.Contains("1 folder(s) counted instead of walked", plan.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ACensusThatFinishedInsideItsBudget_SaysNothingAboutTheClock()
    {
        // Said only when it happened: nobody notices a line that is missing.
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();
        plan.NoteFolderMeasured();
        plan.TryIdentify("Inbox", false, 170, out _);
        plan.Spend(170);

        Assert.DoesNotContain("TIME BUDGET", plan.Describe(), StringComparison.Ordinal);
        Assert.Equal(0, plan.FoldersDeniedByClock);
    }

    [Fact]
    public void TheClockNeverDeniesAFolderThePlanWasNotGoingToWalkAnyway()
    {
        // It counts the folders that were to be walked and for which the time was gone. A folder above the size limit,
        // Deleted Items and a store that is only counted were never to be walked.
        CensusIdentityPlan expired = CensusIdentityPlan.WithClock(() => TimeSpan.FromMilliseconds(600_000));

        Assert.False(expired.TryIdentify("Archive", isVolatile: false, itemCount: 6200, out _));
        Assert.False(expired.TryIdentify(StoreCountTripwire.VolatilePrefix + "Deleted Items", true, 12, out _));
        Assert.Equal(0, expired.FoldersDeniedByClock);
    }

    [Fact]
    public void TheRepeatPassIsBoundedByTheSameClock()
    {
        // The second pass comes at the end of a run of half an hour, when Outlook is most likely to have become slow.
        Dictionary<string, FolderCensus> baseline = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Inbox"] = FolderCensus.WithItems(new[] { new CensusItem("id-1", "fp-1", false) }),
        };

        CensusIdentityPlan inTime = CensusIdentityPlan.RepeatingWithClock(baseline, () => TimeSpan.Zero);
        CensusIdentityPlan expired = CensusIdentityPlan.RepeatingWithClock(
            baseline, () => TimeSpan.FromMilliseconds(120_000));

        Assert.True(inTime.TryIdentify("Inbox", false, 1, out _));
        Assert.False(expired.TryIdentify("Inbox", false, 1, out _));
        Assert.Equal(1, expired.FoldersDeniedByClock);
    }

    [Fact]
    public void TheStaJoinAboveTheBudgetIsStrictlyLargerThanTheBudget()
    {
        // As long as the identity walk, the limit of the whole call would end it before its own limit does. It is that limit
        // and the three minutes that every other call gets.
        TimeSpan identity = TimeSpan.FromMilliseconds(CensusIdentityPlan.DefaultIdentityTimeBudgetMs);

        Assert.Equal(TimeSpan.FromMinutes(3), LiveOutlookTestMailer.DefaultStaBudget);
        Assert.True(
            LiveOutlookTestMailer.CensusStaBudget > identity,
            "the census STA join must outlive the identity budget it contains");
        Assert.Equal(identity + LiveOutlookTestMailer.DefaultStaBudget, LiveOutlookTestMailer.CensusStaBudget);
        Assert.Equal(300d, LiveOutlookTestMailer.CensusStaBudget.TotalSeconds);

        // After the walk gives up, the tree still has to be read and every folder counted, and that gets the ordinary time.
        Assert.True(
            LiveOutlookTestMailer.CensusStaBudget - identity >= TimeSpan.FromMinutes(3),
            "the counting half of the census gets less than the ordinary three minutes");
    }

    [Fact]
    public void TheCensusReallyRunsUnderTheCensusJoin_ReadOutOfTheCompiledIl()
    {
        // CaptureMailFolderCensus is COM from top to bottom, so no test here can run it. Under the ordinary three minutes the
        // walk's limit of 120 s would lose its room, and nothing else would show it. So this reads the compiled method.
        MethodInfo census = typeof(LiveOutlookTestMailer).GetMethod(
            nameof(LiveOutlookTestMailer.CaptureMailFolderCensus),
            BindingFlags.Public | BindingFlags.Static)!;

        Assert.Contains(
            IlReader.Read(census, withFields: true),
            i => i.Field?.Name == nameof(LiveOutlookTestMailer.CensusStaBudget)
                && i.Field.DeclaringType == typeof(LiveOutlookTestMailer));
    }
}
