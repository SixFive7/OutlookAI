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
    public void TheSizeBudgetsAreTheOnesQ9bDecided()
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

        Assert.True(plan.ShouldIdentify("Inbox", isVolatile: false, itemCount: 170));
        Assert.Equal(0, plan.FoldersDeniedByClock);
        Assert.False(plan.IdentityClockExpired);
    }

    [Fact]
    public void OnceTheBudgetIsSpent_TheFolderIsCountedRatherThanWalked()
    {
        // Counted and not skipped: the folder is still watched, with a weaker reading.
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.FromMilliseconds(120_000));

        Assert.False(plan.ShouldIdentify("Inbox", isVolatile: false, itemCount: 170));
        Assert.False(plan.ShouldIdentify("Postvak IN", isVolatile: false, itemCount: 50));
        Assert.Equal(2, plan.FoldersDeniedByClock);
        Assert.True(plan.IdentityClockExpired);
    }

    [Fact]
    public void ACensusThatRanOutOfTime_SaysSoInItsOwnLine()
    {
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.FromMilliseconds(120_000));
        plan.NoteFolderMeasured();
        plan.ShouldIdentify("Inbox", false, 170);

        Assert.Contains("IDENTITY TIME BUDGET EXPIRED (120 s)", plan.Describe(), StringComparison.Ordinal);
        Assert.Contains("1 folder(s) counted instead of walked", plan.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ACensusThatFinishedInsideItsBudget_SaysNothingAboutTheClock()
    {
        // Said only when it happened: nobody notices a line that is missing.
        CensusIdentityPlan plan = CensusIdentityPlan.Baseline();
        plan.NoteFolderMeasured();
        plan.ShouldIdentify("Inbox", false, 170);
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

        Assert.False(expired.ShouldIdentify("Archive", isVolatile: false, itemCount: 6200));
        Assert.False(expired.ShouldIdentify(StoreCountTripwire.VolatilePrefix + "Deleted Items", true, 12));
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

        Assert.True(inTime.ShouldIdentify("Inbox", false, 1));
        Assert.False(expired.ShouldIdentify("Inbox", false, 1));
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
            StaticFieldsReadBy(census),
            field => field.Name == nameof(LiveOutlookTestMailer.CensusStaBudget)
                && field.DeclaringType == typeof(LiveOutlookTestMailer));
    }

    /// <summary>
    /// Every static field that a method loads, from its compiled code. <c>ldsfld</c> is 0x7E and a 4-byte token whose high
    /// byte is 0x04, the table of fields. Asking for that byte and resolving the token keeps other bytes from being read as
    /// one.
    /// </summary>
    private static List<FieldInfo> StaticFieldsReadBy(MethodInfo method)
    {
        byte[] il = method.GetMethodBody()!.GetILAsByteArray()!;
        List<FieldInfo> loaded = new();
        for (int i = 0; i + 4 < il.Length; i++)
        {
            if (il[i] != 0x7E || il[i + 4] != 0x04)
            {
                continue;
            }

            int token = il[i + 1] | (il[i + 2] << 8) | (il[i + 3] << 16) | (il[i + 4] << 24);
            try
            {
                FieldInfo? field = method.Module.ResolveField(token);
                if (field != null)
                {
                    loaded.Add(field);
                }
            }
            catch (ArgumentException)
            {
                // The bytes only looked like an ldsfld.
            }
        }

        return loaded;
    }
}
