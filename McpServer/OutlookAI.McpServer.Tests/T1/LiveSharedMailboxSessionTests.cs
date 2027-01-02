// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The rules of the Exchange VM's shared-mailbox session (<see cref="LiveSharedMailboxTests"/>): whose items may outlive
/// their run (<see cref="LiveKeptItems"/>), and what the host's scripts share with the tests.
/// </summary>
public sealed class LiveSharedMailboxSessionTests
{
    [Fact]
    public void ItemsAreKept_OnlyInARecordedRunInTheTestAccount()
    {
        Assert.Null(LiveKeptItems.RefusalFor(LiveMachineProfile.ExchangeTestAccount, recorded: true));
        Assert.Contains("the host recorded", LiveKeptItems.RefusalFor(LiveMachineProfile.ExchangeTestAccount, recorded: false), StringComparison.Ordinal);
        foreach (LiveMachineProfile profile in Enum.GetValues<LiveMachineProfile>().Where(p => p != LiveMachineProfile.ExchangeTestAccount))
        {
            Assert.Contains("only in the Exchange VM's test account", LiveKeptItems.RefusalFor(profile, recorded: true), StringComparison.Ordinal);
        }

        // Nothing in this process asked for it, so a run sweeps.
        Assert.Null(LiveKeptItems.Why);
        string line = LiveKeptItems.Line("oair20261228170000", "the next run reads them");
        Assert.StartsWith(LiveKeptItems.Kept + ":", line, StringComparison.Ordinal);
        Assert.Contains("oair20261228170000", line, StringComparison.Ordinal);
    }

    [Fact]
    public void TheEndOfARun_KeepsItsItems_OnlyWhenNoOutlookEndedUnexpectedly()
    {
        string[] sweep = SourceText.Lines(SourceText.LiveSource("LiveArtifactSweep"));
        string end = SourceText.CodeOnly(SourceText.MemberBody(sweep, "public static void AtCollectionEnd(", "    ", "LiveArtifactSweep"));
        int kept = end.IndexOf("if (ends.Count == 0 && LiveKeptItems.Why is string why)", StringComparison.Ordinal);
        int asked = end.IndexOf("TakeUnexpectedEnds()", StringComparison.Ordinal);
        Assert.True(asked >= 0 && kept > asked, "the end of a run keeps its items without asking how Outlook ended");
        Assert.Equal(1, end.Split("LiveKeptItems.Why").Length - 1);
        Assert.True(kept < end.IndexOf("ProveNoTaggedArtifactRemains(", StringComparison.Ordinal));
    }

    [Fact]
    public void OnlyTheSeedingTest_KeepsItems_AndOnlyOnceItHasThemAll()
    {
        string[] callers = Directory.GetFiles(Path.Combine(RepoPaths.TestProjectDir(), "T2"), "*.cs")
            .Where(f => File.ReadAllText(f).Contains("LiveKeptItems.KeepForTheNextRun(", StringComparison.Ordinal))
            .Select(SourceText.TypeIn).Distinct().ToArray();
        Assert.Equal(new[] { "LiveSharedMailboxTests" }, callers);

        // A run that keeps its items before the last one is in place leaves the next run half of what it reads.
        string seeding = string.Join("\n", SourceText.Lines(SourceText.LiveSource("LiveSharedMailboxTests")));
        int keeps = seeding.IndexOf("LiveKeptItems.KeepForTheNextRun(", StringComparison.Ordinal);
        foreach (string step in new[] { "LiveInboxArrival.WaitFor(", ".MoveMail(" })
        {
            int last = seeding.LastIndexOf(step, StringComparison.Ordinal);
            Assert.True(last >= 0 && last < keeps, "the items are kept before the last " + step);
        }
    }

    [Fact]
    public void TheTestbedsScripts_NameTheMailsAndFoldersTheFirstRunLeaves()
    {
        string settings = Host("New-LiveTestSettings.ps1");
        Assert.Contains("$script:SharedNestedFolder = '" + LiveSharedMailboxTests.NestedFolder + "'", settings, StringComparison.Ordinal);
        Assert.Contains("$script:SharedParentFolder = '" + LiveSharedMailboxTests.ParentFolder + "'", settings, StringComparison.Ordinal);
        Assert.Contains(
            "$SharedMailboxMails = " + (LiveSharedMailboxTests.InboxMails + LiveSharedMailboxTests.NestedMails) + "\n",
            Host("Invoke-LiveTierOnGuest.ps1").ReplaceLineEndings("\n"),
            StringComparison.Ordinal);

        static string Host(string name) => File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "host", name));
    }
}
