// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The count guard reads the list of a mail folder a second time when the first read failed. A folder that was listed before
/// a run and only counted after it cannot show that one mail went while another came. The real
/// <see cref="LiveOutlookTestMailer.CaptureFolder"/> runs here on a stand-in for Outlook's folder and its table.
/// </summary>
public sealed class CensusFolderReadTwiceTests
{
    /// <summary>A folder with three mails.</summary>
    private static StandInFolder Folder(int tableFailures)
    {
        StandInFolder inbox = new StandInStore("hub@example.invalid").Inbox;
        inbox.TableFailures = tableFailures;
        foreach (string subject in new[] { "first", "second", "third" })
        {
            inbox.Put(subject, "IPM.Note");
        }

        return inbox;
    }

    private static IEnumerable<string> IdsOf(StandInFolder folder) => folder.Held.Select(mail => mail.EntryID);

    [Fact]
    public void AFolderWhoseListFailsOnce_IsListedAtTheSecondRead()
    {
        StandInFolder folder = Folder(tableFailures: 1);
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.Zero);

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(folder, "Inbox", isVolatile: false, plan);

        Assert.True(census.HasIdentities, "the folder was only counted: " + census.CountReason);
        Assert.Equal(IdsOf(folder), census.Items!.Select(i => i.Id));
        Assert.Equal(2, folder.TablesAsked);
        Assert.Equal(0, plan.FoldersDegradedToCount);
        Assert.Equal(1, plan.MeasuredFolders);
        Assert.Equal(1, plan.IdentifiedFolders);
    }

    [Fact]
    public void AMailThatArrivesDuringTheFirstRead_IsInTheSecond()
    {
        StandInFolder folder = Folder(tableFailures: 0);
        folder.AfterTheFirstTable = () => folder.Put("fourth", "IPM.Note");

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(
            folder, "Inbox", isVolatile: false, CensusIdentityPlan.WithClock(() => TimeSpan.Zero));

        Assert.Equal(4, folder.Held.Count);
        Assert.Equal(IdsOf(folder), census.Items?.Select(i => i.Id));
    }

    [Fact]
    public void AFolderWhoseListFailsTwice_IsCounted_AndSaysWhy()
    {
        StandInFolder folder = Folder(tableFailures: 2);
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.Zero);

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(folder, "Inbox", isVolatile: false, plan);

        Assert.False(census.HasIdentities);
        Assert.Equal(3, census.Count);
        Assert.Equal(CensusCountReason.TableUnusable, census.CountReason);
        Assert.Equal(2, folder.TablesAsked);
        Assert.Equal(1, plan.FoldersDegradedToCount);
    }

    [Fact]
    public void AFolderWhoseListReads_IsReadOnce()
    {
        StandInFolder folder = Folder(tableFailures: 0);

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(
            folder, "Inbox", isVolatile: false, CensusIdentityPlan.WithClock(() => TimeSpan.Zero));

        Assert.True(census.HasIdentities);
        Assert.Equal(1, folder.TablesAsked);
    }
}
