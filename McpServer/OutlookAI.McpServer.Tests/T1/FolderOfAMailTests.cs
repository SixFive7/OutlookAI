// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The folder that <c>read</c> and a hit name for a mail. Every tool prints it in one way, so that what one tool says can be
/// given to another.
/// </summary>
public sealed class FolderOfAMailTests
{
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ReadPrintsItsFolder_AsTheOtherToolsDo_NamesJoinedBySlash_WithoutTheStoreOrOutlooksEscapes()
    {
        // Outlook's own FolderPath has the store's name, backslashes and Outlook's escapes. Every tool prints the names of the
        // folder joined by '/', and the store stands beside it.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of today");
        world.ReadAs = (mail, _) => Detail(mail, inbox, "text", "\\\\" + inbox.Mailbox.Name + "\\Inbox\\Projects\\a%2Fb 50%25");
        using MailService service = world.Service();

        HitSummary hit = Assert.Single(service.Search(Request()).Hits);
        ReadOutcome read = service.Read(hit.Id!);

        Assert.Equal("Inbox/Projects/a/b 50%", read.Folder);
        Assert.Equal(inbox.Mailbox.Name, read.Store);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ALiveHitPrintsItsFolder_AsAnIndexHitDoes_TheWholePath_AndItsOwnNameOnlyWhenThePathIsUnknown()
    {
        // A hit from the check of new mail or the walk of a conversation shows its folder as a hit from the index does. It shows
        // the folder's own name only where no path came with it.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Inbox/Projects/50% off", 0);
        Folder unknown = inbox.Mailbox.Holding(world, "Inbox/Projects/Somewhere", 0);
        unknown.PathUnknown = true;
        world.Put(projects, "invoice that was filed");
        world.Put(unknown, "invoice that is somewhere");
        using MailService service = world.Service();

        IReadOnlyList<HitSummary> hits = service.Search(Request(folderId: inbox.Id)).Hits;

        Assert.Equal("Inbox/Projects/50% off", Assert.Single(hits, h => h.Subject == "invoice that was filed").Folder);
        Assert.Equal("Somewhere", Assert.Single(hits, h => h.Subject == "invoice that is somewhere").Folder);
        Assert.All(hits, h => Assert.Equal("live", h.Source));
    }

    [Theory]
    [InlineData("\\\\alice@example.com\\Inbox", "alice@example.com", "Inbox")]
    [InlineData("\\\\alice@example.com", "alice@example.com", "")]
    [InlineData("\\\\Outlook Data File\\Inbox\\Sub", "Outlook Data Fil", "Inbox/Sub")]
    public void ReadsFolder_IsTheStoreRelativePath(string outlookFolderPath, string store, string expected)
    {
        // The third: the display name of an ANSI PST is one character shorter than its root folder's, and the first part is
        // dropped all the same.
        Assert.Equal(expected, MailService.DescribeReadFolder(outlookFolderPath, store));
        Assert.Null(MailService.DescribeReadFolder(null, store));
    }
}
