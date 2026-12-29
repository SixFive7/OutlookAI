using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Where a mailbox's numbers come from (question 260): from one table per mailbox, all of them in one question, and from Outlook folder
/// by folder only where there is no table. Both say the same.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class WholeMailboxCountTests
{
    [Fact]
    public void ASearchOverEverything_AsksForAllTablesAtOnce_AndOutlookForNoFolder()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.DataFile("Archive").Holding(world, "Inbox", 4);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.Before = (step, _) => Assert.False(step == "folders" && world.TablesAsked == 0, "Outlook was asked folder by folder");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal((1, "alice@example.com, Archive"), (world.TablesAsked, string.Join(", ", world.Counted)));
    }

    [Fact]
    public void AMailboxThatGivesNoTable_IsAskedOfOutlook_AndJudgedAsTheOthersAre()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder other = world.DataFile("Archive").Holding(world, "Inbox", 4);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.GivesNoTable = m => m == other.Mailbox;
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal((1, "alice@example.com, Archive"), (world.TablesAsked, string.Join(", ", world.Counted)));

        world.Put(other, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = Working();
        Assert.Equal(("behind", "Archive"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Store));
    }

    [Fact]
    public void ATableQuestionThatFails_LeavesNothingUnjudged()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.GivesNoTable = _ => throw new InvalidOperationException("the helper ended");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal((1, "alice@example.com"), (world.TablesAsked, string.Join(", ", world.Counted)));
    }

    /// <summary>A table is opened by the mailbox's id alone, which the two entries of a mailbox that is listed twice share.</summary>
    [Fact]
    public void AMailboxOutlookListsTwice_IsAskedOfOutlook_WhichKnowsItsEntry()
    {
        SearchWorld world = SearchAnswerOrRefusalTests.ListedTwice(out Mailbox own, out _);
        world.PutIndexed(own.Holding(world, "Inbox", 3), "invoice one", Noon.AddDays(-2));
        List<string> asked = new();
        world.GivesNoTable = m =>
        {
            asked.Add(m.Name);
            return false;
        };
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal(new[] { "alice@example.com" }, asked);
    }

    [Fact]
    public void TheNumberOfMailsInOneMailbox_ComesFromItsTableToo()
    {
        SearchWorld world = OneDataFile(out Folder inbox, mails: 7);
        using MailService service = world.Service();

        Assert.Equal(7, service.CountMails(TestFolders.WithRoots(new[] { inbox.Mailbox.Detail })[0]));
        Assert.Equal(1, world.TablesAsked);
    }
}
