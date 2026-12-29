using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Two mailboxes of one profile can have one name: two data files, or a data file called as a shared mailbox is. A tool goes by a mailbox's
/// own id wherever one is known. By a name alone it takes none of the two.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class MailboxesOfOneNameTests
{
    private const string OneName = "Outlook Data File";

    [Fact]
    public void ArchiveMail_MovesAMailToTheArchiveFolderOfItsOwnMailbox_AndNamesTheOnesItMade()
    {
        SearchWorld world = new();
        Mailbox first = world.DataFile(OneName, at: @"C:\Data\One.pst"), second = world.DataFile(OneName, at: @"C:\Data\Two.pst");
        Mail inFirst = world.Put(first.Holding(world, "Inbox", 0), "one"), inSecond = world.Put(second.Holding(world, "Inbox", 0), "two");
        using MailService service = world.Service();

        ArchiveMailOutcome outcome = service.ArchiveMail(new[] { inSecond.EntryId, inFirst.EntryId });

        Assert.All(outcome.Items, i => Assert.Null(i.Error));
        Assert.Equal(new[] { second["Archive"].Id, first["Archive"].Id }, outcome.Items.Select(i => i.ToFolderId));
        Assert.Equal(new[] { "one", "two" }, new[] { first, second }.Select(m => Assert.Single(m["Archive"].InOutlook).Subject));
        Assert.Equal(new[] { OneName + "/Archive", OneName + "/Archive" }, outcome.CreatedFolders);
        Assert.Equal(new[] { first.Id, second.Id }.Order(), outcome.ArchiveFolders!.Select(f => f.StoreId!).Order());
    }

    [Fact]
    public void AHitOfASharedMailbox_IsItsOwn_WhateverElseHasItsName()
    {
        SearchWorld world = new();
        Mailbox elsewhere = world.DataFile("Sales", at: @"C:\Data\Sales of last year.pst");
        elsewhere.Holding(world, "Inbox", 1);
        elsewhere.Holding(world, "Archive/Orders", 1);
        Mailbox alice = world.Account("alice@example.com", "AA10", "1a2b"), sales = world.Shared("Sales", "AA20", alice);
        alice.Holding(world, "Inbox", 1);
        Folder inbox = sales.Holding(world, "Inbox", 1), orders = sales.Holding(world, "Archive/Orders", 1);
        world.PutIndexed(inbox, "invoice at the top", Noon.AddDays(-2));
        world.PutIndexed(orders, "invoice further down", Noon.AddDays(-3));
        using MailService service = world.Service();

        SearchOutcome found = service.Search(Request());

        Assert.Equal(new[] { "invoice at the top", "invoice further down" }, Subjects(found));
        Assert.All(found.Hits, h => Assert.Equal(("Sales", sales.Id), (h.Store, h.StoreId)));
        MoveMailOutcome moved = service.MoveMail(found.Hits.Select(h => h.Id).ToList(), sales.Holding(world, "Filed", 0).Id);
        Assert.All(moved.Items, i => Assert.Null(i.Error));
        Assert.Equal(2, sales["Filed"].InOutlook.Count);
    }

    [Fact]
    public void ANameAlone_FindsTheOneMailboxThatHasIt_AndNoneOfTwo()
    {
        ComStoreDetail first = new(OneName, "AA01", 3, false), second = new(OneName, "AA02", 3, false), other = new("Other", "AA03", 3, false);

        // One mailbox in two entries of one name: the entry Outlook keeps on this PC stands for it.
        ComStoreDetail online = new("alice@example.com", "AA04", 1, false), cached = new("Alice@example.com", "AA04", 0, true);
        ComStoreDetail[] stores = { first, online, second, cached, other };

        Assert.Equal((4, null), Named("other"));
        Assert.Equal((3, null), Named("alice@example.com"));
        Assert.Equal((-1, StoreTwins.NameNotUnique), Named(OneName));
        Assert.Equal((-1, "StoreNotFound"), Named("Nobody's"));

        (int, string?) Named(string name) => (StoreTwins.OnlyOneNamed(stores, name, out string? error), error);
    }

    [Fact]
    public void WhereANameIsAllThereIs_AndTwoHaveIt_TheAnswerSaysSo()
    {
        string hit = LocateFailureAdvice.Describe("url:StoreNameNotUnique fallback:StoreNameNotUnique");
        Assert.Contains("More than one open mailbox has the name", hit, StringComparison.Ordinal);
        Assert.Contains("storeId from list_accounts as store_id", hit, StringComparison.Ordinal);

        string archive = MailService.DescribeArchiveResolutionFailure(OneName, StoreTwins.NameNotUnique);
        Assert.Contains("More than one open mailbox is called '" + OneName + "'", archive, StringComparison.Ordinal);
        Assert.Contains("Nothing was moved", archive, StringComparison.Ordinal);
    }
}
