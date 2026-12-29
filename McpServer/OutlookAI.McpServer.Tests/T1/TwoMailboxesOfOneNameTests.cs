using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook shows two data files that were each called "Archive" under that one name. A search tells them apart by their ids
/// everywhere, also in its check of new mail: which mailbox is read, from when on, and whether a new mail is the one the index
/// already gave. So does <c>archive_mail</c>, and so does what is done with a hit. By a name alone neither of the two is taken.
/// Driven through the service over a <see cref="SearchWorld"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class TwoMailboxesOfOneNameTests
{
    private const string Name = "Archive";

    /// <summary><c>MailService.SweepSafetyMargin</c>, which is private and taken off every start.</summary>
    private static readonly TimeSpan Margin = TimeSpan.FromMinutes(10);

    /// <summary>Both hold three old mails, all in the index, so the index stands equally far in the two.</summary>
    private static SearchWorld TwoArchives(out Mailbox one, out Mailbox two)
    {
        SearchWorld world = new();
        one = world.DataFile(Name, at: @"C:\Data\2024\Archive.pst");
        two = world.DataFile(Name, at: @"C:\Data\2025\Archive.pst");
        one.Holding(world, "Inbox", 3);
        two.Holding(world, "Inbox", 3);
        Assert.NotEqual(one.Id, two.Id);
        return world;
    }

    [Fact]
    public void ASearchOfOne_ReadsNewMailOfThatOneAlone()
    {
        SearchWorld world = TwoArchives(out Mailbox one, out Mailbox two);
        two.Holding(world, "Sent Items", 2);
        world.Put(one["Inbox"], "invoice for the one");
        world.Put(two["Inbox"], "invoice for the two");
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request(one.Id));

        HitSummary hit = Assert.Single(answer.Hits);
        Assert.Equal(("invoice for the one", one.Id), (hit.Subject, hit.StoreId));
        Assert.Equal(one.StoreEntryId, Assert.Single(world.Swept).OnlyStore);
        Assert.Equal(1, answer.Sweep!.FoldersSwept);
    }

    [Fact]
    public void ASearchOfTheOther_IsNotAnsweredWithTheFirstOnesNewMail()
    {
        // The index stands equally far in both.
        SearchWorld world = TwoArchives(out Mailbox one, out Mailbox two);
        world.Put(one["Inbox"], "invoice for the one");
        world.Put(two["Inbox"], "invoice for the two");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice for the one" }, Subjects(service.Search(Request(one.Id))));
        Assert.Equal(new[] { "invoice for the two" }, Subjects(service.Search(Request(two.Id))));
        Assert.Equal(new[] { one.StoreEntryId, two.StoreEntryId }, world.Swept.Select(s => s.OnlyStore));

        // One folder goes by its own id, and stands in one of the two.
        HitSummary hit = Assert.Single(service.Search(Request(folderId: two["Inbox"].Id)).Hits);
        Assert.Equal(("invoice for the two", two.Id), (hit.Subject, hit.StoreId));
    }

    [Fact]
    public void EachOfTheTwo_AnswersWithItsOwnFoldersAndMail()
    {
        SearchWorld world = TwoArchives(out Mailbox one, out Mailbox two);
        two.Holding(world, "Sent Items", 2);
        world.Put(one["Inbox"], "invoice for the one");
        world.Put(two["Inbox"], "invoice for the two", Noon.AddMinutes(-1));
        using MailService service = world.Service();

        SearchOutcome both = service.Search(Request());
        Assert.Equal(new[] { one.Id, two.Id }, both.Hits.Select(h => h.StoreId));
        Assert.Equal(3, both.Sweep!.FoldersSwept);

        foreach ((Mailbox mailbox, string subject, int folders) in new[] { (one, "invoice for the one", 1), (two, "invoice for the two", 2) })
        {
            SearchOutcome answer = service.Search(Request(mailbox.Id));
            Assert.Equal(new[] { subject }, Subjects(answer));
            Assert.Equal(folders, answer.Sweep!.FoldersSwept);
        }
    }

    [Fact]
    public void EachIsReadFromWhereTheIndexStandsInIt()
    {
        SearchWorld world = TwoArchives(out Mailbox one, out Mailbox two);
        world.PutIndexed(two["Inbox"], "a mail of half an hour ago", Noon.AddMinutes(-30));
        using MailService service = world.Service();

        service.Search(Request());

        IReadOnlyDictionary<string, DateTime> starts = Assert.Single(world.Swept).PerStore!;
        Assert.Equal(Noon.AddDays(-1) - Margin, starts[one.StoreEntryId]);
        Assert.Equal(Noon.AddMinutes(-30) - Margin, starts[two.StoreEntryId]);
        Assert.Equal(2, starts.Count);
    }

    [Fact]
    public void OneMailInBoth_IndexedInOneOfThem_IsFoundInBoth()
    {
        // The index is past the mail in the first, so only the second one's copy is read from Outlook. It has the name of the
        // mailbox, the folder, the subject and the moment of the copy the index gives, and is another mail.
        SearchWorld world = TwoArchives(out Mailbox one, out Mailbox two);
        world.PutIndexed(one["Inbox"], "invoice to everybody", Noon.AddHours(-2));
        world.PutIndexed(one["Inbox"], "something newer");
        world.Put(two["Inbox"], "invoice to everybody", Noon.AddHours(-2));
        using MailService service = world.Service();

        IReadOnlyList<HitSummary> hits = service.Search(Request()).Hits;

        Assert.Equal(
            new[] { (one.Id, "index"), (two.Id, "live") }.OrderBy(h => h.Item2, StringComparer.Ordinal),
            hits.Select(h => (h.StoreId!, h.Source)).OrderBy(h => h.Source, StringComparer.Ordinal));
    }

    [Fact]
    public void TheListOfMailboxes_SaysOfEachWhetherTheIndexHoldsIt()
    {
        // Asked for by name, the one the index does not hold was said to be in it.
        SearchWorld world = new();
        Mailbox one = world.DataFile(Name, at: @"C:\Data\2024\Archive.pst");
        Mailbox two = world.DataFile(Name, indexed: false, at: @"C:\Data\2025\Archive.pst");
        one.Holding(world, "Inbox", 3);
        two.Holding(world, "Inbox", 3);
        using MailService service = world.Service();

        Assert.Equal(
            new[] { ((string?)one.Id, (bool?)true), (two.Id, false) },
            service.ListAccounts().Stores.Select(s => (s.StoreId, s.InLocalIndex)));

        // The list is of now, and so is what the index holds.
        TakeIn(two);
        Assert.Equal(new bool?[] { true, true }, service.ListAccounts().Stores.Select(s => s.InLocalIndex));
    }

    [Fact]
    public void AMailboxListedTwiceUnderOneId_StaysOne()
    {
        SearchWorld world = SearchAnswerOrRefusalTests.ListedTwice(out Mailbox own, out Mailbox view);
        Folder inbox = own.Holding(world, "Inbox", 3);
        world.Leftover(view.Holding(world, "Inbox", 0), "an old mail", Noon.AddDays(-2));
        world.Put(inbox, "invoice of this minute");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice of this minute" }, Subjects(service.Search(Request())));
        SearchOutcome alone = service.Search(Request(own.Id));
        Assert.Equal(new[] { "invoice of this minute" }, Subjects(alone));
        Assert.Equal(1, alone.Sweep!.FoldersSwept);
    }

    [Fact]
    public void ArchiveMail_MovesAMailToTheArchiveFolderOfItsOwnMailbox_AndNamesTheOnesItMade()
    {
        SearchWorld world = TwoArchives(out Mailbox first, out Mailbox second);
        Mail inFirst = world.Put(first["Inbox"], "one"), inSecond = world.Put(second["Inbox"], "two");
        using MailService service = world.Service();

        ArchiveMailOutcome outcome = service.ArchiveMail(new[] { inSecond.EntryId, inFirst.EntryId });

        Assert.All(outcome.Items, i => Assert.Null(i.Error));
        Assert.Equal(new[] { second["Archive"].Id, first["Archive"].Id }, outcome.Items.Select(i => i.ToFolderId));
        Assert.Equal(new[] { "one", "two" }, new[] { first, second }.Select(m => Assert.Single(m["Archive"].InOutlook).Subject));
        Assert.Equal(new[] { Name + "/Archive", Name + "/Archive" }, outcome.CreatedFolders);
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
        ComStoreDetail first = new(Name, "AA01", 3, false), second = new(Name, "AA02", 3, false), other = new("Other", "AA03", 3, false);

        // One mailbox in two entries of one name: the entry Outlook keeps on this PC stands for it.
        ComStoreDetail online = new("alice@example.com", "AA04", 1, false), cached = new("Alice@example.com", "AA04", 0, true);
        ComStoreDetail[] stores = { first, online, second, cached, other };

        Assert.Equal((4, null), Named("other"));
        Assert.Equal((3, null), Named("alice@example.com"));
        Assert.Equal((-1, StoreTwins.NameNotUnique), Named(Name));
        Assert.Equal((-1, "StoreNotFound"), Named("Nobody's"));

        (int, string?) Named(string name) => (StoreTwins.OnlyOneNamed(stores, name, out string? error), error);
    }

    [Fact]
    public void WhereANameIsAllThereIs_AndTwoHaveIt_TheAnswerSaysSo()
    {
        string hit = LocateFailureAdvice.Describe("url:StoreNameNotUnique fallback:StoreNameNotUnique");
        Assert.Contains("More than one open mailbox has the name", hit, StringComparison.Ordinal);
        Assert.Contains("storeId from list_accounts as store_id", hit, StringComparison.Ordinal);

        string archive = MailService.DescribeArchiveResolutionFailure(Name, StoreTwins.NameNotUnique);
        Assert.Contains("More than one open mailbox is called '" + Name + "'", archive, StringComparison.Ordinal);
        Assert.Contains("Nothing was moved", archive, StringComparison.Ordinal);
    }
}
