// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook shows two data files that were each called "Archive" under that one name. A search tells them apart by their ids
/// everywhere, also in its check of new mail: which mailbox is read, from when on, and whether a new mail is the one the index
/// already gave. So does <c>archive_mail</c>, and so does what is done with a hit. By a name alone neither of the two is taken.
/// Two shared mailboxes of one name stand in the index below one name too, and there the numbers of mails tell them apart.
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

    /// <summary>The mail that was named brings what Outlook has beside it, and the name alone does not say that this is another mailbox.</summary>
    [Fact]
    public void AThreadOfOne_FromAMailOfTheOther_SaysWhichTwoWereRead()
    {
        SearchWorld world = TwoArchives(out Mailbox one, out Mailbox two);
        Mail asked = world.PutIndexed(one["Inbox"], "the question", conversation: "conv-1");
        world.PutIndexed(two["Inbox"], "the answer", Noon.AddMinutes(1), conversation: "conv-1");
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(null, asked.EntryId, two.Id);

        Assert.Equal(new[] { ("the question", one.Id), ("the answer", two.Id) }, outcome.Hits.Select(h => (h.Subject!, h.StoreId!)));
        Assert.StartsWith(
            "Only '" + Name + "' (store_id " + two.Id + ") was read, and what Outlook itself has of this conversation in '" + Name + "' (store_id " + one.Id + ").",
            Assert.Single(outcome.Advice!), StringComparison.Ordinal);
    }

    [Fact]
    public void TheListOfMailboxes_SaysOfEachWhetherTheIndexHoldsIt()
    {
        // By the name alone, the one that the index does not hold would be said to be in it.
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
        SearchWorld world = SearchWorld.ListedTwice(out Mailbox own, out Mailbox view);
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

    /// <summary>Two shared mailboxes called Sales, as two organizations can each have one. The index files both below the account, as Sales.</summary>
    private static SearchWorld TwoSales(out Mailbox one, out Mailbox two, Mailbox? secondAccount = null, SearchWorld? of = null)
    {
        SearchWorld world = of ?? new SearchWorld();
        Mailbox alice = world.Account("alice@example.com", "AA10", "1a2b");
        alice.Holding(world, "Inbox", 3);
        one = world.Shared("Sales", "AA20", alice, key: "Sales of one");
        two = world.Shared("Sales", "AA30", secondAccount ?? alice, key: "Sales of the other");
        Assert.NotEqual(one.Id, two.Id);
        return world;
    }

    private static void OnlyInOutlook(SearchWorld world, Folder folder, int mails)
    {
        for (int i = 0; i < mails; i++)
        {
            world.Put(folder, "Old mail that is not in the index", Noon.AddDays(-1).AddHours(-i));
        }
    }

    [Fact]
    public void OfTwoSharedMailboxes_TheOneTheIndexHoldsIsSearched_AndTheOtherIsNamedAsNotInIt()
    {
        SearchWorld world = TwoSales(out Mailbox one, out Mailbox two);
        one.Holding(world, "Orders", 2);
        world.PutIndexed(one.Holding(world, "Inbox", 5), "invoice for the one", Noon.AddDays(-2));
        OnlyInOutlook(world, two.Holding(world, "Inbox", 0), 8);
        using MailService service = world.Service();

        foreach (SearchRequest request in new[] { Request(one.Id), Request(folderId: one["Inbox"].Id) })
        {
            HitSummary found = Assert.Single(service.Search(request).Hits);
            Assert.Equal(("invoice for the one", one.Id), (found.Subject, found.StoreId));
        }

        foreach (SearchRequest request in new[] { Request(two.Id), Request(folderId: two["Inbox"].Id), Request() })
        {
            SearchRefusedException refused = Refused(service, request);
            Assert.Equal(("sharedNotInTheIndex", "Sales", two.Id), (refused.Refusal.Reason, refused.Refusal.Store, refused.Refusal.StoreId));
            Assert.Equal(two.Id, refused.Refusal.LeaveOut!.Arguments["store_id"]);
            Assert.Null(refused.Refusal.Repair);
            Assert.Null(refused.Refusal.AlsoNotComplete);
            Assert.Contains("what it has under that name is another mailbox's", refused.Message, StringComparison.Ordinal);
            Assert.Contains("Download shared folders", refused.Message, StringComparison.Ordinal);
        }

        Assert.Equal(
            new[] { (one.Id, (bool?)true), (two.Id, false) },
            service.ListAccounts().Stores.Where(s => s.DisplayName == "Sales").Select(s => (s.StoreId!, s.InLocalIndex)));
        Assert.Contains(
            "is not in the index", Assert.Throws<InvalidOperationException>(() => service.FindMissingMails(two["Inbox"].Id)).Message, StringComparison.Ordinal);

        // With the other left out a search of everything answers, and what is done with its hit is done in the right mailbox.
        using MailService leavingOut = world.Service(new LeftOutInMemory(two));
        SearchOutcome answer = leavingOut.Search(Request());
        HitSummary hit = Assert.Single(answer.Hits);
        Assert.Equal((one.Id, two.Id), (hit.StoreId, Assert.Single(answer.NotSearched!).StoreId));
        Assert.Null(Assert.Single(leavingOut.MoveMail(new[] { hit.Id }, one["Orders"].Id).Items).Error);
    }

    [Fact]
    public void TwoSharedMailboxes_BelowTwoAccounts_AreEachSearchedInTheirOwnPlace()
    {
        SearchWorld world = new();
        Mailbox bob = world.Account("bob@example.com", "AA11", "5e6f");
        bob.Holding(world, "Inbox", 1);
        TwoSales(out Mailbox one, out Mailbox two, secondAccount: bob, of: world);
        world.PutIndexed(one.Holding(world, "Inbox", 5), "invoice for the one", Noon.AddDays(-2));
        world.PutIndexed(two.Holding(world, "Inbox", 8), "invoice for the two", Noon.AddDays(-3));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice for the one: the one's", "invoice for the two: the other's" }, HitsAndWhose(service.Search(Request()), one, two));
        Assert.Equal(new[] { "invoice for the one: the one's" }, HitsAndWhose(service.Search(Request(one.Id)), one, two));
        Assert.Equal(new[] { "invoice for the two: the other's" }, HitsAndWhose(service.Search(Request(folderId: two["Inbox"].Id)), one, two));
    }

    private static IEnumerable<string> HitsAndWhose(SearchOutcome answer, Mailbox one, Mailbox two) => answer.Hits.Select(h =>
        h.Subject + ": " + (h.StoreId == one.Id ? "the one's" : h.StoreId == two.Id ? "the other's" : h.StoreId == null ? "not said" : "wrong"));

    [Fact]
    public void TwoSharedMailboxesTheIndexHoldsBoth_AreSearchedTogether_AndEachByItself()
    {
        SearchWorld world = TwoSales(out Mailbox one, out Mailbox two);
        world.PutIndexed(one.Holding(world, "Inbox", 14), "invoice for the one", Noon.AddDays(-2));
        world.PutIndexed(two.Holding(world, "Inbox", 20), "invoice for the two", Noon.AddDays(-3));
        two.Holding(world, "Orders", 4);
        using MailService service = world.Service();

        // The numbers come out together, and then nothing says whose a mail is.
        string[] both = { "invoice for the one: not said", "invoice for the two: not said" };
        Assert.Equal(both, HitsAndWhose(service.Search(Request()), one, two));
        Assert.Equal(0, world.Times("mails"));
        Assert.Equal(new[] { "invoice for the one: the one's" }, HitsAndWhose(service.Search(Request(one.Id)), one, two));
        Assert.Equal(new[] { "invoice for the two: the other's" }, HitsAndWhose(service.Search(Request(two.Id)), one, two));
        int looked = world.Times("mails");

        // With an entry of a mail that is gone they do not, and a look at the mails of both tells which it is.
        world.Leftover(one["Inbox"], "invoice that is gone");
        Assert.Equal(both, HitsAndWhose(service.Search(Request()), one, two));
        Assert.True(world.Times("mails") > looked);
    }

    [Fact]
    public void NewMailOfTwoSharedMailboxesAtOnePlace_IsCountedForBoth()
    {
        SearchWorld world = TwoSales(out Mailbox one, out Mailbox two);
        world.Put(one.Holding(world, "Inbox", 30), "invoice, new, for the one");
        world.Put(two.Holding(world, "Inbox", 40), "invoice, new, for the two", Noon.AddMinutes(-1));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice, new, for the one: the one's", "invoice, new, for the two: the other's" }, HitsAndWhose(service.Search(Request()), one, two));
    }

    [Fact]
    public void TwoSharedMailboxesWithTheSameNumbers_AreNotToldApart_UntilTheNumbersDiffer()
    {
        SearchWorld world = TwoSales(out Mailbox one, out Mailbox two);
        world.PutIndexed(one.Holding(world, "Inbox", 2), "invoice for the one", Noon.AddDays(-2));
        OnlyInOutlook(world, two.Holding(world, "Inbox", 0), 3);
        using MailService service = world.Service();

        foreach (Mailbox mailbox in new[] { one, two })
        {
            SearchRefusedException refused = Refused(service, Request(mailbox.Id));
            Assert.Equal(("sharesItsIndexStore", mailbox.Id), (refused.Refusal.Reason, refused.Refusal.StoreId));
            Assert.Contains("Two shared mailboxes of one name do that", refused.Message, StringComparison.Ordinal);
            Assert.DoesNotContain("once Windows Search is done", refused.Message, StringComparison.Ordinal);
            Assert.False(refused.Refusal.TimeHelps);
        }

        // While Windows Search takes one in the numbers are still to come.
        world.Windows = Working();
        SearchRefusedException early = Refused(service, Request(one.Id));
        Assert.Contains("once Windows Search is done with them", early.Message, StringComparison.Ordinal);
        Assert.True(early.Refusal.TimeHelps);
        world.Windows = Idle();

        Assert.All(service.ListAccounts().Stores.Where(s => s.DisplayName == "Sales"), s => Assert.Null(s.InLocalIndex));

        OnlyInOutlook(world, two["Inbox"], 1);
        Assert.Equal(one.Id, Assert.Single(service.Search(Request(one.Id)).Hits).StoreId);
        Assert.Equal("sharedNotInTheIndex", Refused(service, Request(two.Id)).Refusal.Reason);
    }

    [Theory]
    [InlineData("the one", 40, 10, 0, "0")]
    [InlineData("the other", 7, 0, 3, "1")]
    [InlineData("both", 47, 10, 3, "0 1")]
    [InlineData("neither", 0, 0, 0, "")]
    [InlineData("the one, and a mail that just came in or went", 39, 10, 0, "0")]
    [InlineData("the one, half taken in", 20, 5, 0, null)]
    [InlineData("the one, only begun, which is as much as the other", 7, 0, 0, null)]
    public void TheNumbersOfMails_TellWhichOfTwoTheIndexHolds(string held, long inbox, long orders, long archive, string? these)
    {
        // The one has 40 and 10 mails, the other 7 and 3.
        Dictionary<string, long>[] inOutlook =
        {
            new() { ["Inbox"] = 40, ["Orders"] = 10 }, new() { ["Inbox"] = 7, ["Archive"] = 3, ["Drafts"] = 0 },
        };
        var inIndex = new Dictionary<string, long> { ["Inbox"] = inbox, ["Orders"] = orders, ["Archive"] = archive };

        IReadOnlyCollection<int>? told = MailboxesOfOneName.HeldOf(inOutlook, folder => inIndex.GetValueOrDefault(folder));

        Assert.True((told == null ? null : string.Join(" ", told)) == these, held);
    }

    [Fact]
    public void OfTwoWithTheSameNumbers_NoneIsPicked_AndOneWithoutMailIsNeverTheOne()
    {
        Dictionary<string, long> five = new() { ["Inbox"] = 5 }, none = new() { ["Inbox"] = 0 };
        Assert.Null(MailboxesOfOneName.HeldOf(new[] { five, five }, _ => 5));
        Assert.Equal(new[] { 0, 1 }, MailboxesOfOneName.HeldOf(new[] { five, five }, _ => 10));
        Assert.Equal(new[] { 1 }, MailboxesOfOneName.HeldOf(new[] { none, five }, _ => 2));
        Assert.Empty(MailboxesOfOneName.HeldOf(new[] { none, none }, _ => 2)!);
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
