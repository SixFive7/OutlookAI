// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which mailboxes a search goes through: each that Outlook has open, once, also one opened a moment ago, and none that the user
/// left out. One that the index does not hold, or holds under a name that could be another's, is a refusal and no guess. Driven
/// through the service over a <see cref="SearchWorld"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchedMailboxesTests
{
    // ================================================================ mailboxes

    [Fact]
    public void AMailboxWithoutMail_IsNeverARefusal_AndNeverNamed()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Mailbox contacts = world.DataFile("Contacts of 2019", indexed: false);
        Folder people = contacts.Holding(world, "Contacts", 40, forMail: false);
        contacts.Holding(world, "Deleted Items", 0);
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Null(answer.Advice);

        // The search of that mailbox alone: there is no mail in it, and nothing to refuse for.
        Assert.Empty(service.Search(Request(contacts.Id)).Hits);

        // With one mail in it the index misses something.
        world.Put(contacts["Deleted Items"], "a mail", Noon.AddDays(-9));
        Assert.Equal(("notInTheIndex", contacts.Name), (Refused(service).Refusal.Reason, Refused(service).Refusal.Store));
        Assert.Equal(40, people.InOutlook.Count);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ADataFileTheIndexHoldsAtItsOldPlace_IsItsOwnReason_AndIsNotToBeLeftOutWhileWindowsSearchWorks(bool working)
    {
        SearchWorld world = OneDataFile(out _);
        Mailbox moved = world.DataFile("Archive", indexedFrom: @"C:\Old\Archive.pst");
        moved.Holding(world, "Inbox", 5);
        world.Windows = working ? Working() : Idle();
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("indexedAtAnotherPlace", "Archive"), (refusal.Reason, refusal.Store));
        Assert.Null(refusal.AlsoNotComplete);
        if (working)
        {
            Assert.Equal("nothing, and time helps", WaitsFor(refusal));
            Assert.Null(refusal.LeaveOut);
        }
        else
        {
            Assert.Equal("nothing", WaitsFor(refusal));
            Assert.Equal(new Dictionary<string, object> { ["fix"] = "leave_mailbox_out", ["store_id"] = moved.Id }, refusal.LeaveOut!.Arguments);
        }

        // The other mailbox answers by itself.
        Assert.Empty(service.Search(Request(TestFolders.StoreId("alice@example.com"))).Hits);
    }

    [Fact]
    public void OfSeveralMailboxesAtFault_TheOneTheUserCanDoSomethingAboutComesFirst_AndTheOthersAreNamedOnce()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        Mailbox archive = world.DataFile("Archive");
        Folder young = archive.Holding(world, "Inbox", 5);
        using MailService service = world.Service();
        world.StaysOut(service);

        // The archive's mail may only be too new; the damaged one needs a repair.
        world.Put(young, "a mail that has just been moved here", Noon.AddDays(-9));
        SearchRefusedException refused = Refused(service);
        Assert.Equal(("unreadableMails", inbox.Mailbox.Name), (refused.Refusal.Reason, refused.Refusal.Store));
        Assert.Equal(new[] { "Archive" }, refused.Refusal.AlsoNotComplete);
        Assert.Contains("Not complete either: 'Archive'.", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AMailboxOutlookListsTwice_IsCountedOnce_AndHasOneName()
    {
        SearchWorld world = ListedTwice(out Mailbox own, out Mailbox view);
        Folder inbox = own.Holding(world, "Inbox", 3);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Folder copy = view.Holding(world, "Inbox", 0);
        world.Leftover(copy, "invoice one", Noon.AddDays(-2));
        using MailService service = world.Service();

        // The mail stands in the index twice as well, and is one hit.
        HitSummary hit = Assert.Single(service.Search(Request()).Hits);
        Assert.Equal(("invoice one", "info@example.com"), (hit.Subject, hit.Store));
        Assert.Equal(new[] { "alice@example.com", "info@example.com" }, world.Counted);

        Mail missing = world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = Working();
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("info@example.com", null), (refusal.Store, refusal.AlsoNotComplete));

        // Left out, it is out by both of its names and named once. It comes back as one too.
        using MailService another = world.Service(new LeftOutInMemory(own));
        SearchOutcome without = another.Search(Request());
        Assert.Empty(without.Hits);
        Assert.Equal("info@example.com", Assert.Single(without.NotSearched!).Store);
        world.Index(inbox, missing);
        SearchOutcome back = another.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(back));
        Assert.Equal("'info@example.com' can be searched again and is included from now on.", back.Advice![0]);
    }

    [Fact]
    public void AnOldCopyOfAMailboxInTheIndex_IsNotCountedNorSearched_AndNothingIsGuessed()
    {
        // The data file's own place is tied to it by a number made of where the file is. The other one is what it was before.
        SearchWorld world = new();
        Mailbox archive = world.DataFile("Archive");
        world.PutIndexed(archive.Holding(world, "Inbox", 5), "invoice that is there", Noon.AddDays(-3));
        world.PutIndexed(world.OldCopy(archive, "abc1").Holding(world, "Inbox", 50), "invoice deleted since", Noon.AddDays(-2));
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request())));
        Assert.Equal(0, world.Times("mails"));

        // An account's is tied to it by a number too, that of its mapping signature.
        SearchWorld other = new();
        Mailbox account = other.Account("alice@example.com", "AA10", "1a2b");
        other.PutIndexed(account.Holding(other, "Inbox", 5), "invoice of the account", Noon.AddDays(-3));
        other.PutIndexed(other.OldCopy(account, "3c4d").Holding(other, "Inbox", 5), "invoice from before", Noon.AddDays(-2));
        using MailService tied = other.Service();
        foreach (SearchRequest request in new[] { Request(), Request(account.Id), Request(folderId: account["Inbox"].Id) })
        {
            Assert.Equal(new[] { "invoice of the account" }, Subjects(tied.Search(request)));
        }
    }

    [Theory]
    [InlineData("0E0F1011", "indexedAtAnotherPlace")]
    [InlineData("", "sharesItsIndexStore")]
    public void AnAccountThatNoPlaceOfItsNameIsTiedTo_IsRefused_AndNoneIsGuessed(string signature, string reason)
    {
        // The hash of its signature fits neither place, or the signature does not read and nothing says whose they are. That holds
        // where only one place has its name too.
        foreach (bool two in new[] { false, true })
        {
            SearchWorld world = new();
            world.DataFile("Archive").Holding(world, "Inbox", 3);
            Mailbox account = world.Account("alice@example.com", "AA10", "1a2b", signature);
            world.PutIndexed(account.Holding(world, "Inbox", 5), "invoice of somebody", Noon.AddDays(-3));
            if (two)
            {
                world.OldCopy(account, "3c4d").Holding(world, "Inbox", 5);
            }

            using MailService service = world.Service();
            foreach (SearchRequest request in new[] { Request(), Request(account.Id), Request(folderId: account["Inbox"].Id) })
            {
                SearchRefusal refusal = Refused(service, request).Refusal;
                Assert.Equal((reason, "alice@example.com", account.Id), (refusal.Reason, refusal.Store, refusal.StoreId));
                Assert.NotNull(refusal.LeaveOut);
            }

            Assert.Equal(0, world.Times("search"));
        }
    }

    // ================================================================ what was opened or made since the last search

    [Fact]
    public void AMailboxOpenedSinceTheLastSearch_TakesPartInTheNext_AndAClosedOneDoesNotStandInItsWay()
    {
        SearchWorld world = OneDataFile(out _);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        Mailbox archive = world.DataFile("Archive");
        world.PutIndexed(archive.Holding(world, "Inbox", 4), "invoice of the archive", Noon.AddDays(-2));
        Assert.Equal(new[] { "invoice of the archive" }, Subjects(service.Search(Request())));

        // One the index holds nothing of is named, and once it is in the index the next search finds its mail.
        Mailbox old = world.DataFile("Old", indexed: false);
        world.PutIndexed(old.Holding(world, "Inbox", 4), "invoice of long ago", Noon.AddDays(-400));
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("notInTheIndex", "Old"), (refusal.Reason, refusal.Store));
        TakeIn(old);
        Assert.Equal(new[] { "invoice of the archive", "invoice of long ago" }, Subjects(service.Search(Request())));

        world.Close(old);
        Assert.Equal(new[] { "invoice of the archive" }, Subjects(service.Search(Request())));
    }

    [Fact]
    public void AFolderMadeSinceTheLastSearch_IsSearched_InASharedMailboxToo()
    {
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        Folder projects = sales.Holding(world, "Projects", 3);
        sales.Holding(world, "Projects/2026", 2);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request(folderId: projects.Id)).Hits);

        world.PutIndexed(sales.Holding(world, "Projects/2027", 1), "invoice in the new folder", Noon.AddDays(-2));
        world.PutIndexed(sales.Holding(world, "Elsewhere", 1), "invoice in another folder", Noon.AddDays(-2));
        Assert.Equal(new[] { "invoice in the new folder" }, Subjects(service.Search(Request(folderId: projects.Id))));

        // The index is asked for the three folders by name, and for no other of the mailbox.
        string sql = world.Searched[^1];
        Assert.Contains("/alice@example.com/Sales/2027'", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("Elsewhere", sql, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderTheIndexWritesInAnotherWayInItsAddresses_IsSearchedByThePathThatWasCounted()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder odd = inbox.Mailbox.Holding(world, "Offers", 3);
        world.PutIndexed(odd, "invoice in the odd folder", Noon.AddDays(-2));
        Folder other = inbox.Mailbox.Holding(world, "Elsewhere", 1);
        world.PutIndexed(other, "invoice in another odd folder", Noon.AddDays(-2));
        (odd.Address, other.Address) = ("~Offers", "~Elsewhere");
        using MailService service = world.Service();

        // The numbers come out, and the address holds nothing: the paths that were counted are asked for, and no other.
        Assert.Equal(new[] { "invoice in the odd folder" }, Subjects(service.Search(Request(folderId: odd.Id))));
        Assert.Equal(2, world.Times("search"));

        // An address that is right and holds no hit is asked once.
        Assert.Empty(service.Search(Request(folderId: inbox.Id)).Hits);
        Assert.Equal(3, world.Times("search"));
    }

    [Fact]
    public void AFolderAtAnotherAddress_WithMoreFoldersThanASearchCanName_IsARefusal_AndNoEmptyAnswer()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder top = inbox.Mailbox.Holding(world, "Projects", 1);
        world.PutIndexed(top, "invoice of a project", Noon.AddDays(-2));
        for (int i = 0; i < FolderScopeResolver.DelegateFolderOrSetCap; i++)
        {
            inbox.Mailbox.Holding(world, "Projects/" + i.ToString(System.Globalization.CultureInfo.InvariantCulture), 0);
        }

        top.Address = "~Projects";
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service, Request(folderId: top.Id)).Refusal;
        Assert.Equal(("folderNotFound", "Projects", inbox.Mailbox.Id), (refusal.Reason, refusal.Folder, refusal.StoreId));

        // What the refusal advises finds the mail.
        Assert.Equal(new[] { "invoice of a project" }, Subjects(service.Search(Request(storeId: refusal.StoreId))));
    }

    [Fact]
    public void ASharedMailbox_IsFoundInTheIndex_HoweverMuchMailAnotherMailboxHolds()
    {
        // The first 2,000 mails of the index are all the archive's, so a sample of them knows no account.
        SearchWorld world = new();
        world.DataFile("Archive").Holding(world, "Inbox", 2_100);
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Folder inbox = world.Shared("Sales", "AA20", account).Holding(world, "Inbox", 3);
        world.PutIndexed(inbox, "invoice of Sales", Noon.AddDays(-2));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice of Sales" }, Subjects(service.Search(Request(folderId: inbox.Id))));
    }

    // ================================================================ a mailbox the user left out

    [Fact]
    public void AMailboxLeftOut_IsNotSearchedNotCounted_AndNamedInEveryAnswer()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Mailbox archive = world.DataFile("Archive", indexedFrom: @"C:\Old\Archive.pst");
        world.PutIndexed(archive.Holding(world, "Inbox", 5), "invoice of the archive", Noon.AddDays(-3));

        // Of a mailbox without a place in the index new mail is read back from the PC's own clock.
        world.Put(archive["Inbox"], "invoice that has just come in", DateTime.UtcNow);
        LeftOutInMemory leftOut = new(archive);
        using MailService service = world.Service(leftOut);

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        NotSearchedMailbox named = Assert.Single(answer.NotSearched!);
        Assert.Equal(("Archive", archive.Id, "notInTheIndex", Noon.AddDays(-3)), (named.Store, named.StoreId, named.Reason, named.Since));
        Assert.DoesNotContain("Archive", world.Counted);
        Assert.Single(leftOut.Marks);

        // A search that is not about it does not name it, and one that is only about it is refused.
        Assert.Null(service.Search(Request(inbox.Mailbox.Id)).NotSearched);
        SearchRefusedException refused = Refused(service, Request(archive.Id));
        Assert.Equal(("leftOut", "Archive", archive.Id), (refused.Refusal.Reason, refused.Refusal.Store, refused.Refusal.StoreId));
        Assert.Contains("on 2026-06-28 after the user's yes: the index lacks most or all of its mail", refused.Message, StringComparison.Ordinal);
        Assert.Contains("OutlookAI Settings", refused.Message, StringComparison.Ordinal);
        Assert.Contains("undo=true", refused.Message, StringComparison.Ordinal);
        Assert.Equal("leftOut", Refused(service, Request(folderId: archive["Inbox"].Id)).Refusal.Reason);
    }

    [Fact]
    public void ASharedMailboxLeftOut_IsLeftOut_AlthoughItsMailStandsBelowAnotherAccount()
    {
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        world.PutIndexed(account.Holding(world, "Inbox", 3), "invoice of Alice", Noon.AddDays(-2));
        Mailbox sales = world.Shared("Sales", "AA20", account);
        Folder inbox = sales.Holding(world, "Inbox", 4);
        world.PutIndexed(inbox, "invoice of Sales", Noon.AddDays(-2));
        world.Put(inbox, "a mail Windows Search cannot read", Noon.AddDays(-9));
        using MailService service = world.Service(new LeftOutInMemory(sales));

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice of Alice" }, Subjects(answer));
        Assert.Equal("Sales", Assert.Single(answer.NotSearched!).Store);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMailboxLeftOutThatIsWholeAgain_TakesPartInThatSearch_AndOneServerSaysSoOnce(bool anotherServerWasFirst)
    {
        SearchWorld world = OneDataFile(out _);
        Mailbox archive = world.DataFile("Archive");
        world.PutIndexed(archive.Holding(world, "Inbox", 5), "invoice of the archive", Noon.AddDays(-3));
        LeftOutInMemory leftOut = new(archive) { AnotherServerWasFirst = anotherServerWasFirst };
        using MailService service = world.Service(leftOut);

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice of the archive" }, Subjects(answer));
        Assert.Null(answer.NotSearched);
        Assert.Empty(leftOut.Marks);
        Assert.Equal(anotherServerWasFirst ? null : new[] { "'Archive' can be searched again and is included from now on." }, answer.Advice);
        Assert.Null(service.Search(Request()).Advice);
    }

    /// <summary>
    /// A search takes a mark away and is a read all the same (<see cref="ReadOnlyProductApi.InProductExemptions"/>): where nobody left a mailbox
    /// out, it leaves the list alone.
    /// </summary>
    [Fact]
    public void WhereNoMailboxIsLeftOut_NoSearchChangesTheList()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        LeftOutInMemory leftOut = new();
        using MailService service = world.Service(leftOut);

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request(inbox.Mailbox.Id))));
        Assert.Equal(0, leftOut.AskedToTakeBack);
    }

    [Fact]
    public void WhereEveryMailboxIsLeftOut_ASearchRefuses()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.InWindowsSearchScope = _ => false;
        using MailService service = world.Service(new LeftOutInMemory(inbox.Mailbox));
        Assert.Equal(("leftOut", inbox.Mailbox.Name), (Refused(service).Refusal.Reason, Refused(service).Refusal.Store));

        // What stands against it is seen without counting its folders.
        Assert.Empty(world.Counted);
    }
}
