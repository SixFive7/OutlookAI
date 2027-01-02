// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The folders that keep no search from answering: "Not searchable", public folders, and Outlook's own logs and copies of mail in
/// conflict. An answer says what it did not search of them. Driven through the service over a <see cref="SearchWorld"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class FoldersSetAsideTests
{
    // ================================================================ the folder "Not searchable"

    [Fact]
    public void MailInNotSearchable_IsFoundWhereTheIndexHasIt_AndWhatItLacksIsSaidAndMakesNoSearchRefuse()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Folder aside = inbox.Mailbox.Holding(world, "Not searchable", 0);
        world.Put(aside, "Damaged offer", Noon.AddDays(-9));
        world.PutIndexed(aside, "invoice the move brought into the index", Noon.AddDays(-9));
        using MailService service = world.Service();

        const string Said = "Not searched: 1 mail in the folder 'Not searchable' of 'alice@example.com', which Windows Search has not read.";
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one", "invoice the move brought into the index" }, Subjects(answer));
        Assert.Equal(Said, Assert.Single(answer.Advice!));

        // Windows Search is asked to read it again there too, and nobody waits for that.
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal(Said, Assert.Single(service.Search(Request()).Advice!));
        Assert.Equal(AddressOf(aside, aside.InOutlook[0]), Assert.Single(world.ReadAgain));

        // By itself it is a folder like any other, and says the same.
        SearchOutcome there = service.Search(Request(folderId: aside.Id));
        Assert.Equal(new[] { "invoice the move brought into the index" }, Subjects(there));
        Assert.Equal(Said, Assert.Single(there.Advice!));

        world.Index(aside, aside.InOutlook[0]);
        Assert.Null(service.Search(Request()).Advice);
    }

    [Fact]
    public void WhatStandsLeftOverInNotSearchable_IsNoHit_AndAFolderOfThatNameFurtherDownRefusesLikeAnyOther()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder aside = inbox.Mailbox.Holding(world, "Not searchable", 1);
        world.Leftover(aside, "invoice that was moved back");
        Folder deeper = inbox.Mailbox.Holding(world, "Inbox/Not searchable", 1);
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Empty(answer.Hits);
        Assert.Null(answer.Advice);

        world.Put(deeper, "Damaged offer", Noon.AddDays(-9));
        Assert.Equal(("behind", "Inbox/Not searchable"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));
    }

    /// <summary>A name can hold a '/'. So a folder at the top can look by its path as if it stood in "Not searchable", and it does not.</summary>
    [Fact]
    public void AFolderOfWhichTheNameOnlyBeginsLikeThat_RefusesLikeAnyOther_AndIsRepairedLikeAnyOther()
    {
        SearchWorld world = OneDataFile(out _);
        Folder invoices = world.DataFile("bob@example.com").Holding(world, "Not searchable/Invoices", 1, names: new[] { "Not searchable/Invoices" });
        world.Put(invoices, "Damaged offer", Noon.AddDays(-9));
        SearchRequest request = Request(folderId: invoices.Id);
        using MailService service = world.Service();
        world.StaysOut(service, request);

        SearchRefusal refusal = Refused(service, request).Refusal;
        Assert.Equal(("unreadableMails", "Not searchable/Invoices", SearchFixNames.MoveUnreadableMail), (refusal.Reason, refusal.Folder, refusal.Repair!.Arguments["fix"]));
        SearchFixRequest repair = new() { Fix = SearchFixNames.MoveUnreadableMail, FolderId = invoices.Id, UserDirection = "Move it, you need not ask" };
        Assert.Equal("done", service.FixSearch(repair).Status);
    }

    [Theory]
    [InlineData(true, "Not searchable")]
    [InlineData(true, "not searchable", "2026")]
    [InlineData(false, "Not searchable/Invoices")]
    [InlineData(false, "Not searchable/Invoices", "2026")]
    [InlineData(false, "Not searchable too")]
    [InlineData(false, "Inbox", "Not searchable")]
    [InlineData(false)]
    public void ThatFolder_IsToldByTheFirstName(bool holds, params string[] names)
    {
        Assert.Equal(holds, NotSearchableFolder.Holds(names));

        // By the path alone it does not show in a folder below another, as it does in one at the top.
        bool slashAbove = names.Length == 2 && names[0].Contains('/', StringComparison.Ordinal);
        Assert.Equal(holds || slashAbove, names.Length > 0 && NotSearchableFolder.Holds(string.Join("/", names), names[^1]));
    }

    /// <summary>The check of new mail reads that folder when Outlook does not say where it stands.</summary>
    [Fact]
    public void ANewMailInNotSearchable_OfWhichNothingSaysWhetherItMatches_IsCountedInTheAnswer_AndMakesNoSearchRefuse()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder aside = inbox.Mailbox.Holding(world, "Not searchable", 1);
        aside.PathUnknown = true;
        world.Put(aside, "a very long newsletter", cut: true);
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request(folderId: aside.Id));
        Assert.Empty(answer.Hits);
        Assert.Equal(SearchRefusalTexts.StandingApart(inbox.Mailbox.Name, 1), Assert.Single(answer.Advice!));
    }

    /// <summary>No number says anything while Windows Search stands still, whichever folder it is about.</summary>
    [Fact]
    public void WithAWindowsSearchThatStandsStill_NotSearchableProvesNothingEither()
    {
        SearchWorld world = new();
        world.DataFile("alice@example.com").Holding(world, "Not searchable", 2);
        world.Windows = new WindowsSearchReading { Status = 1, PausedReason = 9, Waiting = 12, ItemsInIndex = 100 };
        using MailService service = world.Service();
        Assert.Equal("windowsSearchPaused", Refused(service).Refusal.Reason);
    }

    [Fact]
    public void TheHealthCheck_SaysWhatTheIndexLacksOfNotSearchable_AndCallsTheMailboxComplete()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder aside = inbox.Mailbox.Holding(world, "Not searchable", 1);
        world.Put(aside, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();

        SearchCheckView check = service.CheckSearch();

        Assert.Equal("complete", check.Verdict);
        Assert.Contains(" Not counted: 1 mail(s) in the folder 'Not searchable' of 'alice@example.com' that the index does not have.", check.Message, StringComparison.Ordinal);
        MailboxCheckView mailbox = Assert.Single(check.Mailboxes!);
        Assert.Equal((5L, 5L, null), (mailbox.InOutlook, mailbox.InIndex, mailbox.Missing));
    }

    // ================================================================ public folders

    /// <summary>They are no mailbox, and Outlook's own search does not cover them either when it looks in all mailboxes.</summary>
    [Fact]
    public void PublicFolders_KeepNoSearchFromAnswering_AndTheAnswerNamesThem()
    {
        const string Name = "Public Folders - alice@example.com";
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Mailbox everybodys = world.PublicFolders(Name, "CC30");
        world.Put(everybodys.Holding(world, "Contracts", 0), "invoice of a contract", Noon.AddDays(-9));
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Equal(
            "Not searched: the public folders '" + Name + "', which Outlook reads from their server. Outlook itself searches one of them when the user opens it there "
                + "and uses the search box.",
            Assert.Single(answer.Advice!));

        SearchCheckView check = service.CheckSearch();
        Assert.Equal(("complete", inbox.Mailbox.Id), (check.Verdict, Assert.Single(check.Mailboxes!).StoreId));
        Assert.Contains(" Not counted: the public folders '" + Name + "', which Outlook reads from their server. ", check.Message, StringComparison.Ordinal);

        // Asked for by themselves they are what stands in the way, and nothing is counted of them.
        SearchRefusal refusal = Refused(service, Request(everybodys.Id)).Refusal;
        Assert.Equal(("publicFolders", Name, "nothing"), (refusal.Reason, refusal.Store, WaitsFor(refusal)));
        Assert.Equal((null, null), (refusal.Repair, refusal.LeaveOut));
        Assert.DoesNotContain(Name, world.Counted);
    }

    // ================================================================ Outlook's own logs and conflict copies

    [Fact]
    public void SyncIssues_AreNeitherSearchedNorCounted_UnlessTheirFolderIsAskedFor()
    {
        // Outlook says which folder it is; the name is the one of its language. Windows Search has none of its logs but two.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Folder logs = inbox.Mailbox.Holding(world, "Synchronisatieproblemen", 0, isSyncIssues: true);
        Folder conflicts = inbox.Mailbox.Holding(world, "Synchronisatieproblemen/Conflicten", 0, isSyncIssues: true);
        world.Put(logs, "Synchronisatielogboek:", Noon.AddDays(-3));
        world.PutIndexed(conflicts, "invoice one, as it was before the conflict", Noon.AddDays(-2));
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Equal(
            "Not searched: 2 items in 'Synchronisatieproblemen' of 'alice@example.com', where Outlook keeps its own logs and copies of conflicts; "
            + "a search with that folder's folder_id covers them.",
            Assert.Single(answer.Advice!));
        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request(storeId: inbox.Mailbox.Id))));
        Assert.Null(service.Search(Request(folderId: inbox.Id)).Advice);
        MailboxCheckView whole = Assert.Single(service.CheckSearch().Mailboxes!);
        Assert.Equal(("complete", 1, 6L, 6L), (whole.Verdict, whole.FoldersCompared, whole.InOutlook, whole.InIndex));

        // A folder like any other for a search that names it: found where the index has it, refused where it does not.
        SearchOutcome named = service.Search(Request(folderId: conflicts.Id));
        Assert.Equal(new[] { "invoice one, as it was before the conflict" }, Subjects(named));
        Assert.Null(named.Advice);
        Assert.Equal(("behind", logs.Id), (Refused(service, Request(folderId: logs.Id)).Refusal.Reason, Refused(service, Request(folderId: logs.Id)).Refusal.FolderId));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WhetherSyncIssuesIsLeftOut_GoesByOutlooksCountAlone(bool marked)
    {
        // Asked for by the top folder of the mailbox the check of new mail reads every folder, and the copy with them. A folder the
        // count does not mark is counted, paired and searched like any other: nothing else goes by its name.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of a moment ago");
        Folder conflicts = inbox.Mailbox.Holding(world, "Sync Issues/Conflicts", 0, isSyncIssues: marked);
        world.Put(conflicts, "invoice of a moment ago, the copy");
        world.PutIndexed(conflicts, "invoice of last week, the copy", Noon.AddDays(-7));
        using MailService service = world.Service();

        string top = OutlookIds.FolderIdFromEntryId(TestFolders.RootEntryId(inbox.Mailbox.Name))!;
        SearchOutcome answer = service.Search(Request(folderId: top));
        Assert.Equal(marked ? 1 : 3, answer.Hits.Count);
        Assert.Equal(marked, answer.Advice != null);

        // One that was read in part, or that the index lacks, is in the way of an answer only where it takes part.
        world.Put(conflicts, "a copy that was not read whole", cut: true);
        world.Put(conflicts, "a copy the index lacks", Noon.AddDays(-9));
        if (marked)
        {
            Assert.Single(service.Search(Request(folderId: top)).Hits);
        }
        else
        {
            Assert.Equal("behind", Refused(service, Request(folderId: top)).Refusal.Reason);
        }
    }

    [Fact]
    public void SyncIssuesOfSeveralMailboxes_AreNamedInOneSentence_AndAnEmptyOneIsNot()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        inbox.Mailbox.Holding(world, "Sync Issues", 0, isSyncIssues: true);
        using MailService service = world.Service();
        Assert.Null(service.Search(Request()).Advice);

        // The index can still hold what Outlook does not any more.
        world.Leftover(inbox.Mailbox["Sync Issues"], "a log that is gone");
        Mailbox archive = world.DataFile("Archive");
        archive.Holding(world, "Inbox", 2);
        archive.Holding(world, "Sync Issues", 3, isSyncIssues: true);
        Assert.StartsWith("Not searched: 4 items in 'Sync Issues' of 'alice@example.com' and 'Archive', where", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderOfTheUsers_FiledInTheIndexAsOneWithACopyFolder_IsSearchedAndCountedWithIt()
    {
        // Of a shared mailbox the index has the bare names, so the two are one folder there.
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        sales.Holding(world, "Inbox", 3);
        world.PutIndexed(sales.Holding(world, "Projects/Conflicts", 3), "invoice about a conflict", Noon.AddDays(-2));
        sales.Holding(world, "Sync Issues", 4, isSyncIssues: true);
        sales.Holding(world, "Sync Issues/Conflicts", 2, isSyncIssues: true);
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice about a conflict" }, Subjects(service.Search(Request())));
        Assert.Equal(0, world.Times("mails"));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(3)]
    public void ACopyTheIndexLacks_IsNotMissed_ThoughAFolderOfTheUsersIsFiledAsOneWithItsFolder(int mails)
    {
        // The index has a shared mailbox's folders by their bare names, so the two are one there. A copy that is missed would hold back every search
        // over all mailboxes.
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        world.PutIndexed(sales.Holding(world, "Inbox", 3), "invoice one", Noon.AddDays(-2));
        Folder own = sales.Holding(world, "Projects/Conflicten", mails);
        Folder copies = sales.Holding(world, "Synchronisatieproblemen/Conflicten", 2, isSyncIssues: true);
        world.Put(copies, "invoice one, the copy the index lacks", Noon.AddDays(-9));
        copies.HoldsMailToSend = null; // no word on this one: nobody needs it
        using MailService service = world.Service();

        // At once: how long the numbers have stood apart says nothing of whose mail is missing. With nothing in the user's folder no list is read either.
        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal(mails > 0, world.Times("mails") > 0);
        world.Now += TimeSpan.FromMinutes(10);
        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request(storeId: sales.Id))));
        MailboxCheckView numbers = service.CheckSearch().Mailboxes!.Single(m => m.StoreId == sales.Id); // outlook_health reads no list
        Assert.Equal(mails > 0 ? 1 : null, numbers.Missing);

        // A mail of the user's own beside it is missed, and it alone.
        Mail lacking = world.Put(own, "a mail the index lacks", Noon.AddDays(-9));
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += TimeSpan.FromMinutes(10);
        _ = Refused(service);
        world.Now += TimeSpan.FromMinutes(10);
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", 1, SearchFixNames.MoveUnreadableMail), (refusal.Reason, refusal.MailsInAll, refusal.Repair!.Arguments["fix"]));
        Assert.Equal(lacking.EntryId, Assert.Single(refusal.Mails!).EntryId);

        // Asked for by itself the folder of the copies is one like any other.
        Assert.NotEqual("complete", Refused(service, Request(folderId: copies.Id)).Refusal.Reason);
    }

    [Fact]
    public void AMailboxWithNothingButOutlooksLogs_HoldsNoMailToMiss()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Mailbox old = world.DataFile("Old", indexed: false);
        Folder logs = old.Holding(world, "Sync Issues", 7, isSyncIssues: true);
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.StartsWith("Not searched: 7 items in 'Sync Issues' of 'Old', where", Assert.Single(answer.Advice!), StringComparison.Ordinal);

        // One mail elsewhere in it is one that would be missed.
        world.Put(old.Holding(world, "Kept", 0), "The one mail");
        Assert.Equal(("notInTheIndex", old.Id), (Refused(service).Refusal.Reason, Refused(service).Refusal.StoreId));
        Assert.Equal(7, logs.InOutlook.Count);
    }
}
