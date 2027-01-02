// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// One Windows user has one search index for all their Outlook profiles, and it keeps what it holds of a mailbox that was
/// closed or made anew. A search and a thread give mail of the mailboxes that are open, and of no other place in the index,
/// whatever its name is. <c>outlook_health</c> lists those places as <c>storesNotInProfile</c> by the same rule
/// (<c>StoreIndexMap.Unclaimed</c>).
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class AnotherProfilesMailTests
{
    private const string Alice = "alice@example.com", Talk = "conv-1";

    /// <summary>
    /// An open account with a shared mailbox, and an open data file. <paramref name="others"/> are the Inboxes of what the
    /// index holds beside them: another profile's account, the same shared mailbox below that account, and its data file; an
    /// old copy of the open account with the shared mailbox in it; and another data file with the name of the open one.
    /// </summary>
    private static SearchWorld WithOthers(out Mailbox alice, out Mailbox sales, out Mailbox archive, out List<Folder> others)
    {
        SearchWorld world = new();
        Mailbox boss = world.Account("boss@example.com", "BB10", "3c4d");
        List<Mailbox> elsewhere = new() { boss, world.Shared("Sales", "AA20", boss), world.DataFile("Theirs") };
        elsewhere.ForEach(world.Close);

        alice = world.Account(Alice, "AA10", "1a2b");
        sales = world.Shared("Sales", "AA20", alice);
        archive = world.DataFile("Archive");
        foreach (Mailbox open in new[] { alice, sales, archive })
        {
            open.Holding(world, "Inbox", 3);
        }

        Mailbox oldCopy = world.OldCopy(alice, "9b7b502"), salesInIt = world.Shared("Sales", "AA20", oldCopy);
        world.Close(salesInIt);
        elsewhere.AddRange(new[] { oldCopy, salesInIt, world.OldCopy(archive, "abc1") });
        others = elsewhere.Select(m => m.Holding(world, "Inbox", 3)).ToList();
        return world;
    }

    [Fact]
    public void ASearch_GivesNoneOfIt_OverEverythingNorOfOneMailboxOrFolder()
    {
        SearchWorld world = WithOthers(out Mailbox alice, out Mailbox sales, out Mailbox archive, out List<Folder> others);
        others.ForEach(f => world.PutIndexed(f, "invoice of another profile", Noon.AddHours(-1)));
        world.PutIndexed(alice["Inbox"], "invoice of alice", Noon.AddDays(-2));
        world.PutIndexed(sales["Inbox"], "invoice of sales", Noon.AddDays(-3));
        world.PutIndexed(archive["Inbox"], "invoice in the archive", Noon.AddDays(-4));
        using MailService service = world.Service();

        SearchOutcome everywhere = service.Search(Request());
        Assert.Equal(new[] { "invoice of alice", "invoice of sales", "invoice in the archive" }, Subjects(everywhere));

        // The index gave them, and they were dropped. Only those with an open mailbox's name are worth a word: that name alone
        // does not say which of the two was searched.
        Assert.Equal(others.Count, everywhere.Index!.RowsDropped);
        Assert.Equal(new[] { Alice + "($9b7b502)", "Archive($abc1)" }, everywhere.Index.StoreCopiesLeftOut);
        Assert.Null(everywhere.NotSearched);
        Assert.DoesNotContain(everywhere.Advice ?? Array.Empty<string>(), a => a.Contains("profile", StringComparison.OrdinalIgnoreCase));

        foreach ((Mailbox mailbox, string subject) in new[] { (alice, "invoice of alice"), (sales, "invoice of sales"), (archive, "invoice in the archive") })
        {
            Assert.Equal(new[] { subject }, Subjects(service.Search(Request(mailbox.Id))));
            Assert.Equal(new[] { subject }, Subjects(service.Search(Request(folderId: mailbox["Inbox"].Id))));
        }
    }

    [Fact]
    public void AThread_HasNoMemberOfIt()
    {
        SearchWorld world = WithOthers(out Mailbox alice, out Mailbox sales, out Mailbox archive, out List<Folder> others);
        others.ForEach(f => world.PutIndexed(f, "a mail of another profile", Noon.AddMinutes(5), conversation: Talk));
        string asked = world.PutIndexed(alice["Inbox"], "of alice", Noon.AddMinutes(1), conversation: Talk).EntryId;
        world.PutIndexed(sales["Inbox"], "of sales", Noon.AddMinutes(2), conversation: Talk);
        world.PutIndexed(archive["Inbox"], "in the archive", Noon.AddMinutes(3), conversation: Talk);
        using MailService service = world.Service();

        foreach (string? id in new[] { null, asked })
        {
            Assert.Equal(new[] { "of alice", "of sales", "in the archive" }, service.Thread(Talk, id, null).Hits.Select(h => h.Subject));
        }

        Assert.Equal(new[] { "of alice" }, service.Thread(Talk, null, alice.Id).Hits.Select(h => h.Subject));
        Assert.Equal(new[] { "of sales" }, service.Thread(Talk, null, sales.Id).Hits.Select(h => h.Subject));
        Assert.Equal(new[] { "in the archive" }, service.Thread(Talk, null, archive.Id).Hits.Select(h => h.Subject));
    }

    [Fact]
    public void TheNumberAskedFor_IsFilledWithMailOfThisProfile()
    {
        // All of theirs is newer, and more than a statement asks for at first.
        SearchWorld world = WithOthers(out Mailbox alice, out _, out _, out List<Folder> others);
        for (int i = 0; i < 60; i++)
        {
            world.PutIndexed(others[i % others.Count], "invoice of another profile", Noon.AddMinutes(-i), conversation: Talk);
        }

        for (int i = 1; i <= 3; i++)
        {
            world.PutIndexed(alice["Inbox"], "invoice " + i, Noon.AddDays(-2).AddHours(-i), conversation: Talk);
        }

        using MailService service = world.Service();

        SearchOutcome two = service.Search(Request(top: 2));
        Assert.Equal(new[] { "invoice 1", "invoice 2" }, Subjects(two));
        Assert.True(two.Truncated);
        Assert.True(world.Times("search") > 1, "the first statement was enough, so this proves nothing");

        ThreadOutcome thread = service.Thread(Talk, null, null, top: 2);
        Assert.Equal(new[] { "invoice 2", "invoice 1" }, thread.Hits.Select(h => h.Subject));
        Assert.True(thread.Truncated);
    }

    [Fact]
    public void AnOpenMailboxWhosePlaceIsNotKnown_IsNoneOfThem_AndIsNeverDroppedWithoutAWord()
    {
        // Its place has its name, but the hash of its signature does not fit. To the index it is another mailbox's place,
        // while the mailbox is open and holds mail.
        SearchWorld world = new();
        world.DataFile("Archive").Holding(world, "Inbox", 3);
        Mailbox alice = world.Account(Alice, "AA10", "1a2b", signature: "0E0F1011");
        world.PutIndexed(alice.Holding(world, "Inbox", 3), "invoice of alice", Noon.AddDays(-2), conversation: Talk);
        using MailService service = world.Service();

        foreach (string? storeId in new[] { null, alice.Id })
        {
            SearchRefusal search = Refused(service, Request(storeId)).Refusal;
            SearchRefusal thread = Assert.Throws<SearchRefusedException>(() => service.Thread(Talk, null, storeId)).Refusal;
            Assert.All(new[] { search, thread }, r => Assert.Equal(("indexedAtAnotherPlace", Alice, alice.Id), (r.Reason, r.Store, r.StoreId)));
        }
    }

    [Fact]
    public void ASharedMailboxOnlyAnotherProfileHasInTheIndex_IsNotInIt()
    {
        // The index holds it below the account of the other profile, and there is nothing here to compare that place with.
        SearchWorld world = new();
        Mailbox boss = world.Account("boss@example.com", "BB10", "3c4d"), theirs = world.Shared("Sales", "AA20", boss);
        world.PutIndexed(theirs.Holding(world, "Inbox", 3), "invoice of another profile", Noon.AddDays(-2));
        world.Close(theirs);
        world.Close(boss);
        Mailbox alice = world.Account(Alice, "AA10", "1a2b"), sales = world.Shared("Sales", "AA20", alice);
        alice.Holding(world, "Inbox", 3);
        world.Put(sales.Holding(world, "Inbox", 0), "invoice of sales", Noon.AddDays(-2));
        using MailService service = world.Service();

        Assert.Equal("sharedNotInTheIndex", Refused(service, Request(sales.Id)).Refusal.Reason);
        Assert.Equal(
            new[] { ((string?)alice.Id, (bool?)true), (sales.Id, false) },
            service.ListAccounts().Stores.Select(s => (s.StoreId, s.InLocalIndex)));
    }

    [Fact]
    public void ASharedMailboxBelowTwoAccountsOfThisProfile_IsRefused_BecauseNothingSaysWhichIsWhole()
    {
        SearchWorld world = new();
        Mailbox alice = world.Account(Alice, "AA10", "1a2b"), bob = world.Account("bob@example.com", "AA11", "5e6f");
        alice.Holding(world, "Inbox", 3);
        bob.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", alice), again = world.Shared("Sales", "AA20", bob);
        sales.Holding(world, "Inbox", 3);
        again.Holding(world, "Inbox", 3);
        world.Close(again); // Outlook lists it once
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service, Request(sales.Id)).Refusal;
        Assert.Equal(("sharesItsIndexStore", "Sales"), (refusal.Reason, refusal.Store));
        Assert.Empty(service.Search(Request(alice.Id)).Hits);
    }
}
