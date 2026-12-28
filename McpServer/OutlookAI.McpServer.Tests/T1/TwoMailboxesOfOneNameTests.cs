using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook shows two data files that were each called "Archive" under that one name. A search tells them apart by their ids
/// everywhere, also in its check of new mail: which mailbox is read, from when on, what of a remembered check counts, and
/// whether a new mail is the one the index already gave. Driven through the service over a <see cref="SearchWorld"/>.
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
    public void ASearchOfTheOther_SecondsLater_IsNotAnsweredWithTheFirstOnesNewMail()
    {
        // The check of new mail is remembered for some seconds, and the index stands equally far in both.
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
}
