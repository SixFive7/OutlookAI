using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When a search looks at a folder mail by mail (question 260): at a small one at once, and at a large one beside the search,
/// which refuses until that is done. Driven through the service over a <see cref="SearchWorld"/>; the work beside a search runs
/// when the test says so.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class FolderLookTests
{
    /// <summary>A server that takes <paramref name="most"/> mails for the most to look at in a search; its work beside the searches waits in <paramref name="beside"/>.</summary>
    private static MailService Server(SearchWorld world, out Queue<Action> beside, long most)
    {
        MailService service = world.Service();
        Queue<Action> waiting = beside = new Queue<Action>();
        service.Looker.Start = waiting.Enqueue;
        service.MostMailsLookedAt = most;
        return service;
    }

    // ================================================================ a large folder

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ALargeFolderWhoseNumbersSayNothing_IsLookedAtBesideTheSearch_WhichRefusesUntilThatIsDone(bool working)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice that is there", Noon.AddDays(-2));
        world.Leftover(inbox, "invoice that is gone");
        world.Windows = working ? Working() : Idle();
        using MailService service = Server(world, out Queue<Action> beside, most: 6);

        // A mail that was deleted just now leaves the index in seconds, which is sooner than a look at all of them.
        SearchRefusedException young = Refused(service);
        Assert.Equal(("behind", 20, 0), (young.Refusal.Reason, young.Refusal.AskAgainInSeconds, beside.Count));
        Assert.Equal((6L, 7L), (young.Refusal.InOutlook, young.Refusal.InIndex));
        Assert.Contains("mail in 'Inbox' of 'alice@example.com' has just changed", young.Message, StringComparison.Ordinal);
        world.Now += TimeSpan.FromSeconds(30);
        Assert.Equal(("behind", 10, 0), (Refused(service).Refusal.Reason, Refused(service).Refusal.AskAgainInSeconds, beside.Count));
        world.Now += TimeSpan.FromSeconds(10);

        SearchRefusedException refused = Refused(service);
        SearchRefusal refusal = refused.Refusal;
        Assert.Equal(("beingLookedAt", "Inbox", 6L, 7L), (refusal.Reason, refusal.Folder, refusal.InOutlook, refusal.InIndex));
        Assert.Equal(FolderLooker.FewestSeconds, refusal.AskAgainInSeconds);
        Assert.Null(refusal.Repair);
        Assert.Null(refusal.LeaveOut);
        Assert.Contains("comparing 'Inbox' of 'alice@example.com' with the index mail by mail now", refused.Message, StringComparison.Ordinal);

        // Asked for once more it is still the same look.
        Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
        Assert.Equal((1, 0), (beside.Count, world.Times("mails")));

        beside.Dequeue()();
        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request())));
        Assert.Equal((0, 1), (beside.Count, world.Times("mails")));
    }

    [Fact]
    public void ALookAtALargeFolder_IsGoodForAsLongAsItExplainsTheNumbers()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        using MailService service = Server(world, out Queue<Action> beside, most: 5);
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
        beside.Dequeue()();
        Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);

        // Mail comes in and is indexed: other numbers, and the same mail is what they lack.
        world.PutIndexed(inbox, "a mail like any other", Noon.AddDays(-8));
        world.PutIndexed(inbox, "and another", Noon.AddDays(-8));
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", 8L, 7L), (refusal.Reason, refusal.InOutlook, refusal.InIndex));
        Assert.Equal("Damaged offer", Assert.Single(refusal.Mails!).Subject);

        // It is named by a look from before, so the folder is looked at anew, beside the refusal.
        Assert.Equal((1, 2), (beside.Count, world.Times("mails")));
        beside.Dequeue()();

        // A second mail it cannot read is one the look did not see.
        world.Put(inbox, "Damaged invoice", Noon.AddDays(-7));
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
        beside.Dequeue()();
        Assert.Equal(2, Refused(service).Refusal.MailsInAll);
    }

    [Fact]
    public void ALookThatFails_IsTheReasonOfOneRefusal_AndIsTakenOnceMore()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Leftover(inbox, "a mail that is gone");
        world.Windows = Working();
        world.Before = (step, nth) =>
        {
            if (step == "mails" && nth == 1)
            {
                throw new InvalidOperationException("Outlook gives no table of this folder.");
            }
        };
        using MailService service = Server(world, out Queue<Action> beside, most: 5);
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
        beside.Dequeue()();

        SearchRefusedException failed = Refused(service);
        Assert.Equal("notChecked", failed.Refusal.Reason);
        Assert.Contains("Outlook gives no table of this folder.", failed.Message, StringComparison.Ordinal);
        Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
        beside.Dequeue()();
        Assert.Empty(service.Search(Request()).Hits);
    }

    [Fact]
    public void SeveralSmallFolders_AreLookedAtInTheSearch_AsLongAsTheyAreFewMailsTogether()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Projects", 5);
        world.Leftover(inbox, "a mail that is gone");
        world.Leftover(projects, "another");
        world.Windows = Working();
        using MailService service = Server(world, out Queue<Action> beside, most: 11);

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", "Projects"), (refusal.Reason, refusal.Folder));
        Assert.Equal((1, 0), (world.Times("mails"), beside.Count));

        // The Inbox is known by now, so the next search has time for the other.
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal(2, world.Times("mails"));
    }

    [Fact]
    public void BeforeALookAtALargeFolder_OutlooksNumberIsAskedAgain()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail gone = world.Leftover(inbox, "a mail that is gone");
        using MailService service = Server(world, out Queue<Action> beside, most: 5);
        Refused(service);
        int counted = world.Times("folders");
        world.Now += DifferenceWatch.AnnouncementTime;
        world.Before = (step, nth) =>
        {
            // The mailbox is counted, and then the folder by itself: between the two another mail was deleted.
            if (step == "folders" && nth == counted + 2)
            {
                inbox.InOutlook.RemoveAt(0);
            }
        };
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", 20, 0), (refusal.Reason, refusal.AskAgainInSeconds, beside.Count));

        // The index has followed: nothing had to be looked at.
        inbox.InIndex.Remove(gone);
        inbox.InIndex.RemoveAt(0);
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal((0, 0), (beside.Count, world.Times("mails")));
    }

    [Fact]
    public void ADifferenceThatWasSettled_DoesNotCountForTheNextOne()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail gone = world.Leftover(inbox, "a mail that is gone");
        using MailService service = Server(world, out Queue<Action> beside, most: 5);
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        inbox.InIndex.Remove(gone);
        service.Search(Request());

        // An hour later another mail is deleted: as many too many, and just as young.
        world.Now += TimeSpan.FromHours(1);
        world.Leftover(inbox, "another that is gone");
        Assert.Equal(("behind", 20, 0), (Refused(service).Refusal.Reason, Refused(service).Refusal.AskAgainInSeconds, beside.Count));
    }

    // ================================================================ a folder that changes while it is looked at

    [Fact]
    public void AMailThatComesInAndIsIndexedWhileALargeFolderIsLookedAt_IsAHitAfterIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Leftover(inbox, "a mail that is gone");
        using MailService service = Server(world, out Queue<Action> beside, most: 5);
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
        world.Before = (step, nth) =>
        {
            if (step == "entries" && nth == 2)
            {
                world.PutIndexed(inbox, "invoice that came in meanwhile", Noon.AddDays(-2));
            }
        };
        beside.Dequeue()();

        // Taken for an entry of a mail that is gone, it would be subtracted, and the folder would never come out.
        Assert.Equal(new[] { "invoice that came in meanwhile" }, Subjects(service.Search(Request())));
        Assert.Empty(beside);
    }

    [Fact]
    public void AMailThatCameAndWentWhileAFolderWasRead_IsNotMissing()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail? passing = null;
        world.Before = (step, nth) =>
        {
            if (step == "mails" && nth == 1)
            {
                passing = world.Put(inbox, "a mail a rule files elsewhere");
            }
            else if (step == "entries" && nth == 2)
            {
                inbox.InOutlook.Remove(passing!);
            }
        };
        using MailService service = world.Service();
        Assert.Empty(service.FindMissingMails(inbox.Id).Missing);
        Assert.Equal(2, world.Times("mails"));
    }

    // ================================================================ a look from before

    [Theory]
    [InlineData(100)]
    [InlineData(5)]
    public void AMailThatWasMissingAndIsGone_IsNotNamedForAnother_ThatIsMissingNow(int most)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail first = world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        using MailService service = Server(world, out Queue<Action> beside, most);
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Refused(service);
        if (beside.Count > 0)
        {
            beside.Dequeue()();
        }

        Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);
        if (beside.Count > 0)
        {
            beside.Dequeue()();
        }

        // The user deletes it, and another mail comes in that Windows Search cannot read: the numbers are what they were.
        inbox.InOutlook.Remove(first);
        world.Put(inbox, "Damaged invoice", Noon.AddDays(-7));
        if (most == 5)
        {
            // The refusal starts the look that finds it out, and the one after it is right.
            Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);
            beside.Dequeue()();
        }

        Assert.Equal("Damaged invoice", Assert.Single(Refused(service).Refusal.Mails!).Subject);

        // A repair goes by nothing from before, however large the folder is.
        inbox.InOutlook.RemoveAt(inbox.InOutlook.Count - 1);
        world.Put(inbox, "Damaged report", Noon.AddDays(-6));
        SearchStanding standing = service.LookAt(new SearchCheckScope { StoreEntryId = inbox.Mailbox.StoreEntryId, Looks = MailByMail.Whole });
        Assert.Equal("Damaged report", Assert.Single(standing.Mailboxes[0].Missing!.Missing).Subject);
    }

    [Fact]
    public void OfAMailboxThatIsLeftOut_NoLargeFolderIsLookedAt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Folder old = world.DataFile("Archive").Holding(world, "Inbox", 20);
        world.Leftover(old, "a mail that is gone");
        LeftOutInMemory leftOut = new(old.Mailbox);
        using MailService service = world.Service(leftOut);
        Queue<Action> beside = new();
        service.Looker.Start = beside.Enqueue;
        service.MostMailsLookedAt = 10;
        for (int search = 0; search < 2; search++)
        {
            Assert.Equal("Archive", Assert.Single(service.Search(Request()).NotSearched!).Store);
            world.Now += DifferenceWatch.AnnouncementTime;
        }

        Assert.Equal((0, 0), (beside.Count, world.Times("mails")));

        // A small one is, and brings it back.
        service.MostMailsLookedAt = 100;
        Assert.Null(service.Search(Request()).NotSearched);
        Assert.Empty(leftOut.Marks);
    }

    // ================================================================ equal numbers

    [Fact]
    public void EqualNumbers_AreTakenAtTheirWord_AndNoFolderIsLookedAtAfterAnAnswer()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        inbox.Mailbox.Holding(world, "Projects", 2);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        world.Leftover(inbox, "a mail that is gone");
        using MailService service = Server(world, out Queue<Action> beside, most: 5);

        // Six mails and six entries: nothing tells that one of them is another, and the README says so.
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal((0, 0), (beside.Count, world.Times("mails")));
    }

    // ================================================================ the work beside the searches

    [Fact]
    public void Looks_AreTakenOneAfterTheOther_EachOnceHoweverOftenItIsAskedFor()
    {
        using FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        List<string> done = new();
        Assert.Equal(20, looker.Ask("large", 20_000, _ => done.Add("large")));
        Assert.Equal(50, looker.Ask("second", 30_000, _ => done.Add("second")));
        Assert.Equal(20, looker.Ask("LARGE", 20_000, _ => done.Add("twice")));
        Assert.Equal(FolderLooker.MostSeconds, looker.Ask("huge", 1_000_000, _ => done.Add("huge")));
        Assert.Single(beside);
        beside.Dequeue()();
        Assert.Equal(new[] { "large", "second", "huge" }, done);

        // It has stopped, and starts again for the next one.
        looker.Ask("large", 1, _ => done.Add("again"));
        beside.Dequeue()();
        Assert.Equal("again", done[^1]);
    }

    [Fact]
    public void WhileSomebodyWaitsForAnAnswer_NoStepBegins()
    {
        using FolderLooker looker = new();
        List<string> done = new();
        using ManualResetEventSlim begun = new();
        using ManualResetEventSlim over = new();
        IDisposable one = looker.StandAside();
        IDisposable another = looker.StandAside();
        looker.Ask("folder", 100, beforeStep =>
        {
            begun.Set();
            beforeStep();
            done.Add("first step");
            beforeStep();
            done.Add("second step");
            over.Set();
        });
        Assert.True(begun.Wait(TimeSpan.FromSeconds(30)));
        one.Dispose();
        one.Dispose();
        Assert.False(over.Wait(TimeSpan.FromMilliseconds(200)));
        Assert.Empty(done);
        another.Dispose();
        Assert.True(over.Wait(TimeSpan.FromSeconds(30)));
        Assert.Equal(new[] { "first step", "second step" }, done);
    }

    [Fact]
    public void ALook_CarriesNothingOfTheRequestThatAskedForIt()
    {
        using FolderLooker looker = new();
        AsyncLocal<string?> ofTheRequest = new() { Value = "its time limit" };
        string? seen = "nothing yet";
        using ManualResetEventSlim over = new();
        looker.Ask("folder", 100, _ =>
        {
            seen = ofTheRequest.Value;
            over.Set();
        });
        Assert.True(over.Wait(TimeSpan.FromSeconds(30)));
        Assert.Null(seen);
        Assert.Equal("its time limit", ofTheRequest.Value);
    }

    [Fact]
    public void ALookThatEndedWithOutlook_DidNotFail_AndIsTakenAnew()
    {
        using FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        looker.Ask("folder", 100, _ => throw new OutlookUnavailableException("Outlook was closed."));
        beside.Dequeue()();
        looker.Ask("folder", 100, _ => throw new InvalidOperationException("No table."));
        beside.Dequeue()();
        Assert.Equal("No table.", Assert.Throws<InvalidOperationException>(() => looker.Ask("folder", 100, _ => { })).Message);
    }

    [Fact]
    public void AServerThatCloses_EndsTheLookAtItsNextStep_AndBeginsNoOther()
    {
        FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        List<string> done = new();
        looker.Ask("one", 100, beforeStep =>
        {
            done.Add("begun");
            looker.Dispose();
            beforeStep();
            done.Add("went on");
        });
        looker.Ask("two", 100, _ => done.Add("two"));
        beside.Dequeue()();
        Assert.Equal(new[] { "begun" }, done);
        looker.Ask("three", 100, _ => done.Add("three"));
        Assert.Empty(beside);
    }
}
