// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When a search looks at a folder mail by mail: at a small one at once, and at a large one beside the search, which refuses
/// until that is done. Driven through the service over a <see cref="SearchWorld"/>; the work beside a search runs when the
/// test says so.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class FolderLookTests
{
    /// <summary>
    /// A server that looks at no more than <paramref name="most"/> mails within a search; its work beside the searches waits in
    /// <paramref name="beside"/>.
    /// </summary>
    private static MailService Server(SearchWorld world, out Queue<Action> beside, long most)
    {
        MailService service = world.Service();
        Queue<Action> waiting = beside = new Queue<Action>();
        service.Looker.Start = waiting.Enqueue;
        service.MostMailsLookedAt = most;
        return service;
    }

    /// <summary>
    /// Windows Search reads the mails a look found missing once more, and the search is refused for that time without another
    /// look. After it a large folder is looked at once more.
    /// </summary>
    private static void ReadAgainInVain(SearchWorld world, MailService service, Queue<Action> beside)
    {
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", "130 s to read again", null), (refusal.Reason, WaitsFor(refusal), refusal.Repair));
        world.Now += MailsReadAgain.Time;
        SearchRefusal after = Refused(service).Refusal;
        if (service.MostMailsLookedAt < after.InOutlook)
        {
            Assert.Equal(("beingLookedAt", 1), (after.Reason, beside.Count));
            beside.Dequeue()();
        }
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

        // A mail that was deleted just now leaves the index within seconds, sooner than a look at all of them would end.
        SearchRefusedException young = Refused(service);
        Assert.Equal(("behind", "a change", 0), (young.Refusal.Reason, WaitsFor(young.Refusal), beside.Count));
        Assert.Equal((6L, 7L), (young.Refusal.InOutlook, young.Refusal.InIndex));
        Assert.Contains("mail in 'Inbox' of 'alice@example.com' has just changed", young.Message, StringComparison.Ordinal);
        world.Now += TimeSpan.FromSeconds(30);
        Assert.Equal(("behind", "a change", 0), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal), beside.Count));
        world.Now += TimeSpan.FromSeconds(10);

        SearchRefusedException refused = Refused(service);
        SearchRefusal refusal = refused.Refusal;
        Assert.Equal(("beingLookedAt", "Inbox", 6L, 7L), (refusal.Reason, refusal.Folder, refusal.InOutlook, refusal.InIndex));
        Assert.Equal("a look of 10 s", WaitsFor(refusal));
        Assert.Null(refusal.Repair);
        Assert.Null(refusal.LeaveOut);
        Assert.Contains("comparing 'Inbox' of 'alice@example.com' with the index mail by mail now", refused.Message, StringComparison.Ordinal);

        // Asked for once more, it is still the same look.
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
        ReadAgainInVain(world, service, beside);
        Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);

        // Mail comes in and is indexed: the numbers differ, and the same mail is still what the index lacks.
        world.PutIndexed(inbox, "a mail like any other", Noon.AddDays(-8));
        world.PutIndexed(inbox, "and another", Noon.AddDays(-8));
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", 8L, 7L), (refusal.Reason, refusal.InOutlook, refusal.InIndex));
        Assert.Equal("Damaged offer", Assert.Single(refusal.Mails!).Subject);

        // The mail is named by an earlier look, so the folder is looked at anew beside the refusal, once in so many seconds,
        // however often a chat asks.
        Assert.Equal((1, 4), (beside.Count, world.Times("mails")));
        beside.Dequeue()();
        Refused(service);
        Assert.Empty(beside);

        // A second mail Windows Search cannot read is one the look did not see.
        world.Put(inbox, "Damaged invoice", Noon.AddDays(-7));
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
        beside.Dequeue()();
        ReadAgainInVain(world, service, beside);
        Assert.Equal(2, Refused(service).Refusal.MailsInAll);
        Assert.Equal(new[] { "Damaged offer", "Damaged invoice" }.Select(s => AddressOf(inbox, inbox.InOutlook.Single(m => m.Subject == s))), world.ReadAgain);
    }

    /// <summary>
    /// The index follows a move in 8 to 17 seconds. Until then a large folder with entries that are known to be left over is one
    /// mail short. Reading its list can take a minute, so no search does that while somebody waits.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AMailThatWasJustMovedIntoALargeFolder_MakesNobodyReadTheListOfTheIndex(bool working)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Leftover(inbox, "a mail that is gone");
        world.Windows = working ? Working() : Idle();
        using MailService service = Server(world, out Queue<Action> beside, most: 5);
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Refused(service);
        beside.Dequeue()();
        Assert.Empty(service.Search(Request()).Hits);
        int lists = world.Times("entries");

        Mail moved = world.Put(inbox, "a mail that was just moved here", Noon.AddDays(-9));
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += TimeSpan.FromSeconds(8);
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Index(inbox, moved);
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal((lists, 0), (world.Times("entries"), beside.Count));

        // Windows Search drops the entry that was left over: that shows as one too few as well, and a look beside the searches settles it.
        inbox.InIndex.RemoveAll(m => m.Subject == "a mail that is gone");
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal(("beingLookedAt", lists), (Refused(service).Refusal.Reason, world.Times("entries")));
        beside.Dequeue()();
        Assert.Empty(service.Search(Request()).Hits);
    }

    [Theory]
    [InlineData(0, 60)]
    [InlineData(149, 60)]
    [InlineData(150, 61)]
    [InlineData(88_037, 646)]
    public void TheListOfAFolder_HasLongerTheMoreEntriesItHas(long entries, int seconds)
    {
        Assert.Equal(seconds, MailService.SecondsToReadAFolder(entries));
        Assert.True(MailService.SecondsToReadAFolder(long.MaxValue) > 0);
    }

    [Fact]
    public void ALookAtAFolder_GivesTheIndexThatTime()
    {
        SearchWorld world = OneDataFile(out Folder inbox, mails: 300);
        world.Leftover(inbox, "a mail that is gone");
        world.Windows = Working();
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);
        service.FindMissingMails(inbox.Id);
        Assert.Equal(new int?[] { 62, 62, 62, 62 }, world.SecondsForAFolder);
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

        // The Inbox is known by now, so this search has time for the other folder.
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
            // The mailbox is counted, and then the folder by itself: between the two another mail is deleted.
            if (step == "folders" && nth == counted + 2)
            {
                inbox.InOutlook.RemoveAt(0);
            }
        };
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", "a change", 0), (refusal.Reason, WaitsFor(refusal), beside.Count));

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

        // An hour later another mail is deleted: again one too many, and again a new difference.
        world.Now += TimeSpan.FromHours(1);
        world.Leftover(inbox, "another that is gone");
        Assert.Equal(("behind", "a change", 0), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal), beside.Count));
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

        // Taken for an entry of a mail that is gone, it would be subtracted, and the search would leave it out without a word.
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

    /// <summary>
    /// The numbers are what they were, but the mail is another one that came in just now. Windows Search may still take it, so
    /// nothing is called unreadable or offered to be moved before it had the time.
    /// </summary>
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

        ReadAgainInVain(world, service, beside);
        Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);
        Assert.Empty(beside);
        world.Now += DifferenceWatch.AnnouncementTime;

        // The user deletes it, and another mail comes in: the numbers are what they were.
        inbox.InOutlook.Remove(first);
        world.Put(inbox, "Damaged invoice", Noon.AddDays(-7));
        if (most == 5)
        {
            // The refusal starts the look that finds it out, and the next refusal is right.
            Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);
            beside.Dequeue()();
        }

        SearchRefusal young = Refused(service).Refusal;
        Assert.Equal(("behind", 6L, 5L, null), (young.Reason, young.InOutlook, young.InIndex, young.Repair));
        world.Now += DifferenceWatch.AnnouncementTime;
        ReadAgainInVain(world, service, beside);
        Assert.Equal("Damaged invoice", Assert.Single(Refused(service).Refusal.Mails!).Subject);

        // A repair uses nothing from an earlier look, however large the folder is.
        inbox.InOutlook.RemoveAt(inbox.InOutlook.Count - 1);
        world.Put(inbox, "Damaged report", Noon.AddDays(-6));
        SearchVerdict Whole() => service.LookAt(new SearchCheckScope { StoreEntryId = inbox.Mailbox.StoreEntryId, Looks = MailByMail.Whole }).Mailboxes[0].Verdict;
        Assert.Equal(SearchVerdict.Behind, Whole());
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal((SearchVerdict.Behind, 3), (Whole(), world.ReadAgain.Count));
        world.Now += MailsReadAgain.Time;
        Assert.Equal(SearchVerdict.UnreadableMails, Whole());
    }

    [Fact]
    public void AMailThatCameAfterAnHourInWhichNobodyLooked_IsNotUnreadable_BecauseAnotherWas()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail first = world.Put(inbox, "slow offer", Noon.AddDays(-9));
        using MailService service = world.Service();
        world.StaysOut(service);
        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);

        // Windows Search took it after all, an hour went by, and another mail has just come: six and five again.
        world.Index(inbox, first);
        world.Now += TimeSpan.FromHours(1);
        Mail second = world.Put(inbox, "invoice of today", Noon.AddDays(-7));
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", null), (refusal.Reason, refusal.Repair));
        world.Index(inbox, second);
        Assert.Equal(new[] { "invoice of today" }, Subjects(service.Search(Request())));
    }

    /// <summary>The user answers an hour later, and the same mails are still missing.</summary>
    [Fact]
    public void MailsThatAreStillMissingAnHourLater_AreUnreadableAtOnce()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();
        world.StaysOut(service);
        world.Now += TimeSpan.FromHours(1);
        Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);

        // An indexer that was started anew has not been told of the mails, so it is told again.
        world.Windows = new WindowsSearchReading { Status = 0, ItemsInIndex = 100, ProcessId = 4711 };
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.StaysOut(service);
        Assert.Equal(("unreadableMails", 2), (Refused(service).Refusal.Reason, world.ReadAgain.Count));
    }

    /// <summary>
    /// One mail was deleted, and an hour later another one: nobody saw that it is another, so the difference counts as new.
    /// </summary>
    [Fact]
    public void ALargeFolderNobodyAskedForForAnHour_IsNotReadForADifferenceThatIsNew()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail gone = world.Leftover(inbox, "a mail that is gone");
        using MailService service = Server(world, out Queue<Action> beside, most: 5);
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        inbox.InIndex.Remove(gone);
        world.Now += TimeSpan.FromHours(1);
        world.Leftover(inbox, "another that is gone");
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", "a change", 0), (refusal.Reason, WaitsFor(refusal), beside.Count));
    }

    /// <summary>What a look found while a mail came or went is about past numbers, and settles nothing for the next search.</summary>
    [Fact]
    public void ALookDuringWhichAMailWent_IsNotTheLastWordOnTheNumbersBeforeIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail passing = world.Put(inbox, "a mail a rule files elsewhere", Noon.AddDays(-3));
        using MailService service = world.Service();
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        world.Before = (step, nth) =>
        {
            if (step == "entries" && nth == 2)
            {
                inbox.InOutlook.Remove(passing);
            }
        };
        Assert.Empty(service.Search(Request()).Hits);

        // Six and five once more, this time for a mail that is there.
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.StaysOut(service);
        Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);
    }

    [Fact]
    public void AMailboxThatIsLeftOut_ComesBackAfterALookAtItsLargeFolder_WhichIsTakenOnceForTheSameNumbers()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Folder old = world.DataFile("Archive").Holding(world, "Inbox", 20);
        world.Leftover(old, "a mail that is gone");
        Mail[] damaged = { world.Put(old, "Damaged offer", Noon.AddDays(-9)), world.Put(old, "Damaged report", Noon.AddDays(-8)) };
        LeftOutInMemory leftOut = new(old.Mailbox);
        using MailService service = world.Service(leftOut);
        Queue<Action> beside = new();
        service.Looker.Start = beside.Enqueue;
        service.MostMailsLookedAt = 10;
        for (int search = 0; search < 2; search++)
        {
            Assert.Equal("Archive", Assert.Single(service.Search(Request()).NotSearched!).Store);
            Assert.Equal((0, 0), (beside.Count, world.Times("mails")));
            world.Now += DifferenceWatch.AnnouncementTime - TimeSpan.FromSeconds(1);
        }

        // The look is taken once for these numbers, and the search answers meanwhile.
        for (int search = 0; search < 3; search++)
        {
            Assert.Equal("Archive", Assert.Single(service.Search(Request()).NotSearched!).Store);
            Assert.Equal(search == 0 ? 1 : 0, beside.Count);
            beside.TryDequeue(out Action? look);
            look?.Invoke();
            world.Now += DifferenceWatch.AnnouncementTime;
        }

        // Both are indexed after all, and the entry of the mail that is gone is known from that look.
        world.Index(old, damaged[0]);
        world.Index(old, damaged[1]);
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

        // Six mails and six entries: nothing shows that one of them is another. McpServer/README.md says so.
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
        (int Number, int Seconds) Ask(string folder, long mails, string says)
        {
            LookUnderWay look = looker.Ask(folder, mails, _ => done.Add(says));
            return (look.Number, look.Seconds);
        }

        Assert.Equal((1, 20), Ask("large", 20_000, "large"));
        Assert.Equal((2, 50), Ask("second", 30_000, "second"));
        Assert.Equal((1, 20), Ask("LARGE", 20_000, "twice"));
        Assert.Equal((3, FolderLooker.MostSeconds), Ask("huge", 1_000_000, "huge"));
        Assert.Single(beside);
        beside.Dequeue()();
        Assert.Equal(new[] { "large", "second", "huge" }, done);
        Assert.Equal(3, looker.Done);

        // It has stopped, and starts again for the next one.
        Assert.Equal((4, FolderLooker.FewestSeconds), Ask("large", 1, "again"));
        beside.Dequeue()();
        Assert.Equal(("again", 4), (done[^1], looker.Done));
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

    /// <summary>A look says at which step it stands aside, also of one that is behind it, so that a search can tell whether it gets on.</summary>
    [Fact]
    public void ALookThatStandsAside_SaysAtWhichStep_AndOneAtWorkSaysNothing()
    {
        using FolderLooker looker = new();
        using ManualResetEventSlim atWork = new();
        using ManualResetEventSlim goesOn = new();
        bool StandsAsideAt(int step) => SpinWait.SpinUntil(() => looker.HeldAtStep == step, TimeSpan.FromSeconds(30));
        LookUnderWay Ask(string folder) => looker.Ask(folder, 100, beforeStep =>
        {
            beforeStep();
            atWork.Set();
            goesOn.Wait(TimeSpan.FromSeconds(30));
            beforeStep();
        });

        IDisposable caller = looker.StandAside();
        Ask("folder");
        Assert.True(StandsAsideAt(0));
        Assert.Equal((0, 0), (Ask("folder").HeldAtStep, Ask("the next").HeldAtStep));

        caller.Dispose();
        Assert.True(atWork.Wait(TimeSpan.FromSeconds(30)));
        using (looker.StandAside())
        {
            Assert.Null(Ask("folder").HeldAtStep);
            goesOn.Set();
            Assert.True(StandsAsideAt(1));
        }

        Assert.True(SpinWait.SpinUntil(() => looker.Done == 2, TimeSpan.FromSeconds(30)));
        Assert.Null(looker.HeldAtStep);
    }

    /// <summary>A search that waits for a look does not count as one that waits for its answer. It counts again when it goes on.</summary>
    [Fact]
    public void ASearchThatWaits_LetsTheLookGoOn_AndIsWokenByItsEnd()
    {
        using FolderLooker looker = new();
        List<string> done = new();
        using ManualResetEventSlim begun = new();
        using ManualResetEventSlim over = new();
        using (looker.StandAside())
        {
            looker.Ask("folder", 100, beforeStep =>
            {
                beforeStep();
                done.Add("the look");
            });
            Assert.True(looker.Wait(TimeSpan.FromMinutes(10), 0, CancellationToken.None));
            Assert.Equal(("the look", 1), (Assert.Single(done), looker.Done));

            looker.Ask("another", 100, beforeStep =>
            {
                begun.Set();
                beforeStep();
                over.Set();
            });
            Assert.True(begun.Wait(TimeSpan.FromSeconds(30)));
            Assert.False(over.Wait(TimeSpan.FromMilliseconds(200)));
        }

        Assert.True(over.Wait(TimeSpan.FromSeconds(30)));
    }

    /// <summary>The look ended between the search's own look and its waiting.</summary>
    [Fact]
    public void ALookThatHasEndedByThen_IsNotWaitedFor()
    {
        using FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        looker.Ask("folder", 100, _ => { });
        int before = looker.Done;
        beside.Dequeue()();
        Assert.True(looker.Wait(TimeSpan.FromMinutes(10), before, CancellationToken.None));
    }

    [Fact]
    public async Task ASearchThatWaits_LetsGoOfNoOtherSearch()
    {
        using FolderLooker looker = new();
        using ManualResetEventSlim over = new();
        IDisposable other = await Task.Run(() => looker.StandAside());
        using (looker.StandAside())
        {
            looker.Ask("folder", 100, beforeStep =>
            {
                beforeStep();
                over.Set();
            });
            Assert.True(looker.Wait(TimeSpan.FromMilliseconds(200), 0, CancellationToken.None));
            Assert.False(over.IsSet);
            other.Dispose();
            Assert.True(looker.Wait(TimeSpan.FromMinutes(10), 0, CancellationToken.None));
            Assert.True(over.IsSet);
        }
    }

    [Fact]
    public async Task AWait_EndsWhenItsCallerGoesAway_AndWhenTheServerCloses()
    {
        FolderLooker looker = new();
        using CancellationTokenSource gone = new();
        Task<bool> waiting = Task.Run(() => looker.Wait(TimeSpan.FromMinutes(10), 0, gone.Token));
        gone.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waiting);

        Task<bool> another = Task.Run(() => looker.Wait(TimeSpan.FromMinutes(10), 0, CancellationToken.None));
        looker.Dispose();
        Assert.False(await another);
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

    public static TheoryData<Exception> OfAnOutlookThatIsAway => new()
    {
        new OutlookUnavailableException("Outlook was closed."),
        new ComHostStartingException(5, "it is closing"),
        new OutlookNotRespondingException("Outlook does not respond.", 30, 4242),
        new System.Runtime.InteropServices.COMException("The RPC server is unavailable.", unchecked((int)0x800706BA)),
    };

    [Theory]
    [MemberData(nameof(OfAnOutlookThatIsAway))]
    public void ALookThatEndedWithOutlook_DidNotFail_AndIsTakenAnew(Exception away)
    {
        using FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        looker.Ask("folder", 100, _ => throw away);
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
