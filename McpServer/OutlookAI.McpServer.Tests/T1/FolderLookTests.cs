using OutlookAI.Core.AddIn;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When a search looks at a folder mail by mail (question 260): at a small one at once, at a large one beside the search, which
/// refuses until that is done, and after an answer once at every folder, because equal numbers can hide a mail that is missing
/// beside an entry of one that is gone. Driven through the service over a <see cref="SearchWorld"/>; the work beside a search
/// runs when the test says so.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class FolderLookTests
{
    /// <summary>What the looks said, in memory.</summary>
    private sealed class LookedAtInMemory : ILookedAtFolders
    {
        internal Dictionary<string, bool> Folders { get; } = new();

        public IReadOnlyDictionary<string, bool> Read() => new Dictionary<string, bool>(Folders);

        public void Remember(string name, bool? clean)
        {
            Folders.Remove(name);
            if (clean != null)
            {
                Folders[name] = clean.Value;
            }
        }
    }

    /// <summary>A server that takes <paramref name="most"/> mails for the most to look at in a search; its work beside the searches waits in <paramref name="beside"/>.</summary>
    private static MailService Server(SearchWorld world, out Queue<Action> beside, long most = 10_000, LookedAtInMemory? lookedAt = null)
    {
        MailService service = world.Service();
        Queue<Action> waiting = beside = new Queue<Action>();
        service.Looker.Start = waiting.Enqueue;
        service.MostMailsLookedAt = most;
        service.LookedAt = lookedAt;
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

        if (!working)
        {
            // A mail that was deleted just now leaves the index in seconds, which is sooner than a look at all of them.
            SearchRefusal young = Refused(service).Refusal;
            Assert.Equal(("behind", 20, 0), (young.Reason, young.AskAgainInSeconds, beside.Count));
            world.Now += DifferenceWatch.AnnouncementTime;
        }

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
        Assert.Equal((0, 1), (beside.Count, world.Times("mails")));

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
        Assert.Equal(("beingLookedAt", "Projects"), (refusal.Reason, refusal.Folder));
        Assert.Equal((1, 1), (world.Times("mails"), beside.Count));

        // The Inbox is known by now, so the next search has time for the other.
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal(2, world.Times("mails"));
    }

    // ================================================================ equal numbers

    [Fact]
    public void AfterAnAnswer_EveryFolderIsLookedAtOnce_AndAMailHiddenBehindEqualNumbersIsFoundOut()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        inbox.Mailbox.Holding(world, "Projects", 2);
        inbox.Mailbox.Holding(world, "Empty", 0);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        world.Leftover(inbox, "a mail that is gone");
        LookedAtInMemory lookedAt = new();
        using MailService service = Server(world, out Queue<Action> beside, lookedAt: lookedAt);

        // Six mails and six entries: nothing tells that one of them is another.
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal((1, 0), (beside.Count, world.Times("mails")));
        beside.Dequeue()();
        Assert.Equal(2, world.Times("mails"));
        Assert.Equal(new[] { false, true }, lookedAt.Folders.Values.Order());

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", "Inbox", 6L, 5L), (refusal.Reason, refusal.Folder, refusal.InOutlook, refusal.InIndex));
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("Damaged offer", Assert.Single(Refused(service).Refusal.Mails!).Subject);
        Assert.Equal((0, 2), (beside.Count, world.Times("mails")));

        // A server that starts later does not take that folder at its numbers, and does not look at the other again.
        using MailService later = Server(world, out Queue<Action> theirs, lookedAt: lookedAt);
        Assert.Equal(("behind", "Inbox"), (Refused(later).Refusal.Reason, Refused(later).Refusal.Folder));
        Assert.Equal((0, 3), (theirs.Count, world.Times("mails")));

        // Once both are gone it is a folder like any other, for the server after that as well.
        inbox.InOutlook.RemoveAll(m => m.Subject == "Damaged offer");
        inbox.InIndex.RemoveAll(m => m.Subject == "a mail that is gone");
        using MailService last = Server(world, out Queue<Action> none, lookedAt: lookedAt);
        Assert.Empty(last.Search(Request()).Hits);
        Assert.Equal((0, 4), (none.Count, world.Times("mails")));
        Assert.All(lookedAt.Folders.Values, clean => Assert.True(clean));
        using MailService another = Server(world, out none, lookedAt: lookedAt);
        Assert.Empty(another.Search(Request()).Hits);
        Assert.Equal((0, 4), (none.Count, world.Times("mails")));
    }

    [Fact]
    public void AFolderInWhichOnlyAMailIsMissing_OrOnlyAnEntryLeftOver_IsNotKept_BecauseItsNumbersSaySo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Leftover(inbox, "a mail that is gone");
        LookedAtInMemory lookedAt = new();
        using MailService service = Server(world, out Queue<Action> beside, lookedAt: lookedAt);
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal((1, 0, 0), (world.Times("mails"), beside.Count, lookedAt.Folders.Count));
    }

    [Fact]
    public void WhereNothingIsKept_NoFolderIsLookedAtForItsOwnSake()
    {
        // Every other host of the service: a test, the live tier, the add-in's part.
        SearchWorld world = OneDataFile(out _);
        using MailService service = Server(world, out Queue<Action> beside);
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Empty(beside);
    }

    [Fact]
    public void WhileAnotherServerLooksAtFolders_ThisOneDoesNot_AndTriesAgainAfterItsNextAnswer()
    {
        SearchWorld world = OneDataFile(out _);
        using MailService service = Server(world, out Queue<Action> beside, lookedAt: new LookedAtInMemory());
        using ManualResetEventSlim taken = new();
        using ManualResetEventSlim over = new();
        Thread other = new(() =>
        {
            using IDisposable claim = ProcessClaim.Take(FolderLooker.ClaimName, TimeSpan.FromSeconds(30))!;
            taken.Set();
            over.Wait();
        });
        other.Start();
        taken.Wait();
        try
        {
            Assert.Empty(service.Search(Request()).Hits);
            beside.Dequeue()();
            Assert.Equal(0, world.Times("mails"));
        }
        finally
        {
            over.Set();
            other.Join();
        }

        Assert.Empty(service.Search(Request()).Hits);
        beside.Dequeue()();
        Assert.Equal(1, world.Times("mails"));

        // Once it was looked at, that is all.
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Empty(beside);
    }

    // ================================================================ the work beside the searches

    [Fact]
    public void WhatASearchWaitsFor_GoesFirst_AndLeavesOutlookNoRest()
    {
        using FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        List<string> done = new();
        void Look(string name, Action<TimeSpan> rest)
        {
            // With the rest this asks for, the test would take an hour each time.
            done.Add(name);
            if (name != "offered")
            {
                rest(TimeSpan.FromMinutes(20));
            }
        }

        looker.Offer("offered", 100, rest => Look("offered", rest));
        Assert.Equal(20, looker.Ask("large", 20_000, rest => Look("large", rest)));
        Assert.Equal(50, looker.Ask("second", 30_000, rest => Look("second", rest)));
        Assert.Equal(20, looker.Ask("LARGE", 20_000, rest => Look("twice", rest)));
        Assert.Equal(FolderLooker.MostSeconds, looker.Ask("huge", 1_000_000, rest => Look("huge", rest)));
        Assert.Single(beside);
        beside.Dequeue()();
        Assert.Equal(new[] { "large", "second", "huge", "offered" }, done);

        // It has stopped, and starts again for the next one.
        looker.Ask("large", 1, rest => Look("again", rest));
        beside.Dequeue()();
        Assert.Equal("again", done[^1]);
    }

    [Fact]
    public void ALookNobodyWaitsFor_LeavesOutlookThreeTimesAsLongAsEachStepTook_UntilASearchNeedsIt()
    {
        using FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        TimeSpan rested = TimeSpan.Zero;
        int looks = 0;
        int? seconds = null;
        looker.Offer("folder", 100, rest =>
        {
            DateTime from = MonotonicClock.UtcNow;
            rest(TimeSpan.FromMilliseconds(40));
            rested = MonotonicClock.UtcNow - from;

            // From here on a search waits for this very folder, and there is no more rest.
            seconds = looker.Ask("folder", 100, _ => looks++);
            rest(TimeSpan.FromMinutes(20));
            looks++;
        });
        beside.Dequeue()();
        Assert.True(rested >= TimeSpan.FromMilliseconds(115), "It rested " + rested);
        Assert.Equal((FolderLooker.FewestSeconds, 1), (seconds, looks));
        Assert.Empty(beside);
    }

    [Fact]
    public void AServerThatCloses_EndsTheLookAtItsNextStep_AndBeginsNoOther()
    {
        FolderLooker looker = new();
        Queue<Action> beside = new();
        looker.Start = beside.Enqueue;
        List<string> done = new();
        looker.Ask("one", 100, rest =>
        {
            done.Add("begun");
            looker.Dispose();
            rest(TimeSpan.Zero);
            done.Add("went on");
        });
        looker.Ask("two", 100, _ => done.Add("two"));
        beside.Dequeue()();
        Assert.Equal(new[] { "begun" }, done);
        looker.Ask("three", 100, _ => done.Add("three"));
        Assert.Empty(beside);
    }

    [Fact]
    public void AFoldersNameInTheList_TellsNothingOfTheFolder_AndIsTheSameHoweverItsPlaceIsWritten()
    {
        string name = LookedAtFoldersRegistry.NameOf("mapi16://x/alice@example.com($1a2b)\0Inbox\0AA10");
        Assert.Matches("^[0-9a-f]{32}$", name);
        Assert.Equal(name, LookedAtFoldersRegistry.NameOf("MAPI16://X/Alice@example.com($1A2B)\0inbox\0aa10"));
        Assert.NotEqual(name, LookedAtFoldersRegistry.NameOf("mapi16://x/alice@example.com($1a2b)\0Inbox\0AA11"));
    }
}
