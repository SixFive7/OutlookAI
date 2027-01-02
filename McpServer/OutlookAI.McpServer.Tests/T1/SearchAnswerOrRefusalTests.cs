// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A search answers or refuses: it answers when the index's number of mails in every folder searched, together with the new
/// mail read from Outlook, is Outlook's own number, and is the same after the search as before it. Everything else is a
/// refusal that says why. Driven through the service over a <see cref="SearchWorld"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchAnswerOrRefusalTests
{
    // ================================================================ an answer

    [Fact]
    public void WhereTheIndexHoldsEveryMail_ASearchAnswers_AlsoWithNothing()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = world.Service();

        // No match at all is an answer too, for it is known that there is none.
        SearchOutcome none = service.Search(Request());
        Assert.Empty(none.Hits);
        Assert.Null(none.Advice);
        Assert.Null(none.NotSearched);

        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));

        // One search: one look at new mail, one count in Outlook, the index counted before the search and after it.
        SearchWorld fresh = OneDataFile(out _);
        using MailService another = fresh.Service();
        another.Search(Request());
        Assert.Equal(
            (1, 1, 2, 1, 0, 0),
            (fresh.Times("sweep"), fresh.Times("folders"), fresh.Times("count"), fresh.Times("search"), fresh.Times("mails"), fresh.Times("entries")));
    }

    [Theory]
    [InlineData(0)] // One day asked for as from that day until that day.
    [InlineData(-31)]
    public void APeriodWithNoMomentInIt_IsRefusedInTheWordsOfTheTool(int days)
    {
        SearchRequest request = Request();
        request.AfterUtc = Noon.Date;
        request.BeforeUtc = Noon.Date.AddDays(days);
        AssertRefusedUnasked(request, "after has to be earlier than before", "after=2026-07-01 and before=2026-07-02");
    }

    [Theory]
    [InlineData("alice@example.com; bob@example.com")]
    [InlineData("alice@example.com,bob@example.com")]
    [InlineData("Alice <alice@example.com>, Bob <bob@example.com>")]
    public void TwoSenders_AreRefused_WhereAnEmptyAnswerWouldSayThatNeitherWrote(string from)
    {
        SearchRequest request = Request();
        request.From = from;
        AssertRefusedUnasked(request, "from takes one sender", "one search for each");
    }

    [Theory]
    [InlineData("Alice <alice@example.com>")]
    [InlineData("alice@example.com Bob")] // What Alice sent for Bob.
    public void OneAddressAndANameInFrom_IsSearched(string from)
    {
        using MailService service = OneDataFile(out _).Service();
        SearchRequest request = Request();
        request.From = from;
        Assert.Empty(service.Search(request).Hits);
    }

    /// <summary>Some programs give the address of a sender without a name as the name too.</summary>
    [Theory]
    [InlineData("bob@example.com <bob@example.com>")]
    [InlineData("Bob@Example.com <bob@example.com>")]
    public void OneAddressTwiceInFrom_IsOneSender(string from)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "an indexed invoice", Noon.AddHours(-1));
        world.Put(inbox, "a new invoice");
        using MailService service = world.Service();
        SearchRequest request = Request();
        request.From = from;
        Assert.Equal(new[] { "a new invoice", "an indexed invoice" }, Subjects(service.Search(request)));
    }

    /// <summary>The index compares whole seconds, so a period that begins and ends within one would hold nothing there.</summary>
    [Fact]
    public void APeriodWithAPartOfASecond_HoldsTheWholeOfIt_InTheIndexAndInNewMail()
    {
        // The first is older than what is read from Outlook as new mail, so only the index can find it.
        SearchWorld world = OneDataFile(out Folder inbox);
        DateTime longAgo = Noon.AddDays(-9);
        world.PutIndexed(inbox, "an indexed invoice", longAgo);
        world.PutIndexed(inbox, "an indexed invoice a second later", longAgo.AddSeconds(1));
        world.Put(inbox, "a new invoice", Noon);
        world.Put(inbox, "a new invoice a second later", Noon.AddSeconds(1));
        using MailService service = world.Service();
        foreach ((DateTime from, string subject, string source) in new[] { (longAgo, "an indexed invoice", "index"), (Noon, "a new invoice", "live") })
        {
            SearchRequest request = Request();
            request.AfterUtc = from;
            request.BeforeUtc = from.AddMilliseconds(500);
            HitSummary hit = Assert.Single(service.Search(request).Hits);
            Assert.Equal((subject, source), (hit.Subject, hit.Source));
        }
    }

    private static void AssertRefusedUnasked(SearchRequest request, params string[] said)
    {
        SearchWorld world = OneDataFile(out _);
        using MailService service = world.Service();
        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.Search(request));
        Assert.All(said, text => Assert.Contains(text, refused.Message, StringComparison.Ordinal));
        Assert.Null(refused.ParamName);
        Assert.Equal((0, 0), (world.Times("sweep"), world.Times("search")));
    }

    [Fact]
    public void TheNextPage_BeginsWithTheSecondThePageBeforeEndedIn_SoNoMailIsOnNeither()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        for (int i = 0; i < 7; i++)
        {
            // The third, the fourth and the fifth came in in one second.
            world.PutIndexed(inbox, "invoice " + i, Noon.AddDays(-2).AddSeconds(-Math.Clamp(i, 0, 2) - Math.Max(0, i - 4)));
        }

        using MailService service = world.Service();
        SearchOutcome page = service.Search(Request(top: 4));
        HashSet<string?> found = new(Subjects(page));
        int pages = 1;
        while (page.Truncated)
        {
            SearchRequest next = Request(top: 4);
            next.BeforeUtc = ToolDates.Before(
                System.Text.RegularExpressions.Regex.Match(Assert.Single(page.Advice!), "before=(\\S+Z)").Groups[1].Value, TimeZoneInfo.Utc);
            page = service.Search(next);
            found.UnionWith(Subjects(page));
            Assert.True(++pages <= 3, "Each page ends in an older second than the one before.");
        }

        Assert.Equal(7, found.Count);
    }

    [Fact]
    public void HitsOfOneSecondThatDoNotFit_AreNotSaidToBeReachedWithBefore()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        for (int i = 0; i < 4; i++)
        {
            world.PutIndexed(inbox, "invoice " + i, Noon.AddDays(-2));
        }

        using MailService service = world.Service();
        string advice = Assert.Single(service.Search(Request(top: 3)).Advice!);
        Assert.DoesNotContain("before=", advice, StringComparison.Ordinal);
        Assert.Contains("raise top, or narrow", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderThatIsNotForMail_IsSearched_AndTheAnswerSaysThatItWasNotChecked()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder calendar = inbox.Mailbox.Holding(world, "Calendar", 3, forMail: false);
        world.Put(calendar, "invoice to discuss");
        using MailService service = world.Service();

        Assert.Contains("was not checked", Assert.Single(service.Search(Request(folderId: calendar.Id)).Advice!), StringComparison.Ordinal);
        Assert.Null(service.Search(Request(folderId: inbox.Id)).Advice);
    }

    [Fact]
    public void AMailThatCameInJustNow_IsReadFromOutlook_AndTheNumbersComeOut()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of this minute");
        world.Put(inbox, "something else of this minute", Noon.AddMinutes(-1));
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request());
        HitSummary hit = Assert.Single(answer.Hits);
        Assert.Equal(("live", "invoice of this minute"), (hit.Source, hit.Subject));
    }

    [Fact]
    public void AMailInBoth_IsShownOnce_AndOneOfTwoAlikeSecondsApartIsNotLost()
    {
        // A monitoring system sends two mails of one subject within seconds. The index holds the first.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice alarm", Noon);
        world.Put(inbox, "invoice alarm", Noon.AddSeconds(8));
        using MailService service = world.Service();

        Assert.Equal(new[] { "live", "index" }, service.Search(Request()).Hits.Select(h => h.Source));
    }

    /// <summary>One mail went to two addresses, and a rule filed one of the two in a folder of its own that has the same name.</summary>
    [Fact]
    public void TwoMailsAlikeInTwoFoldersOfOneName_AreTwo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox.Mailbox.Holding(world, "Projects/Inbox", 2), "invoice for both", Noon, size: 2000);
        world.Put(inbox, "invoice for both", Noon);
        using MailService service = world.Service();

        Assert.Equal(
            new[] { ("index", "Projects/Inbox"), ("live", "Inbox") },
            service.Search(Request()).Hits.Select(h => (h.Source, h.Folder!)).OrderBy(h => h.Source, StringComparer.Ordinal));
    }

    /// <summary>The index file holds more folders than one statement reads, and each mailbox fewer: the other ones are no reason to refuse.</summary>
    [Fact]
    public void TheFoldersOfAllMailboxesTogether_MayBeMoreThanOneStatementReads()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mailbox archive = world.DataFile("Archive");
        for (int i = 0; i < MailService.FolderWalkAbsoluteCap / 2; i++)
        {
            string path = "Customer " + i.ToString(System.Globalization.CultureInfo.InvariantCulture);
            inbox.Mailbox.Holding(world, path, 1);
            archive.Holding(world, path, 1);
        }

        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request(folderId: inbox.Id))));
    }

    /// <summary>The index finds the first by the text of its attachment, which Outlook does not give. That hit is not the second mail.</summary>
    [Fact]
    public void AHitOfANewMailThatDoesNotMatchByItself_IsNotTakenForAnotherOfThatSubject()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail first = world.Put(inbox, "alarm", Noon, attachments: true);
        world.Index(inbox, first);
        inbox.AttachmentsInIndex.Add(new AttachmentText(first, "log.txt", "document"));
        world.Put(inbox, "alarm", Noon.AddSeconds(8), body: "an invoice was not paid");
        using MailService service = world.Service();

        Assert.Equal(new[] { ("live", null), ("index", "log.txt") }, service.Search(Request()).Hits.Select(h => (h.Source, h.AttachmentFileName)));
    }

    [Fact]
    public void ASearchOfOneFolder_AsksNothingAboutTheOthers_AndAnswersWhereTheMailboxCannot()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Projects", 3);
        Folder below = inbox.Mailbox.Holding(world, "Projects/2026", 2);
        world.PutIndexed(below, "invoice of a project", Noon.AddDays(-4));
        world.Windows = Working();
        world.Put(inbox, "a mail Windows Search has not taken in yet", Noon.AddDays(-9));
        using MailService service = world.Service();

        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Counted.Clear();
        Assert.Equal(new[] { "invoice of a project" }, Subjects(service.Search(Request(folderId: projects.Id))));
        Assert.Equal(new[] { "alice@example.com:Projects" }, world.Counted);
    }

    [Fact]
    public void ASearchOverEverything_FindsAnAttachmentOfAnyKind_AndNoContactCard()
    {
        // Windows files a .json under no kind at all. A list of kinds in the statement would pass over it.
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail parent = world.PutIndexed(inbox, "the numbers of June", Noon.AddDays(-2));
        inbox.AttachmentsInIndex.Add(new AttachmentText(parent, "numbers.json", null));
        Folder people = inbox.Mailbox.Holding(world, "Contacts", 0, forMail: false);
        world.PutIndexed(people, "Invoice Department", Noon.AddDays(-2));
        using MailService service = world.Service();

        HitSummary hit = Assert.Single(service.Search(Request()).Hits);
        Assert.Equal((true, "numbers.json"), (hit.IsAttachmentHit, hit.AttachmentFileName));
        Assert.DoesNotContain("System.Kind=", Assert.Single(world.Searched), StringComparison.Ordinal);
        Assert.Contains("SCOPE='mapi16://", world.Searched[0], StringComparison.Ordinal);
    }

    // ================================================================ numbers that move while a search looks

    [Fact]
    public void AnIndexThatShowsNothingForAMoment_IsAskedAgain_AndTheAnswerIsWhole()
    {
        // While Windows Search takes in deletions, a whole folder can read as empty for a moment.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        List<Mail> held = inbox.InIndex.ToList();
        world.Before = (step, nth) =>
        {
            if (step == "search" && nth == 1)
            {
                inbox.InIndex.Clear();
            }
            else if (step == "count" && nth == 3)
            {
                inbox.InIndex.AddRange(held);
            }
        };
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal(2, world.Times("search"));
    }

    [Fact]
    public void AnIndexThatStaysEmpty_IsARefusal_NotAnAnswerWithNothing()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.Before = (step, _) =>
        {
            if (step == "search")
            {
                inbox.InIndex.Clear();
            }
        };
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service).Refusal;

        // New mail is read once more before it refuses, now from the time an empty index is given, and none of these is that new.
        Assert.Equal(("behind", 6L, 0L), (refusal.Reason, refusal.InOutlook, refusal.InIndex));
        Assert.Equal("a change", WaitsFor(refusal));
    }

    [Fact]
    public void AMailThatArrivesDuringTheSearch_IsReadInASecondLook_AtThatFolderAlone()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        inbox.Mailbox.Holding(world, "Archive", 4);
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                world.Put(inbox, "invoice that came in between");
            }
        };
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice that came in between" }, Subjects(service.Search(Request())));
        Assert.Equal(2, world.Times("sweep"));
        Assert.Equal(new[] { "alice@example.com", "alice@example.com:Inbox" }, world.Counted);
    }

    [Fact]
    public void AnIndexThatNeverStandsStill_IsRefusedAfterThreeRounds_AndOutlookIsAskedOnce()
    {
        // Every count finds one entry of a deleted mail more. No mail is ever missing, and no two counts are equal.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Before = (step, _) =>
        {
            if (step == "count")
            {
                world.Leftover(inbox, "a mail that was deleted");
            }
        };
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal("indexChanging", refused.Refusal.Reason);
        Assert.Contains(" Search again later. What still works: ", refused.Message, StringComparison.Ordinal);
        Assert.Equal("a change", WaitsFor(refused.Refusal));
        Assert.Equal((3, 1, 1), (world.Times("search"), world.Times("folders"), world.Times("sweep")));
    }

    // ================================================================ every search asks Outlook anew

    [Fact]
    public void AMailThatCameInRightAfterASearch_IsInTheNextOne()
    {
        // No number of the index's changes with it. By what Outlook gave the first search the second would be complete without it.
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);
        world.Put(inbox, "invoice of right now");
        Assert.Equal(new[] { "invoice of right now" }, Subjects(service.Search(Request())));
        Assert.Equal((2, 2), (world.Times("sweep"), world.Times("folders")));

        // And one that is gone again is in none.
        inbox.InOutlook.RemoveAll(m => m.Subject == "invoice of right now");
        Assert.Empty(service.Search(Request()).Hits);
    }

    [Fact]
    public void AMailFiledRightAfterASearch_InAFolderTheCheckOfNewMailDoesNotRead_IsNotMissedInSilence()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Projects", 3);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        Mail filed = world.Put(projects, "invoice a rule filed");
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", "Projects"), (refusal.Reason, refusal.Folder));
        projects.InOutlook.Remove(filed);
        Assert.Empty(service.Search(Request()).Hits);
    }

    [Fact]
    public void MoreMissingThanCanHaveJustComeIn_IsNotLookedAtTwice()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        for (int i = 0; i <= MailService.SweepPerFolderCap; i++)
        {
            world.Put(inbox, "a mail of last year", Noon.AddDays(-300).AddMinutes(i));
        }

        world.Windows = Working();
        using MailService service = world.Service();

        Assert.Equal("behind", Refused(service).Refusal.Reason);
        Assert.Equal((1, 1, 0), (world.Times("sweep"), world.Times("folders"), world.Times("search")));
    }

    // ================================================================ mail Windows Search has not taken in, or cannot

    [Fact]
    public void AMailFiledWhereNewMailIsNotLookedFor_MakesTheSearchRefuseForSomeSeconds_AndASearchOfItsFolderFindsIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Projects", 3);
        world.Put(projects, "invoice a rule filed");
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        SearchRefusal refusal = refused.Refusal;
        Assert.Equal(("behind", inbox.Mailbox.Name, "Projects", projects.Id), (refusal.Reason, refusal.Store, refusal.Folder, refusal.FolderId));
        Assert.Equal((4L, 3L), (refusal.InOutlook, refusal.InIndex));
        Assert.Equal("a change", WaitsFor(refusal));
        Assert.Null(refusal.Repair);
        Assert.Null(refusal.LeaveOut);
        Assert.Contains("'Projects'", refused.Message, StringComparison.Ordinal);

        Assert.Equal(new[] { "invoice a rule filed" }, Subjects(service.Search(Request(folderId: projects.Id))));
    }

    [Fact]
    public void WhileWindowsSearchBuildsItsIndex_TheRefusalSaysHowFarItIs_AndThatTimeIsAllItNeeds()
    {
        SearchWorld world = OneDataFile(out Folder inbox, mails: 40);
        inbox.InIndex.RemoveRange(10, 30);
        world.Windows = Working(waiting: 1350);
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal(("behind", 40L, 10L, (string?)null), (refused.Refusal.Reason, refused.Refusal.InOutlook, refused.Refusal.InIndex, refused.Refusal.Folder));
        Assert.Contains("30 of the 40 mails to search in 'alice@example.com' are not in the index yet, and 1,350 items wait", refused.Message, StringComparison.Ordinal);
        Assert.Contains("If nothing moves for 8 minutes, the next refusal says that it is stuck.", refused.Message, StringComparison.Ordinal);
        Assert.Equal(("30 to take in", null), (WaitsFor(refused.Refusal), refused.Refusal.LeaveOut));
    }

    [Fact]
    public void AMailWindowsSearchCannotRead_IsNamed_WithItsRepair_AndLeavingOutIsForAfterANo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();

        // Windows Search is idle, and may not have heard of the mail yet: the search waits for that before it says anything.
        SearchRefusal first = Refused(service).Refusal;
        Assert.Equal(("behind", null), (first.Reason, first.Repair));
        Assert.Equal("a change", WaitsFor(first));

        // Then it was passed over, and is read again before it is called unreadable (T1/ReadAgainTests).
        world.StaysOut(service);
        SearchRefusedException refused = Refused(service);
        SearchRefusal refusal = refused.Refusal;
        Assert.Equal(("unreadableMails", "Inbox", 6L, 5L, 1), (refusal.Reason, refusal.Folder, refusal.InOutlook, refusal.InIndex, refusal.MailsInAll));
        Assert.Equal("Damaged offer", Assert.Single(refusal.Mails!).Subject);
        Assert.Contains("cannot read 1 mail in 'Inbox' of 'alice@example.com'", refused.Message, StringComparison.Ordinal);
        Assert.Contains("'Damaged offer' of 2026-06-22", refused.Message, StringComparison.Ordinal);
        Assert.Equal("nothing", WaitsFor(refusal));

        Assert.Equal(new Dictionary<string, object> { ["fix"] = "move_unreadable_mail", ["folder_id"] = inbox.Id }, refusal.Repair!.Arguments);
        Assert.Equal(
            new Dictionary<string, object> { ["fix"] = "leave_mailbox_out", ["store_id"] = inbox.Mailbox.Id, ["other_fix_refused"] = true },
            refusal.LeaveOut!.Arguments);
        Assert.True(refusal.Repair.NeedsUsersYes);
        Assert.Contains("Only if the user says no to that", refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null, 0, "windowsSearchDoesNotAnswer", "nothing, and time helps")]
    [InlineData(1, 9, "windowsSearchPaused", "nothing")]
    [InlineData(1, 8, "behind", "1 to take in")]
    public void AWindowsSearchThatDoesNotWork_IsItsOwnReason_AndIsNotRestarted(int? status, int pausedReason, string reason, string waitsFor)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = new WindowsSearchReading
        {
            Status = status, PausedReason = pausedReason, Waiting = 1069, ItemsInIndex = 100,
            Error = status == null ? "no answer within 30 seconds" : null,
        };
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal((reason, waitsFor), (refused.Refusal.Reason, WaitsFor(refused.Refusal)));
        Assert.Null(refused.Refusal.Repair);
        Assert.Null(refused.Refusal.LeaveOut);
        Assert.Contains(status == null ? "no answer within 30 seconds" : world.Windows.PausedBecause!, refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AWindowsSearchThatStoppedMoving_IsCalledStuck_WithHowLongAndHowManyWait()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = Working(waiting: 1069);
        using MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);

        world.GoesBy(service, TimeSpan.FromMinutes(23));
        SearchRefusedException refused = Refused(service);
        Assert.Equal("windowsSearchStuck", refused.Refusal.Reason);
        Assert.Contains("stopped moving 23 minutes ago while 1,069 items wait", refused.Message, StringComparison.Ordinal);
        Assert.Equal(new Dictionary<string, object> { ["fix"] = "restart_windows_search" }, refused.Refusal.Repair!.Arguments);
        Assert.Null(refused.Refusal.LeaveOut);
    }

    /// <summary>
    /// Two searches an hour apart find it at work with the same numbers: it can have been done in between. The second one waits as for
    /// any index at work, and says stuck when it sees nothing move in that time.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AWindowsSearchThatStoodTheSameAnHourAgo_IsCalledStuckOnlyWhenTheSearchSeesItStand(bool moves)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail waits = world.Put(inbox, "invoice it has not taken in", Noon.AddDays(-9));
        world.Windows = Working(waiting: 1069);
        using MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += TimeSpan.FromHours(1);

        world.DuringAPause = () =>
        {
            if (moves && world.Pauses.Count == 2)
            {
                world.Index(inbox, waits);
                world.Windows = Idle();
            }
        };

        if (moves)
        {
            Assert.Equal(waits.Subject, Assert.Single(service.Search(Request()).Hits).Subject);
            return;
        }

        Assert.Equal("windowsSearchStuck", Refused(service).Refusal.Reason);
        Assert.InRange(world.Pauses.Sum(), WindowsSearchWatch.SeenStanding.TotalSeconds, DifferenceWatch.AnnouncementTime.TotalSeconds);
    }

    // ================================================================ Outlook or Windows Search gives nothing

    [Fact]
    public void AnOutlookThatCannotBeAsked_IsTheReason_AndTheIndexAloneIsNoAnswer()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.Before = (step, _) =>
        {
            if (step is "sweep" or "folders")
            {
                throw new OutlookUnavailableException("Outlook is not running and could not be started.");
            }
        };
        using MailService service = world.Service();

        // Outlook gives its list of mailboxes and no numbers: that is said of the mailbox.
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("foldersNotAllRead", null), (refusal.Reason, refusal.LeaveOut));

        // It gives nothing at all, and does not start: time does not help that.
        world.OutlookIsGone = true;
        using MailService another = world.Service();
        SearchRefusedException refused = Refused(another);
        Assert.Equal(("outlookDoesNotAnswer", "nothing"), (refused.Refusal.Reason, WaitsFor(refused.Refusal)));
        Assert.EndsWith("Outlook is not running and could not be started. Start Outlook, then ask again.", refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("it does not answer", "windowsSearchDoesNotAnswer", null)]
    [InlineData("it is paused by somebody", "windowsSearchPaused", null)]
    [InlineData("it is stuck", "windowsSearchStuck", "restart_windows_search")]
    [InlineData("its service does not run", "windowsSearchDoesNotRun", "restart_windows_search")]
    public void EqualNumbers_AreNoAnswer_WhileWindowsSearchTakesNothingInOrDoesNotSayWhetherItDoes(string windows, string reason, string? fix)
    {
        // Three mails went and three others came: the index still holds the first three, and the numbers are the same.
        SearchWorld world = OneDataFile(out Folder inbox, mails: 0);
        for (int i = 0; i < 3; i++)
        {
            world.Leftover(inbox, "invoice of a mail that went", Noon.AddDays(-2));
            world.Put(inbox, "invoice of a mail that came", Noon.AddDays(-9));
        }

        world.Windows = windows switch
        {
            "it does not answer" => new WindowsSearchReading { Error = "no answer within 30 seconds" },
            "it is paused by somebody" => new WindowsSearchReading { Status = 1, PausedReason = 9, ItemsInIndex = 100 },
            "it is stuck" => Working(),
            _ => new WindowsSearchReading { Running = false },
        };
        using MailService service = world.Service();
        if (windows == "it is stuck")
        {
            service.CheckSearch();
            world.GoesBy(service, WindowsSearchWatch.StuckAfter + TimeSpan.FromSeconds(1));
        }

        SearchRefusedException refused = Refused(service);
        Assert.Equal((reason, fix), (refused.Refusal.Reason, (string?)refused.Refusal.Repair?.Arguments["fix"]));
        Assert.Null(refused.Refusal.LeaveOut);
        Assert.Contains("so nothing shows that the index holds every mail.", refused.Message, StringComparison.Ordinal);

        // No list of mails says more than the numbers then, so no folder is read mail by mail.
        Assert.Equal((0, 0, 0), (world.Times("mails"), world.Times("entries"), world.Times("search")));
    }

    [Fact]
    public void WhileTheServiceDoesNotRun_AMailboxLeftOutStaysOut_AndTheServiceIsTheReason()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mailbox archive = world.DataFile("Archive");
        archive.Holding(world, "Inbox", 5);
        world.Windows = new WindowsSearchReading { Running = false };
        LeftOutInMemory leftOut = new(archive);
        using MailService service = world.Service(leftOut);

        Assert.Equal("windowsSearchDoesNotRun", Refused(service).Refusal.Reason);
        Assert.Equal("windowsSearchDoesNotRun", Refused(service, Request(inbox.Mailbox.Id)).Refusal.Reason);
        Assert.Equal("leftOut", Refused(service, Request(archive.Id)).Refusal.Reason);
        Assert.Single(leftOut.Marks);
        Assert.Empty(world.Counted);
    }

    [Fact]
    public void AnIndexThatDoesNotAnswer_IsARefusal_NotAnError()
    {
        SearchWorld world = OneDataFile(out _);
        world.Before = (step, _) =>
        {
            if (step == "search")
            {
                throw new InvalidOperationException("the index is broken");
            }
        };
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal("notChecked", refused.Refusal.Reason);
        Assert.Contains("the index is broken", refused.Message, StringComparison.Ordinal);
        Assert.Contains("show_search_results", refused.Message, StringComparison.Ordinal);
    }
}
