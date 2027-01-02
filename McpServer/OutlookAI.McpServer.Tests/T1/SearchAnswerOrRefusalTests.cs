// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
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

        world.Now += TimeSpan.FromMinutes(23);
        SearchRefusedException refused = Refused(service);
        Assert.Equal("windowsSearchStuck", refused.Refusal.Reason);
        Assert.Contains("stopped moving 23 minutes ago while 1,069 items wait", refused.Message, StringComparison.Ordinal);
        Assert.Equal(new Dictionary<string, object> { ["fix"] = "restart_windows_search" }, refused.Refusal.Repair!.Arguments);
        Assert.Null(refused.Refusal.LeaveOut);
    }

    // ================================================================ entries of mail that is gone

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EntriesOfMailThatIsGone_AreNoHits_AndTheFolderIsReadMailByMailOnce(bool working)
    {
        // 59 entries where Outlook has 3 mails, and none of the 3 missing.
        SearchWorld world = OneDataFile(out Folder inbox, mails: 2);
        world.PutIndexed(inbox, "invoice that is there", Noon.AddDays(-20));
        for (int i = 0; i < 56; i++)
        {
            world.Leftover(inbox, "invoice that is gone", Noon.AddDays(-3));
        }

        world.Windows = working ? Working() : Idle();
        using MailService service = world.Service();

        // Two hits asked for: the entries that are no hits take no place on the page.
        SearchOutcome first = service.Search(Request(top: 2));
        Assert.Equal(new[] { "invoice that is there" }, Subjects(first));
        Assert.False(first.Truncated);
        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request())));
        Assert.Equal((1, 2), (world.Times("mails"), world.Times("entries")));
    }

    [Fact]
    public void AMailMissingBehindEntriesOfMailThatIsGone_IsFoundOut()
    {
        SearchWorld world = OneDataFile(out Folder inbox, mails: 2);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        for (int i = 0; i < 56; i++)
        {
            world.Leftover(inbox, "a mail that is gone");
        }

        using MailService service = world.Service();
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Refused(service);
        world.Now += MailsReadAgain.Time;

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", 3L, 2L), (refusal.Reason, refusal.InOutlook, refusal.InIndex));
        Assert.Equal("Damaged offer", Assert.Single(refusal.Mails!).Subject);

        // Looked at once by each of the three searches, and what is missing is looked for once more at the end of it.
        Assert.Equal(6, world.Times("mails"));
    }

    [Fact]
    public void EntriesWindowsSearchDropsLater_AreNotSubtractedAnyMore()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        List<Mail> gone = Enumerable.Range(0, 3).Select(_ => world.Leftover(inbox, "invoice that is gone")).ToList();
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        inbox.InIndex.Remove(gone[0]);
        inbox.InIndex.Remove(gone[1]);
        Assert.Empty(service.Search(Request()).Hits);

        // Outlook's folder was read once, for the first search; the second asked the index alone which entries are left.
        Assert.Equal((1, 3), (world.Times("mails"), world.Times("entries")));

        // With the entries subtracted, a mail that goes missing is seen.
        inbox.InIndex.RemoveAll(m => m.Subject == "Old mail 1");
        Assert.Equal("behind", Refused(service).Refusal.Reason);
    }

    [Fact]
    public void AMailMissingBesideAnEntryOfOneThatIsGone_BecomesUnreadableToo_AlthoughTheTwoNumbersAreEqual()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Leftover(inbox, "a mail that is gone");
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        SearchRefusal first = Refused(service).Refusal;
        Assert.Equal(("behind", "a change"), (first.Reason, WaitsFor(first)));
        world.Now += TimeSpan.FromSeconds(30);
        SearchRefusal second = Refused(service).Refusal;
        Assert.Equal(("behind", "a change"), (second.Reason, WaitsFor(second)));
        world.Now += TimeSpan.FromSeconds(10);
        SearchRefusal third = Refused(service).Refusal;
        Assert.Equal(("behind", "130 s to read again"), (third.Reason, WaitsFor(third)));
        world.Now += MailsReadAgain.Time;
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", "Damaged offer"), (refusal.Reason, Assert.Single(refusal.Mails!).Subject));
    }

    [Fact]
    public void AFolderOnlyTheIndexKnows_HasNoHits()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder gone = inbox.Mailbox.Holding(world, "Deleted long ago", 0);
        gone.OutlookHasIt = false;
        world.Leftover(gone, "invoice in a folder that is gone", Noon);
        world.PutIndexed(inbox, "invoice that is there", Noon.AddDays(-20));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request(top: 1))));
        Assert.Equal(0, world.Times("mails"));
    }

    [Fact]
    public void ManyMoreEntriesThanAPage_DoNotHideAMail_AndMoreThanOneSearchGoesThroughIsRefused()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        for (int i = 0; i < 400; i++)
        {
            world.Leftover(inbox, "invoice that is gone", Noon.AddDays(-2));
        }

        world.PutIndexed(inbox, "invoice behind them", Noon.AddDays(-20));
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice behind them" }, Subjects(service.Search(Request(top: 5))));

        for (int i = 0; i < OutlookAI.Core.IndexSearch.WsSqlBuilder.MaxTop; i++)
        {
            world.Leftover(inbox, "invoice that is gone", Noon.AddDays(-2));
        }

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("tooManyToSift", "nothing"), (refusal.Reason, WaitsFor(refusal)));
    }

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

    /// <summary>
    /// One mailbox is an account of its own and, listed first and by another name, a shared mailbox of another account. Outlook gives
    /// both entries one StoreID and one top folder.
    /// </summary>
    internal static SearchWorld ListedTwice(out Mailbox own, out Mailbox view)
    {
        SearchWorld world = new();
        string top = TestFolders.RootEntryId("info@example.com");
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        view = world.Add(new Mailbox(new ComStoreDetail("Info", "AA80", 1, false, rootFolderEntryId: top), account.IndexPrefix, account.IndexName, account));
        own = world.Add(new Mailbox(
            new ComStoreDetail("info@example.com", "AA80", 4, true, mappingSignatureHex: SignatureOf("3c4d"), rootFolderEntryId: top),
            OutlookAI.Core.IndexSearch.IndexSearchService.CurrentUserMapiRoot() + "info@example.com($3c4d)", "info@example.com", null));
        return world;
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

    // ================================================================ what no number shows

    [Fact]
    public void AMailInTheOutbox_IsFound_WhetherWindowsSearchTookItInOrNot()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        Mail waiting = world.Put(outbox, "invoice waiting to be sent", Noon.AddDays(-12));
        for (int look = 0; look < 2; look++)
        {
            // Once the index holds it as well it is still one hit, and Outlook's: equal numbers do not show what the index holds.
            using MailService service = world.Service();
            SearchOutcome answer = service.Search(Request());
            Assert.Equal(new[] { ("live", "invoice waiting to be sent") }, answer.Hits.Select(h => (h.Source, h.Subject!)));
            Assert.Equal(SearchRefusalTexts.WaitingInTheOutbox, Assert.Single(answer.Advice!));
            world.Index(outbox, waiting);
        }

        Assert.Equal((0, 0), (world.Times("entries"), world.Times("open")));
    }

    [Fact]
    public void AMailInTheOutboxThatWasNotReadWhole_NeverMakesASearchRefuse_AndTheAnswerSaysHowFarItWasSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        Mail waiting = world.Put(outbox, "a long mail with delayed delivery", whole: "a long text with the invoice at its end");
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        using MailService service = world.Service();
        const string Said = "Of the mail waiting in the Outbox to be sent, 1 mail was searched by subject, names and at most the beginning of the text.";
        for (int look = 0; look < 2; look++)
        {
            SearchOutcome answer = service.Search(Request());
            Assert.Equal(new[] { "invoice one" }, Subjects(answer));
            Assert.Equal(Said, Assert.Single(answer.Advice!));

            // Windows Search took it in: what the index holds of the Outbox is no hit, since it can be an older state of it.
            world.Index(outbox, waiting);
        }

        // A search that needs no text of it says nothing, and one of the folder itself answers as well.
        Assert.Null(service.Search(new SearchRequest { StoreId = inbox.Mailbox.Id, Top = 25 }).Advice!.SingleOrDefault(a => a == Said));
        Assert.Equal(Said, Assert.Single(service.Search(Request(folderId: outbox.Id)).Advice!));
        Assert.Equal((0, 0, 0), (world.Times("entries"), world.Times("open"), world.Times("mails")));

        // It is not among what is compared, so that outlook_health says what a search does.
        Assert.Equal(("complete", 1, 6L, 6L), service.CheckSearch().Mailboxes!.Select(m => (m.Verdict, m.FoldersCompared, m.InOutlook, m.InIndex)).Single());
    }

    [Theory]
    [InlineData("the index alone")]
    [InlineData("Outlook does not give the folder")]
    public void AMailInTheOutboxThatWasNotReadAtAll_IsCountedInTheAnswer(string why)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        world.Index(outbox, world.Put(outbox, "invoice one, waiting"));
        world.Put(outbox, "invoice two, waiting");
        SearchRequest request = Request();
        request.IndexOnly = why == "the index alone";
        outbox.NotGiven = why == "Outlook does not give the folder";
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(request);
        Assert.Empty(answer.Hits);
        Assert.Contains("Of the mail waiting in the Outbox to be sent, 2 mails were not searched.", answer.Advice!);
    }

    [Fact]
    public void AnOutboxOfWhichOutlookGivesNoNumber_IsSaidNotToHaveBeenSearched_UnlessItsMailWasRead()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        world.Put(outbox, "a mail that waits");
        outbox.CountNotGiven = true;
        using MailService service = world.Service();
        Assert.Null(service.Search(Request()).Advice);

        outbox.NotGiven = true;
        Assert.Equal(
            "Mail waiting in the Outbox to be sent may be missing from this answer: Outlook did not give all of that folder, nor how many mails it holds.",
            Assert.Single(service.Search(Request()).Advice!));
    }

    [Fact]
    public void DraftsThatOutlookDidNotGive_AreSearchedAsTheIndexHasThem_AndTheAnswerSaysSo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "An offer", Noon.AddDays(-1), whole: "with an invoice");
        world.Index(drafts, offer);
        Edit(drafts, offer, "without it", Noon);
        Folder others = world.DataFile("Archive").Holding(world, "Drafts", 1);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        // An edit changes no number, so nothing else would tell that this goes by an old text.
        drafts.NotGiven = true;
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "An offer" }, Subjects(answer));
        Assert.Equal(
            "Outlook did not give the drafts in 'alice@example.com' for this search. They were searched as Windows Search last read them, so a change "
                + "that was made in one after that is not found.",
            Assert.Single(answer.Advice!));

        // One sentence for all of them, and none for a mailbox that was not asked for.
        others.NotGiven = true;
        Assert.Contains("the drafts in 'alice@example.com' and 'Archive' for", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);
        drafts.NotGiven = false;
        Assert.Null(service.Search(Request(inbox.Mailbox.Id)).Advice);
    }

    [Fact]
    public void MoreMailInTheOutboxThanASearchReads_IsSearchedAsFarAsItWasRead_AndTheAnswerSaysHowManyWereNot()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        for (int i = 0; i < OutlookComSession.WholeFolderCap + 2; i++)
        {
            world.Put(outbox, i == 0 ? "invoice of a mailing" : "a mailing", Noon.AddSeconds(-i));
        }

        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice of a mailing" }, Subjects(answer));
        Assert.Contains("Of the mail waiting in the Outbox to be sent, 2 mails were not searched.", answer.Advice!);
    }

    [Fact]
    public void AMailThatLeavesTheOutboxWhileTheSearchLooks_IsNotCountedAsOneThatWasNotSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        Folder sent = inbox.Mailbox.Holding(world, "Sent Items", 0);
        Mail mail = world.Put(outbox, "invoice on its way");
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                outbox.InOutlook.Clear();
                sent.InOutlook.Add(mail);
            }
        };
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { ("invoice on its way", "Sent Items") }, answer.Hits.Select(h => (h.Subject!, h.Folder!)));
        Assert.Null(answer.Advice);
    }

    [Fact]
    public void ADraftThatIsAsManyAsTheOneThatWasSent_IsFound_AndTheOneThatWasSentIsNot()
    {
        // One was sent and another made: the index holds one draft, Outlook holds one draft, and they are two.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Leftover(drafts, "invoice that was sent", Noon.AddMinutes(-1));
        world.Put(drafts, "invoice that was just written");
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice that was just written" }, Subjects(service.Search(Request())));

        // Its beginning does not hold the word: it is opened, and it alone.
        SearchWorld another = OneDataFile(out Folder second);
        drafts = second.Mailbox.Holding(another, "Drafts", 0);
        another.PutIndexed(drafts, "an old draft", Noon.AddDays(-3));
        another.Leftover(drafts, "invoice that was sent", Noon.AddMinutes(-1));
        another.Put(drafts, "a draft", whole: "a long text with the invoice at its end");
        using MailService later = another.Service();
        Assert.Equal(new[] { "a draft" }, Subjects(later.Search(Request())));
        Assert.Equal(new[] { "a draft" }, another.Opened);
    }

    [Theory]
    [InlineData("a text with the invoice in it", "a text without it", 0)]
    [InlineData("a text without it", "a text with the invoice in it", 1)]
    public void ADraftThatWasChanged_IsSearchedByItsTextOfNow(string before, string now, int hits)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail first = world.Put(drafts, "Offer", Noon.AddMinutes(-9), whole: before);
        world.Index(drafts, first);
        SearchWorld.Edit(drafts, first, now, Noon);
        using MailService service = world.Service();
        Assert.Equal(hits, service.Search(Request()).Hits.Count);
        Assert.Equal(new[] { "Offer" }, world.Opened);
    }

    [Fact]
    public void ADraftTheIndexHoldsAsItIs_IsNotOpened_AndIsOneHit()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Index(drafts, world.Put(drafts, "Offer", Noon.AddDays(-3), whole: "a text with the invoice in it"));
        world.Index(drafts, world.Put(drafts, "Another offer", Noon.AddDays(-4), whole: "a text without it"));
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { ("index", "Offer") }, answer.Hits.Select(h => (h.Source, h.Subject!)));
        Assert.Null(answer.Advice);
        Assert.Equal((1, 0), (world.Times("entries"), world.Times("open")));

        // A search without words needs no text: neither the index's list nor a draft is read.
        Assert.Equal(2, service.Search(new SearchRequest { FolderId = drafts.Id, Top = 25 }).Hits.Count);
        Assert.Equal((1, 0), (world.Times("entries"), world.Times("open")));
    }

    [Fact]
    public void AWordInTheAttachmentOfADraft_IsFoundWhereTheIndexHoldsTheDraftAsItIs()
    {
        // Outlook gives no text of an attachment, so only the index's own hit finds this draft, and it counts because the index holds
        // the draft as it is now. Nothing is in doubt, and nothing is opened.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "Offer", Noon.AddDays(-20), attachments: true);
        world.Index(drafts, offer);
        drafts.AttachmentsInIndex.Add(new AttachmentText(offer, "terms.pdf", "document"));
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { ("index", "terms.pdf") }, answer.Hits.Select(h => (h.Source, h.AttachmentFileName!)));
        Assert.Null(answer.Advice);
        Assert.Equal((1, 0), (world.Times("entries"), world.Times("open")));

        // Changed since: what the index has of it is old, so its attachment is no hit, and the answer says that it was not searched.
        drafts.InOutlook[0] = offer with { ReceivedUtc = Noon };
        answer = service.Search(Request());
        Assert.Empty(answer.Hits);
        Assert.Equal(SearchRefusalTexts.AttachmentTextNotSearched(1), Assert.Single(answer.Advice!));
    }

    [Fact]
    public void DraftsWithNothingInDoubtAndNoAttachment_CostNoList()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.PutIndexed(drafts, "Offer with an invoice", Noon.AddDays(-20));
        world.PutIndexed(drafts, "Another offer", Noon.AddDays(-21));
        using MailService service = world.Service();
        Assert.Equal(new[] { "Offer with an invoice" }, Subjects(service.Search(Request())));
        Assert.Equal((0, 0), (world.Times("entries"), world.Times("open")));
    }

    [Fact]
    public void MoreDraftsThanASearchOpens_WaitForWindowsSearch_AndThenGoByWhatItHas()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        List<Mail> made = Enumerable.Range(0, MailService.MostDraftsOpened + 1)
            .Select(i => world.Put(drafts, "Offer " + i, Noon.AddMinutes(-i), whole: i == 0 ? "with the invoice" : "without it")).ToList();
        using MailService service = world.Service();
        Assert.Equal(("newMailNotRead", "Drafts"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        // The index has taken them in, and as they were before a change it does not know of.
        made.ForEach(m => world.Index(drafts, m with { ReceivedUtc = m.ReceivedUtc.AddHours(-1) }));
        Assert.Equal("newMailNotRead", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "Offer 0" }, Subjects(answer));
        Assert.Equal(
            "26 mails in 'Drafts' of 'alice@example.com' were searched as Windows Search last read them, and have changed since: a word that was written "
                + "in them after that is not found.",
            Assert.Single(answer.Advice!));
        Assert.Empty(world.Opened);

        // One fewer, and all of them are opened.
        drafts.InOutlook.RemoveAt(1);
        using MailService another = world.Service();
        Assert.Null(another.Search(Request()).Advice);
        Assert.Equal(MailService.MostDraftsOpened, world.Opened.Count);
    }

    /// <summary>Such a difference is no draft that came or went, so it is not waited for either while Windows Search has work of its own.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WhereOutlooksNumberOfDraftsAndItsListDifferForGood_TheSearchAnswersOnceAChangeHadItsTime(bool working)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        drafts.CountedAndNotListed = 1;
        world.Put(drafts, "an invoice to be sent");
        world.Windows = working ? Working() : Idle();
        using MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);

        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal(new[] { "an invoice to be sent" }, Subjects(service.Search(Request())));
    }

    [Fact]
    public void ADraftThatGoesWhileTheSearchLooks_IsNoHit()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Put(drafts, "invoice that is just being sent");
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                drafts.InOutlook.Clear();
            }
        };
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal(2, world.Times("sweep"));
    }

    [Fact]
    public void ADraftThatComesRightAfterDraftsWasReadEmpty_IsFound_AlthoughAnOldEntryStandsForIt()
    {
        // The index still holds a draft that was sent, so one draft and one entry: only what was read there tells them apart.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Leftover(drafts, "a draft that was sent");
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                world.Put(drafts, "invoice that is just being written");
            }
        };
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice that is just being written" }, Subjects(service.Search(Request())));
        Assert.Equal(2, world.Times("sweep"));
    }

    [Fact]
    public void NewMailThatWasNotReadWhole_AndDoesNotMatch_IsNotTakenForNoMatch()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail cut = world.Put(inbox, "a very long newsletter", cut: true);
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal(("newMailNotRead", "Inbox", "a change"), (refused.Refusal.Reason, refused.Refusal.Folder, WaitsFor(refused.Refusal)));
        Assert.Contains("1 mail in 'Inbox' of 'alice@example.com' is not in the index yet", refused.Message, StringComparison.Ordinal);

        // Once the index holds it, the index has searched the whole of it, also while it does not hold another yet.
        world.Index(inbox, cut);
        using MailService later = world.Service();
        Assert.Empty(later.Search(Request()).Hits);
        world.Put(inbox, "a mail of this second");
        Assert.Empty(later.Search(Request()).Hits);

        // Cut and matching as far as it was read: a hit like any other.
        SearchWorld another = OneDataFile(out Folder second);
        another.Put(second, "invoice in a very long newsletter", cut: true);
        using MailService last = another.Service();
        Assert.Equal(new[] { "invoice in a very long newsletter" }, Subjects(last.Search(Request())));
    }

    /// <summary>
    /// Nobody could do anything about such a mail otherwise, and every search would refuse for as long as it counts as new. With
    /// <paramref name="besideALeftover"/> an entry of a mail that was deleted just now makes the numbers come out, and the repair finds it all the same.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ANewMailInDoubtThatWindowsSearchPassedOver_IsReadAgain_AndWhenThatDoesNotHelpItCanBeMoved(bool besideALeftover)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail cut = world.Put(inbox, "a very long newsletter", cut: true);
        if (besideALeftover)
        {
            world.Leftover(inbox, "a mail that was deleted just now", Noon);
        }

        using MailService service = world.Service();
        Assert.Equal(("newMailNotRead", "a change"), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal)));
        world.Now += DifferenceWatch.AnnouncementTime;

        SearchRefusal asked = Refused(service).Refusal;
        Assert.Equal(("behind", "Inbox", "130 s to read again"), (asked.Reason, asked.Folder, WaitsFor(asked)));
        Assert.Equal(AddressOf(inbox, cut), Assert.Single(world.ReadAgain));
        world.Now += MailsReadAgain.Time;

        SearchRefusal unreadable = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", cut.Subject), (unreadable.Reason, Assert.Single(unreadable.Mails!).Subject));
        Assert.Equal((SearchFixNames.MoveUnreadableMail, inbox.Id), (unreadable.Repair!.Arguments["fix"], unreadable.Repair.Arguments["folder_id"]));

        // What the searches found out is not found out once more, so the yes is followed at once.
        SearchFixRequest move = new() { Fix = SearchFixNames.MoveUnreadableMail, FolderId = inbox.Id, UserDirection = "Move what cannot be read" };
        Assert.Equal("done", service.FixSearch(move).Status);
        Assert.Equal(new[] { cut.Subject }, inbox.Mailbox["Not searchable"].InOutlook.Select(m => m.Subject));
        Assert.Single(world.ReadAgain);
        Assert.Equal(SearchRefusalTexts.StandingApart(inbox.Mailbox.Name, 1), Assert.Single(service.Search(Request()).Advice!));
    }

    /// <summary>
    /// Whether a word begins behind the apostrophe goes by the language Windows takes the mail to be in, so the search waits for the
    /// index and says what that says, whichever way it goes. The index of this world finds a word in the subject and none in the text.
    /// </summary>
    [Theory]
    [InlineData("voici l'invoice", "text", true)]
    [InlineData("voici l\u2019invoice", "text", true)]
    [InlineData("a mail", "Mr O'invoice called", false)]
    [InlineData("a mail", "Mr O\u2019invoice called", false)]
    public void NewMailWithTheWordBehindAnApostrophe_WaitsForTheIndex_AndFollowsIt(string subject, string body, bool found)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail mail = world.Put(inbox, subject, body: body);
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal(("newMailNotRead", "Inbox", "a change"), (refused.Refusal.Reason, refused.Refusal.Folder, WaitsFor(refused.Refusal)));
        Assert.Contains("only the index can say whether it matches", refused.Message, StringComparison.Ordinal);

        world.Index(inbox, mail);
        using MailService later = world.Service();
        Assert.Equal(found ? new[] { subject } : Array.Empty<string>(), Subjects(later.Search(Request())));

        // The word by itself in the same mail is a hit at once.
        SearchWorld another = OneDataFile(out Folder second);
        another.Put(second, subject, body: body + " invoice");
        using MailService last = another.Service();
        Assert.Equal(new[] { subject }, Subjects(last.Search(Request())));
    }

    [Fact]
    public void AMailWithoutATimeThatWasNotReadWhole_IsRefusedFor_UntilTheIndexHasIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail notice = world.Put(inbox, "a long notice", cut: true, noTime: true);

        // An entry of the same subject and size that has a time is another mail's, and equal numbers do not say otherwise.
        Mail gone = world.Leftover(inbox, "a long notice");
        using MailService service = world.Service();
        Assert.Equal(("newMailNotRead", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        inbox.InIndex.Remove(gone);
        world.Index(inbox, notice);
        Assert.Empty(service.Search(Request()).Hits);
    }

    /// <summary>The entry from before the mail was moved out is known as left over and is no hit, so it does not say that the mail was searched.</summary>
    [Fact]
    public void ANewMailThatWasMovedOutAndBack_IsNotTakenForSearchedByItsOldEntry()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail moved = world.Put(inbox, "a very long newsletter", cut: true);
        world.Index(inbox, moved);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        // It is moved out, and an entry too many makes the search look at the folder mail by mail.
        inbox.InOutlook.Remove(moved);
        world.Leftover(inbox, "another that is gone", Noon.AddDays(-2));
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal(1, world.Times("mails"));

        // Back under another id: with what the check of new mail read, the numbers come out.
        Mail back = world.Put(inbox, moved.Subject, cut: true);
        Assert.Equal(("newMailNotRead", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        inbox.InIndex.Remove(moved);
        world.Index(inbox, back);
        Assert.Empty(service.Search(Request()).Hits);
    }

    /// <summary>New mail is read from the newest one in the index on, and a mail with a wrong date is not that.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMailWithADateToCome_DoesNotKeepNewMailFromBeingRead(bool oneMailbox)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "a mail with a wrong date", DateTime.UtcNow.AddYears(1));
        world.Put(inbox, "invoice that has just come in");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice that has just come in" }, Subjects(service.Search(Request(oneMailbox ? inbox.Mailbox.Id : null))));
    }

    [Fact]
    public void WhereNewMailCouldNotBeRead_EqualNumbersAreNoAnswer()
    {
        // The index holds a draft as it was before its last edit, and no number shows that.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "An offer", Noon.AddDays(-1), whole: "with an invoice");
        world.Index(drafts, offer);
        Edit(drafts, offer, "without it", Noon);
        Exception? failure = new TimeoutException("Outlook took longer than 20 seconds.");
        world.Before = (step, _) =>
        {
            if (step == "sweep" && failure != null)
            {
                throw failure;
            }
        };
        using MailService service = world.Service();
        SearchRefusedException refused = Refused(service);
        Assert.Equal(("newMailNotRead", null, OutlookNextSteps.LookAtIt), (refused.Refusal.Reason, refused.Refusal.Store, refused.Refusal.ByHand));
        Assert.Equal("nothing", WaitsFor(refused.Refusal));
        Assert.StartsWith(
            SearchRefusalTexts.Opening + "Outlook did not give the mail that came in or was changed just now. Outlook took longer than 20 seconds. "
                + OutlookNextSteps.LookAtIt,
            refused.Message, StringComparison.Ordinal);
        Assert.Empty(world.Searched);

        failure = new InvalidOperationException("Outlook gives no table of this folder.");
        refused = Refused(service);
        Assert.Equal(("newMailNotRead", null, "nothing, and time helps"), (refused.Refusal.Reason, refused.Refusal.ByHand, WaitsFor(refused.Refusal)));

        // A folder whose numbers do not come out is the better reason, and names itself.
        Mail came = world.Put(inbox, "invoice that has just come in");
        Assert.Equal(("behind", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));
        inbox.InOutlook.Remove(came);

        failure = null;
        Assert.Empty(service.Search(Request()).Hits);
    }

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
            world.Now += WindowsSearchWatch.StuckAfter + TimeSpan.FromSeconds(1);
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

    [Fact]
    public void ASearchOfTheIndexAlone_IsRefusedForNewMail_ThatAnyOtherSearchReads()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of this minute");
        using MailService service = world.Service();

        Assert.Single(service.Search(Request()).Hits);
        SearchRequest indexOnly = Request();
        indexOnly.IndexOnly = true;
        Assert.Equal("behind", Refused(service, indexOnly).Refusal.Reason);
    }

    [Fact]
    public void NewMailWithAnAttachment_IsAnAnswer_ThatSaysWhichTextWasNotSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();

        Assert.Equal(
            "The text inside the attachments of 1 mail that came in or changed just now was not searched. Windows Search has it in about 20 seconds.",
            Assert.Single(service.Search(Request()).Advice!));

        // A search without words is not about any text, and one of subjects not about this one.
        Assert.Null(service.Search(new SearchRequest { AfterUtc = Noon.AddDays(-1) }).Advice);
        Assert.Null(service.Search(new SearchRequest { Query = Word, SearchIn = SearchIn.SubjectOnly }).Advice);
    }

    /// <summary>
    /// The mail itself is read from Outlook for as long as no newer one is in the index, so no search refuses for it. Windows Search is asked to read it
    /// again all the same: without that, every answer would go on promising its attachment "in about 20 seconds".
    /// </summary>
    [Fact]
    public void NewMailWithAnAttachmentThatWindowsSearchPassedOver_IsReadAgain_AndTheAnswerSaysSo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail passedOver = world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();
        _ = service.Search(Request());
        world.Now += DifferenceWatch.AnnouncementTime;

        static string NotSearched(string mails, string passedOver) =>
            $"The text inside the attachments of {mails} that came in or changed just now was not searched. Windows Search passed over {passedOver} and was asked to read it again.";
        Assert.Equal(NotSearched("1 mail", "it"), Assert.Single(service.Search(Request()).Advice!));
        Assert.Equal(AddressOf(inbox, passedOver), Assert.Single(world.ReadAgain));

        // One that comes in after it has its own time, and nobody asks for the first one twice.
        Mail another = world.Put(inbox, "another with a document", attachments: true);
        Assert.Equal(NotSearched("2 mails", "1 of them"), Assert.Single(service.Search(Request()).Advice!));
        Assert.Single(world.ReadAgain);

        world.Index(inbox, passedOver);
        world.Index(inbox, another);
        Assert.Null(service.Search(Request()).Advice);
    }

    /// <summary>
    /// After its service was started Windows Search goes through everything for minutes and is asked for no mail meanwhile, and one with thousands of
    /// mails waiting takes many minutes. No answer names a time that is not known.
    /// </summary>
    [Theory]
    [InlineData(4, 0L, false)]
    [InlineData(5, 1350L, false)]
    [InlineData(5, 3L, true)]
    public void TheTextOfANewAttachment_IsPromisedInSeconds_OnlyWhereWindowsSearchComesToItByThen(int status, long waiting, bool soon)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail with a document", attachments: true);
        world.Windows = Idle();
        (world.Windows.Status, world.Windows.Waiting) = (status, waiting);
        using MailService service = world.Service();
        Assert.Equal(
            "The text inside the attachments of 1 mail that came in or changed just now was not searched. Windows Search has "
                + (soon ? "it in about 20 seconds." : "not taken it in yet, and does not say when it will."),
            Assert.Single(service.Search(Request()).Advice!));
        Assert.Empty(world.ReadAgain);
    }

    /// <summary>One it passed over and cannot be asked for, because an id as long as some on Exchange makes no address, is not promised either.</summary>
    [Fact]
    public void ANewMailThatCannotBeAskedFor_IsPromisedInSeconds_OnlyForThoseSeconds()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail document = world.Put(inbox, "a mail with a document", attachments: true);
        inbox.InOutlook[^1] = document with { EntryId = document.EntryId + "00000000" };
        using MailService service = world.Service();
        Assert.Contains("in about 20 seconds", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.EndsWith("Windows Search has not taken it in yet, and does not say when it will.", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);
        Assert.Empty(world.ReadAgain);
    }

    [Fact]
    public void AMailThatSomethingElseAskedForRulesOut_IsNotCountedAmongThoseWhoseAttachmentWasNotSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();
        foreach (SearchRequest request in new[]
        {
            new SearchRequest { From = "carol" }, new SearchRequest { To = "carol" }, new SearchRequest { AfterUtc = Noon.AddHours(1) },
            new SearchRequest { BeforeUtc = Noon }, new SearchRequest { UnreadOnly = true }, new SearchRequest { HasAttachments = false },
        })
        {
            request.Query = Word;
            Assert.Null(service.Search(request).Advice);
        }

        Assert.Single(service.Search(new SearchRequest { Query = Word, From = "bob", AfterUtc = Noon, HasAttachments = true }).Advice!);
    }

    [Fact]
    public void AnAttachmentOfADraft_IsSaidNotToHaveBeenSearched_OnlyWhereTheDraftChangedSinceTheIndexReadIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "An offer", Noon.AddDays(-20), attachments: true);
        world.Index(drafts, offer);
        using MailService service = world.Service();
        Assert.Null(service.Search(Request()).Advice);

        drafts.InOutlook[0] = offer with { ReceivedUtc = Noon };
        Assert.StartsWith(
            "The text inside the attachments of 1 mail that came in or changed just now was not searched.",
            Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);

        // To whom it is, Drafts shows by name alone. It is opened for that, and is to somebody else.
        static ComSearchFields ToDave(bool known) => new(
            null, null, new[] { "Dave" }, known ? new[] { "dave@example.com" } : null, null, senderAddressesKnown: true, recipientsComplete: true,
            recipientAddressesKnown: known, attachmentsComplete: known, othersComplete: true);
        drafts.InOutlook[0] = offer with { ReceivedUtc = Noon, Fields = ToDave(known: false), WholeFields = ToDave(known: true) };
        Assert.Null(service.Search(new SearchRequest { Query = Word, To = "erin@example.com" }).Advice);
        Assert.Equal(new[] { "An offer" }, world.Opened);
    }

    [Fact]
    public void EqualNumbers_DoNotSayThatTheIndexHasReadTheMailThatJustCameIn()
    {
        // One mail was deleted and another came in, and Windows Search knows of neither.
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail gone = world.Leftover(inbox, "a mail that was deleted just now", Noon.AddDays(-3));
        Mail document = world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();
        Assert.StartsWith("The text inside the attachments of 1 mail that came in or changed just now", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);

        Mail alsoGone = world.Leftover(inbox, "another that was deleted", Noon.AddDays(-4));
        Mail cut = world.Put(inbox, "a very long newsletter", cut: true);
        Assert.Equal(("newMailNotRead", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        // Then it takes in all four.
        inbox.InIndex.Remove(gone);
        inbox.InIndex.Remove(alsoGone);
        world.Index(inbox, document);
        world.Index(inbox, cut);
        Assert.Null(service.Search(Request()).Advice);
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

    [Fact]
    public void APeriodInTheSearch_DoesNotNarrowTheCheckOfNewMail()
    {
        // The numbers of a folder come out only with every mail the index lacks, whatever period is asked for.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice of June", Noon.AddDays(-20));
        world.Put(inbox, "invoice of this minute");
        using MailService service = world.Service();

        SearchRequest june = Request();
        june.BeforeUtc = Noon.AddDays(-10);
        Assert.Equal(new[] { "invoice of June" }, Subjects(service.Search(june)));
    }
}
