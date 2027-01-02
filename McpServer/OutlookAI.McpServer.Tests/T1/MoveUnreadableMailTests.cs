// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.RepairAsks;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The repair that moves the mails Windows Search cannot read out of the way. It looks them up itself, moves those and
/// no others, and never touches a folder that mail is sent from.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class MoveUnreadableMailTests
{
    private const string Words = "Move the mails Windows cannot read, you need not ask";

    private static SearchFixRequest Move(Folder folder, string? words = null) =>
        new() { Fix = SearchFixNames.MoveUnreadableMail, FolderId = folder.Id, UserDirection = words };

    private static SearchFixRefusedException NotMoved(MailService service, SearchFixRequest request) =>
        Assert.Throws<SearchFixRefusedException>(() => service.FixSearch(request));

    /// <summary>A server whose search refused, and refused for so long that what is missing is called unreadable.</summary>
    private static MailService Refusing(SearchWorld world)
    {
        MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.StaysOut(service);
        return service;
    }

    /// <summary>An Inbox of five mails the index holds, and these beside them it does not.</summary>
    private static SearchWorld WithUnreadable(out Folder inbox, params string[] subjects)
    {
        SearchWorld world = OneDataFile(out inbox);
        foreach (string subject in subjects)
        {
            world.Put(inbox, subject, Noon.AddDays(-9));
        }

        return world;
    }

    private static IEnumerable<string> InOutlook(Folder folder) => folder.InOutlook.Select(m => m.Subject);

    private static Folder Aside(Folder of) => of.Mailbox["Not searchable"];

    private static bool AsideExists(Folder of) => of.Mailbox.Folders.Any(f => f.Path == "Not searchable");

    /// <summary>Nothing was moved and no folder was made.</summary>
    private static void NothingHappened(SearchWorld world, Folder folder, SearchFixRefusedException refused, string reason)
    {
        Assert.Equal(reason, refused.Reason);
        Assert.Equal(0, world.Times("move"));
        Assert.False(AsideExists(folder));
        Assert.All(refused.Message, c => Assert.InRange(c, ' ', '~'));
    }

    private static void LeavingOutInstead(Folder folder, SearchFixRefusedException refused)
    {
        Assert.Equal(
            new Dictionary<string, object> { ["fix"] = SearchFixNames.LeaveMailboxOut, ["store_id"] = folder.Mailbox.Id, ["other_fix_refused"] = true }.OrderBy(a => a.Key),
            refused.Instead!.Arguments.OrderBy(a => a.Key));
        Assert.EndsWith("Ask the user before you start it.", refused.Message, StringComparison.Ordinal);
    }

    // ================================================================ what it does

    [Fact]
    public void HeldBack_ItNamesTheMailsAndWhereTheyGo_AndMovesNothing()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer", "Encrypted contract");
        using MailService service = Refusing(world);

        // With what the refusal hands over, as it stands.
        SearchFixOffer offer = Refused(service).Refusal.Repair!;
        string would = HeldBack(service, new SearchFixRequest { Fix = (string)offer.Arguments["fix"], FolderId = (string)offer.Arguments["folder_id"] });

        Assert.StartsWith(
            "2 mails in 'Inbox' of 'alice@example.com' that Windows Search cannot read would be moved to the folder 'Not searchable' at the top of "
            + "the same mailbox, which is made when it is not there: 'Damaged offer' of 2026-06-22; 'Encrypted contract' of 2026-06-22.",
            would, StringComparison.Ordinal);
        Assert.Contains("move_mail puts each of them back", would, StringComparison.Ordinal);
        Assert.DoesNotContain("wrong repair", would, StringComparison.Ordinal);
        Assert.EndsWith(" " + MailService.FixAskFirst, would, StringComparison.Ordinal);
        Assert.Equal((0, 0, 7), (world.Times("make"), world.Times("move"), inbox.InOutlook.Count));
    }

    [Fact]
    public void AfterTheYes_ThoseMailsAreMovedAndNoOthers_AndSearchAnswersForTheRest()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        List<string> before = InOutlook(inbox).Where(s => s != "Damaged offer").ToList();
        using MailService service = Refusing(world);

        SearchFixOutcome done = AfterTheYes(service, Move(inbox));

        Assert.Equal("done", done.Status);
        Assert.StartsWith(
            "1 mail was moved from 'Inbox' of 'alice@example.com' to the folder 'Not searchable' at the top of the same mailbox, which was made for it. ",
            done.Message, StringComparison.Ordinal);
        Assert.Equal(before, InOutlook(inbox));
        Mail moved = Assert.Single(Aside(inbox).InOutlook);
        SearchFixMovedMail told = Assert.Single(done.Moved!);
        Assert.Equal((moved.EntryId, "Damaged offer", inbox.Id, null), (told.Id, told.Subject, told.FromFolderId, told.Error));

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Contains(SearchRefusalTexts.StandingApart(inbox.Mailbox.Name, 1), answer.Advice!);

        // What the answer hands over puts it back.
        MoveMailOutcome back = service.MoveMail(new[] { told.Id! }, told.FromFolderId);
        Assert.Equal((1, "Inbox"), (back.Moved, back.TargetFolder));
        Assert.Contains("Damaged offer", InOutlook(inbox));
    }

    [Fact]
    public void AFolderNotSearchableThatIsThere_IsUsed_WhateverItsCapitals()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        Folder there = inbox.Mailbox.Holding(world, "not SEARCHABLE", 0);
        using MailService service = Refusing(world);

        SearchFixOutcome done = service.FixSearch(Move(inbox, words: Words));

        Assert.Equal("done", done.Status);
        Assert.Contains("at the top of the same mailbox. What Windows Search", done.Message, StringComparison.Ordinal);
        Assert.Equal(new[] { "Damaged offer" }, InOutlook(there));
        Assert.False(AsideExists(inbox));
    }

    /// <summary>
    /// There are more than the refusal named, so what the user said up front was not about each of them, and the index
    /// can have lost them: the number and the warning come before one is moved.
    /// </summary>
    [Fact]
    public void MoreMailsThanTheRefusalNamed_AreHeldBackOnceWithTheNumber_AlsoWithWordsUpFront()
    {
        const string Warning = "the index has lost a part of this folder. Moving them is then the wrong repair, because the user may want to find them";
        SearchWorld world = WithUnreadable(out Folder inbox, Enumerable.Range(1, 11).Select(i => "Mail " + i).ToArray());

        // With most of a mailbox missing it is the index that lost it, and no move is offered at all (ReadAgainTests).
        inbox.Mailbox.Holding(world, "Filed", 20);
        using MailService service = Refusing(world);
        SearchRefusedException refused = Refused(service);
        Assert.Equal((10, 11), (refused.Refusal.Mails!.Count, refused.Refusal.MailsInAll));
        Assert.Contains(Warning, refused.Message, StringComparison.Ordinal);

        SearchFixRequest request = Move(inbox, Words);
        string would = HeldBack(service, request);

        Assert.StartsWith("11 mails in 'Inbox' of 'alice@example.com'", would, StringComparison.Ordinal);
        Assert.Contains("; and 1 more.", would, StringComparison.Ordinal);
        Assert.Contains(Warning, would, StringComparison.Ordinal);
        Assert.EndsWith(" " + MailService.FixAskAllTheSame, would, StringComparison.Ordinal);
        Assert.Equal((0, 16), (world.Times("move"), inbox.InOutlook.Count));

        Assert.Equal(("done", 11), (service.FixSearch(request).Status, Aside(inbox).InOutlook.Count));
    }

    [Fact]
    public void AsManyMailsAsTheRefusalNamed_AreCoveredByWordsUpFront_AndGetNoWarning()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, Enumerable.Range(1, SearchRefusalTexts.MailsNamed).Select(i => "Mail " + i).ToArray());
        using MailService service = Refusing(world);

        Assert.DoesNotContain("wrong repair", Refused(service).Message, StringComparison.Ordinal);
        Assert.DoesNotContain("wrong repair", new MoveUnreadableMail(service).Plan(Move(inbox)).WhatHappens, StringComparison.Ordinal);
        Assert.Equal("done", service.FixSearch(Move(inbox, Words)).Status);
    }

    /// <summary>
    /// A bounce that the index lacks keeps the search refused as a mail does, so the repair takes it along. move_mail
    /// moves mails only.
    /// </summary>
    [Fact]
    public void AnItemThatIsNoMail_IsMovedToo_ThoughMoveMailDoesNotPutItBack()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        world.Put(inbox, "Undeliverable: offer", Noon.AddDays(-8), noMail: true);
        using MailService service = Refusing(world);
        SearchFixRequest request = Move(inbox);
        Assert.Contains("A bounce, a receipt, a meeting request and what came from Deleted Items go back by hand: the user drags them in Outlook.", HeldBack(service, request), StringComparison.Ordinal);

        SearchFixOutcome done = service.FixSearch(request);

        Assert.Equal(("done", 2), (done.Status, done.Moved!.Count));
        Assert.All(done.Moved, m => Assert.Null(m.Error));
        Assert.Equal(new[] { "Damaged offer", "Undeliverable: offer" }, InOutlook(Aside(inbox)).Order());
        Assert.Contains("what came from Deleted Items go back by hand", Assert.Single(done.Advice!), StringComparison.Ordinal);
        Assert.Empty(service.Search(Request()).Hits);

        SearchFixMovedMail bounce = done.Moved.Single(m => m.Subject == "Undeliverable: offer");
        MoveMailOutcome back = service.MoveMail(new[] { bounce.Id! }, bounce.FromFolderId);
        Assert.Equal((0, "Only mail items can be moved by this tool."), (back.Moved, Assert.Single(back.Items).Error));
        Assert.Equal(2, Aside(inbox).InOutlook.Count);
    }

    /// <summary>The user said yes to one move, also when the same mail stands there again.</summary>
    [Fact]
    public void AfterItWasDone_TheSameCallIsHeldBackAnew()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        Mail damaged = inbox.InOutlook.Single(m => m.Subject == "Damaged offer");
        Assert.Equal("done", AfterTheYes(service, Move(inbox)).Status);
        Assert.Empty(service.Search(Request()).Hits);

        // Put back by hand, under the id it had: the folder is as it was at the yes.
        Aside(inbox).InOutlook.Clear();
        inbox.InOutlook.Add(damaged);
        Assert.Equal("behind", NotMoved(service, Move(inbox)).Reason);
        world.StaysOut(service);

        SearchFixRequest request = Move(inbox);
        HeldBack(service, request);
        Assert.Equal(1, world.Times("move"));
        Assert.Equal("done", service.FixSearch(request).Status);
    }

    // ================================================================ a mail that is not one of them

    [Fact]
    public void AMailThatComesInBetweenTheTwoLists_IsNotTaken()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        int before = world.Times("mails");
        world.Before = (step, nth) =>
        {
            // The first look says what is missing for certain, the second is taken right before the move. Each reads the folder twice.
            if (step == "mails" && nth == before + 3)
            {
                world.Put(inbox, "A mail that has just come in");
            }
        };

        SearchFixOutcome done = service.FixSearch(Move(inbox, words: Words));

        Assert.Equal(new[] { "Damaged offer" }, done.Moved!.Select(m => m.Subject));
        Assert.Contains("A mail that has just come in", InOutlook(inbox));
        Assert.Equal(new[] { "Damaged offer" }, InOutlook(Aside(inbox)));
    }

    [Fact]
    public void WhileAnotherMailHasOnlyJustComeIn_NothingIsMoved()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        SearchFixRequest request = Move(inbox);
        HeldBack(service, request);
        world.Put(inbox, "A mail that has just come in", Noon.AddDays(-8));

        SearchFixRefusedException refused = NotMoved(service, request);

        NothingHappened(world, inbox, refused, "behind");
        Assert.Contains("this repair does not help with what is wrong now: mail in 'Inbox' of 'alice@example.com' has just changed", refused.Message, StringComparison.Ordinal);
        Assert.EndsWith(" Search again later: a refusal names the repair, if one is needed.", refused.Message, StringComparison.Ordinal);
        Assert.Null(refused.Instead);
    }

    [Fact]
    public void AMailThatCannotBeReadEitherSinceTheYes_IsNotMovedOnThatYes()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        SearchFixRequest request = Move(inbox);
        HeldBack(service, request);
        world.Put(inbox, "Another one", Noon.AddDays(-8));
        Assert.Equal("behind", NotMoved(service, request).Reason);
        world.StaysOut(service);

        Assert.StartsWith("2 mails in 'Inbox'", HeldBack(service, request), StringComparison.Ordinal);
        Assert.Equal(0, world.Times("move"));
        Assert.False(AsideExists(inbox));
        Assert.Equal(("done", 2), (service.FixSearch(request).Status, Aside(inbox).InOutlook.Count));
    }

    /// <summary>The user may answer late, and what the yes was given for is still as it was.</summary>
    [Fact]
    public void AYesThatComesAnHourLater_StillMovesThem()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        SearchFixRequest request = Move(inbox);
        HeldBack(service, request);
        world.Now += TimeSpan.FromHours(1);
        Assert.Equal("done", service.FixSearch(request).Status);
        Assert.Equal(new[] { "Damaged offer" }, InOutlook(Aside(inbox)));
    }

    /// <summary>The same numbers an hour later, and another mail: a healthy one that came in a second ago.</summary>
    [Fact]
    public void AMailThatCameInInsteadOfTheOneThatWasMissing_IsNotMoved()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "slow offer");
        using MailService service = Refusing(world);
        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);
        world.Index(inbox, inbox.InOutlook.Single(m => m.Subject == "slow offer"));
        world.Now += TimeSpan.FromHours(1);
        Mail healthy = world.Put(inbox, "invoice of today", Noon.AddDays(-8));

        NothingHappened(world, inbox, NotMoved(service, Move(inbox, words: Words)), "behind");
        world.Index(inbox, healthy);
        Assert.Equal(new[] { "invoice of today" }, Subjects(service.Search(Request())));
    }

    [Fact]
    public void AMailWindowsSearchTookInAfterAll_IsLeftWhereItIs()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        SearchFixRequest request = Move(inbox);
        HeldBack(service, request);
        world.Index(inbox, inbox.InOutlook.Single(m => m.Subject == "Damaged offer"));

        SearchFixRefusedException refused = NotMoved(service, request);

        NothingHappened(world, inbox, refused, SearchFixTexts.NothingToRepair);
        Assert.Equal(
            "Nothing was changed, because nothing is wrong there now: the index holds every mail of 'Inbox' of 'alice@example.com'. Search again.", refused.Message);
    }

    [Fact]
    public void AMailTakenInBetweenTheTwoLists_LeavesNothingToMove()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        int before = world.Times("entries");
        world.Before = (step, nth) =>
        {
            if (step == "entries" && nth == before + 3)
            {
                world.Index(inbox, inbox.InOutlook.Single(m => m.Subject == "Damaged offer"));
            }
        };

        SearchFixRefusedException refused = NotMoved(service, Move(inbox, words: Words));

        NothingHappened(world, inbox, refused, SearchFixTexts.NothingToRepair);
        Assert.Contains("are in the index now, or gone", refused.Message, StringComparison.Ordinal);
    }

    /// <summary>Until then Windows Search can still be coming to it.</summary>
    [Fact]
    public void WhileWindowsSearchHasOtherWork_AMailIsMovedOnlyWhenItHadTheTimeForThatToo()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        world.Windows = Working();

        SearchFixRefusedException refused = NotMoved(service, Move(inbox, words: Words));

        NothingHappened(world, inbox, refused, "behind");
        Assert.Contains(
            "1 mail in 'Inbox' of 'alice@example.com' is not in the index, although OutlookAI has asked Windows Search to read it again. It has other work",
            refused.Message, StringComparison.Ordinal);

        world.Now += MailsReadAgain.TimeBesideOtherWork;
        world.Windows = Working(waiting: 900);
        Assert.Equal("done", service.FixSearch(Move(inbox, words: Words)).Status);
        Assert.Equal(new[] { "Damaged offer" }, InOutlook(Aside(inbox)));
    }

    /// <summary>What Windows Search has to do after that makes the mail no more readable, and the user has said yes.</summary>
    [Fact]
    public void AMailThatIsKnownToBeUnreadable_IsMovedWhateverWindowsSearchHasToDoSince()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "Damaged offer");
        using MailService service = Refusing(world);
        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);
        world.Windows = Working();

        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);
        Assert.Equal("done", service.FixSearch(Move(inbox, words: Words)).Status);
        Assert.Equal(new[] { "Damaged offer" }, InOutlook(Aside(inbox)));
    }

    // ================================================================ mail that is still to be sent

    /// <summary>
    /// A folder below Drafts, and one of which Outlook does not say whether mail is sent from it. Drafts itself is not
    /// here: a search reads it from Outlook, whatever the index holds.
    /// </summary>
    [Theory]
    [InlineData("Drafts/Offers", true)]
    [InlineData("Offers", null)]
    public void NothingIsMovedOutOfAFolderMailIsSentFrom_NorOutOfOneThatCouldBe(string path, bool? holdsMailToSend)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder offers = inbox.Mailbox.Holding(world, path, 2);
        offers.HoldsMailToSend = holdsMailToSend;
        world.Put(offers, "Offer for Bob", Noon.AddDays(-9));
        using MailService service = Refusing(world);

        // The search does not offer it, and offers leaving the mailbox out at once.
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", path, null), (refusal.Reason, refusal.Folder, refusal.Repair));
        Assert.False(refusal.LeaveOut!.Arguments.ContainsKey("other_fix_refused"));

        SearchFixRefusedException refused = NotMoved(service, Move(offers, words: Words));

        NothingHappened(world, offers, refused, "mailToSend");
        LeavingOutInstead(offers, refused);
        Assert.Contains("a mail moved out of the Outbox is never sent", refused.Message, StringComparison.Ordinal);
        Assert.Contains(
            holdsMailToSend == true ? "'Drafts/Offers' of 'alice@example.com' holds mail that is still to be sent" : "Outlook did not say where Drafts and the Outbox of 'alice@example.com' are, or did not give every folder above 'Offers', so mail that is still to be sent could stand there",
            refused.Message, StringComparison.Ordinal);
    }

    /// <summary>
    /// A search answers over Drafts and names no repair for it. Asked for all the same, the repair finds the mail and
    /// leaves it.
    /// </summary>
    [Fact]
    public void DraftsItself_IsNotRepairedEither_ThoughNoSearchRefusesForIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 2);
        drafts.HoldsMailToSend = true;
        world.Put(drafts, "Offer for Bob", Noon.AddDays(-9));
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal("behind", NotMoved(service, Move(drafts, words: Words)).Reason);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("behind", NotMoved(service, Move(drafts, words: Words)).Reason);
        world.Now += MailsReadAgain.Time;

        NothingHappened(world, drafts, NotMoved(service, Move(drafts, words: Words)), "mailToSend");
    }

    [Fact]
    public void WhetherMailIsSentFromIt_IsAskedOnceMoreRightBeforeTheMove()
    {
        SearchWorld world = WithUnreadable(out Folder folder, "Damaged offer");
        using MailService service = Refusing(world);
        int before = world.Times("mails");
        world.Before = (step, nth) => folder.HoldsMailToSend = step == "mails" && nth == before + 4 ? true : folder.HoldsMailToSend;

        NothingHappened(world, folder, NotMoved(service, Move(folder, words: Words)), "mailToSend");
    }

    // ================================================================ when Outlook does not do it

    [Theory]
    [InlineData("RootFolderUnavailable", "The item's store root could not be opened")]
    [InlineData("NotMoved:COMException 0x80040119", "Outlook answered the move with an error (COMException 0x80040119). Nothing was moved")]
    public void AMailOutlookDoesNotMove_IsNamedWithTheReason_AndTheOthersAreMoved(string refusal, string reason)
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "One", "Two", "Three");
        world.MoveRefused = mail => mail.Subject == "Two" ? refusal : null;
        using MailService service = Refusing(world);

        SearchFixOutcome partly = service.FixSearch(Move(inbox, words: Words));

        Assert.Equal("partly_done", partly.Status);
        Assert.StartsWith("2 of 3 mails were moved from 'Inbox'", partly.Message, StringComparison.Ordinal);
        Assert.Contains("In 'moved', 'error' says what went wrong with a mail", partly.Message, StringComparison.Ordinal);
        Assert.Equal(new[] { "One", "Three" }, InOutlook(Aside(inbox)).Order());
        SearchFixMovedMail stayed = Assert.Single(partly.Moved!, m => m.Error != null);
        Mail two = inbox.InOutlook.Single(m => m.Subject == "Two");
        Assert.Equal((two.EntryId, "Two", inbox.Id), (stayed.Id, stayed.Subject, stayed.FromFolderId));
        Assert.StartsWith(reason, stayed.Error, StringComparison.Ordinal);
        Assert.All(partly.Moved!.Where(m => m.Error == null), m => Assert.Contains(m.Id, Aside(inbox).InOutlook.Select(i => i.EntryId)));
    }

    [Fact]
    public void WhenItIsNotKnownWhatBecameOfAMail_TheOthersAreNotTried()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "One", "Two", "Three");
        world.MoveRefused = _ => world.Times("move") == 2 ? throw new TimeoutException("no answer within 240000 ms") : null;
        using MailService service = Refusing(world);

        SearchFixOutcome partly = service.FixSearch(Move(inbox, words: Words));

        Assert.Equal(("partly_done", 2), (partly.Status, world.Times("move")));
        Assert.Equal(3, partly.Moved!.Count);
        Assert.Null(partly.Moved[0].Error);
        Assert.Contains("no answer within 240000 ms", partly.Moved[1].Error, StringComparison.Ordinal);
        Assert.StartsWith("Not tried, because an earlier one stopped the repair: ", partly.Moved[2].Error, StringComparison.Ordinal);
        Assert.Single(Aside(inbox).InOutlook);
    }

    /// <summary>It moved, so it is counted and has the id that puts it back. The next ones are not tried without a line in the log.</summary>
    [Fact]
    public void AMailThatMovedWithoutItsAuditLine_IsToldAsMoved_AndStopsTheRepair()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "One", "Two");
        FileStream? held = null;
        world.MoveRefused = _ =>
        {
            held ??= AuditIsolation.HoldTheLog();
            return null;
        };
        using MailService service = Refusing(world);

        SearchFixOutcome partly;
        try
        {
            partly = service.FixSearch(Move(inbox, words: Words));
        }
        finally
        {
            held?.Dispose();
        }

        Mail moved = Assert.Single(Aside(inbox).InOutlook);
        Assert.Equal("partly_done", partly.Status);
        Assert.StartsWith("1 of 2 mails was moved from 'Inbox'", partly.Message, StringComparison.Ordinal);
        Assert.Equal((moved.EntryId, moved.Subject, inbox.Id), (partly.Moved![0].Id, partly.Moved[0].Subject, partly.Moved[0].FromFolderId));
        Assert.Contains("WAS moved", partly.Moved[0].Error, StringComparison.Ordinal);
        Assert.StartsWith("Not tried, because an earlier one stopped the repair: ", partly.Moved[1].Error, StringComparison.Ordinal);
        Assert.StartsWith("To put a mail back: ", partly.Advice![0], StringComparison.Ordinal);
    }

    [Fact]
    public void WhenTheOnlyMoveIsUncertain_ThatIsNoRefusal_BecauseSomethingCanHaveHappened()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "One");
        world.MoveRefused = _ => throw new TimeoutException("no answer within 240000 ms");
        using MailService service = Refusing(world);

        SearchFixOutcome partly = service.FixSearch(Move(inbox, words: Words));

        Assert.Equal("partly_done", partly.Status);
        Assert.StartsWith("0 of 1 mail were moved from", partly.Message, StringComparison.Ordinal);
        Assert.Contains("or what is not known of it", partly.Message, StringComparison.Ordinal);
        Assert.Null(partly.Advice);
    }

    [Fact]
    public void WhenOutlookMovesNone_ItIsARefusal_ThatNamesWhatElseCanBeDone()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "One", "Two");
        inbox.Mailbox.Holding(world, "Not searchable", 0);
        world.MoveRefused = _ => "RootFolderUnavailable";
        using MailService service = Refusing(world);

        SearchFixRefusedException refused = NotMoved(service, Move(inbox, words: Words));

        Assert.Equal(("nothingMoved", 2), (refused.Reason, world.Times("move")));
        Assert.StartsWith(
            "Nothing was moved. No mail could be moved out of 'Inbox' of 'alice@example.com'. The item's store root could not be opened; retry when Outlook is responsive "
            + "(see outlook_health). The user can also do it in Outlook: drag them to 'Not searchable'",
            refused.Message, StringComparison.Ordinal);
        LeavingOutInstead(inbox, refused);
        Assert.Empty(Aside(inbox).InOutlook);
    }

    /// <summary>A refusal says that nothing was changed, and a folder that was made for the mails is there.</summary>
    [Fact]
    public void WhenOutlookMovesNone_AndTheFolderWasMade_ItIsPartlyDone_AndSaysWhatElseCanBeDone()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "One", "Two");
        world.MoveRefused = _ => "RootFolderUnavailable";
        using MailService service = Refusing(world);

        SearchFixOutcome partly = service.FixSearch(Move(inbox, words: Words));

        Assert.Equal(("partly_done", 2), (partly.Status, world.Times("move")));
        Assert.Equal(
            "No mail could be moved out of 'Inbox' of 'alice@example.com'. The item's store root could not be opened; retry when Outlook is responsive (see outlook_health). "
            + "The folder 'Not searchable' was made at the top of the same mailbox, and is empty.",
            partly.Message);
        Assert.Equal(new[] { "One", "Two" }, partly.Moved!.Select(m => m.Subject));
        Assert.All(partly.Moved!, m => Assert.NotNull(m.Error));
        Assert.StartsWith("The user can also do it in Outlook: drag them to 'Not searchable'", Assert.Single(partly.Advice!), StringComparison.Ordinal);
        Assert.Empty(Aside(inbox).InOutlook);

        // What it says of a new search holds.
        Assert.Equal(SearchFixNames.LeaveMailboxOut, Refused(service).Refusal.LeaveOut!.Arguments["fix"]);
    }

    [Fact]
    public void WhenTheFolderIsNotMade_NothingIsMoved()
    {
        SearchWorld world = WithUnreadable(out Folder inbox, "One");
        world.FolderRefused = "CreateFailed:0x80070005";
        using MailService service = Refusing(world);

        SearchFixRefusedException refused = NotMoved(service, Move(inbox, words: Words));

        NothingHappened(world, inbox, refused, "folderNotMade");
        LeavingOutInstead(inbox, refused);
        Assert.Contains("0x80070005", refused.Message, StringComparison.Ordinal);

        // Not known whether it was made is another thing: the answer must not say that nothing was changed.
        world.FolderRefused = "CreateUnconfirmed:0x80010108";
        OperationOutcomeException unsure = Assert.Throws<OperationOutcomeException>(() => service.FixSearch(Move(inbox, words: Words)));
        Assert.Equal(MutationOutcome.Unknown, unsure.Outcome);
        Assert.Equal(0, world.Times("move"));
    }

    // ================================================================ which folder

    [Theory]
    [InlineData("Not searchable")]
    [InlineData("Not searchable/2026")]
    public void TheFolderTheMailsAreMovedTo_IsNotRepairedItself(string path)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        inbox.Mailbox.Holding(world, "Not searchable", 0);
        Folder asked = path == "Not searchable" ? inbox.Mailbox[path] : inbox.Mailbox.Holding(world, path, 0);
        world.Put(asked, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();

        Assert.Equal("alreadyNotSearchable", NotMoved(service, Move(asked, words: Words)).Reason);
        Assert.Equal(0, world.Times("move"));
    }

    [Theory]
    [InlineData(null)]
    [InlineData(" ")]
    public void WithoutAFolder_TheCallIsAnArgumentError(string? folderId)
    {
        using MailService service = OneDataFile(out _).Service();
        ArgumentException refused = Assert.Throws<ArgumentException>(
            () => service.FixSearch(new SearchFixRequest { Fix = SearchFixNames.MoveUnreadableMail, FolderId = folderId, UserDirection = Words }));
        Assert.Equal("folder_id", refused.ParamName);
    }

    /// <summary>
    /// The index files a shared mailbox's folders by their name alone, so two of one name are one place there. The
    /// refusal names both, and offers the repair for the one that holds the mail.
    /// </summary>
    [Fact]
    public void OfTwoFoldersTheIndexCannotTellApart_OnlyTheOneThatHoldsTheMailIsRepaired()
    {
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        Folder first = sales.Holding(world, "Inbox/Offers", 3);
        Folder second = sales.Holding(world, "Old/Offers", 3);
        world.Put(second, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();
        SearchRefusedException behind = Refused(service);
        Assert.Equal(("behind", 7L, 6L), (behind.Refusal.Reason, behind.Refusal.InOutlook, behind.Refusal.InIndex));
        Assert.Contains("mail in 'Inbox/Offers' or 'Old/Offers' of 'Sales' has just changed", behind.Message, StringComparison.Ordinal);
        world.StaysOut(service);

        // The index files a shared mailbox's folder at an address of its own kind, which the entries of the folder tell.
        Assert.Equal(AddressOf(second, second.InOutlook[^1]), Assert.Single(world.ReadAgain));

        SearchRefusedException refused = Refused(service);
        Assert.Equal(("unreadableMails", "Old/Offers", second.Id), (refused.Refusal.Reason, refused.Refusal.Folder, refused.Refusal.FolderId));
        Assert.Equal(new[] { ("Inbox/Offers", first.Id), ("Old/Offers", second.Id) }, refused.Refusal.Folders!.Select(f => (f.Folder, f.FolderId)));
        Assert.Equal(second.Id, refused.Refusal.Repair!.Arguments["folder_id"]);
        Assert.Equal((second.Id, "Old/Offers"), (Assert.Single(refused.Refusal.Mails!).FolderId, refused.Refusal.Mails![0].Folder));
        Assert.Contains("cannot read 1 mail in 'Old/Offers' of 'Sales', so no search finds it", refused.Message, StringComparison.Ordinal);
        Assert.Contains("The index files 'Inbox/Offers' and 'Old/Offers' as one folder, because they have the same name.", refused.Message, StringComparison.Ordinal);

        SearchFixRefusedException other = NotMoved(service, Move(first, words: Words));
        Assert.Equal(("otherFolder", 0), (other.Reason, world.Times("move")));
        Assert.Contains("What it lacks stands in 'Old/Offers', which the index files as the same folder", other.Message, StringComparison.Ordinal);
        Assert.Equal(second.Id, other.Instead!.Arguments["folder_id"]);

        SearchFixOutcome done = service.FixSearch(Move(second, words: Words));

        Assert.Equal(("done", second.Id), (done.Status, Assert.Single(done.Moved!).FromFolderId));
        Assert.Equal((3, 3, 1), (first.InOutlook.Count, second.InOutlook.Count, sales["Not searchable"].InOutlook.Count));
        Assert.Empty(service.Search(Request()).Hits);
    }

    [Fact]
    public void WhenBothFoldersOfOneNameHoldSuchMail_EachIsRepairedByItself_AndNoMailIsMovedInTheOthersName()
    {
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        Folder first = sales.Holding(world, "Inbox/Offers", 3);
        Folder second = sales.Holding(world, "Old/Offers", 3);
        world.Put(first, "Damaged offer", Noon.AddDays(-9));
        world.Put(second, "Another damaged offer", Noon.AddDays(-8));
        using MailService service = Refusing(world);

        SearchRefusedException refused = Refused(service);
        Assert.Equal((first.Id, 2), (refused.Refusal.Repair!.Arguments["folder_id"], refused.Refusal.MailsInAll));
        Assert.Contains("cannot read 2 mails in 'Inbox/Offers' and 'Old/Offers' of 'Sales'", refused.Message, StringComparison.Ordinal);
        Assert.Contains("The repair does one folder at a time: this one is for 'Inbox/Offers'.", refused.Message, StringComparison.Ordinal);

        Assert.Equal(first.Id, Assert.Single(service.FixSearch(Move(first, words: Words)).Moved!).FromFolderId);
        Assert.Equal(new[] { "Damaged offer" }, InOutlook(sales["Not searchable"]));

        // The numbers are others now, and Windows Search gets its time for them.
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.StaysOut(service);
        refused = Refused(service);
        Assert.Equal((second.Id, 1), (refused.Refusal.Repair!.Arguments["folder_id"], refused.Refusal.MailsInAll));
        Assert.Equal(second.Id, Assert.Single(service.FixSearch(Move(second, words: Words)).Moved!).FromFolderId);
        Assert.Empty(service.Search(Request()).Hits);
    }

    /// <summary>
    /// What so many unreadable mails can mean does not change with how they are spread over two folders that the index
    /// files as one.
    /// </summary>
    [Fact]
    public void ManyOverTwoFoldersOfOneName_AreMovedOnlyAfterTheWarning_ThoughEachFolderHasFew()
    {
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        Folder first = sales.Holding(world, "Inbox/Offers", 3);
        Folder second = sales.Holding(world, "Old/Offers", 3);
        sales.Holding(world, "Filed", 20);
        for (int i = 1; i <= 6; i++)
        {
            world.Put(first, "Damaged offer " + i, Noon.AddDays(-9));
            world.Put(second, "Another damaged offer " + i, Noon.AddDays(-8));
        }

        using MailService service = Refusing(world);
        string warning = SearchRefusalTexts.WarningOf(12)!;
        SearchRefusedException refused = Refused(service);
        Assert.Equal(12, refused.Refusal.MailsInAll);
        Assert.Contains(warning, refused.Message, StringComparison.Ordinal);

        SearchFixRequest request = Move(first, words: Words);
        string would = HeldBack(service, request);

        Assert.StartsWith("6 mails in ", would, StringComparison.Ordinal);
        Assert.Contains(warning, would, StringComparison.Ordinal);
        Assert.Equal(0, world.Times("move"));
        Assert.Equal(("done", 6), (service.FixSearch(request).Status, sales["Not searchable"].InOutlook.Count));
    }
}
