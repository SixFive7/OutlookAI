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
/// <c>thread</c> gives the whole conversation or refuses, over a <see cref="SearchWorld"/>. It goes the way of a
/// search, which <see cref="SearchAnswerOrRefusalTests"/> proves. These are about the members, and about what only
/// thread has: Outlook's own conversation, which answers for one mailbox where the index cannot. A mail's subject is
/// "mail" and the minutes after noon at which it came in.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class ThreadAnswerOrRefusalTests
{
    internal const string Alice = "alice@example.com", Archive = "Archive", Talk = "conv-1", Another = "conv-2";

    private const string WayOn = "What also works: ";

    /// <summary>Two data files, each with an Inbox of three mails that the index holds.</summary>
    internal static SearchWorld TwoMailboxes(out Folder alice, out Folder archive)
    {
        SearchWorld world = new();
        alice = world.DataFile(Alice).Holding(world, "Inbox", 3);
        archive = world.DataFile(Archive).Holding(world, "Inbox", 3);
        return world;
    }

    /// <summary>A mail of the conversation that the index holds, or not.</summary>
    internal static Mail Member(SearchWorld world, Folder folder, int minute, bool indexed = true)
    {
        Mail mail = world.Put(folder, "mail " + minute, Noon.AddMinutes(minute), conversation: Talk);
        if (indexed)
        {
            world.Index(folder, mail);
        }

        return mail;
    }

    /// <summary>
    /// The mailbox gets a mail the index lacks, in a folder the check of new mail does not read: nothing tells of which
    /// conversation it is. Back comes its folder.
    /// </summary>
    internal static Folder LacksAMail(SearchWorld world, Mailbox mailbox)
    {
        Folder projects = mailbox.Folders.SingleOrDefault(f => f.Path == "Projects") ?? mailbox.Holding(world, "Projects", 3);
        world.Put(projects, "a mail a rule filed", conversation: Another);
        return projects;
    }

    // ============================================================ the index is complete

    [Fact]
    public void WithEveryMailboxComplete_ItGivesTheMembersOfAllOfThem_OldestFirst()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Member(world, archive, 3);
        Mail asked = Member(world, alice, 1);
        Member(world, alice.Mailbox.Holding(world, "Sent Items", 0), 2);
        world.PutIndexed(alice, "a mail of another conversation", Noon.AddMinutes(4), conversation: Another);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);

        AssertMembers(outcome, 1, 2, 3);
        Assert.Equal("index", outcome.Source);
        Assert.All(outcome.Hits, h => Assert.Equal(("index", Talk), (h.Source, h.ConversationId)));
        Assert.Equal((true, null, 2, 0), (outcome.Live!.Performed, outcome.Live.Error, outcome.Live.MembersWalked, outcome.Live.MembersAdded));
        Assert.Equal((false, null), (outcome.Truncated, outcome.ScopeStore));
        Assert.Null(outcome.NotSearched);
        Assert.Null(outcome.Advice);
    }

    [Fact]
    public void AConversationIdAlone_IsAnswered_WhenTheIndexIsComplete_AndRefused_WhenNot()
    {
        // Without a mail to start from Outlook cannot look, so only the index can answer.
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail mail = Member(world, alice, 1);
        using MailService service = world.Service();
        AssertMembers(service.Thread(Talk, null, null), 1);
        Assert.Equal(0, world.Times("conversation"));

        LacksAMail(world, alice.Mailbox);
        SearchRefusedException refused = AssertRefused("behind", alice.Mailbox, () => service.Thread(Talk, null, null));
        Assert.Contains(WayOn + "thread with the id of one of the conversation's mails and the store_id of that mail's mailbox.", refused.Message, StringComparison.Ordinal);

        // And it does.
        AssertMembers(service.Thread(null, mail.EntryId, alice.Mailbox.Id), 1);
    }

    /// <summary>A space came along when the ID was copied. The member only Outlook has is held against the ID too.</summary>
    [Fact]
    public void AConversationIdWithSpacesAroundIt_IsThatId()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Member(world, alice, 1);
        Member(world, alice, 2, indexed: false);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(" " + Talk + " ", null, null);

        AssertMembers(outcome, 1, 2);
        Assert.Equal(Talk, outcome.ConversationId);
        Assert.Throws<ArgumentException>(() => service.Thread(" ", null, null));
    }

    [Fact]
    public void ARawEntryId_HasTheIndexAskedToo_SoAMemberInAnotherMailboxIsFound()
    {
        // Outlook's own conversation stays within one mailbox, so without the index the member in the other one would
        // be missing, and nothing would say so.
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 2);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(null, asked.EntryId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Equal(Talk, outcome.ConversationId);
    }

    [Fact]
    public void AHitId_NeedsNoConversationId_AndItsMailboxNarrowsNothing()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Member(world, alice, 1);
        Member(world, archive, 2);
        using MailService service = world.Service();
        string hitId = service.Thread(Talk, null, null).Hits[0].Id;

        ThreadOutcome outcome = service.Thread(null, hitId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Null(outcome.ScopeStore);
        Assert.All(world.Searched, sql => Assert.Equal(IndexSearchService.CurrentUserMapiRoot(), IndexRows.ScopeOf(sql)));
    }

    // ============================================================ mail of the last seconds

    [Fact]
    public void NewMailInAnotherMailbox_IsReadFromOutlook_AndIsAMemberByItsId()
    {
        // The answer to a mail comes in at another account of the same person, seconds before he asks.
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 2, indexed: false);
        world.Put(archive, "mail 3", Noon.AddMinutes(3), conversation: Another);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Equal(new[] { "index", "live" }, outcome.Hits.Select(h => h.Source));
        Assert.Equal((Archive, Talk), (outcome.Hits[1].Store, outcome.Hits[1].ConversationId));

        // Of Outlook's own conversation it is not, and the check of new mail is a search's: one for the whole call.
        Assert.Equal(0, outcome.Live!.MembersAdded);
        Assert.Equal(1, world.Times("sweep"));

        // It needs no mail to start from.
        AssertMembers(service.Thread(Talk, null, null), 1, 2);
    }

    [Fact]
    public void AMailInTheOutbox_IsAMemberByTheIdInTheFoldersList_AndIsNeverOpened()
    {
        // Its subject proves nothing, one way or the other.
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        Folder outbox = alice.Mailbox.Holding(world, "Outbox", 0);
        world.Put(outbox, "another subject", Noon.AddMinutes(5), conversation: Talk);
        world.Put(outbox, "RE: mail 1", Noon.AddMinutes(6), conversation: Another);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);
        Assert.Equal(new[] { "mail 1", "another subject" }, outcome.Hits.Select(h => h.Subject));
        HitSummary waiting = outcome.Hits[1];
        Assert.Equal(("live", OutlookComSession.WholeSweptFolderKind, Talk), (waiting.Source, waiting.FolderKind, waiting.ConversationId));
        Assert.Equal(SearchRefusalTexts.WaitingInTheOutbox, Assert.Single(outcome.Advice!));

        // Passed as id it is not opened either: that can stop it from being sent, and its conversation is known.
        ThreadOutcome byItself = service.Thread(null, waiting.Id, null);
        Assert.Equal(new[] { "mail 1", "another subject" }, byItself.Hits.Select(h => h.Subject));
        Assert.Equal((false, "WaitsInTheOutbox"), (byItself.Live!.Performed, byItself.Live.Error));
        Assert.Equal(1, world.Times("conversation"));

        // Its own id says nothing of where it is, and Outlook does.
        ThreadOutcome withTheConversation = service.Thread(Talk, Assert.Single(outbox.InOutlook, m => m.Conversation == Talk).EntryId, null);
        Assert.Equal(new[] { "mail 1", "another subject" }, withTheConversation.Hits.Select(h => h.Subject));
        Assert.Equal((false, "WaitsInTheOutbox"), (withTheConversation.Live!.Performed, withTheConversation.Live.Error));
        string refused = Assert.Throws<ArgumentException>("id", () => service.Thread(null, outbox.InOutlook[0].EntryId, null)).Message;
        Assert.Contains("Pass its conversation_id", refused, StringComparison.Ordinal);
        Assert.Empty(world.Opened);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMailInTheOutboxOfWhichTheListGivesNoId_NeverMakesThreadRefuse_AndTheAnswerSaysWhenItWasMade(bool outlookHasToAnswer)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        world.ListsGiveNoConversationId = true;
        Mail asked = Member(world, alice, 1);
        Folder outbox = alice.Mailbox.Holding(world, "Outbox", 0);
        Mail waiting = world.Put(outbox, "a subject nobody asked for", Noon.AddMinutes(5), conversation: Talk);
        if (outlookHasToAnswer)
        {
            LacksAMail(world, alice.Mailbox);
        }

        using MailService service = world.Service();
        const string Said = "Whether 1 mail waiting in the Outbox to be sent belongs to this conversation is not known: made 2026-07-01 11:55 UTC. "
            + "The user can see it in the Outbox.";
        for (int look = 0; look < 2; look++)
        {
            ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);
            AssertMembers(outcome, 1);
            Assert.Equal(Said, Assert.Single(outcome.Advice!));

            // Nor is it a member once the index holds it, which can have an older state of it.
            world.Index(outbox, waiting);
        }

        // It is no matter where another mailbox was asked for, and its own id says nothing of a conversation.
        Assert.DoesNotContain(Said, service.Thread(Talk, null, archive.Mailbox.Id).Advice!);
        string hitId = Assert.Single(service.Search(new SearchRequest { Query = "nobody", FolderId = outbox.Id }).Hits).Id;
        Assert.Contains("Outbox", Assert.Throws<ArgumentException>("id", () => service.Thread(null, hitId, null)).Message, StringComparison.Ordinal);
        Assert.Empty(world.Opened);
    }

    [Fact]
    public void MailInTheOutboxThatOutlookDidNotList_IsToldByItsNumber()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        Folder outbox = alice.Mailbox.Holding(world, "Outbox", 0);
        world.Put(outbox, "one", Noon.AddMinutes(5), conversation: Talk);
        world.Put(outbox, "two", Noon.AddMinutes(6), conversation: Another);
        outbox.NotGiven = true;
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);

        AssertMembers(outcome, 1);
        Assert.Equal(
            "Whether 2 mails waiting in the Outbox to be sent belong to this conversation is not known. The user can see them in the Outbox.",
            Assert.Single(outcome.Advice!));

        // Outlook gave no new mail at all: one that came in while another went is in no number.
        world.Before = (step, _) =>
        {
            if (step == "sweep")
            {
                throw new InvalidOperationException("Outlook gives no table of this folder.");
            }
        };
        Assert.Equal("newMailNotRead", Assert.Throws<SearchRefusedException>(() => service.Thread(Talk, asked.EntryId, null)).Refusal.Reason);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ADraft_IsAMemberByItsOwnConversation_WhateverItsSubject(bool outlookHasToAnswer, bool listGivesNoId)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        world.ListsGiveNoConversationId = listGivesNoId;
        Mail asked = Member(world, alice, 1);
        Folder drafts = alice.Mailbox.Holding(world, "Drafts", 0);
        Mail answer = world.Put(drafts, "another subject", Noon.AddMinutes(2), conversation: Talk);
        Mail other = world.Put(drafts, "RE: mail 1", Noon.AddMinutes(3), conversation: Another);
        if (outlookHasToAnswer)
        {
            LacksAMail(world, alice.Mailbox);
        }

        using MailService service = world.Service();

        // Outlook's own conversation leaves Drafts out. The folder's list gives the ID, or they are opened.
        Assert.Equal(new[] { "mail 1", "another subject" }, service.Thread(Talk, asked.EntryId, null).Hits.Select(h => h.Subject));
        Assert.Equal(listGivesNoId ? new[] { "another subject", "RE: mail 1" } : Array.Empty<string>(), world.Opened);

        world.Opened.Clear();
        world.Index(drafts, answer);
        world.Index(drafts, other);
        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);
        Assert.Equal(new[] { "mail 1", "another subject" }, outcome.Hits.Select(h => h.Subject));
        Assert.Equal(listGivesNoId ? "index" : "live", outcome.Hits[1].Source);
        Assert.Empty(world.Opened);
    }

    [Theory]
    [InlineData("offer", "offer")]
    [InlineData("RE: offer", "offer")]
    [InlineData("Re: FW: offer", "offer")]
    [InlineData("Antw: offer", "offer")]
    [InlineData("RE[2]: offer", "offer")]
    [InlineData("Re : offer", "offer")]
    [InlineData("offer: the second one", "the second one")]
    [InlineData("project offer: new", "project offer: new")]
    [InlineData("RE:", "")]
    [InlineData(null, "")]
    public void ATopic_IsTheSubjectWithoutWhatAReplyPutsBeforeIt(string? subject, string topic)
    {
        Assert.Equal(topic, MailService.TopicOf(subject));
    }

    [Fact]
    public void WithoutOutlook_ThreadIsRefusedInTheWordsOfASearch()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        world.OutlookIsGone = true;
        using MailService service = world.Service();

        SearchRefusedException refused = AssertRefused("outlookDoesNotAnswer", null, () => service.Thread(Talk, asked.EntryId, null));

        Assert.EndsWith(OutlookNextSteps.StartIt, refused.Message, StringComparison.Ordinal);
        Assert.Equal((OutlookNextSteps.StartIt, "nothing"), (refused.Refusal.ByHand, WaitsFor(refused.Refusal)));
        Assert.Equal(Assert.Throws<SearchRefusedException>(() => service.Search(new SearchRequest { Query = "mail" })).Message, refused.Message);
    }

    // ======================================================== another mailbox is not complete

    [Fact]
    public void AMailFiledInAnotherMailbox_RefusesUntilItIsIndexed_AndIsUnreadableWhenItStays()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Folder projects = LacksAMail(world, archive.Mailbox);
        using MailService service = world.Service();

        SearchRefusedException refused = AssertRefused("behind", archive.Mailbox, () => service.Thread(Talk, asked.EntryId, null));
        SearchRefusal behind = refused.Refusal;
        Assert.Equal(("Projects", projects.Id, 4L, 3L), (behind.Folder, behind.FolderId, behind.InOutlook, behind.InIndex));
        Assert.Equal("a change", WaitsFor(behind));

        // The way on, and it answers: the mailbox the mail stands in, alone.
        Assert.EndsWith(WayOn + "thread with this id and store_id=" + alice.Mailbox.Id + ", for the conversation's mails in '" + Alice + "' alone.", refused.Message, StringComparison.Ordinal);
        AssertMembers(service.Thread(null, asked.EntryId, alice.Mailbox.Id), 1);

        world.Now += DifferenceWatch.AnnouncementTime;
        AssertRefused("behind", archive.Mailbox, () => service.Thread(Talk, asked.EntryId, null));
        world.Now += MailsReadAgain.Time;
        SearchRefusal unreadable = AssertRefused("unreadableMails", archive.Mailbox, () => service.Thread(Talk, asked.EntryId, null)).Refusal;
        Assert.Equal(("nothing", 1), (WaitsFor(unreadable), unreadable.MailsInAll));

        // Taken into the index after all.
        world.Index(projects, projects.InOutlook[^1]);
        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1);
    }

    [Theory]
    [InlineData(true, "leftOutOfWindowsSearch")]
    [InlineData(false, "notInTheIndex")]
    public void AMailboxTheIndexCannotAnswerFor_IsRefusedWithItsOwnReason(bool inIndex, string reason)
    {
        SearchWorld world = new();
        Folder alice = world.DataFile(Alice).Holding(world, "Inbox", 3);
        Mailbox archive = world.DataFile(Archive, indexed: inIndex);
        archive.Holding(world, "Inbox", 3);
        Mail asked = Member(world, alice, 1);
        world.InWindowsSearchScope = url => !inIndex || !url.Contains(Archive, StringComparison.Ordinal);
        using MailService service = world.Service();

        AssertRefused(reason, archive, () => service.Thread(Talk, asked.EntryId, null));
    }

    [Fact]
    public void EveryMailboxAtFault_IsNamed_AndTheWayOnIsOnlyNamedWhereItLeadsAnywhere()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        LacksAMail(world, archive.Mailbox);
        Mailbox old = world.DataFile("Old mail");
        LacksAMail(world, old);
        using MailService service = world.Service();

        SearchRefusedException refused = AssertRefused("behind", archive.Mailbox, () => service.Thread(Talk, asked.EntryId, null));
        Assert.Equal(new[] { "Old mail" }, refused.Refusal.AlsoNotComplete);
        Assert.Contains(WayOn, refused.Message, StringComparison.Ordinal);

        // The mail's own mailbox refuses as well: asked for alone it would do the same.
        LacksAMail(world, alice.Mailbox);
        world.ConversationNotWhole = ComConversation.MemberNotOpened;
        refused = Assert.Throws<SearchRefusedException>(() => service.Thread(Talk, asked.EntryId, null));
        Assert.DoesNotContain(WayOn, refused.Message, StringComparison.Ordinal);
    }

    // ================================================ the mailbox Outlook itself has read

    [Fact]
    public void AMemberTheIndexDoesNotHaveYet_ComesFromOutlook()
    {
        // Filed by a rule, where the check of new mail does not look: Outlook's own conversation has it.
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 3);
        Member(world, LacksAMail(world, alice.Mailbox), 2, indexed: false);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);

        // The index is not asked about a mailbox it lacks mail of, so all of that one comes from Outlook.
        AssertMembers(outcome, 1, 2, 3);
        Assert.Equal(new[] { "com", "com", "index" }, outcome.Hits.Select(h => h.Source));
        Assert.Equal((2, 2), (outcome.Live!.MembersWalked, outcome.Live.MembersAdded));
    }

    [Fact]
    public void AFolderOutlookLeavesOutOfAConversation_IsJudgedByTheIndex()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        Folder folder = alice.Mailbox.Holding(world, "Deleted Items", 3);
        Member(world, folder, 2);
        LacksAMail(world, alice.Mailbox);
        using MailService service = world.Service();

        // The index has all of that folder, so the member in it is no sign that Outlook's conversation lacks something.
        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1, 2);

        // An old mail, which the check of new mail does not read there.
        world.Put(folder, "a mail of last week", Noon.AddDays(-7), conversation: Another);
        SearchRefusal refusal = AssertRefused("behind", alice.Mailbox, () => service.Thread(Talk, asked.EntryId, null)).Refusal;
        Assert.Equal("Deleted Items", refusal.Folder);
    }

    [Theory]
    [InlineData(ComConversation.NoConversation)]
    [InlineData(ComConversation.MemberNotOpened)]
    [InlineData(ComConversation.FolderNotRead)]
    public void AConversationThatIsNotWhole_DoesNotMakeUpForTheIndex(string notWhole)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        world.ConversationNotWhole = notWhole;
        using MailService service = world.Service();

        // It is not needed while the index is complete.
        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);
        AssertMembers(outcome, 1);
        Assert.Equal(notWhole, outcome.Live!.Error);

        LacksAMail(world, alice.Mailbox);
        SearchRefusedException refused = AssertRefused("behind", alice.Mailbox, () => service.Thread(Talk, asked.EntryId, null));
        Assert.DoesNotContain(WayOn, refused.Message, StringComparison.Ordinal);
    }

    /// <summary>In the Inbox the check of new mail reads that member too, and it is as much a sign as one that check does not see.</summary>
    [Theory]
    [InlineData("Inbox")]
    [InlineData("Projects")]
    public void AMemberOutlooksConversationLacks_ShowsThatItIsNotWhole(string folder)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        LacksAMail(world, alice.Mailbox);
        world.MissingFromConversations.Add(Member(world, alice.Mailbox[folder], 2));
        using MailService service = world.Service();

        AssertRefused("behind", alice.Mailbox, () => service.Thread(Talk, asked.EntryId, null));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ACopyOfAConflict_IsNoMember_AndNoSignAgainstOutlook(bool outlookHasToAnswer, bool outlookGivesIt)
    {
        // It stands in Outlook's own "Sync Issues", which no search over a mailbox reads, whether Outlook's conversation has it or not.
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        Mail copy = Member(world, alice.Mailbox.Holding(world, "Sync Issues/Conflicts", 0, isSyncIssues: true), 2);
        if (!outlookGivesIt)
        {
            world.MissingFromConversations.Add(copy);
        }

        if (outlookHasToAnswer)
        {
            LacksAMail(world, alice.Mailbox);
        }

        using MailService service = world.Service();

        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1);

        // But for the very mail that is asked about: an answer without it would be no answer.
        if (outlookGivesIt)
        {
            AssertMembers(service.Thread(null, copy.EntryId, null), 1, 2);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnEntryOfAMailThatIsGone_IsNoMember_AndNoSignAgainstOutlook(bool outlookHasToAnswer)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        world.Leftover(alice, "mail 2", Noon.AddDays(-2), Talk);
        world.Leftover(archive, "mail 3", Noon.AddDays(-2), Talk);
        if (outlookHasToAnswer)
        {
            LacksAMail(world, alice.Mailbox);
        }

        using MailService service = world.Service();

        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1);
    }

    [Fact]
    public void AWalkThatFails_CostsNothingWhileTheIndexIsComplete_AndRefusesWhenItIsNot()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        TimeoutException slow = new("Outlook took too long.");
        world.Before = (step, _) =>
        {
            if (step == "conversation")
            {
                throw slow;
            }
        };
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);
        AssertMembers(outcome, 1);
        Assert.Equal((false, slow.Message), (outcome.Live!.Performed, outcome.Live.Error));

        // With nothing else to go by, and with an ID nobody knows, the failure itself is the answer.
        Assert.Same(slow, Assert.Throws<TimeoutException>(() => service.Thread(null, asked.EntryId, null)));
        Assert.Same(slow, Assert.Throws<TimeoutException>(() => service.Thread("conv-nobody-knows", asked.EntryId, null)));

        LacksAMail(world, alice.Mailbox);
        AssertRefused("behind", alice.Mailbox, () => service.Thread(Talk, asked.EntryId, null));
    }

    [Fact]
    public void AMailInTheNotSearchableFolder_IsStillInItsConversation_AndTheAnswerSaysWhatSearchSays()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        Member(world, alice.Mailbox.Holding(world, NotSearchableFolder.Name, 0), 2, indexed: false);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Equal(SearchRefusalTexts.StandingApart(Alice, 1), Assert.Single(outcome.Advice!));
    }

    // ============================================================ the index while it is read

    [Fact]
    public void AMemberThatArrivesWhileTheCallRuns_IsReadInASecondLook()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                Member(world, archive, 2, indexed: false);
            }
        };
        using MailService service = world.Service();

        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1, 2);
        Assert.Equal((2, 1), (world.Times("sweep"), world.Times("conversation")));
    }

    [Fact]
    public void AnIndexThatKeepsChanging_IsNotAskedForEver()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        world.Before = (step, _) =>
        {
            if (step == "count")
            {
                world.Leftover(archive, "a mail that was deleted");
            }
        };
        using MailService service = world.Service();

        SearchRefusedException refused = AssertRefused("indexChanging", null, () => service.Thread(Talk, asked.EntryId, null));
        Assert.Equal("a change", WaitsFor(refused.Refusal));
    }

    [Theory]
    [InlineData("count")]
    [InlineData("search")]
    public void AnIndexThatDoesNotAnswer_IsNeverAnEmptyConversation(string failing)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        world.Before = (step, _) =>
        {
            if (step == failing)
            {
                throw new InvalidOperationException("the index is away");
            }
        };
        using MailService service = world.Service();

        SearchRefusedException refused = AssertRefused("notChecked", null, () => service.Thread(Talk, asked.EntryId, null));
        Assert.Contains("the index is away", refused.Message, StringComparison.Ordinal);
    }

    // ================================================================ which conversation

    [Fact]
    public void AConversationIdOfAnotherConversation_IsRefused_AndNotTakenForOneWithoutOtherMembers()
    {
        // The index knows nothing under it. That must not read as a conversation without mails in other mailboxes.
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 2);
        using MailService service = world.Service();
        AssertRefused("notChecked", alice.Mailbox, () => service.Thread("conv-nobody-knows", asked.EntryId, null));

        // Nor when Outlook makes up for the index there: it still says nothing of the other mailbox.
        LacksAMail(world, alice.Mailbox);
        AssertRefused("notChecked", alice.Mailbox, () => service.Thread("conv-nobody-knows", asked.EntryId, null));
        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1, 2);
    }

    /// <summary>Two conversations can have one subject, or none: that they do makes neither key the other's.</summary>
    [Theory]
    [InlineData("Invoice")]
    [InlineData("")]
    public void AMailAndTheIdOfAnotherConversationOfThatSubject_AreRefused(string subject)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = world.PutIndexed(alice, subject, Noon.AddMinutes(1), conversation: Talk);
        world.PutIndexed(archive, subject, Noon.AddMinutes(2), conversation: Talk);
        world.PutIndexed(alice, subject, Noon.AddMinutes(3), conversation: Another);
        using MailService service = world.Service();

        SearchRefusedException refused = AssertRefused("notChecked", alice.Mailbox, () => service.Thread(Another, asked.EntryId, null));
        Assert.Contains("Call thread with id alone", refused.Message, StringComparison.Ordinal);
        Assert.Equal(new DateTime?[] { Noon.AddMinutes(1), Noon.AddMinutes(2) }, service.Thread(null, asked.EntryId, null).Hits.Select(h => h.ReceivedUtc));
        Assert.Equal(Noon.AddMinutes(3), Assert.Single(service.Thread(Another, null, null).Hits).ReceivedUtc);
    }

    [Fact]
    public void TheIdTheIndexHasForAConversation_GoesWithAMailOfIt_ThoughOutlookWritesItInAnotherWay()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1, indexed: false);
        world.Index(alice, asked with { Conversation = Another });
        world.Index(archive, Member(world, archive, 2, indexed: false) with { Conversation = Another });
        Member(world, archive, 3, indexed: false);
        using MailService service = world.Service();

        // The mail that just came in has Outlook's way of writing it.
        AssertMembers(service.Thread(Another, asked.EntryId, null), 1, 2, 3);
    }

    [Fact]
    public void AnIdTheIndexWritesInAnotherWay_IsRefused_WhileANewConversationIsNot()
    {
        // Outlook gives an ID, the index holds the folder whole, and nothing under that ID.
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1, indexed: false);
        using MailService service = world.Service();

        // The first mail of a conversation, not in the index yet: nothing under its ID is what there is.
        AssertMembers(service.Thread(null, asked.EntryId, null), 1);

        world.Index(alice, asked with { Conversation = "conv-as-the-index-writes-it" });
        AssertRefused("notChecked", alice.Mailbox, () => service.Thread(null, asked.EntryId, null));

        // Another mail that the index has not taken in yet changes nothing about that.
        world.Put(alice, "a mail that just came in", Noon.AddMinutes(2), conversation: Another);
        AssertRefused("notChecked", alice.Mailbox, () => service.Thread(null, asked.EntryId, null));
    }

    [Fact]
    public void ANewConversation_RightAfterASearch_IsNotTakenForOneTheIndexWritesInAnotherWay()
    {
        // By the numbers that search read a moment ago the index holds the whole folder, and it has nothing of this mail.
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);
        Mail asked = Member(world, alice, 1, indexed: false);

        AssertMembers(service.Thread(null, asked.EntryId, null), 1);
        Assert.Equal(2, world.Times("sweep"));
    }

    /// <summary>The index has as many entries as Outlook has mails, and none of the one that just came in.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ANewConversation_IsAnswered_ThoughAnEntryOfAnotherMailMakesTheNumbersEqual(bool justArchived)
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        if (justArchived)
        {
            alice.InOutlook.RemoveAt(0);
        }
        else
        {
            world.Leftover(alice, "a mail that was deleted", Noon);
        }

        world.Put(alice, "an invoice", Noon.AddMinutes(1), conversation: Talk);
        Assert.Equal(alice.InOutlook.Count, alice.InIndex.Count);
        using MailService service = world.Service();

        string id = Assert.Single(service.Search(Request()).Hits).Id;

        Assert.Equal(new[] { "an invoice" }, service.Thread(null, id, null).Hits.Select(h => h.Subject));
    }

    [Fact]
    public void AMailTheIndexTakesInRightAfterItWasSearched_IsNotHeldAgainstIt()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1, indexed: false);

        // The entries of each mailbox's Inbox are read before the search as well, for the new mails without a conversation ID.
        world.Before = (step, _) =>
        {
            if (step == "entries" && world.Times("search") == 1)
            {
                world.Index(alice, asked);
            }
        };
        using MailService service = world.Service();

        AssertMembers(service.Thread(null, asked.EntryId, null), 1);
        Assert.Equal((3, 2), (world.Times("entries"), world.Times("search")));
    }

    [Fact]
    public void AMailWithoutAConversationId_StandsAlone_AndTheAnswerSaysSo()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = world.Put(alice, "mail 1", Noon.AddMinutes(1));
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(null, asked.EntryId, null);

        AssertMembers(outcome, 1);
        Assert.Contains("stands alone", Assert.Single(outcome.Advice!), StringComparison.Ordinal);
        Assert.Empty(world.Searched);
    }

    // ============================================================ mailboxes left out of searches

    [Fact]
    public void AMailboxTheUserLeftOut_IsNotRead_DoesNotRefuse_AndIsNamed()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 2);
        Member(world, archive, 3, indexed: false);
        LacksAMail(world, archive.Mailbox);
        LeftOutInMemory leftOut = new(archive.Mailbox);
        using MailService service = world.Service(leftOut);

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);

        // What the index and the check of new mail have of it is no member either: half of a mailbox reads as all of it.
        AssertMembers(outcome, 1);
        NotSearchedMailbox named = Assert.Single(outcome.NotSearched!);
        LeftOutMailbox mark = Assert.Single(leftOut.Marks);
        Assert.Equal((Archive, archive.Mailbox.Id, mark.Reason, mark.SinceUtc), (named.Store, named.StoreId, named.Reason, named.Since));
        AssertRefused("leftOut", archive.Mailbox, () => service.Thread(Talk, null, archive.Mailbox.Id));
        AssertRefused("leftOut", archive.Mailbox, () => service.Thread(Talk, asked.EntryId, archive.Mailbox.Id));
    }

    [Fact]
    public void AMailboxLeftOutThatIsWholeAgain_TakesPart_AndTheAnswerSaysSo()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 2);
        LeftOutInMemory leftOut = new(archive.Mailbox);
        using MailService service = world.Service(leftOut);

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Null(outcome.NotSearched);
        Assert.Equal(SearchRefusalTexts.BackInSearches(Archive), Assert.Single(outcome.Advice!));
        Assert.Empty(leftOut.Marks);
    }

    [Fact]
    public void TheMailboxOfTheMailItself_IsReadByOutlook_ThoughItIsLeftOut()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Member(world, alice, 1);
        Mail asked = Member(world, LacksAMail(world, archive.Mailbox), 2, indexed: false);
        using MailService service = world.Service(new LeftOutInMemory(archive.Mailbox));

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, null);
        AssertMembers(outcome, 1, 2);
        Assert.Equal(Archive, Assert.Single(outcome.NotSearched!).Store);

        // Asked for alone, what Outlook has is the answer, with the mailbox named as left out.
        outcome = service.Thread(null, asked.EntryId, archive.Mailbox.Id);
        AssertMembers(outcome, 2);
        Assert.Equal(Archive, Assert.Single(outcome.NotSearched!).Store);
    }

    [Fact]
    public void ASharedMailboxLeftOut_GivesNoMember_ThoughItStandsInTheIndexBelowAnotherAccount()
    {
        SearchWorld world = new();
        Mailbox account = world.Account(Alice, "AA10", "1a2b");
        Mail asked = Member(world, account.Holding(world, "Inbox", 3), 1);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        Folder inbox = sales.Holding(world, "Inbox", 3);
        Member(world, inbox, 2);
        using MailService both = world.Service();
        AssertMembers(both.Thread(Talk, asked.EntryId, null), 1, 2);

        world.Put(inbox, "a mail Windows Search cannot read", Noon.AddDays(-9), conversation: Another);
        using MailService service = world.Service(new LeftOutInMemory(sales));
        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1);
    }

    // ==================================================================== how many

    [Fact]
    public void WithMoreMembersThanWereAskedFor_TheNewestStay_AndTruncatedSaysIt()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        for (int minute = 1; minute <= 5; minute++)
        {
            // The last two are not in the index: a cap that keeps the oldest, or the index's, loses them.
            Member(world, alice, minute, indexed: minute <= 3);
        }

        using MailService service = world.Service();
        string id = alice.InOutlook[^1].EntryId;

        ThreadOutcome outcome = service.Thread(Talk, id, null, top: 3);
        AssertMembers(outcome, 3, 4, 5);
        Assert.True(outcome.Truncated);

        outcome = service.Thread(Talk, id, null, top: 5);
        AssertMembers(outcome, 1, 2, 3, 4, 5);
        Assert.False(outcome.Truncated);

        // The one that stays has another subject than those the index gives. That does not make it another
        // conversation.
        outcome = service.Thread(Talk, id, null, top: 1);
        AssertMembers(outcome, 5);
        Assert.True(outcome.Truncated);
    }

    [Fact]
    public void AMailInAStoreOutlookNoLongerHasOpen_IsNoMember()
    {
        // The index keeps the mail of a data file that was closed: it opens nowhere, and no mailbox was judged by it.
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        Mailbox closed = world.DataFile("Closed file");
        Member(world, closed.Holding(world, "Inbox", 3), 2);
        world.Close(closed);
        using MailService service = world.Service();

        AssertMembers(service.Thread(Talk, asked.EntryId, null), 1);
    }

    private static void AssertMembers(ThreadOutcome outcome, params int[] minutes)
    {
        Assert.Equal(minutes.Select(m => "mail " + m), outcome.Hits.Select(h => h.Subject));
    }

    private static SearchRefusedException AssertRefused(string reason, Mailbox? mailbox, Action call)
    {
        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(call);
        Assert.Equal((reason, mailbox?.Name, mailbox?.Id), (refused.Refusal.Reason, refused.Refusal.Store, refused.Refusal.StoreId));
        Assert.StartsWith(SearchRefusalTexts.Opening, refused.Message, StringComparison.Ordinal);
        return refused;
    }
}
