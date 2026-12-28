using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.ConversationWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>thread</c> gives the whole conversation or refuses (question 260): over the real <see cref="MailService"/>, with a
/// profile and an index that hold what each test puts there. A mailbox answers when the index holds all of its mail, or
/// when Outlook itself gave its part of the conversation; every other one refuses the call.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class ThreadAnswerOrRefusalTests
{
    // ============================================================ the index is complete

    [Fact]
    public void WithEveryMailboxComplete_ItGivesTheMembersOfAllOfThem_OldestFirst()
    {
        ConversationWorld world = new ConversationWorld()
            .With(Archive, Inbox, 3, fromOutlook: false).With(Alice, Inbox, 1).With(Alice, "Sent Items", 2);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationId, MailEntryId, null);

        AssertMembers(outcome, 1, 2, 3);
        Assert.Equal("index", outcome.Source);
        Assert.Equal((true, null, 0), (outcome.Live!.Performed, outcome.Live.Error, outcome.Live.MembersAdded));
        Assert.Equal((false, null, null), (outcome.Truncated, outcome.ScopeStore, outcome.ScopeWidened));
        Assert.Null(outcome.NotSearched);
        Assert.Null(outcome.Advice);
    }

    [Fact]
    public void AConversationIdAlone_IsAnswered_WhenTheIndexIsComplete_AndRefused_WhenNot()
    {
        // Without a mail to start from Outlook cannot look, so only the index can answer.
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1);
        using MailService service = world.Service();
        AssertMembers(service.Thread(ConversationId, null, null), 1);
        Assert.Equal(0, world.Walks);

        world.WithNewMail(Alice);
        AssertRefused("behind", Alice, () => service.Thread(ConversationId, null, null));
    }

    [Fact]
    public void ARawEntryId_HasTheIndexAskedToo_SoAMemberInAnotherMailboxIsFound()
    {
        // It used to be answered from Outlook's conversation alone, which stays in one mailbox, and nothing said so.
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).With(Archive, Inbox, 2, fromOutlook: false);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(null, MailEntryId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Equal(ConversationWorld.ConversationId, outcome.ConversationId);
    }

    [Fact]
    public void AHitId_NeedsNoConversationId_AndItsMailboxNarrowsNothing()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).With(Archive, Inbox, 2, fromOutlook: false);
        using MailService service = world.Service();
        string hitId = service.Thread(ConversationId, null, null).Hits[0].Id;

        ThreadOutcome outcome = service.Thread(null, hitId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Null(outcome.ScopeStore);
        Assert.All(world.ConversationStatements, sql => Assert.Null(IndexRows.ScopeOf(sql)));
    }

    // ======================================================== another mailbox is not complete

    [Fact]
    public void AMailThatCameInAnotherMailbox_RefusesUntilItIsIndexed_AndIsUnreadableWhenItStays()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).WithNewMail(Archive);
        using MailService service = world.Service();

        SearchRefusal behind = AssertRefused("behind", Archive, () => service.Thread(ConversationId, MailEntryId, null));
        Assert.Equal((Inbox, TestFolders.FolderId(Archive, Inbox)), (behind.Folder, behind.FolderId));
        Assert.Equal((4L, 3L), (behind.InOutlook!.Value, behind.InIndex!.Value));
        Assert.Equal((int)DifferenceWatch.AnnouncementTime.TotalSeconds, behind.AskAgainInSeconds);

        world.Now += DifferenceWatch.AnnouncementTime;
        SearchRefusal unreadable = AssertRefused("unreadableMails", Archive, () => service.Thread(ConversationId, MailEntryId, null));
        Assert.Null(unreadable.AskAgainInSeconds);

        // Taken into the index after all.
        world.NotInTheIndex.Clear();
        AssertMembers(service.Thread(ConversationId, MailEntryId, null), 1);
    }

    [Theory]
    [InlineData(true, "leftOutOfWindowsSearch")]
    [InlineData(false, "notInTheIndex")]
    public void AMailboxTheIndexCannotAnswerFor_IsRefusedWithItsOwnReason(bool inIndex, string reason)
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1);
        if (inIndex)
        {
            world.ExcludedFromWindowsSearch.Add(Archive);
        }
        else
        {
            world.InIndex.Remove(Archive);
        }

        using MailService service = world.Service();
        AssertRefused(reason, Archive, () => service.Thread(ConversationId, MailEntryId, null));

        // The way on: the mailbox the mail stands in, alone.
        AssertMembers(service.Thread(ConversationId, MailEntryId, TestFolders.StoreId(Alice)), 1);
    }

    [Fact]
    public void EveryMailboxAtFault_IsNamed()
    {
        ConversationWorld world = new ConversationWorld(Alice, Archive, "Old mail").With(Alice, Inbox, 1).WithNewMail(Archive).WithNewMail("Old mail");
        using MailService service = world.Service();

        SearchRefusal refusal = AssertRefused("behind", Archive, () => service.Thread(ConversationId, MailEntryId, null));

        Assert.Equal(new[] { "Old mail" }, refusal.AlsoNotComplete);
    }

    // ================================================ the mailbox Outlook itself has read

    [Fact]
    public void AMemberTheIndexDoesNotHaveYet_ComesFromOutlook()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).With(Alice, Inbox, 2, inIndex: false).WithNewMail(Alice, "Sent Items");
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationId, MailEntryId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Equal(new[] { "index", "com" }, outcome.Hits.Select(h => h.Source));
        Assert.Equal(1, outcome.Live!.MembersAdded);
    }

    [Theory]
    [InlineData(DeletedItems)]
    [InlineData(Drafts)]
    public void AFolderOutlookLeavesOutOfAConversation_IsJudgedByTheIndex(string folder)
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).WithNewMail(Alice).With(Alice, folder, 2, fromOutlook: false);
        using MailService service = world.Service();

        // The index has all of that folder, so the member in it is no sign that Outlook's conversation lacks something.
        AssertMembers(service.Thread(ConversationId, MailEntryId, null), 1, 2);

        world.WithNewMail(Alice, folder);
        SearchRefusal refusal = AssertRefused("behind", Alice, () => service.Thread(ConversationId, MailEntryId, null));
        Assert.Equal(folder, refusal.Folder);
    }

    [Theory]
    [InlineData(ComConversation.NoConversation)]
    [InlineData(ComConversation.MemberNotOpened)]
    [InlineData(ComConversation.FolderNotRead)]
    public void AConversationThatIsNotWhole_DoesNotMakeUpForTheIndex(string notWhole)
    {
        ConversationWorld world = new ConversationWorld { NotWhole = notWhole }.With(Alice, Inbox, 1);
        using MailService service = world.Service();

        // It is not needed while the index is complete.
        ThreadOutcome outcome = service.Thread(ConversationId, MailEntryId, null);
        AssertMembers(outcome, 1);
        Assert.Equal(notWhole, outcome.Live!.Error);

        world.WithNewMail(Alice);
        AssertRefused("behind", Alice, () => service.Thread(ConversationId, MailEntryId, null));
    }

    [Fact]
    public void AMemberOnlyTheIndexKnows_ShowsThatOutlooksConversationIsNotWhole()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).With(Alice, Inbox, 2, fromOutlook: false).WithNewMail(Alice);
        using MailService service = world.Service();

        AssertRefused("behind", Alice, () => service.Thread(ConversationId, MailEntryId, null));
    }

    [Fact]
    public void AWalkThatFails_CostsNothingWhileTheIndexIsComplete_AndRefusesWhenItIsNot()
    {
        ConversationWorld world = new ConversationWorld { WalkFailure = new TimeoutException("Outlook took too long.") }.With(Alice, Inbox, 1);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationId, MailEntryId, null);
        AssertMembers(outcome, 1);
        Assert.Equal((false, "Outlook took too long."), (outcome.Live!.Performed, outcome.Live.Error));

        world.WithNewMail(Alice);
        AssertRefused("behind", Alice, () => service.Thread(ConversationId, MailEntryId, null));

        // With nothing else to go by, and with an ID the index does not know, the failure itself is the answer.
        Assert.Same(world.WalkFailure, Assert.Throws<TimeoutException>(() => service.Thread(null, MailEntryId, null)));
        Assert.Same(world.WalkFailure, Assert.Throws<TimeoutException>(() => service.Thread("conv-other", MailEntryId, null)));
    }

    [Fact]
    public void AMailInTheNotSearchableFolder_IsStillInItsConversation()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).With(Alice, NotSearchableFolder.Name, 2, inIndex: false);
        using MailService service = world.Service();

        AssertMembers(service.Thread(ConversationId, MailEntryId, null), 1, 2);
    }

    // ============================================================ the index while it is read

    [Fact]
    public void AMemberThatIsIndexedWhileTheCallRuns_IsInTheAnswer()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1);
        world.BeforeQuery = query =>
        {
            if (query == 2)
            {
                world.With(Archive, Inbox, 2, fromOutlook: false);
            }
        };
        using MailService service = world.Service();

        AssertMembers(service.Thread(ConversationId, MailEntryId, null), 1, 2);
        Assert.Equal(3, world.ConversationStatements.Count);
    }

    [Fact]
    public void AnIndexThatIsEmptyForAMoment_IsAskedAgain()
    {
        ConversationWorld world = new ConversationWorld();
        world.BeforeQuery = query =>
        {
            if (query == 2)
            {
                world.With(Alice, Inbox, 1).With(Archive, Inbox, 2, fromOutlook: false);
            }
        };
        using MailService service = world.Service();

        AssertMembers(service.Thread(ConversationId, null, null), 1, 2);
    }

    [Fact]
    public void AnIndexThatKeepsChanging_IsNotAskedForEver()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1);
        world.BeforeQuery = query => world.With(Archive, Inbox, 10 + query, fromOutlook: false);
        using MailService service = world.Service();

        SearchRefusal refusal = AssertRefused("behind", null, () => service.Thread(ConversationId, MailEntryId, null));

        Assert.NotNull(refusal.AskAgainInSeconds);
        Assert.Equal(MailService.ThreadLooksAtMost + 1, world.ConversationStatements.Count);
    }

    [Theory]
    [InlineData(true, 1)]
    [InlineData(false, 2)]
    public void AnIndexThatDoesNotAnswer_IsNeverAnEmptyConversation(bool countFails, int queries)
    {
        InvalidOperationException away = new("the index is away");
        ConversationWorld world = new ConversationWorld { CountFailure = countFails ? away : null }.With(Alice, Inbox, 1);
        world.BeforeQuery = countFails ? null : _ => throw away;
        using MailService service = world.Service();

        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(() => service.Thread(ConversationId, MailEntryId, null));

        Assert.Equal("notChecked", refused.Refusal.Reason);
        Assert.Contains(away.Message, refused.Message, StringComparison.Ordinal);
        Assert.Equal(queries, world.ConversationStatements.Count);
    }

    // ================================================================ which conversation

    [Fact]
    public void AConversationIdOfAnotherConversation_IsRefused_AndNotTakenForOneWithoutOtherMembers()
    {
        // The index knows nothing under it, which used to read as: this conversation has no mails in other mailboxes.
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).With(Archive, Inbox, 2, fromOutlook: false);
        using MailService service = world.Service();
        AssertRefused("notChecked", Alice, () => service.Thread("conv-other", MailEntryId, null));

        // Nor when Outlook makes up for the index there: it still says nothing of the other mailbox.
        world.WithNewMail(Alice);
        AssertRefused("notChecked", Alice, () => service.Thread("conv-other", MailEntryId, null));
        AssertMembers(service.Thread(ConversationId, MailEntryId, null), 1, 2);
    }

    [Fact]
    public void AnIdTheIndexWritesInAnotherWay_IsRefused_WhileANewConversationIsNot()
    {
        // Outlook gives an ID, the index holds the mailbox whole, and nothing under that ID.
        ConversationWorld world = new ConversationWorld { WalkedConversationId = "conv-as-outlook-writes-it" }.With(Alice, Inbox, 1);
        using MailService service = world.Service();
        AssertRefused("notChecked", Alice, () => service.Thread(null, MailEntryId, null));

        // The first mail of a conversation, not in the index yet: nothing under its ID is what there is.
        ConversationWorld young = new ConversationWorld().With(Alice, Inbox, 1, inIndex: false);
        using MailService other = young.Service();
        AssertMembers(other.Thread(null, MailEntryId, null), 1);
    }

    [Fact]
    public void AMailWithoutAConversationId_StandsAlone_AndTheAnswerSaysSo()
    {
        ConversationWorld world = new ConversationWorld { WalkedConversationId = null, NotWhole = ComConversation.NoConversation }.With(Alice, Inbox, 1, inIndex: false);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(null, MailEntryId, null);

        AssertMembers(outcome, 1);
        Assert.Contains("stands alone", Assert.Single(outcome.Advice!), StringComparison.Ordinal);
        Assert.Empty(world.ConversationStatements);
    }

    // ============================================================ mailboxes left out of searches

    [Fact]
    public void AMailboxTheUserLeftOut_IsNotRead_DoesNotRefuse_AndIsNamed()
    {
        ConversationWorld world = new ConversationWorld()
            .With(Alice, Inbox, 1).With(Archive, Inbox, 2, fromOutlook: false).WithNewMail(Archive).LeavingOut(Archive);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationId, MailEntryId, null);

        // What the index still holds of it is no member either: half of a mailbox reads as all of it.
        AssertMembers(outcome, 1);
        NotSearchedMailbox named = Assert.Single(outcome.NotSearched!);
        LeftOutMailbox mark = Assert.Single(world.LeftOut);
        Assert.Equal((Archive, TestFolders.StoreId(Archive), mark.Reason, mark.SinceUtc), (named.Store, named.StoreId, named.Reason, named.Since));
    }

    [Fact]
    public void TheMailboxOfTheMailItself_IsReadByOutlook_ThoughItIsLeftOut()
    {
        ConversationWorld world = new ConversationWorld { WalkedStore = Archive }
            .With(Alice, Inbox, 1).With(Archive, Inbox, 2, inIndex: false).LeavingOut(Archive);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationId, MailEntryId, null);

        AssertMembers(outcome, 1, 2);
        Assert.Equal(Archive, Assert.Single(outcome.NotSearched!).Store);
    }

    [Fact]
    public void AskedForALeftOutMailboxAlone_ItRefuses_BecauseNothingWasRead()
    {
        ConversationWorld world = new ConversationWorld().With(Archive, Inbox, 1).LeavingOut(Archive);
        using MailService service = world.Service();

        AssertRefused(MailService.ThreadLeftOutReason, Archive, () => service.Thread(ConversationId, null, TestFolders.StoreId(Archive)));
    }

    // ==================================================================== how many

    [Fact]
    public void WithMoreMembersThanWereAskedFor_TheNewestStay_AndTruncatedSaysIt()
    {
        ConversationWorld world = new ConversationWorld();
        for (int minute = 1; minute <= 5; minute++)
        {
            // The last two stand in Outlook alone: a cap that keeps the oldest, or the index's, loses them.
            world.With(Alice, Inbox, minute, inIndex: minute <= 3);
        }

        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationId, MailEntryId, null, top: 3);
        AssertMembers(outcome, 3, 4, 5);
        Assert.True(outcome.Truncated);

        outcome = service.Thread(ConversationId, MailEntryId, null, top: 5);
        AssertMembers(outcome, 1, 2, 3, 4, 5);
        Assert.False(outcome.Truncated);
    }

    [Fact]
    public void AMailInAStoreOutlookNoLongerHasOpen_IsNoMember()
    {
        // The index keeps the mail of a data file that was closed: it opens nowhere, and no mailbox was judged by it.
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).With("Closed file", Inbox, 2, fromOutlook: false);
        world.InIndex.Add("Closed file");
        using MailService service = world.Service();

        AssertMembers(service.Thread(ConversationId, MailEntryId, null), 1);
    }

    [Theory]
    [InlineData(null, 0, "Inbox", true)]
    [InlineData(null, 1, "Shared box", false)]
    [InlineData("Shared box", 1, "shared BOX", true)]
    [InlineData("Shared box", 1, "Another box", false)]
    [InlineData("Shared box", 0, "Shared box", false)]
    public void ASharedMailboxsRows_AreToldApartFromThoseOfTheAccountThatOpenedIt(string? filedAs, int storeType, string firstFolder, bool holds)
    {
        // Both stand in one index store: an own folder can bear the shared mailbox's name, and only the store type differs.
        MailboxToJudge mailbox = new() { FiledAs = filedAs, IndexStore = StoreScopeInfo.FromStorePrefix(SearchCheckTests.PrefixOf(Alice)) };
        IndexHit row = new() { StorePrefix = SearchCheckTests.PrefixOf(Alice), StoreType = storeType, FolderSegments = new[] { firstFolder, "Inbox" } };

        Assert.Equal(holds, MailService.HoldsRow(mailbox, row));
        row.StorePrefix = SearchCheckTests.PrefixOf(Archive);
        Assert.False(MailService.HoldsRow(mailbox, row));
    }

    private static void AssertMembers(ThreadOutcome outcome, params int[] minutes)
    {
        Assert.Equal(minutes.Select(m => "mail " + m), outcome.Hits.Select(h => h.Subject));
    }

    private static SearchRefusal AssertRefused(string reason, string? store, Action call)
    {
        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(call);
        Assert.Equal((reason, store, store == null ? null : TestFolders.StoreId(store)), (refused.Refusal.Reason, refused.Refusal.Store, refused.Refusal.StoreId));
        Assert.StartsWith("No answer: a mail of this conversation could be missing. ", refused.Message, StringComparison.Ordinal);
        return refused.Refusal;
    }
}
