// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.FakeStore;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The guards of the write tools, which compare a folder with the mailbox's own (<see cref="SpecialFolderGuards"/>): move_mail
/// puts nothing into the Outbox, Deleted Items or a folder under it, and update_draft and discard_draft take only what lies in
/// Drafts. They refuse where they cannot tell, and never make the folder they ask about. Against <see cref="FakeStore"/>; where
/// the discard and the makers of drafts say what was not done yet is held in their source.
/// </summary>
public sealed class FolderGuardTests
{
    // ------------------------------------------------------------------ the guards of the write tools
    //
    // move_mail's "not the Outbox, not Deleted Items or under it" and update_draft's and discard_draft's "in the Drafts folder"
    // only compare folders, so they never need one to be there.

    [Fact]
    public void MoveGuard_OnAStoreWithNeitherFolder_AsksForNeither_AndRefusesNothingOnThatGround()
    {
        // Nothing can be moved into a Deleted Items or an Outbox the store does not have.
        FakeStore bare = FakeStore.WithoutSpecialFolders();
        FakeFolder target = bare.AddPlain("Projects");

        Assert.Null(SpecialFolderGuards.MoveTargetRefusal(bare, target.EntryId, Chain(target.EntryId)));

        Assert.Empty(bare.GetDefaultFolderCalls);
        AssertCreatedNothing(bare);
    }

    [Fact]
    public void MoveGuard_OnADataFileThatIsNoDeliveryStore_AsksOnlyForTheFolderItHas()
    {
        FakeStore dataFile = FakeStore.NonDeliveryPst();
        FakeFolder target = dataFile.AddPlain("Projects");

        Assert.Null(SpecialFolderGuards.MoveTargetRefusal(dataFile, target.EntryId, Chain(target.EntryId)));

        // Deleted Items is proven by the store's mask and asked for; the Outbox is not there and is not asked for.
        Assert.Equal(new[] { SpecialFolders.OlFolderDeletedItems }, dataFile.GetDefaultFolderCalls);
        AssertCreatedNothing(dataFile);
    }

    [Fact]
    public void MoveGuard_StillRefusesTheOutbox_AndDeletedItems_AndEverythingUnderIt()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        string outbox = pst.EntryIdOfSpecial(SpecialFolders.OlFolderOutbox)!;
        string deleted = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        FakeFolder underDeleted = pst.AddPlain("Old");
        FakeFolder plain = pst.AddPlain("Projects");

        Assert.Equal(SpecialFolderGuards.TargetIsOutbox, SpecialFolderGuards.MoveTargetRefusal(pst, outbox, Chain(outbox)));
        Assert.Equal(SpecialFolderGuards.TargetIsDeletedItems, SpecialFolderGuards.MoveTargetRefusal(pst, deleted, Chain(deleted)));
        Assert.Equal(
            SpecialFolderGuards.TargetIsDeletedItems,
            SpecialFolderGuards.MoveTargetRefusal(pst, underDeleted.EntryId, Chain(underDeleted.EntryId, deleted)));
        Assert.Null(SpecialFolderGuards.MoveTargetRefusal(pst, plain.EntryId, Chain(plain.EntryId)));

        AssertCreatedNothing(pst);
    }

    /// <summary>Outlook has two ids for a folder of a shared mailbox, and a target is named by either.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TheGuards_KnowAFolderOfASharedMailboxByEitherOfItsIds(bool targetAsOutlookGivesIt)
    {
        string Id(string name, bool asOutlookGivesIt) => TestFolders.SharedFolderEntryId("Team", name, asOutlookGivesIt);
        FakeStore shared = FakeStore.PstWithoutArchiveOrJunk();
        FakeFolder outbox = shared.AddSpecial(SpecialFolders.OlFolderOutbox, "Outbox", entryId: Id("Outbox", !targetAsOutlookGivesIt));
        FakeFolder deleted = shared.AddSpecial(SpecialFolders.OlFolderDeletedItems, "Deleted Items", entryId: Id("Deleted Items", !targetAsOutlookGivesIt));
        FakeFolder plain = shared.AddPlain("Projects");
        Assert.NotEqual(Id("Outbox", true), Id("Outbox", false));

        Assert.Equal(SpecialFolderGuards.TargetIsOutbox, SpecialFolderGuards.MoveTargetRefusal(shared, Id("Outbox", targetAsOutlookGivesIt), _ => false));
        foreach ((FakeFolder folder, bool isIt) in new[] { (deleted, true), (shared.AddPlain("Old", under: deleted), true), (plain, false), (outbox, false) })
        {
            Assert.Equal(isIt, SpecialFolderGuards.IsOrIsUnder(shared, folder, null, Id("Deleted Items", targetAsOutlookGivesIt)));
        }
    }

    [Theory]
    [InlineData(PropertyReadStatus.Failed)]
    [InlineData(PropertyReadStatus.NotFound)]
    public void MoveGuard_FailsClosed_WhenTheStoreWillNotSayWhichFoldersItHas(PropertyReadStatus mask)
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.MaskRead = mask;
        FakeFolder plain = pst.AddPlain("Projects");

        Assert.Equal(
            SpecialFolderGuards.TargetGuardUnreadable,
            SpecialFolderGuards.MoveTargetRefusal(pst, plain.EntryId, Chain(plain.EntryId)));

        Assert.Empty(pst.GetDefaultFolderCalls);
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void MoveGuard_FailsClosed_WhenAFolderResolvesButWillNotSayWhoItIs()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.EntryIdUnreadable.Add(pst.EntryIdOfSpecial(SpecialFolders.OlFolderOutbox)!);
        FakeFolder plain = pst.AddPlain("Projects");

        Assert.Equal(
            SpecialFolderGuards.TargetGuardUnreadable,
            SpecialFolderGuards.MoveTargetRefusal(pst, plain.EntryId, Chain(plain.EntryId)));
    }

    [Fact]
    public void MoveGuard_NamesAProvenRefusal_EvenWhenTheOtherLookupFailed()
    {
        // Refused either way, and the reason given is the one that is known.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.EntryIdUnreadable.Add(pst.EntryIdOfSpecial(SpecialFolders.OlFolderOutbox)!);
        string deleted = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        FakeFolder underDeleted = pst.AddPlain("Old");

        Assert.Equal(
            SpecialFolderGuards.TargetIsDeletedItems,
            SpecialFolderGuards.MoveTargetRefusal(pst, underDeleted.EntryId, Chain(underDeleted.EntryId, deleted)));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void MoveGuard_FailsClosed_OnATargetThatWillNotSayWhoItIs(string? targetEntryId)
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();

        Assert.Equal(SpecialFolderGuards.TargetGuardUnreadable, SpecialFolderGuards.MoveTargetRefusal(pst, targetEntryId, Chain()));
    }

    [Fact]
    public void MoveGuard_OnTheExchangeShape_AsksOnlyForTheFoldersItNeeds()
    {
        // An Exchange mailbox has both folders, so there the guard asks for them outright: the calls in this order, no property
        // read, and the right answer for every kind of target.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        string outbox = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderOutbox)!;
        string deleted = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        string underDeleted = mailbox.AddPlain("Old").EntryId;
        string plain = mailbox.AddPlain("Projects").EntryId;

        (string Target, string[] Folders, string? Expected)[] cases =
        {
            (outbox, new[] { outbox }, SpecialFolderGuards.TargetIsOutbox),
            (deleted, new[] { deleted }, SpecialFolderGuards.TargetIsDeletedItems),
            (underDeleted, new[] { underDeleted, deleted }, SpecialFolderGuards.TargetIsDeletedItems),
            (plain, new[] { plain }, null),
        };
        foreach ((string target, string[] chain, string? expected) in cases)
        {
            Assert.Equal(expected, SpecialFolderGuards.MoveTargetRefusal(mailbox, target, Chain(chain)));
        }

        Assert.Equal(new[] { 3, 4, 3, 4, 3, 4, 3, 4 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.PropertyReads);
        AssertCreatedNothing(mailbox);
    }

    [Fact]
    public void MoveGuard_OnExchange_ALookupThatFails_Refuses()
    {
        // A failed lookup of Deleted Items must not read as "there is none", or a move into Deleted Items would go ahead.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        mailbox.DefaultFolderCallFails.Add(SpecialFolders.OlFolderDeletedItems);
        string deleted = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;

        Assert.Equal(SpecialFolderGuards.TargetGuardUnreadable, SpecialFolderGuards.MoveTargetRefusal(mailbox, deleted, Chain(deleted)));
    }

    [Fact]
    public void DraftsGate_OnAStoreWithoutDrafts_IsNotADraft_AndCreatesNothing()
    {
        // A store with no Drafts folder holds no draft.
        FakeStore dataFile = FakeStore.NonDeliveryPst();
        FakeFolder folder = dataFile.AddPlain("Projects");

        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, SpecialFolderGuards.DraftsFolderRefusal(dataFile, Chain(folder.EntryId)));

        Assert.DoesNotContain(SpecialFolders.OlFolderDrafts, dataFile.GetDefaultFolderCalls);
        AssertCreatedNothing(dataFile);
    }

    [Fact]
    public void DraftsGate_FindsDraftsThroughTheInboxDesignation_WithoutAskingForIt()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        string drafts = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;
        string inbox = pst.EntryIdOfSpecial(SpecialFolders.OlFolderInbox)!;
        FakeFolder underDrafts = pst.AddPlain("Held");

        Assert.Null(SpecialFolderGuards.DraftsFolderRefusal(pst, Chain(drafts)));
        Assert.Null(SpecialFolderGuards.DraftsFolderRefusal(pst, Chain(underDrafts.EntryId, drafts)));
        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, SpecialFolderGuards.DraftsFolderRefusal(pst, Chain(inbox)));

        Assert.DoesNotContain(SpecialFolders.OlFolderDrafts, pst.GetDefaultFolderCalls);
        AssertCreatedNothing(pst);
    }

    [Theory]
    [InlineData(PropertyReadStatus.Failed, PropertyReadStatus.Found)]
    [InlineData(PropertyReadStatus.NotFound, PropertyReadStatus.Found)]
    [InlineData(PropertyReadStatus.Found, PropertyReadStatus.Failed)]
    public void DraftsGate_FailsClosed_WhenWhereDraftsIsCannotBeRead(PropertyReadStatus mask, PropertyReadStatus inboxDesignation)
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.MaskRead = mask;
        pst.InboxDesignationRead = inboxDesignation;
        string drafts = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;

        // Also for an item that is in Drafts: what is not proven is refused.
        Assert.Equal(SpecialFolderGuards.DraftsFolderUnreadable, SpecialFolderGuards.DraftsFolderRefusal(pst, Chain(drafts)));

        Assert.DoesNotContain(SpecialFolders.OlFolderDrafts, pst.GetDefaultFolderCalls);
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void DraftsGate_AnInboxThatDesignatesNoDrafts_ReadsAsNoDraftsFolder()
    {
        // Outside Exchange Drafts is found where MS-OXOSFLD 2.2.3 puts it, on the Inbox, or else on the store object or the
        // store's true root. A store that says it anywhere else reads as having no Drafts folder, and every draft in it is
        // refused as not_in_drafts_folder.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.InboxDesignationRead = PropertyReadStatus.NotFound;
        string drafts = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;

        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, SpecialFolderGuards.DraftsFolderRefusal(pst, Chain(drafts)));
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void DraftsGate_OnTheExchangeShape_AsksOnlyForDrafts()
    {
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        string drafts = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;
        string inbox = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderInbox)!;

        Assert.Null(SpecialFolderGuards.DraftsFolderRefusal(mailbox, Chain(drafts)));
        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, SpecialFolderGuards.DraftsFolderRefusal(mailbox, Chain(inbox)));

        Assert.Equal(new[] { 16, 16 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.PropertyReads);
        AssertCreatedNothing(mailbox);
    }

    [Fact]
    public void DraftsGate_OnExchange_ALookupThatFails_IsRefused_WithTheTrueReason()
    {
        // "Not in Drafts" would claim something that was not checked: the reason says that the check could not be made.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        mailbox.DefaultFolderCallFails.Add(SpecialFolders.OlFolderDrafts);
        string drafts = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;

        Assert.Equal(SpecialFolderGuards.DraftsFolderUnreadable, SpecialFolderGuards.DraftsFolderRefusal(mailbox, Chain(drafts)));
    }

    [Fact]
    public void ADraftInDeletedItemsOrBelowIt_IsKnownForSend_WithoutCreatingAnything()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        string deleted = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        string drafts = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;
        FakeFolder below = pst.AddPlain("Old");

        Assert.True(SpecialFolderGuards.IsInDeletedItems(pst, Chain(deleted)));
        Assert.True(SpecialFolderGuards.IsInDeletedItems(pst, Chain(below.EntryId, deleted)));
        Assert.False(SpecialFolderGuards.IsInDeletedItems(pst, Chain(drafts)));
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void ADraftWhoseDeletedItemsCannotBeRead_IsNotHeldBack()
    {
        // The other way round than the guards above: it is a reason to think about the send, and none to stop it.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        string deleted = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        pst.EntryIdUnreadable.Add(deleted);
        Assert.False(SpecialFolderGuards.IsInDeletedItems(pst, Chain(deleted)));

        FakeStore mask = FakeStore.PstWithoutArchiveOrJunk();
        mask.MaskRead = PropertyReadStatus.Failed;
        Assert.False(SpecialFolderGuards.IsInDeletedItems(mask, Chain(mask.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!)));
        AssertCreatedNothing(mask);
    }

    [Theory]
    [InlineData(SpecialFolderGuards.TargetIsOutbox)]
    [InlineData(SpecialFolderGuards.TargetIsDeletedItems)]
    [InlineData(SpecialFolderGuards.TargetGuardUnreadable)]
    [InlineData(SpecialFolderGuards.TargetPathUnreadable)]
    [InlineData(ComErrorTokens.WaitsInOutbox)]
    [InlineData(ComErrorTokens.OpenWithUnsavedChanges)]
    public void EveryMoveGuardRefusal_IsNamed_AndProvablyMovedNothing(string code)
    {
        // A code without a name of its own is told as "the move may have happened", while every refusal of the guard comes before
        // Move() is called.
        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome(code));
        Assert.DoesNotContain(
            "UNKNOWN",
            MailService.DescribeMoveFailure(code, "Projects"),
            StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the walk up from a folder

    [Fact]
    public void TheWalkUp_FindsTheFolderAtEveryLevel_AndSaysNoOnlyAtTheTopOfTheStore()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        FakeFolder deleted = pst.Special(SpecialFolders.OlFolderDeletedItems);
        FakeFolder old = pst.AddPlain("Old", under: deleted);
        FakeFolder deep = pst.AddPlain("2024", under: old);
        FakeFolder plain = pst.AddPlain("Invoices", under: pst.AddPlain("Projects"));

        Assert.True(Walk(pst, deleted)(deleted.EntryId));
        Assert.True(Walk(pst, old)(deleted.EntryId));
        Assert.True(Walk(pst, deep)(deleted.EntryId.ToLowerInvariant()));
        Assert.False(Walk(pst, plain)(deleted.EntryId));
        Assert.False(Walk(pst, pst.Root)(deleted.EntryId));

        // Where the root does not give the id a walk ends at, the session above it ends the walk.
        pst.RootSaysAnotherId = true;
        Assert.False(Walk(pst, plain)(deleted.EntryId));
        Assert.True(Walk(pst, deep)(deleted.EntryId));

        // Every folder the walk was handed is released once, and the one it was given is not.
        Assert.NotEmpty(pst.Released);
        Assert.Equal(pst.ParentsHandedOut, pst.Released);
    }

    [Theory]
    [InlineData(BrokenOnTheWayUp.Parent)]
    [InlineData(BrokenOnTheWayUp.EntryId)]
    [InlineData(BrokenOnTheWayUp.Top)]
    public void TheWalkUp_DoesNotKnow_WhereAFolderOnTheWayDoesNotRead(BrokenOnTheWayUp what)
    {
        // "No" here would let a move go into a folder under Deleted Items.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        FakeFolder deleted = pst.Special(SpecialFolders.OlFolderDeletedItems);
        FakeFolder above = pst.AddPlain("Projects");
        FakeFolder folder = pst.AddPlain("Invoices", under: above);
        Assert.False(Walk(pst, folder)(deleted.EntryId));

        pst.Break(what, above);

        Assert.Null(Walk(pst, folder)(deleted.EntryId));

        // What it met before that is known all the same.
        Assert.True(Walk(pst, folder)(folder.EntryId));
        Assert.Equal(pst.ParentsHandedOut, pst.Released);
    }

    [Fact]
    public void TheWalkUp_DoesNotKnow_PastItsDepthGuard_NorFromAFolderThatDoesNotSayWhoItIs()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        string deleted = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        FakeFolder folder = pst.AddPlain("1");
        for (int level = 2; level < OutlookComSession.FolderWalkDepthGuard; level++)
        {
            folder = pst.AddPlain(level.ToString(System.Globalization.CultureInfo.InvariantCulture), under: folder);
        }

        // The last folder whose way to the top, the top included, is no longer than the guard.
        Assert.False(Walk(pst, folder)(deleted));
        Assert.Null(Walk(pst, pst.AddPlain("one deeper", under: folder))(deleted));

        FakeFolder nameless = pst.AddPlain("Projects");
        pst.EntryIdUnreadable.Add(nameless.EntryId);
        Assert.Null(SpecialFolderGuards.IsOrIsUnder(pst, nameless, null, deleted));
    }

    [Theory]
    [InlineData(BrokenOnTheWayUp.Parent)]
    [InlineData(BrokenOnTheWayUp.EntryId)]
    [InlineData(BrokenOnTheWayUp.Top)]
    public void MoveGuard_RefusesATargetWhosePlaceIsNotKnown_WithAReasonOfItsOwn(BrokenOnTheWayUp what)
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        FakeFolder above = pst.AddPlain("Projects");
        FakeFolder target = pst.AddPlain("Invoices", under: above);
        Assert.Null(SpecialFolderGuards.MoveTargetRefusal(pst, target.EntryId, Walk(pst, target)));

        pst.Break(what, above);
        Assert.Equal(SpecialFolderGuards.TargetPathUnreadable, SpecialFolderGuards.MoveTargetRefusal(pst, target.EntryId, Walk(pst, target)));

        // What is proven is named all the same.
        FakeFolder outbox = pst.Special(SpecialFolders.OlFolderOutbox);
        FakeFolder deleted = pst.Special(SpecialFolders.OlFolderDeletedItems);
        Assert.Equal(SpecialFolderGuards.TargetIsOutbox, SpecialFolderGuards.MoveTargetRefusal(pst, outbox.EntryId, Walk(pst, outbox)));
        Assert.Equal(SpecialFolderGuards.TargetIsDeletedItems, SpecialFolderGuards.MoveTargetRefusal(pst, deleted.EntryId, Walk(pst, deleted)));

        // Which folder is the Outbox is not known either: that is the wider reason.
        pst.EntryIdUnreadable.Add(outbox.EntryId);
        Assert.Equal(SpecialFolderGuards.TargetGuardUnreadable, SpecialFolderGuards.MoveTargetRefusal(pst, target.EntryId, Walk(pst, target)));
        AssertCreatedNothing(pst);

        // Where the store has no Deleted Items there is nothing to stand under.
        FakeStore bare = FakeStore.WithoutSpecialFolders();
        FakeFolder there = bare.AddPlain("Projects");
        bare.Break(BrokenOnTheWayUp.Parent, there);
        Assert.Null(SpecialFolderGuards.MoveTargetRefusal(bare, there.EntryId, Walk(bare, there)));
    }

    [Theory]
    [InlineData(BrokenOnTheWayUp.Parent)]
    [InlineData(BrokenOnTheWayUp.EntryId)]
    [InlineData(BrokenOnTheWayUp.Top)]
    public void DraftsGate_RefusesAnItemWhosePlaceIsNotKnown_WithAReasonOfItsOwn(BrokenOnTheWayUp what)
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        FakeFolder drafts = pst.Special(SpecialFolders.OlFolderDrafts);
        FakeFolder above = pst.AddPlain("Projects");
        FakeFolder folder = pst.AddPlain("Invoices", under: above);
        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, SpecialFolderGuards.DraftsFolderRefusal(pst, Walk(pst, folder)));

        pst.Break(what, above);

        Assert.Equal(SpecialFolderGuards.ItemFolderUnreadable, SpecialFolderGuards.DraftsFolderRefusal(pst, Walk(pst, folder)));

        // A draft in Drafts is one, whatever stands above that.
        Assert.Null(SpecialFolderGuards.DraftsFolderRefusal(pst, Walk(pst, drafts)));
        AssertCreatedNothing(pst);
    }

    /// <summary>The walk as the session makes it, from a folder whose EntryID it has read.</summary>
    private static Func<string, bool?> Walk(FakeStore store, FakeFolder from)
    {
        return wanted => SpecialFolderGuards.IsOrIsUnder(store, from, from.EntryId, wanted);
    }

    /// <summary>A folder chain, the item's or target's own folder first: true for any EntryID on it.</summary>
    private static Func<string, bool?> Chain(params string[] entryIds)
    {
        return wanted => entryIds.Any(entryId => string.Equals(entryId, wanted, StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void TheDiscard_SaysTheDraftWasNotDeleted_OnlyAboveTheDelete()
    {
        // The marker on which a failure says "the draft was not deleted" has to turn right before Delete(), the one call that
        // moves the draft, and nothing above it may delete, move, save or send. Otherwise that sentence is false.
        string body = SourceText.CodeOnly(SourceText.MemberOf("McpServer/OutlookAI.Core/Com/OutlookComSession", "TryDiscardDraft"));
        const string Flip = "deleteStarted = true;";

        int declared = body.IndexOf("bool deleteStarted = false;", StringComparison.Ordinal);
        int flipped = body.IndexOf(Flip, StringComparison.Ordinal);
        int delete = body.IndexOf(".Delete();", StringComparison.Ordinal);

        Assert.True(declared >= 0, "TryDiscardDraft must declare the marker");
        Assert.True(flipped > declared && flipped < delete, "TryDiscardDraft must flip the marker before the delete");
        Assert.Equal(1, SourceText.Count(body, Flip));
        Assert.Equal(1, SourceText.Count(body, ".Delete();"));
        Assert.Equal("((dynamic)toDelete)", body.Substring(flipped + Flip.Length, delete - flipped - Flip.Length).Trim());
        Assert.EndsWith("object toDelete = inWindow ?? item!;", body[..flipped].TrimEnd(), StringComparison.Ordinal);

        string aboveTheMarker = body.Substring(0, flipped);
        foreach (string mutating in new[] { ".Delete(", ".Move(", ".Save()", ".Send(", "PermanentlyDelete" })
        {
            Assert.DoesNotContain(mutating, aboveTheMarker, StringComparison.Ordinal);
        }

        // A failure is worded through the marker; the plain COM wording would say that nobody knows whether the draft is gone.
        Assert.Contains("capturedError = FailureOfChange(deleteStarted, ex);", body, StringComparison.Ordinal);
        Assert.Equal(0, SourceText.Count(body, "capturedError = DescribeComFailure(ex);"));
    }

    [Theory]
    [InlineData("TryCreateNewDraft")]
    [InlineData("TryCreateDerivedDraft")]
    public void TheDraftCreators_SayNoDraftExists_OnlyAboveTheFirstStepThatCanSaveOne(string member)
    {
        // The marker on which a failure says "no draft was saved" has to turn before ComposeReopened, whose Save is the first
        // step that can put the draft in the mailbox, and nothing above it may save, show or close. Otherwise that sentence is
        // false.
        string body = SourceText.CodeOnly(SourceText.MemberOf("McpServer/OutlookAI.Core/Com/OutlookComSession", member));

        int declared = body.IndexOf("bool draftMayExist = false;", StringComparison.Ordinal);
        int flipped = body.IndexOf("draftMayExist = true;", StringComparison.Ordinal);
        int compose = body.IndexOf("ComposeReopened(", StringComparison.Ordinal);

        Assert.True(declared >= 0, member + " must declare the marker");
        Assert.True(flipped > declared && flipped < compose, member + " must flip the marker before the compose");
        Assert.Equal(1, SourceText.Count(body, "draftMayExist = true;"));
        string aboveTheMarker = body.Substring(0, flipped);
        foreach (string saving in new[] { ".Save()", ".Display()", ".Close(", "GetInspector", "ComposeReopened(", ".Send(", ".Move(" })
        {
            Assert.DoesNotContain(saving, aboveTheMarker, StringComparison.Ordinal);
        }

        // A failure is worded through the marker; the plain COM wording would say that a draft may have been saved.
        Assert.Contains("capturedError = DraftFailure(draftMayExist, ex);", body, StringComparison.Ordinal);
        Assert.Equal(0, SourceText.Count(body, "capturedError = DescribeComFailure(ex);"));
    }
}
