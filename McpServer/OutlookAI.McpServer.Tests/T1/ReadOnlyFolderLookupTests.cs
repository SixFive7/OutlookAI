// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Sdk;
using static OutlookAI.McpServer.Tests.FakeStore;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A lookup that only reads never makes a folder. Outlook's <c>Store.GetDefaultFolder</c> makes the folder it is asked for when
/// the store does not have it: in a data file of Outlook LTSC 2024 (16.0.17932) it made Archive (39) and Junk Email (23). Only
/// the move to the archive may make one, and it says so (<see cref="ArchivingFolderTests"/>).
/// <para>
/// <see cref="FakeStore"/> is a store that does the same for every kind of folder, and records every call. The resolver
/// (<see cref="SpecialFolders"/>) and the archive lookup (<see cref="ArchiveFolderResolution"/>) run against it as they are
/// shipped; the part that talks to Outlook (<see cref="ComSpecialFolderStore"/>) is the live tests' to prove.
/// <see cref="CreatingLookupSourceTests"/> reads the product's source for any other call that can make a folder.
/// </para>
/// </summary>
public sealed class ReadOnlyFolderLookupTests
{
    // ------------------------------------------------------------------ the control: the fake makes folders, and that is seen

    [Fact]
    public void Control_AFolderThatOutlookIsAskedFor_IsMade_AndTheAssertionSeesIt()
    {
        // As on a guest: 14 folders, no Archive and no Junk Email, and asking Outlook for the two makes them. If the fake did not
        // do that, "created nothing" below would prove nothing.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        Assert.Equal(14, pst.FolderCount);

        _ = pst.GetDefaultFolder(ArchiveFolderResolution.OlFolderArchive);
        _ = pst.GetDefaultFolder(SpecialFolders.OlFolderJunk);

        Assert.Equal(new[] { ArchiveFolderResolution.OlFolderArchive, SpecialFolders.OlFolderJunk }, pst.Created);
        Assert.Equal(16, pst.FolderCount);
        Assert.ThrowsAny<XunitException>(() => AssertCreatedNothing(pst));
    }

    // ------------------------------------------------------------------ read-only archive resolution

    [Fact]
    public void ReadOnlyArchive_OnThePstWithoutOne_AnswersNoDesignatedArchiveFolder_AndCreatesNothing()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(pst, FakeStore.StoreId);

        Assert.Equal(ArchiveFolderResolution.NoDesignatedArchiveFolder, answer.Error);
        Assert.Null(answer.EntryId);
        Assert.False(answer.Created);
        AssertCreatedNothing(pst);
        Assert.DoesNotContain(ArchiveFolderResolution.OlFolderArchive, pst.GetDefaultFolderCalls);
        Assert.Equal(14, pst.FolderCount);
    }

    [Fact]
    public void ReadOnlyArchive_OnAPstThatHasOne_FindsItFromTheInboxDesignation_WithoutAskingForIt()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.AddSpecial(ArchiveFolderResolution.OlFolderArchive, "Archive");

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(pst, FakeStore.StoreId);

        Assert.Null(answer.Error);
        Assert.Equal(pst.EntryIdOfSpecial(ArchiveFolderResolution.OlFolderArchive), answer.EntryId);
        Assert.Equal("Archive", answer.Name);
        Assert.Equal(ArchiveFolderResolution.ViaInboxArchiveProperty, answer.Via);
        Assert.False(answer.Created);
        AssertCreatedNothing(pst);
        Assert.DoesNotContain(ArchiveFolderResolution.OlFolderArchive, pst.GetDefaultFolderCalls);

        // The verification ran and looked for Junk Email, which this store does not have, without making it.
        Assert.DoesNotContain(SpecialFolders.OlFolderJunk, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void ReadOnlyArchive_OnTheExchangeShape_ComesFromOutlooksOwnAnswer()
    {
        // An Exchange mailbox has its default folders, so there asking Outlook is right: it makes nothing, and no property is
        // read.
        FakeStore mailbox = FakeStore.ExchangeMailbox();

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(mailbox, FakeStore.StoreId);

        Assert.Null(answer.Error);
        Assert.Equal(mailbox.EntryIdOfSpecial(ArchiveFolderResolution.OlFolderArchive), answer.EntryId);
        Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, answer.Via);
        Assert.Equal(new[] { 39, 3, 4, 5, 6, 16, 23 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.PropertyReads);
        Assert.Equal(0, mailbox.RootListings);
        AssertCreatedNothing(mailbox);
    }

    [Fact]
    public void ReadOnlyArchive_OnExchange_FallsBackToTheStoresOwnProperty()
    {
        // Where GetDefaultFolder(39) gives null on Exchange, the store object's PR_IPM_ARCHIVE_ENTRYID says where it is.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        mailbox.ArchiveCallAnswersNull = true;
        mailbox.DesignatedOnStore.Add(ArchiveFolderResolution.OlFolderArchive);

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(mailbox, FakeStore.StoreId);

        Assert.Null(answer.Error);
        Assert.Equal(ArchiveFolderResolution.ViaStoreArchiveProperty, answer.Via);
        AssertCreatedNothing(mailbox);
    }

    [Theory]
    [InlineData(0)] // olPrimaryExchangeMailbox
    [InlineData(1)] // olExchangeMailbox: a delegate or shared mailbox
    public void ArchiveOnExchange_WhoseLookupFails_NeverListsTheRoot(int exchangeStoreType)
    {
        // When Outlook does not hand over the Archive folder of an Exchange mailbox and the store designates none, the answer is
        // that it has no designated Archive folder: set one up and try again. That holds for the read-only lookup and for the
        // move. "Could not be read without asking Outlook to create one" is for other stores; on Exchange nothing would be made.
        FakeStore readOnlyStore = FakeStore.ExchangeMailbox();
        FakeStore moveStore = FakeStore.ExchangeMailbox();
        foreach (FakeStore store in new[] { readOnlyStore, moveStore })
        {
            store.ExchangeStoreTypeValue = exchangeStoreType;
            store.DefaultFolderCallFails.Add(ArchiveFolderResolution.OlFolderArchive);
        }

        ArchiveFolderAnswer readOnly = ArchiveFolderResolution.ResolveReadOnly(readOnlyStore, FakeStore.StoreId);
        ArchiveFolderAnswer forMove = ArchiveFolderResolution.ResolveForMove(moveStore, FakeStore.StoreId);

        Assert.Equal(ArchiveFolderResolution.NoDesignatedArchiveFolder, readOnly.Error);
        Assert.Equal(ArchiveFolderResolution.NoDesignatedArchiveFolder, forMove.Error);
        Assert.False(forMove.Created);
        AssertCreatedNothing(readOnlyStore);
        AssertCreatedNothing(moveStore);
        Assert.Equal(0, moveStore.RootListings);
    }

    [Fact]
    public void ReadOnlyArchive_WhoseDesignationCannotBeRead_SaysSo_AndCreatesNothing()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.AddSpecial(ArchiveFolderResolution.OlFolderArchive, "Archive");
        pst.InboxDesignationRead = PropertyReadStatus.Failed;

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(pst, FakeStore.StoreId);

        Assert.Equal(ArchiveFolderResolution.ArchiveDesignationUnreadable, answer.Error);
        AssertCreatedNothing(pst);
        Assert.DoesNotContain(ArchiveFolderResolution.OlFolderArchive, pst.GetDefaultFolderCalls);
    }

    /// <summary>What the store object itself says is read last but one. When that does not read, nothing proves that there is no such folder.</summary>
    [Fact]
    public void AStoreThatDoesNotSayWhichFoldersItHas_IsNeverReadAsHavingNone()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.StoreDesignationFails = true;
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Unreadable,
            SpecialFolders.Resolve(pst, ArchiveFolderResolution.OlFolderArchive, out _, out _));
        Assert.Equal(
            ArchiveFolderResolution.ArchiveDesignationUnreadable, ArchiveFolderResolution.ResolveReadOnly(pst, FakeStore.StoreId).Error);
        AssertCreatedNothing(pst);

        // The true root is still asked after it, and one that has the folder settles it.
        FakeStore dataFile = FakeStore.NonDeliveryPst();
        dataFile.DesignatesOnTrueRoot = true;
        dataFile.StoreDesignationFails = true;
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Unreadable, SpecialFolders.Resolve(dataFile, SpecialFolders.OlFolderDrafts, out _, out _));
        _ = dataFile.GetDefaultFolder(SpecialFolders.OlFolderDrafts);
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Resolved, SpecialFolders.Resolve(dataFile, SpecialFolders.OlFolderDrafts, out _, out _));
    }

    [Fact]
    public void ReadOnlyArchive_ThatDesignatesACoreDefault_IsRefused_AndCreatesNothing()
    {
        // An Archive that is the Sent Items folder in truth is refused, and that check makes no folder either.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.DesignateOnInbox(ArchiveFolderResolution.OlFolderArchive, pst.EntryIdOfSpecial(SpecialFolders.OlFolderSentMail)!);

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(pst, FakeStore.StoreId);

        Assert.Equal("ArchiveFolderVerificationFailed:coreDefault", answer.Error);
        AssertCreatedNothing(pst);
    }

    // ------------------------------------------------------------------ where a data file says which folder is its Archive

    /// <summary>
    /// The Inbox's PR_ADDITIONAL_REN_ENTRYIDS_EX as Outlook writes it in a POP3 data file (Office LTSC 2024) once archive_mail
    /// has made the Archive folder: seven PersistData blocks and the sentinel. Block 0x800F names the Archive folder, by an
    /// EntryID that ends in <c>82830000</c>.
    /// </summary>
    private const string InboxPersistData =
        "01801C000100180000000000D5BFA8E240B6654FA879D711CDDBAA8CE2810000"
        + "06801C000100180000000000D5BFA8E240B6654FA879D711CDDBAA8C02820000"
        + "07801C000100180000000000D5BFA8E240B6654FA879D711CDDBAA8C22820000"
        + "09801C000100180000000000D5BFA8E240B6654FA879D711CDDBAA8C63000800"
        + "02801C000100180000000000D5BFA8E240B6654FA879D711CDDBAA8C83000800"
        + "0F801C000100180000000000D5BFA8E240B6654FA879D711CDDBAA8C82830000"
        + "04801C000100180000000000D5BFA8E240B6654FA879D711CDDBAA8CC3010800"
        + "00000000";

    [Fact]
    public void TheMeasuredPersistData_DesignatesTheArchiveFolder_UnderPersistId0x800F()
    {
        byte[] blob = Convert.FromHexString(InboxPersistData);

        DesignatedEntryId archive = SpecialFolders.ReadPersistDataEntryId(blob, SpecialFolders.ArchivePersistId);
        Assert.Equal(DesignatedEntryIdKind.EntryId, archive.Kind);
        Assert.Equal("00000000D5BFA8E240B6654FA879D711CDDBAA8C82830000", archive.Hex);

        // Every other block reads as its own entry id: the parser goes through the blocks and does not guess.
        Assert.Equal("00000000D5BFA8E240B6654FA879D711CDDBAA8CE2810000", SpecialFolders.ReadPersistDataEntryId(blob, 0x8001).Hex);
        Assert.Equal("00000000D5BFA8E240B6654FA879D711CDDBAA8CC3010800", SpecialFolders.ReadPersistDataEntryId(blob, 0x8004).Hex);

        // A PersistID the blob does not carry designates nothing.
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadPersistDataEntryId(blob, 0x8005).Kind);
    }

    [Fact]
    public void APersistDataBlob_ThatCannotBeRead_IsNeverReadAsNotDesignated()
    {
        byte[] blob = Convert.FromHexString(InboxPersistData);

        // Cut off before the archive block ends: not recognised, which is not "no archive".
        byte[] truncated = blob.Take(5 * 32 + 20).ToArray();
        Assert.Equal(DesignatedEntryIdKind.Unrecognised, SpecialFolders.ReadPersistDataEntryId(truncated, SpecialFolders.ArchivePersistId).Kind);

        // A value of another shape is not recognised either; no value is no designation.
        Assert.Equal(DesignatedEntryIdKind.Unrecognised, SpecialFolders.ReadPersistDataEntryId(new object[] { blob }, SpecialFolders.ArchivePersistId).Kind);
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadPersistDataEntryId(null, SpecialFolders.ArchivePersistId).Kind);

        // A blob that ends well without the block, the sentinel alone, designates nothing.
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadPersistDataEntryId(new byte[] { 0, 0, 0, 0 }, SpecialFolders.ArchivePersistId).Kind);
    }

    [Fact]
    public void ReadOnlyArchive_AfterArchiveMailMadeItOnAPst_FindsItWhereOutlookRecordsIt_WithoutAskingForIt()
    {
        // archive_mail makes the Archive folder, and Outlook records it in the Inbox's PersistData and not in
        // PR_IPM_ARCHIVE_ENTRYID. A lookup that did not read the first would say that there is no Archive folder, and every sweep
        // of a live run would leave the archived mail behind.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.ArchiveDesignatedInPersistData = true;

        ArchiveFolderAnswer made = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);
        Assert.Null(made.Error);
        Assert.True(made.Created);
        int callsAfterTheMove = pst.GetDefaultFolderCalls.Count;

        ArchiveFolderAnswer readBack = ArchiveFolderResolution.ResolveReadOnly(pst, FakeStore.StoreId);

        Assert.Null(readBack.Error);
        Assert.Equal(made.EntryId, readBack.EntryId);
        Assert.Equal(ArchiveFolderResolution.ViaInboxPersistData, readBack.Via);
        Assert.False(readBack.Created);

        // The read never asked Outlook for the Archive folder. The verification after it does ask for the core default folders,
        // each only once it is proven to exist, so in all of this one folder was made, by the move.
        Assert.DoesNotContain(ArchiveFolderResolution.OlFolderArchive, pst.GetDefaultFolderCalls.Skip(callsAfterTheMove));
        Assert.Equal(new[] { ArchiveFolderResolution.OlFolderArchive }, pst.Created);

        // And the store object really says nothing of it.
        Assert.Equal(PropertyReadStatus.NotFound, pst.ReadStoreProperty(ArchiveFolderResolution.ArchiveEntryIdPropertySchema).Status);
    }

    [Fact]
    public void TheResolverTheSweepsUse_FindsThePstArchive_FromItsPersistData()
    {
        // The sweeps of the live tests find the Archive through SpecialFolders.Resolve.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.ArchiveDesignatedInPersistData = true;
        _ = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        OutlookComSession.DefaultFolderResolution resolution =
            SpecialFolders.Resolve(pst, ArchiveFolderResolution.OlFolderArchive, out object? folder, out SpecialFolderSource source);

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, resolution);
        Assert.Equal(SpecialFolderSource.InboxPersistData, source);
        Assert.Equal(pst.EntryIdOfSpecial(ArchiveFolderResolution.OlFolderArchive), pst.EntryIdOf(folder!));
    }

    // ------------------------------------------------------------------ the true root: a data file with no Inbox

    [Fact]
    public void ADraftsFolderAReplyMadeInADataFileWithNoInbox_IsFoundOnTheTrueRoot_WithoutAskingForIt()
    {
        // A reply into a data file that has Deleted Items and nothing else makes Outlook create Drafts and designate it on the
        // store's true root: there is no Inbox, and the store object says nothing. A lookup that did not read the root would say
        // "no Drafts folder" of the one the reply was just saved in, and discard_draft and update_draft would refuse every draft.
        FakeStore dataFile = FakeStore.NonDeliveryPst();
        dataFile.DesignatesOnTrueRoot = true;

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Absent,
            SpecialFolders.Resolve(dataFile, SpecialFolders.OlFolderDrafts, out _, out _));

        // The reply's own lookup of Drafts is the one that makes the folder.
        object? made = dataFile.GetDefaultFolder(SpecialFolders.OlFolderDrafts);
        Assert.NotNull(made);
        int callsAfterTheReply = dataFile.GetDefaultFolderCalls.Count;

        OutlookComSession.DefaultFolderResolution after =
            SpecialFolders.Resolve(dataFile, SpecialFolders.OlFolderDrafts, out object? drafts, out SpecialFolderSource source);

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, after);
        Assert.Equal(SpecialFolderSource.RootDesignation, source);
        Assert.Equal(dataFile.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts), dataFile.EntryIdOf(drafts!));
        Assert.Equal(callsAfterTheReply, dataFile.GetDefaultFolderCalls.Count); // found without asking for it

        // And discard_draft and update_draft let a draft there through.
        string draftsId = dataFile.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;
        Assert.Null(SpecialFolderGuards.DraftsFolderRefusal(dataFile, id => string.Equals(id, draftsId, StringComparison.OrdinalIgnoreCase)));
        Assert.Equal(new[] { SpecialFolders.OlFolderDrafts }, dataFile.Created);
    }

    [Fact]
    public void ATrueRootThatCannotBeRead_IsNeverReadAsNoDraftsFolder()
    {
        // The root is the last place read; when it does not say where it is, nothing proves that there is no Drafts folder.
        FakeStore dataFile = FakeStore.NonDeliveryPst();
        dataFile.DesignatesOnTrueRoot = true;
        dataFile.TrueRootParentRead = PropertyReadStatus.Failed;

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Unreadable,
            SpecialFolders.Resolve(dataFile, SpecialFolders.OlFolderDrafts, out _, out _));
        Assert.Empty(dataFile.GetDefaultFolderCalls);

        // A subtree that names no parent leaves nothing to read, so the store has none.
        dataFile.TrueRootParentRead = PropertyReadStatus.NotFound;
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Absent,
            SpecialFolders.Resolve(dataFile, SpecialFolders.OlFolderDrafts, out _, out _));
    }

    // ------------------------------------------------------------------ the resolver the sweep and the others use

    [Theory]
    [InlineData(SpecialFolders.OlFolderInbox)]
    [InlineData(SpecialFolders.OlFolderSentMail)]
    [InlineData(SpecialFolders.OlFolderDeletedItems)]
    [InlineData(SpecialFolders.OlFolderOutbox)]
    [InlineData(SpecialFolders.OlFolderDrafts)]
    public void Resolve_OnTheMeasuredPst_FindsWhatItHas_WithoutCreatingAnything(int folderId)
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();

        OutlookComSession.DefaultFolderResolution resolution = SpecialFolders.Resolve(pst, folderId, out object? folder, out _);

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, resolution);
        Assert.Equal(pst.EntryIdOfSpecial(folderId), pst.EntryIdOf(folder!));
        AssertCreatedNothing(pst);
    }

    [Theory]
    [InlineData(SpecialFolders.OlFolderJunk)]
    [InlineData(ArchiveFolderResolution.OlFolderArchive)]
    [InlineData(SpecialFolders.OlFolderConflicts)]
    [InlineData(SpecialFolders.OlFolderSyncIssues)]
    [InlineData(SpecialFolders.OlFolderLocalFailures)]
    [InlineData(SpecialFolders.OlFolderServerFailures)]
    public void Resolve_OnTheMeasuredPst_AnswersAbsentForWhatItLacks_WithoutAskingForIt(int folderId)
    {
        // Junk Email (23) among them, which every search of more than one folder looks for.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();

        OutlookComSession.DefaultFolderResolution resolution = SpecialFolders.Resolve(pst, folderId, out object? folder, out _);

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, resolution);
        Assert.Null(folder);
        Assert.DoesNotContain(folderId, pst.GetDefaultFolderCalls);
        AssertCreatedNothing(pst);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SyncIssues_IsFoundByWhatTheInboxSaysOfIt_AndNeverAskedForByItsKind(bool exchange)
    {
        FakeStore store = exchange ? FakeStore.ExchangeMailbox() : FakeStore.PstWithoutArchiveOrJunk();
        Assert.Empty(SpecialFolders.SyncIssuesEntryIds(store));

        // The three others usually stand below "Sync Issues", and count by themselves too.
        store.AddSpecial(SpecialFolders.OlFolderConflicts, "Conflicten");
        Assert.Equal(store.EntryIdOfSpecial(SpecialFolders.OlFolderConflicts), Assert.Single(SpecialFolders.SyncIssuesEntryIds(store)));
        store.AddSpecial(SpecialFolders.OlFolderSyncIssues, "Synchronisatieproblemen");
        Assert.Equal(
            new[] { store.EntryIdOfSpecial(SpecialFolders.OlFolderSyncIssues)!, store.EntryIdOfSpecial(SpecialFolders.OlFolderConflicts)! },
            SpecialFolders.SyncIssuesEntryIds(store));

        Assert.All(store.GetDefaultFolderCalls, kind => Assert.Equal(SpecialFolders.OlFolderInbox, kind));
        AssertCreatedNothing(store);

        // An Inbox that does not open, or does not say, leaves these folders like any other.
        store.InboxDesignationRead = PropertyReadStatus.Failed;
        Assert.Empty(SpecialFolders.SyncIssuesEntryIds(store));
        store.InboxDesignationRead = PropertyReadStatus.Found;
        store.DefaultFolderCallFails.Add(SpecialFolders.OlFolderInbox);
        Assert.Empty(SpecialFolders.SyncIssuesEntryIds(store));
    }

    /// <summary>
    /// Opened through MAPI a mailbox does not say that it is on Exchange, and one of somebody else's can say nothing of its
    /// folders.
    /// </summary>
    [Theory]
    [InlineData(PropertyReadStatus.Failed)]
    [InlineData(PropertyReadStatus.NotFound)]
    public void SyncIssues_OfAMailboxOnExchange_IsFound_ThoughItSaysNothingOfTheFoldersItHas(PropertyReadStatus mask)
    {
        FakeStore store = FakeStore.PstWithoutArchiveOrJunk();
        store.MaskRead = mask;
        store.AddSpecial(SpecialFolders.OlFolderSyncIssues, "Synchronisatieproblemen");

        Assert.Empty(SpecialFolders.SyncIssuesEntryIds(store));
        Assert.Empty(store.GetDefaultFolderCalls);
        Assert.Equal(store.EntryIdOfSpecial(SpecialFolders.OlFolderSyncIssues), Assert.Single(SpecialFolders.SyncIssuesEntryIds(store, isExchange: true)));
        Assert.Equal(new[] { SpecialFolders.OlFolderInbox }, store.GetDefaultFolderCalls);
        AssertCreatedNothing(store);
    }

    [Fact]
    public void Resolve_TheSweepsFourFolders_OnTheMeasuredPst_CreatesNothing()
    {
        // Inbox, Sent Items, Deleted Items and Junk Email, in the order in which a search looks for new mail.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        List<OutlookComSession.DefaultFolderResolution> verdicts = new List<OutlookComSession.DefaultFolderResolution>();
        foreach (int folderId in new[] { 6, 5, 3, 23 })
        {
            verdicts.Add(SpecialFolders.Resolve(pst, folderId, out object? folder, out _));
            pst.Release(folder);
        }

        Assert.Equal(
            new[]
            {
                OutlookComSession.DefaultFolderResolution.Resolved,
                OutlookComSession.DefaultFolderResolution.Resolved,
                OutlookComSession.DefaultFolderResolution.Resolved,
                OutlookComSession.DefaultFolderResolution.Absent,
            },
            verdicts);
        AssertCreatedNothing(pst);
        Assert.Equal(14, pst.FolderCount);
    }

    [Fact]
    public void Resolve_OnAPstThatIsNotADeliveryStore_NeverAsksForAnInbox()
    {
        // A data file with Deleted Items only: its mask says so, and nothing else is asked for.
        FakeStore dataFile = FakeStore.NonDeliveryPst();

        foreach (int folderId in new[] { 6, 5, 4, 16, 23, 39 })
        {
            Assert.Equal(
                OutlookComSession.DefaultFolderResolution.Absent,
                SpecialFolders.Resolve(dataFile, folderId, out _, out _));
        }

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Resolved,
            SpecialFolders.Resolve(dataFile, SpecialFolders.OlFolderDeletedItems, out object? deleted, out _));
        dataFile.Release(deleted);

        Assert.Equal(new[] { SpecialFolders.OlFolderDeletedItems }, dataFile.GetDefaultFolderCalls);
        AssertCreatedNothing(dataFile);
    }

    [Theory]
    [InlineData(PropertyReadStatus.Failed)]
    [InlineData(PropertyReadStatus.NotFound)]
    public void Resolve_WhenTheStoreWillNotSayWhatItHas_IsUnreadable_AndAsksForNothing(PropertyReadStatus mask)
    {
        // Unreadable and not absent, and no guess that ends in a folder being made.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.MaskRead = mask;

        foreach (int folderId in new[] { 6, 5, 3, 4, 16, 23, 39 })
        {
            Assert.Equal(
                OutlookComSession.DefaultFolderResolution.Unreadable,
                SpecialFolders.Resolve(pst, folderId, out _, out _));
        }

        Assert.Empty(pst.GetDefaultFolderCalls);
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void Resolve_ADesignationPointingAtAFolderThatIsGone_IsAbsent_AndCreatesNothing()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.DesignateOnInbox(SpecialFolders.OlFolderJunk, "00000000DEADBEEFDEADBEEFDEADBEEFDEADBEEF01020304");

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Absent,
            SpecialFolders.Resolve(pst, SpecialFolders.OlFolderJunk, out _, out _));
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void Resolve_ADesignatedJunkFolder_IsFoundThroughTheInbox_NotThroughGetDefaultFolder()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.AddSpecial(SpecialFolders.OlFolderJunk, "Junk Email");

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Resolved,
            SpecialFolders.Resolve(pst, SpecialFolders.OlFolderJunk, out object? junk, out SpecialFolderSource source));

        Assert.Equal(SpecialFolderSource.InboxDesignation, source);
        Assert.Equal(pst.EntryIdOfSpecial(SpecialFolders.OlFolderJunk), pst.EntryIdOf(junk!));
        Assert.DoesNotContain(SpecialFolders.OlFolderJunk, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void Resolve_OnExchange_IsOneCallToOutlook()
    {
        FakeStore mailbox = FakeStore.ExchangeMailbox();

        foreach (int folderId in new[] { 6, 5, 3, 23 })
        {
            Assert.Equal(
                OutlookComSession.DefaultFolderResolution.Resolved,
                SpecialFolders.Resolve(mailbox, folderId, out _, out SpecialFolderSource source));
            Assert.Equal(SpecialFolderSource.DefaultFolderCall, source);
        }

        Assert.Equal(new[] { 6, 5, 3, 23 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.PropertyReads);
    }

    [Fact]
    public void Resolve_AnUnreadableStoreType_TakesTheBranchThatNeverCreates()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.ExchangeStoreTypeValue = null;

        Assert.False(SpecialFolders.IsExchangeStore(null));
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Absent,
            SpecialFolders.Resolve(pst, SpecialFolders.OlFolderJunk, out _, out _));
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void Resolve_AFolderNothingDocumentsTheLocationOf_IsUnreadable_NotAsked()
    {
        // Of the Calendar (9) this resolver knows no designation. Only the call that makes it could tell whether it is there, so
        // the call is not made.
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Unreadable,
            SpecialFolders.Resolve(pst, 9, out _, out _));
        Assert.Empty(pst.GetDefaultFolderCalls);
    }

    // ------------------------------------------------------------------ the documented layouts

    [Fact]
    public void TheValidFolderMaskBits_AreMapiDefsValues()
    {
        // Microsoft's MAPIDefS.h: FOLDER_IPM_INBOX_VALID 0x02, OUTBOX 0x04, WASTEBASKET 0x08, SENTMAIL 0x10. A wrong bit reads
        // "absent" for a folder that is there.
        Assert.Equal(0x02, SpecialFolders.ValidFolderBit(SpecialFolders.OlFolderInbox));
        Assert.Equal(0x04, SpecialFolders.ValidFolderBit(SpecialFolders.OlFolderOutbox));
        Assert.Equal(0x08, SpecialFolders.ValidFolderBit(SpecialFolders.OlFolderDeletedItems));
        Assert.Equal(0x10, SpecialFolders.ValidFolderBit(SpecialFolders.OlFolderSentMail));
        Assert.Null(SpecialFolders.ValidFolderBit(SpecialFolders.OlFolderJunk));
    }

    [Fact]
    public void TheAdditionalRenIndexes_AreTheMsOxosfldTable()
    {
        // MS-OXOSFLD 2.2.4: 0 Conflicts, 1 Sync Issues, 2 Local Failures, 3 Server Failures,
        // 4 Junk E-mail; OlDefaultFolders 19, 20, 21, 22, 23.
        Assert.Equal(0, SpecialFolders.AdditionalRenIndex(19));
        Assert.Equal(1, SpecialFolders.AdditionalRenIndex(20));
        Assert.Equal(2, SpecialFolders.AdditionalRenIndex(21));
        Assert.Equal(3, SpecialFolders.AdditionalRenIndex(22));
        Assert.Equal(4, SpecialFolders.AdditionalRenIndex(23));
        Assert.Null(SpecialFolders.AdditionalRenIndex(ArchiveFolderResolution.OlFolderArchive));
    }

    [Fact]
    public void ThePropertyTags_AreTheDocumentedOnes()
    {
        // MS-OXPROPS: PidTagIpmArchiveEntryId 0x35FF PtypBinary (2.752), PidTagIpmDraftsEntryId
        // 0x36D7 PtypBinary (2.754), PidTagAdditionalRenEntryIds 0x36D8 PtypMultipleBinary
        // (2.509); MAPITags.h: PR_VALID_FOLDER_MASK 0x35DF PT_LONG.
        Assert.Equal("http://schemas.microsoft.com/mapi/proptag/0x35FF0102", ArchiveFolderResolution.ArchiveEntryIdPropertySchema);
        Assert.Equal("http://schemas.microsoft.com/mapi/proptag/0x36D70102", SpecialFolders.DraftsEntryIdSchema);
        Assert.Equal("http://schemas.microsoft.com/mapi/proptag/0x36D81102", SpecialFolders.AdditionalRenEntryIdsSchema);
        Assert.Equal("http://schemas.microsoft.com/mapi/proptag/0x35DF0003", SpecialFolders.ValidFolderMaskSchema);
        Assert.Equal(SpecialFolders.DraftsEntryIdSchema, SpecialFolders.DesignationSchema(SpecialFolders.OlFolderDrafts));
        Assert.Equal(ArchiveFolderResolution.ArchiveEntryIdPropertySchema, SpecialFolders.DesignationSchema(39));
        Assert.Equal(SpecialFolders.AdditionalRenEntryIdsSchema, SpecialFolders.DesignationSchema(23));
    }

    [Fact]
    public void JunkIsReadAtIndexFour()
    {
        // As an Inbox in Outlook has it: five slots, and a trailer of 4 bytes that is no EntryID.
        object[] measured =
        {
            Bytes(0x10), Bytes(0x11), Bytes(0x12), Bytes(0x13), Bytes(0x14), new byte[] { 1, 2, 3, 4 },
        };

        DesignatedEntryId junk = SpecialFolders.ReadEntryIdAt(measured, 4);

        Assert.Equal(DesignatedEntryIdKind.EntryId, junk.Kind);
        Assert.Equal(Convert.ToHexString(Bytes(0x14)), junk.Hex);

        // The first slot with an id in it, which the archive lookup takes, would be Conflicts.
        Assert.NotEqual(junk.Hex, ArchiveFolderResolution.TryReadEntryIdHex(measured));
    }

    [Fact]
    public void AnEmptySlot_OrAnArrayTooShort_DesignatesNothing()
    {
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadEntryIdAt(new object[] { Bytes(1), Bytes(2) }, 4).Kind);
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadEntryIdAt(new object[] { Bytes(1), Bytes(2), Bytes(3), Bytes(4), Array.Empty<byte>() }, 4).Kind);
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadEntryIdAt(new object?[] { null, null, null, null, null }, 4).Kind);
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadEntryIdAt(null, 4).Kind);
    }

    [Fact]
    public void AValueOfTheWrongShape_IsUnrecognised_NotAbsent()
    {
        // By position a byte array would give a byte; a string is not this property.
        Assert.Equal(DesignatedEntryIdKind.Unrecognised, SpecialFolders.ReadEntryIdAt(Bytes(7), 4).Kind);
        Assert.Equal(DesignatedEntryIdKind.Unrecognised, SpecialFolders.ReadEntryIdAt("00112233", 0).Kind);
        Assert.Equal(DesignatedEntryIdKind.Unrecognised, SpecialFolders.ReadEntryIdAt(new object[] { "x", "y", "z", "w", 42 }, 4).Kind);
        Assert.Equal(DesignatedEntryIdKind.Unrecognised, SpecialFolders.ReadEntryId(42).Kind);
        Assert.Equal(DesignatedEntryIdKind.Unrecognised, SpecialFolders.ReadEntryId("not hex").Kind);
    }

    [Fact]
    public void ASingleBinaryDesignation_IsRead()
    {
        Assert.Equal(Convert.ToHexString(Bytes(9)), SpecialFolders.ReadEntryId(Bytes(9)).Hex);
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadEntryId(new byte[] { 1, 2 }).Kind);
        Assert.Equal(DesignatedEntryIdKind.None, SpecialFolders.ReadEntryId(null).Kind);
    }

    [Fact]
    public void TheMaskReadsAsAnInteger_AndOnlyAsOne()
    {
        Assert.True(SpecialFolders.TryReadMask(0xFF, out int bits));
        Assert.Equal(0xFF, bits);
        Assert.True(SpecialFolders.TryReadMask((short)0x1E, out bits));
        Assert.Equal(0x1E, bits);
        Assert.False(SpecialFolders.TryReadMask("255", out _));
        Assert.False(SpecialFolders.TryReadMask(null, out _));
    }

    [Fact]
    public void OnlyMapiNotFound_ReadsAsNotThere()
    {
        Assert.True(SpecialFolders.IsMapiNotFound(new COMException("The property is unknown or cannot be found.", SpecialFolders.MapiENotFound)));
        Assert.False(SpecialFolders.IsMapiNotFound(new COMException("RPC server unavailable", unchecked((int)0x800706BA))));
        Assert.False(SpecialFolders.IsMapiNotFound(new InvalidCastException()));
        Assert.False(SpecialFolders.IsMapiNotFound(null));
    }

    [Fact]
    public void OnlyANonExchangeStore_TakesTheProvingBranch()
    {
        Assert.True(SpecialFolders.IsExchangeStore(0)); // olPrimaryExchangeMailbox
        Assert.True(SpecialFolders.IsExchangeStore(1)); // olExchangeMailbox (delegate)
        Assert.True(SpecialFolders.IsExchangeStore(2)); // olExchangePublicFolder
        Assert.True(SpecialFolders.IsExchangeStore(4)); // olAdditionalExchangeMailbox
        Assert.False(SpecialFolders.IsExchangeStore(3)); // olNotExchange
    }

    private static byte[] Bytes(byte seed)
    {
        byte[] bytes = new byte[24];
        for (int i = 0; i < bytes.Length; i++)
        {
            bytes[i] = (byte)(seed + i);
        }

        return bytes;
    }
}
