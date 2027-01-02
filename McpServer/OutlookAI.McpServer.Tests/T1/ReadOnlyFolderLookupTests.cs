// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;

using Xunit;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A lookup that only reads never makes a folder. Outlook's <c>Store.GetDefaultFolder</c> makes the folder it is asked for when
/// the store does not have it: in a data file of Outlook LTSC 2024 (16.0.17932) it made Archive (39) and Junk Email (23). Only
/// the move to the archive may make one, and it says so.
/// <para>
/// <see cref="FakeStore"/> is a store that does the same for every kind of folder, and records every call. The resolver
/// (<see cref="SpecialFolders"/>), the archive lookup (<see cref="ArchiveFolderResolution"/>) and the guards
/// (<see cref="SpecialFolderGuards"/>) run against it as they are shipped; the part that talks to Outlook
/// (<see cref="ComSpecialFolderStore"/>) is the live tests' to prove.
/// <see cref="EveryCreatingLookupInTheProduct_IsOnTheReviewedList"/> reads the product's source for any other call that can
/// make a folder.
/// </para>
/// </summary>
public sealed class ReadOnlyFolderLookupTests
{
    private const string TierStore = "tier@vm.invalid";

    private const string ItemId = "01AA02BB03CC04DD05EE06FF07AA08BB09CC10DD11EE12FF13AA14BB15CC16DD17EE18FF19AA20BB"
        + "21CC22DD23EE24FF25AA26BB27CC28DD29EE30FF31AA32BB33CC34DD35EE36FF37AA38BB39CC40DD";

    private const string SecondItemId = "02AA02BB03CC04DD05EE06FF07AA08BB09CC10DD11EE12FF13AA14BB15CC16DD17EE18FF19AA20BB"
        + "21CC22DD23EE24FF25AA26BB27CC28DD29EE30FF31AA32BB33CC34DD35EE36FF37AA38BB39CC40DD";

    // ------------------------------------------------------------------ the controls: the fake makes folders, and that is seen

    [Fact]
    public void Control_ThePreFixLookup_OnTheMeasuredPst_CreatesExactlyWhatTheGuestSaw()
    {
        // 14 folders, no Archive and no Junk Email; after one plain lookup of the Archive both are there. If the fake did not
        // do that, "created nothing" below would prove nothing.
        FakeStore pst = FakeStore.MeasuredTierPst();
        Assert.Equal(14, pst.FolderCount);

        (string? error, string? entryId, string? via) = PreFixReadOnlyResolution(pst);

        Assert.Null(error);
        Assert.Equal(pst.EntryIdOfSpecial(ArchiveFolderResolution.OlFolderArchive), entryId);
        Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, via);
        Assert.Equal(new[] { ArchiveFolderResolution.OlFolderArchive, SpecialFolders.OlFolderJunk }, pst.Created);
        Assert.Equal(16, pst.FolderCount);
    }

    [Fact]
    public void Control_TheNoCreationAssertion_FailsWhenAReadOnlyPathIsPointedBackAtGetDefaultFolder()
    {
        // The assertion of the read-only tests, run against a lookup that asks GetDefaultFolder: it has to fail.
        FakeStore pst = FakeStore.MeasuredTierPst();
        _ = PreFixReadOnlyResolution(pst);

        Assert.ThrowsAny<XunitException>(() => AssertCreatedNothing(pst));

        // And against one single call for Junk Email, which is what the check of new mail would ask.
        FakeStore sweepTarget = FakeStore.MeasuredTierPst();
        _ = sweepTarget.GetDefaultFolder(SpecialFolders.OlFolderJunk);
        Assert.ThrowsAny<XunitException>(() => AssertCreatedNothing(sweepTarget));
    }

    // ------------------------------------------------------------------ read-only archive resolution

    [Fact]
    public void ReadOnlyArchive_OnThePstWithoutOne_AnswersNoDesignatedArchiveFolder_AndCreatesNothing()
    {
        FakeStore pst = FakeStore.MeasuredTierPst();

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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
    public void ReadOnlyArchive_OnTheExchangeShape_IsExactlyWhatItWasBefore()
    {
        // An Exchange mailbox has its default folders, so there the plain lookup is the right one: the same folder, found the
        // same way by the same calls, and no property is read.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        FakeStore twin = FakeStore.ExchangeMailbox();

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(mailbox, FakeStore.StoreId);
        (string? preError, string? preEntryId, string? preVia) = PreFixReadOnlyResolution(twin);

        Assert.Null(answer.Error);
        Assert.Null(preError);
        Assert.Equal(preEntryId, answer.EntryId);
        Assert.Equal(preVia, answer.Via);
        Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, answer.Via);
        Assert.Equal(twin.GetDefaultFolderCalls, mailbox.GetDefaultFolderCalls);
        Assert.Equal(new[] { 39, 3, 4, 5, 6, 16, 23 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.PropertyReads);
        Assert.Equal(0, mailbox.RootListings);
        AssertCreatedNothing(mailbox);
    }

    [Fact]
    public void ReadOnlyArchive_OnExchange_KeepsTheD39StorePropertyFallback()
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
    public void ArchiveOnExchange_WhoseLookupFails_AnswersWhatItAlwaysDid_AndNeverListsTheRoot(int exchangeStoreType)
    {
        // When Outlook does not hand over the Archive folder of an Exchange mailbox and the store designates none, the answer is
        // that it has no designated Archive folder: set one up and try again. That holds for the read-only lookup and for the
        // move. "Could not be read without asking Outlook to create one" is for other stores; on Exchange nothing would be made.
        FakeStore readOnlyStore = FakeStore.ExchangeMailbox();
        FakeStore moveStore = FakeStore.ExchangeMailbox();
        FakeStore twin = FakeStore.ExchangeMailbox();
        foreach (FakeStore store in new[] { readOnlyStore, moveStore, twin })
        {
            store.ExchangeStoreTypeValue = exchangeStoreType;
            store.DefaultFolderCallFails.Add(ArchiveFolderResolution.OlFolderArchive);
        }

        ArchiveFolderAnswer readOnly = ArchiveFolderResolution.ResolveReadOnly(readOnlyStore, FakeStore.StoreId);
        ArchiveFolderAnswer forMove = ArchiveFolderResolution.ResolveForMove(moveStore, FakeStore.StoreId);
        (string? preError, _, _) = PreFixReadOnlyResolution(twin);

        Assert.Equal(ArchiveFolderResolution.NoDesignatedArchiveFolder, preError);
        Assert.Equal(preError, readOnly.Error);
        Assert.Equal(preError, forMove.Error);
        Assert.False(forMove.Created);
        AssertCreatedNothing(readOnlyStore);
        AssertCreatedNothing(moveStore);
        Assert.Equal(0, moveStore.RootListings);
    }

    [Fact]
    public void ReadOnlyArchive_WhoseDesignationCannotBeRead_SaysSo_AndCreatesNothing()
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
        pst.AddSpecial(ArchiveFolderResolution.OlFolderArchive, "Archive");
        pst.InboxDesignationRead = PropertyReadStatus.Failed;

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveReadOnly(pst, FakeStore.StoreId);

        Assert.Equal(ArchiveFolderResolution.ArchiveDesignationUnreadable, answer.Error);
        AssertCreatedNothing(pst);
        Assert.DoesNotContain(ArchiveFolderResolution.OlFolderArchive, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void ReadOnlyArchive_ThatDesignatesACoreDefault_IsRefused_AndCreatesNothing()
    {
        // An Archive that is the Sent Items folder in truth is refused, and that check makes no folder either.
        FakeStore pst = FakeStore.MeasuredTierPst();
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
    private const string MeasuredInboxPersistData =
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
        byte[] blob = Convert.FromHexString(MeasuredInboxPersistData);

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
        byte[] blob = Convert.FromHexString(MeasuredInboxPersistData);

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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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

    // ------------------------------------------------------------------ the move path: may create, must say so

    [Fact]
    public void MoveArchive_OnThePstWithoutOne_CreatesTheArchiveOnly_AndReportsIt()
    {
        FakeStore pst = FakeStore.MeasuredTierPst();

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        Assert.Null(answer.Error);
        Assert.True(answer.Created);
        Assert.Equal("\\\\" + TierStore + "\\Archive", answer.FolderPath);
        Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, answer.Via);

        // One call that makes a folder, and the folder the mail is to go into: the verification does not make Junk Email too.
        Assert.Equal(1, pst.GetDefaultFolderCalls.Count(id => id == ArchiveFolderResolution.OlFolderArchive));
        Assert.Equal(new[] { ArchiveFolderResolution.OlFolderArchive }, pst.Created);
        Assert.Equal(15, pst.FolderCount);
    }

    [Fact]
    public void MoveArchive_OnAPstThatAlreadyHasOne_ResolvesItAsBefore_AndReportsNothingCreated()
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
        pst.AddSpecial(ArchiveFolderResolution.OlFolderArchive, "Archive");

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        Assert.Null(answer.Error);
        Assert.False(answer.Created);
        Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, answer.Via);
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void MoveArchive_WhoseCreatedFolderIsRefusedByVerification_StillReportsTheCreation()
    {
        // A folder that was made and then refused is still there, and this server cannot delete folders.
        FakeStore pst = FakeStore.MeasuredTierPst();
        pst.CreatedArchiveItemType = 1; // a non-mail folder: the verification refuses it

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        Assert.Equal("ArchiveFolderVerificationFailed:itemType", answer.Error);
        Assert.True(answer.Created);
        Assert.Equal("\\\\" + TierStore + "\\Archive", answer.FolderPath);
    }

    [Fact]
    public void MoveArchive_OnExchange_IsTheReadOnlyResolution_AndNeverListsTheRoot()
    {
        FakeStore mailbox = FakeStore.ExchangeMailbox();

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(mailbox, FakeStore.StoreId);

        Assert.Null(answer.Error);
        Assert.False(answer.Created);
        Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, answer.Via);
        Assert.Equal(new[] { 39, 3, 4, 5, 6, 16, 23 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.RootListings);
    }

    [Fact]
    public void MoveArchive_ThatCannotListTheRootFirst_DoesNotAskAtAll()
    {
        // Without the list from before nobody could tell that a folder was made, so nothing is asked for.
        FakeStore pst = FakeStore.MeasuredTierPst();
        pst.RootListingFails = true;

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        Assert.Equal(ArchiveFolderResolution.ArchiveFolderStateUnreadable, answer.Error);
        Assert.Empty(pst.GetDefaultFolderCalls);
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void MoveArchive_WhenOutlookReturnsNothing_ClaimsNothingCreatedOnlyIfTheRootProvesIt()
    {
        FakeStore unchanged = FakeStore.MeasuredTierPst();
        unchanged.ArchiveCallAnswersNull = true;
        Assert.Equal(
            ArchiveFolderResolution.NoDesignatedArchiveFolder,
            ArchiveFolderResolution.ResolveForMove(unchanged, FakeStore.StoreId).Error);

        FakeStore changed = FakeStore.MeasuredTierPst();
        changed.ArchiveCallAnswersNull = true;
        changed.ArchiveCallAddsUnreturnedRootFolder = true;
        Assert.Equal(
            ArchiveFolderResolution.ArchiveFolderCreationUnverified,
            ArchiveFolderResolution.ResolveForMove(changed, FakeStore.StoreId).Error);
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
        FakeStore pst = FakeStore.MeasuredTierPst();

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
        FakeStore pst = FakeStore.MeasuredTierPst();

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
        FakeStore store = exchange ? FakeStore.ExchangeMailbox() : FakeStore.MeasuredTierPst();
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
        FakeStore store = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
        pst.DesignateOnInbox(SpecialFolders.OlFolderJunk, "00000000DEADBEEFDEADBEEFDEADBEEFDEADBEEF01020304");

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Absent,
            SpecialFolders.Resolve(pst, SpecialFolders.OlFolderJunk, out _, out _));
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void Resolve_ADesignatedJunkFolder_IsFoundThroughTheInbox_NotThroughGetDefaultFolder()
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
        pst.AddSpecial(SpecialFolders.OlFolderJunk, "Junk Email");

        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Resolved,
            SpecialFolders.Resolve(pst, SpecialFolders.OlFolderJunk, out object? junk, out SpecialFolderSource source));

        Assert.Equal(SpecialFolderSource.InboxDesignation, source);
        Assert.Equal(pst.EntryIdOfSpecial(SpecialFolders.OlFolderJunk), pst.EntryIdOf(junk!));
        Assert.DoesNotContain(SpecialFolders.OlFolderJunk, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void Resolve_OnExchange_IsTheCallItAlwaysWas()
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();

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
    public void JunkIsReadAtIndexFour_OfTheShapeTheLiveProbeRecorded()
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
    public void ASingleBinaryDesignation_ReadsAsItAlwaysDid()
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

    // ------------------------------------------------------------------ the contract and the tool

    [Fact]
    public void TheReadOnlyResolution_StaysRetryable_AndTheCreatingOneDoesNot()
    {
        Assert.True(ComSessionOperations.IsRetryable(nameof(IOutlookSession.TryResolveArchiveFolder)));
        Assert.False(ComSessionOperations.IsRetryable(nameof(IOutlookSession.TryResolveOrCreateArchiveFolder)));
        Assert.Contains(nameof(IOutlookSession.TryResolveOrCreateArchiveFolder), ComSessionOperations.MutatingOperations);
    }

    [Fact]
    public void ArchiveMail_UsesTheCreatingResolution_AndReportsAFolderItMadeEvenWhenNothingMoved()
    {
        ArchiveSession session = new ArchiveSession { CreatedFolderPath = "Archive", MoveRefusal = "TargetFolderNotFound" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        ArchiveMailOutcome outcome = service.ArchiveMail(new[] { ItemId });

        Assert.Equal(0, outcome.Archived);
        Assert.Equal(new[] { TierStore + "/Archive" }, outcome.CreatedFolders);
        Assert.Contains(nameof(IOutlookSession.TryResolveOrCreateArchiveFolder), session.Calls);
        Assert.DoesNotContain(nameof(IOutlookSession.TryResolveArchiveFolder), session.Calls);
    }

    [Fact]
    public void AnArchiveFolderThatArchiveMailMakes_HasItsLineInTheAuditLog_AndNoMailMovesWithoutIt()
    {
        // The first is made and used; the second is made and is then not the folder it should be. Each has one line, for two
        // mails.
        foreach (string? refused in new string?[] { null, "ArchiveFolderVerificationFailed:itemType" })
        {
            string made = "Archive " + Guid.NewGuid().ToString("N");
            using MailService service = new MailService(new DirectGateway(
                new ArchiveSession { CreatedFolderPath = made, ResolveError = refused, MoveRefusal = "TargetFolderNotFound" }.AsSession));
            _ = service.ArchiveMail(new[] { ItemId, SecondItemId });

            string line = Assert.Single(AuditLines.Of(made));
            Assert.Contains(" op=create_folder store=\"" + TierStore + "\"", line, StringComparison.Ordinal);
            Assert.Equal(refused == null, line.Contains("folderEntryId=\"folder-archive\"", StringComparison.Ordinal));
        }

        ArchiveSession session = new ArchiveSession { CreatedFolderPath = "Archive" };
        using MailService unaudited = new MailService(new DirectGateway(session.AsSession));
        using (AuditLines.Lock())
        {
            ArchiveMailOutcome outcome = unaudited.ArchiveMail(new[] { ItemId, SecondItemId });

            Assert.All(outcome.Items, item => Assert.Equal((false, MutationOutcome.Unchanged), (item.Ok, item.Outcome)));
            Assert.Contains("CREATED before this failed", outcome.Items[0].Error!, StringComparison.Ordinal);
            Assert.StartsWith("Not attempted", outcome.Items[1].Error, StringComparison.Ordinal);
            Assert.DoesNotContain(nameof(IOutlookSession.TryMoveItemToFolderId), session.Calls);
        }
    }

    [Fact]
    public void ArchiveMail_RefusedAfterCreating_NamesTheFolderInTheItemError_AndTheOutcome()
    {
        ArchiveSession session = new ArchiveSession
        {
            CreatedFolderPath = "Archive",
            ResolveError = "ArchiveFolderVerificationFailed:itemType",
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        ArchiveMailOutcome outcome = service.ArchiveMail(new[] { ItemId });

        MoveItemView item = Assert.Single(outcome.Items);
        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
        Assert.Contains("CREATED before this failed", item.Error!, StringComparison.Ordinal);
        Assert.Contains("Archive", item.Error!, StringComparison.Ordinal);
        Assert.Equal(new[] { TierStore + "/Archive" }, outcome.CreatedFolders);
        Assert.Null(outcome.ArchiveFolders);
    }

    [Fact]
    public void ArchiveMail_ThatCreatedNothing_ReportsNoCreatedFolders()
    {
        ArchiveSession session = new ArchiveSession { MoveRefusal = "TargetFolderNotFound" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        ArchiveMailOutcome outcome = service.ArchiveMail(new[] { ItemId });

        Assert.Null(outcome.CreatedFolders);
    }

    [Fact]
    public void ArchiveMail_ResolvesEachStoreOnce_SoACreationIsReportedOnce()
    {
        ArchiveSession session = new ArchiveSession { CreatedFolderPath = "Archive", MoveRefusal = "TargetFolderNotFound" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        ArchiveMailOutcome outcome = service.ArchiveMail(new[] { ItemId, SecondItemId });

        Assert.Equal(1, session.Calls.Count(c => c == nameof(IOutlookSession.TryResolveOrCreateArchiveFolder)));
        Assert.Equal(new[] { TierStore + "/Archive" }, outcome.CreatedFolders);
    }

    [Theory]
    [InlineData(ArchiveFolderResolution.NoDesignatedArchiveFolder, "Nothing was created")]
    [InlineData(ArchiveFolderResolution.ArchiveFolderStateUnreadable, "Nothing was moved or created")]
    [InlineData(ArchiveFolderResolution.ArchiveDesignationUnreadable, "Nothing was moved or created")]
    [InlineData(ArchiveFolderResolution.ArchiveFolderCreationUnverified, "may have CREATED")]
    public void EveryArchiveRefusal_SaysWhatItCanProveAboutCreation(string token, string claim)
    {
        string text = MailService.DescribeArchiveResolutionFailure("Store X", token);

        Assert.Contains("Store X", text, StringComparison.Ordinal);
        Assert.Contains(claim, text, StringComparison.Ordinal);
    }

    [Fact]
    public void TheUnverifiedCreation_NeverClaimsNothingWasCreated()
    {
        string text = MailService.DescribeArchiveResolutionFailure("Store X", ArchiveFolderResolution.ArchiveFolderCreationUnverified);

        Assert.DoesNotContain("Nothing was created", text, StringComparison.Ordinal);
        Assert.Contains("Nothing was moved", text, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the guards of the write tools
    //
    // move_mail's "not the Outbox, not Deleted Items or under it" and update_draft's and discard_draft's "in the Drafts folder"
    // only compare folders, so they never need one to be there.

    [Fact]
    public void Control_TheOldGuards_OnStoresLackingTheirFolders_CreateThem_AndTheAssertionSeesIt()
    {
        // The fake makes every folder it is asked for and does not have. Guards that ask GetDefaultFolder make some here, and
        // the assertion the tests below rest on sees it.
        FakeStore bare = FakeStore.WithoutSpecialFolders();
        FakeFolder target = bare.AddPlain("Projects");
        _ = PreFixMoveGuard(bare, target.EntryId, Chain(target.EntryId));
        Assert.Equal(new[] { SpecialFolders.OlFolderDeletedItems, SpecialFolders.OlFolderOutbox }, bare.Created);
        Assert.ThrowsAny<XunitException>(() => AssertCreatedNothing(bare));

        FakeStore dataFile = FakeStore.NonDeliveryPst();
        FakeFolder folder = dataFile.AddPlain("Projects");
        _ = PreFixDraftsGate(dataFile, Chain(folder.EntryId));
        Assert.Equal(new[] { SpecialFolders.OlFolderDrafts }, dataFile.Created);
        Assert.ThrowsAny<XunitException>(() => AssertCreatedNothing(dataFile));
    }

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
        FakeStore pst = FakeStore.MeasuredTierPst();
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

    [Theory]
    [InlineData(PropertyReadStatus.Failed)]
    [InlineData(PropertyReadStatus.NotFound)]
    public void MoveGuard_FailsClosed_WhenTheStoreWillNotSayWhichFoldersItHas(PropertyReadStatus mask)
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();

        Assert.Equal(SpecialFolderGuards.TargetGuardUnreadable, SpecialFolderGuards.MoveTargetRefusal(pst, targetEntryId, Chain()));
    }

    [Fact]
    public void MoveGuard_OnTheExchangeShape_AsksExactlyWhatTheOldGuardAsked_AndAnswersTheSame()
    {
        // An Exchange mailbox has both folders, so there the guard asks for them outright: the calls in this order, no property
        // read, and the right answer for every kind of target.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        FakeStore twin = FakeStore.ExchangeMailbox();
        string outbox = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderOutbox)!;
        string deleted = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        string underDeleted = mailbox.AddPlain("Old").EntryId;
        string plain = mailbox.AddPlain("Projects").EntryId;
        Assert.Equal(underDeleted, twin.AddPlain("Old").EntryId);
        Assert.Equal(plain, twin.AddPlain("Projects").EntryId);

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
            Assert.Equal(expected, PreFixMoveGuard(twin, target, Chain(chain)));
        }

        Assert.Equal(twin.GetDefaultFolderCalls, mailbox.GetDefaultFolderCalls);
        Assert.Equal(new[] { 3, 4, 3, 4, 3, 4, 3, 4 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.PropertyReads);
        AssertCreatedNothing(mailbox);
    }

    [Fact]
    public void MoveGuard_OnExchange_ALookupThatFails_NowRefuses_WhereTheOldGuardLetTheMoveThrough()
    {
        // A failed lookup of Deleted Items must not read as "there is none", or a move into Deleted Items would go ahead.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        FakeStore twin = FakeStore.ExchangeMailbox();
        mailbox.DefaultFolderCallFails.Add(SpecialFolders.OlFolderDeletedItems);
        twin.DefaultFolderCallFails.Add(SpecialFolders.OlFolderDeletedItems);
        string deleted = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;

        Assert.Null(PreFixMoveGuard(twin, deleted, Chain(deleted)));
        Assert.Equal(SpecialFolderGuards.TargetGuardUnreadable, SpecialFolderGuards.MoveTargetRefusal(mailbox, deleted, Chain(deleted)));
        Assert.Equal(twin.GetDefaultFolderCalls, mailbox.GetDefaultFolderCalls);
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
        pst.InboxDesignationRead = PropertyReadStatus.NotFound;
        string drafts = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;

        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, SpecialFolderGuards.DraftsFolderRefusal(pst, Chain(drafts)));
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void DraftsGate_OnTheExchangeShape_AsksExactlyWhatTheOldGateAsked_AndAnswersTheSame()
    {
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        FakeStore twin = FakeStore.ExchangeMailbox();
        string drafts = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;
        string inbox = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderInbox)!;

        Assert.Null(SpecialFolderGuards.DraftsFolderRefusal(mailbox, Chain(drafts)));
        Assert.Null(PreFixDraftsGate(twin, Chain(drafts)));
        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, SpecialFolderGuards.DraftsFolderRefusal(mailbox, Chain(inbox)));
        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, PreFixDraftsGate(twin, Chain(inbox)));

        Assert.Equal(twin.GetDefaultFolderCalls, mailbox.GetDefaultFolderCalls);
        Assert.Equal(new[] { 16, 16 }, mailbox.GetDefaultFolderCalls);
        Assert.Equal(0, mailbox.PropertyReads);
        AssertCreatedNothing(mailbox);
    }

    [Fact]
    public void DraftsGate_OnExchange_ALookupThatFails_IsStillRefused_NowWithTheTrueReason()
    {
        // "Not in Drafts" would claim something that was not checked: the reason says that the check could not be made.
        FakeStore mailbox = FakeStore.ExchangeMailbox();
        FakeStore twin = FakeStore.ExchangeMailbox();
        mailbox.DefaultFolderCallFails.Add(SpecialFolders.OlFolderDrafts);
        twin.DefaultFolderCallFails.Add(SpecialFolders.OlFolderDrafts);
        string drafts = mailbox.EntryIdOfSpecial(SpecialFolders.OlFolderDrafts)!;

        Assert.Equal(SpecialFolderGuards.NotInDraftsFolder, PreFixDraftsGate(twin, Chain(drafts)));
        Assert.Equal(SpecialFolderGuards.DraftsFolderUnreadable, SpecialFolderGuards.DraftsFolderRefusal(mailbox, Chain(drafts)));
    }

    [Fact]
    public void ADraftInDeletedItemsOrBelowIt_IsKnownForSend_WithoutCreatingAnything()
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
        string deleted = pst.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!;
        pst.EntryIdUnreadable.Add(deleted);
        Assert.False(SpecialFolderGuards.IsInDeletedItems(pst, Chain(deleted)));

        FakeStore mask = FakeStore.MeasuredTierPst();
        mask.MaskRead = PropertyReadStatus.Failed;
        Assert.False(SpecialFolderGuards.IsInDeletedItems(mask, Chain(mask.EntryIdOfSpecial(SpecialFolders.OlFolderDeletedItems)!)));
        AssertCreatedNothing(mask);
    }

    [Theory]
    [InlineData(SpecialFolderGuards.TargetIsOutbox)]
    [InlineData(SpecialFolderGuards.TargetIsDeletedItems)]
    [InlineData(SpecialFolderGuards.TargetGuardUnreadable)]
    [InlineData(SpecialFolderGuards.TargetPathUnreadable)]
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

    /// <summary>What can go wrong on the way up from a folder two levels under another one.</summary>
    public enum Broken
    {
        /// <summary>The folder above gives no parent.</summary>
        Parent,

        /// <summary>The folder above gives no EntryID.</summary>
        EntryId,

        /// <summary>The store's top folder is not known, so nothing says that the walk came to the end.</summary>
        Top,
    }

    [Fact]
    public void TheWalkUp_FindsTheFolderAtEveryLevel_AndSaysNoOnlyAtTheTopOfTheStore()
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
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
    [InlineData(Broken.Parent)]
    [InlineData(Broken.EntryId)]
    [InlineData(Broken.Top)]
    public void TheWalkUp_DoesNotKnow_WhereAFolderOnTheWayDoesNotRead(Broken what)
    {
        // "No" here would let a move go into a folder under Deleted Items.
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        FakeStore pst = FakeStore.MeasuredTierPst();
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
    [InlineData(Broken.Parent)]
    [InlineData(Broken.EntryId)]
    [InlineData(Broken.Top)]
    public void MoveGuard_RefusesATargetWhosePlaceIsNotKnown_WithAReasonOfItsOwn(Broken what)
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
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
        bare.Break(Broken.Parent, there);
        Assert.Null(SpecialFolderGuards.MoveTargetRefusal(bare, there.EntryId, Walk(bare, there)));
    }

    [Theory]
    [InlineData(Broken.Parent)]
    [InlineData(Broken.EntryId)]
    [InlineData(Broken.Top)]
    public void DraftsGate_RefusesAnItemWhosePlaceIsNotKnown_WithAReasonOfItsOwn(Broken what)
    {
        FakeStore pst = FakeStore.MeasuredTierPst();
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

    /// <summary>
    /// A guard for move_mail that asks <c>GetDefaultFolder</c> for both folders and reads a failed lookup as "no such folder":
    /// what the real one may not do.
    /// </summary>
    private static string? PreFixMoveGuard(FakeStore store, string targetEntryId, Func<string, bool?> targetIsOrIsUnder)
    {
        string? deletedItemsEntryId = PreFixEntryId(store, SpecialFolders.OlFolderDeletedItems);
        string? outboxEntryId = PreFixEntryId(store, SpecialFolders.OlFolderOutbox);
        if (outboxEntryId != null && string.Equals(targetEntryId, outboxEntryId, StringComparison.OrdinalIgnoreCase))
        {
            return SpecialFolderGuards.TargetIsOutbox;
        }

        return deletedItemsEntryId != null && targetIsOrIsUnder(deletedItemsEntryId) == true
            ? SpecialFolderGuards.TargetIsDeletedItems
            : null;
    }

    /// <summary>A Drafts gate that asks <c>GetDefaultFolder(16)</c> and reads a failed lookup as "not in Drafts".</summary>
    private static string? PreFixDraftsGate(FakeStore store, Func<string, bool?> itemFolderIsOrIsUnder)
    {
        string? draftsEntryId = PreFixEntryId(store, SpecialFolders.OlFolderDrafts);
        return draftsEntryId != null && itemFolderIsOrIsUnder(draftsEntryId) == true ? null : SpecialFolderGuards.NotInDraftsFolder;
    }

    private static string? PreFixEntryId(FakeStore store, int folderId)
    {
        try
        {
            object? folder = store.GetDefaultFolder(folderId);
            return folder == null ? null : store.EntryIdOf(folder);
        }
        catch (COMException)
        {
            return null;
        }
    }

    [Fact]
    public void TheDiscard_SaysTheDraftWasNotDeleted_OnlyAboveTheDelete()
    {
        // Q96 question 4 (b). The marker that lets a failure say "the draft was NOT deleted" must
        // flip IMMEDIATELY before Delete() - the one call that moves the draft - and nothing above
        // it may delete, move, save or send anything. Moving the delete above it, or anything
        // between them, would turn the sentence into a false claim; so the order is pinned.
        string body = CodeOnly(MemberBody("McpServer/OutlookAI.Core/Com/OutlookComSession", "TryDiscardDraft"));
        const string Flip = "deleteStarted = true;";

        int declared = body.IndexOf("bool deleteStarted = false;", StringComparison.Ordinal);
        int flipped = body.IndexOf(Flip, StringComparison.Ordinal);
        int delete = body.IndexOf(".Delete();", StringComparison.Ordinal);

        Assert.True(declared >= 0, "TryDiscardDraft must declare the marker");
        Assert.True(flipped > declared && flipped < delete, "TryDiscardDraft must flip the marker before the delete");
        Assert.Equal(1, CountOccurrences(body, Flip));
        Assert.Equal(1, CountOccurrences(body, ".Delete();"));
        Assert.Equal("((dynamic)toDelete)", body.Substring(flipped + Flip.Length, delete - flipped - Flip.Length).Trim());
        Assert.EndsWith("object toDelete = inWindow ?? item!;", body[..flipped].TrimEnd(), StringComparison.Ordinal);

        string aboveTheMarker = body.Substring(0, flipped);
        foreach (string mutating in new[] { ".Delete(", ".Move(", ".Save()", ".Send(", "PermanentlyDelete" })
        {
            Assert.DoesNotContain(mutating, aboveTheMarker, StringComparison.Ordinal);
        }

        // A failure is worded through the marker; the plain COM wording would say that nobody knows whether the draft is gone.
        Assert.Contains("capturedError = FailureOfChange(deleteStarted, ex);", body, StringComparison.Ordinal);
        Assert.Equal(0, CountOccurrences(body, "capturedError = DescribeComFailure(ex);"));
    }

    [Theory]
    [InlineData("TryCreateNewDraft")]
    [InlineData("TryCreateDerivedDraft")]
    public void TheDraftCreators_SayNoDraftExists_OnlyAboveTheFirstStepThatCanSaveOne(string member)
    {
        // Q96 (iii). The marker that lets a failure say "no draft was saved" must flip before
        // the compose - ComposeReopened, whose Save is the first step that can put the item in
        // the mailbox - and nothing above it may save, display or close anything. Moving a
        // saving call above it would turn the sentence back into a false claim, so the order is
        // pinned rather than left to reading.
        string body = CodeOnly(MemberBody("McpServer/OutlookAI.Core/Com/OutlookComSession", member));

        int declared = body.IndexOf("bool draftMayExist = false;", StringComparison.Ordinal);
        int flipped = body.IndexOf("draftMayExist = true;", StringComparison.Ordinal);
        int compose = body.IndexOf("ComposeReopened(", StringComparison.Ordinal);

        Assert.True(declared >= 0, member + " must declare the marker");
        Assert.True(flipped > declared && flipped < compose, member + " must flip the marker before the compose");
        Assert.Equal(1, CountOccurrences(body, "draftMayExist = true;"));
        string aboveTheMarker = body.Substring(0, flipped);
        foreach (string saving in new[] { ".Save()", ".Display()", ".Close(", "GetInspector", "ComposeReopened(", ".Send(", ".Move(" })
        {
            Assert.DoesNotContain(saving, aboveTheMarker, StringComparison.Ordinal);
        }

        // A failure is worded through the marker; the plain COM wording would say that a draft may have been saved.
        Assert.Contains("capturedError = DraftFailure(draftMayExist, ex);", body, StringComparison.Ordinal);
        Assert.Equal(0, CountOccurrences(body, "capturedError = DescribeComFailure(ex);"));
    }

    private static string CodeOnly(string body) => SourceText.CodeOnly(body);

    private static int CountOccurrences(string text, string needle)
    {
        int count = 0;
        for (int at = text.IndexOf(needle, StringComparison.Ordinal); at >= 0; at = text.IndexOf(needle, at + needle.Length, StringComparison.Ordinal))
        {
            count++;
        }

        return count;
    }

    // ------------------------------------------------------------------ the scan of the product's source

    /// <summary>
    /// Every member of the product that may call a lookup that can make a folder, and why. The test fails for any other member
    /// that calls <c>.GetDefaultFolder(</c>, <c>.GetSharedDefaultFolder(</c> or <c>GetDefaultFolderMayCreate(</c>: a path that
    /// only reads, or a guard of a write tool. The makers of drafts and the discard may make the folder they put a draft into.
    /// </summary>
    private static readonly Dictionary<string, string> ReviewedCreatingLookups = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["McpServer/OutlookAI.Core/Com/SpecialFolders::CallDefaultFolder"] =
            "the resolver's ONE call: an Exchange store as before, any other store only once the folder is proven to exist",
        ["McpServer/OutlookAI.Core/Com/SpecialFolders::GetDefaultFolder"] =
            "ComSpecialFolderStore's COM implementation of ISpecialFolderStore.GetDefaultFolder",
        ["McpServer/OutlookAI.Core/Com/SpecialFolders::GetDefaultFolderMayCreate"] =
            "the declaration of the product's explicit creating entry point",
        ["McpServer/OutlookAI.Core/Com/ArchiveFolderResolution::ResolveForMove"] =
            "archive_mail: the one path allowed to create (Q84 (c)); it reports what it created",
        ["McpServer/OutlookAI.Core/Com/ComposeSurface::TryPinProcess"] =
            "NOT CHANGED (D49 process pin): NameSpace.GetDefaultFolder(6), the default store's Inbox; see the Q84 report",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::EnsureVisibleExplorer"] =
            "NOT CHANGED (display tools): NameSpace.GetDefaultFolder(6), the default store's Inbox; see the Q84 report",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::TryCreateNewDraft"] =
            "WRITE PATH (may create): the new draft's destination, Drafts of the account's delivery store",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::TryCreateDerivedDraft"] =
            "WRITE PATH (may create): a reply/forward's destination, Drafts of its source store",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::TryDiscardDraft"] =
            "WRITE PATH (may create): the Deleted Items a discarded draft goes to",
    };

    [Fact]
    public void EveryCreatingLookupInTheProduct_IsOnTheReviewedList()
    {
        List<string> found = FindCreatingLookups();

        Assert.True(found.Count > 0, "the scan found no GetDefaultFolder call at all - it has stopped proving anything");

        List<string> unreviewed = found.Distinct(StringComparer.Ordinal)
            .Where(site => !ReviewedCreatingLookups.ContainsKey(site))
            .OrderBy(site => site, StringComparer.Ordinal)
            .ToList();
        Assert.True(
            unreviewed.Count == 0,
            "These product members call a lookup that CREATES a folder on a store that lacks it (measured on a PST "
            + "for GetDefaultFolder 23 and 39), and are not on the reviewed list: " + string.Join(", ", unreviewed)
            + ". A read-only path must use SpecialFolders.Resolve instead (Q84). Only the move-to-archive path may create.");

        List<string> stale = ReviewedCreatingLookups.Keys
            .Where(site => !found.Contains(site, StringComparer.Ordinal))
            .OrderBy(site => site, StringComparer.Ordinal)
            .ToList();
        Assert.True(
            stale.Count == 0,
            "These reviewed sites no longer call a creating lookup - take them off the list so it keeps meaning something: "
            + string.Join(", ", stale));
    }

    [Theory]
    [InlineData("ResolveDefaultFolder")]
    [InlineData("CountOutboxItems")]
    [InlineData("ResolveNavigationFolder")]
    [InlineData("TryGetDefaultFolderInfo")]
    [InlineData("ResolveArchiveFolderCore")]
    public void EveryReadOnlyLookup_GoesThroughTheResolver(string member)
    {
        // The positive half of the scan above: the members that used to call GetDefaultFolder
        // directly now reach SpecialFolders.Resolve, which is pinned behaviourally above.
        string body = MemberBody("McpServer/OutlookAI.Core/Com/OutlookComSession", member);

        Assert.True(
            body.Contains("SpecialFolders.Resolve(", StringComparison.Ordinal)
                || body.Contains("ResolveDefaultFolder(special", StringComparison.Ordinal)
                || body.Contains("ArchiveFolderResolution.ResolveReadOnly(", StringComparison.Ordinal),
            member + " no longer reaches the non-creating resolver");
        Assert.DoesNotContain(".GetDefaultFolder(", body, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("TargetRefusal", "SpecialFolderGuards.MoveTargetRefusal(")]
    [InlineData("VerifyMoveTarget", "TargetRefusal(")]
    [InlineData("CheckInDraftsFolder", "SpecialFolderGuards.DraftsFolderRefusal(")]
    [InlineData("IsInDeletedItems", "SpecialFolderGuards.IsInDeletedItems,")]
    public void EveryWriteToolGuard_GoesThroughTheNonCreatingGuard(string member, string guard)
    {
        // Decision A, direction 1: the two checks that only compare folder identities left the
        // reviewed list above. This is the positive half - each reaches its guard, which is
        // pinned behaviourally in the section on the write tools' guards.
        string body = MemberBody("McpServer/OutlookAI.Core/Com/OutlookComSession", member);

        Assert.Contains(guard, body, StringComparison.Ordinal);
        Assert.DoesNotContain(".GetDefaultFolder(", body, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ support

    private static void AssertCreatedNothing(FakeStore store)
    {
        Assert.True(
            store.Created.Count == 0,
            "a read-only lookup CREATED folder(s) " + string.Join(", ", store.Created) + " in the store");
    }

    /// <summary>
    /// A lookup of the Archive folder that asks <c>GetDefaultFolder</c> for it, then the store's property, and then
    /// <c>GetDefaultFolder</c> for each folder the Archive may not be: what a read-only lookup may not do outside Exchange.
    /// </summary>
    private static (string? Error, string? EntryId, string? Via) PreFixReadOnlyResolution(FakeStore store)
    {
        object? folder;
        string via = ArchiveFolderResolution.ViaOutlookDefaultFolder;
        try
        {
            folder = store.GetDefaultFolder(ArchiveFolderResolution.OlFolderArchive);
        }
        catch (COMException)
        {
            folder = null;
        }

        if (folder == null)
        {
            via = ArchiveFolderResolution.ViaStoreArchiveProperty;
            PropertyRead read = store.ReadStoreProperty(ArchiveFolderResolution.ArchiveEntryIdPropertySchema);
            string? hex = read.Status == PropertyReadStatus.Found ? ArchiveFolderResolution.TryReadEntryIdHex(read.Value) : null;
            if (hex != null && store.OpenFolder(hex, out object? opened) == PropertyReadStatus.Found)
            {
                folder = opened;
            }
        }

        if (folder == null)
        {
            return (ArchiveFolderResolution.NoDesignatedArchiveFolder, null, null);
        }

        SpecialFolderFacts facts = store.Describe(folder);
        if (!string.Equals(facts.StoreId, FakeStore.StoreId, StringComparison.OrdinalIgnoreCase))
        {
            return ("ArchiveFolderVerificationFailed:store", null, null);
        }

        if (facts.DefaultItemType != 0)
        {
            return ("ArchiveFolderVerificationFailed:itemType", null, null);
        }

        foreach (int coreDefault in new[] { 3, 4, 5, 6, 16, 23 })
        {
            try
            {
                object? defaultFolder = store.GetDefaultFolder(coreDefault);
                if (string.Equals(store.EntryIdOf(defaultFolder!), facts.EntryId, StringComparison.OrdinalIgnoreCase))
                {
                    return ("ArchiveFolderVerificationFailed:coreDefault", null, null);
                }
            }
            catch (COMException)
            {
            }
        }

        return (null, facts.EntryId, via);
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

    /// <summary>A call that can make a folder, or the product's own way to one, on a line of code.</summary>
    private static readonly Regex CreatingLookup = new Regex(
        @"\.GetDefaultFolder\s*\(|\.GetSharedDefaultFolder\s*\(|\bGetDefaultFolderMayCreate\s*\(",
        RegexOptions.CultureInvariant);

    /// <summary>
    /// Every line of the product that calls such a lookup, as <c>file::member</c>: the three projects of the mail server and the
    /// add-in. The tests and RemediationTools are not shipped.
    /// </summary>
    private static List<string> FindCreatingLookups()
    {
        string root = RepoPaths.RepoRoot();
        List<string> files = new List<string>();
        foreach (string project in new[] { "OutlookAI.Core", "OutlookAI.McpServer", "OutlookAI.ComHost" })
        {
            string dir = Path.Combine(root, "McpServer", project);
            Assert.True(Directory.Exists(dir), "product project is missing: " + dir);
            files.AddRange(Directory.EnumerateFiles(dir, "*.cs", SearchOption.AllDirectories)
                .Where(f => !IsBuildOutput(f)));
        }

        files.AddRange(Directory.EnumerateFiles(root, "*.cs", SearchOption.TopDirectoryOnly));
        foreach (string addInDir in new[] { "Services", "TaskPane" })
        {
            files.AddRange(Directory.EnumerateFiles(Path.Combine(root, addInDir), "*.cs", SearchOption.AllDirectories));
        }

        List<string> sites = new List<string>();
        foreach (string file in files)
        {
            string type = Path.Combine(Path.GetRelativePath(root, Path.GetDirectoryName(file)!), SourceText.TypeIn(file)).Replace('\\', '/');
            sites.AddRange(SourceText.Members(File.ReadAllText(file))
                .Where(m => SourceText.Lines(SourceText.CodeOnly(m.Text)).Any(line => CreatingLookup.IsMatch(line)))
                .Select(m => type + "::" + m.Name));
        }

        return sites;
    }

    private static bool IsBuildOutput(string path)
    {
        string normalized = path.Replace('\\', '/');
        return normalized.Contains("/bin/", StringComparison.OrdinalIgnoreCase)
            || normalized.Contains("/obj/", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The source of one member: its declaration line through the next member declaration.</summary>
    private static string MemberBody(string type, string member)
    {
        return SourceText.Member(SourceText.OfType(type), member, type);
    }

    /// <summary>One folder of a <see cref="FakeStore"/>.</summary>
    private sealed class FakeFolder
    {
        internal FakeFolder(string entryId, string name, string folderPath, int defaultItemType, FakeFolder? above = null)
        {
            Above = above;
            EntryId = entryId;
            Name = name;
            FolderPath = folderPath;
            DefaultItemType = defaultItemType;
        }

        internal string EntryId { get; }

        internal string Name { get; }

        internal string FolderPath { get; }

        internal int DefaultItemType { get; }

        /// <summary>The folder it stands in; null for the store's top folder.</summary>
        internal FakeFolder? Above { get; }
    }

    /// <summary>
    /// An Outlook store as far as special folders go: which there are, where each is designated (the store's
    /// PR_VALID_FOLDER_MASK for Inbox, Outbox, Deleted Items and Sent Items, the Inbox's properties for the rest), and what
    /// <c>GetDefaultFolder</c> does for one that is missing: it makes the folder at the root and designates it, as Outlook does
    /// for 23 and 39 and as MS-OXOSFLD 3.1.4.1 tells a client to. Every call is recorded.
    /// </summary>
    private sealed class FakeStore : ISpecialFolderStore
    {
        internal const string StoreId = "0000000038A1BB1005E5101AA1BB08002B2A56C20000";

        private readonly string _displayName;
        private readonly Dictionary<int, FakeFolder> _special = new Dictionary<int, FakeFolder>();
        private readonly Dictionary<string, FakeFolder> _byEntryId = new Dictionary<string, FakeFolder>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<int, string> _inboxDesignations = new Dictionary<int, string>();
        private readonly Dictionary<int, string> _persistData = new Dictionary<int, string>();
        private readonly Dictionary<int, string> _rootDesignations = new Dictionary<int, string>();
        private readonly List<string> _rootChildren = new List<string>();
        private FakeFolder? _trueRoot;
        private int _nextId = 0x100;

        private FakeStore(string displayName, int? exchangeStoreType)
        {
            _displayName = displayName;
            ExchangeStoreTypeValue = exchangeStoreType;
        }

        internal int? ExchangeStoreTypeValue { get; set; }

        internal PropertyReadStatus MaskRead { get; set; } = PropertyReadStatus.Found;

        internal PropertyReadStatus InboxDesignationRead { get; set; } = PropertyReadStatus.Found;

        internal bool RootListingFails { get; set; }

        internal bool ArchiveCallAnswersNull { get; set; }

        /// <summary>
        /// Designate an Archive folder as Outlook does in a data file: in a PersistData block (0x800F) of the Inbox's
        /// PR_ADDITIONAL_REN_ENTRYIDS_EX, and not in PR_IPM_ARCHIVE_ENTRYID. Off unless a test asks for it.
        /// </summary>
        internal bool ArchiveDesignatedInPersistData { get; set; }

        /// <summary>
        /// The store's true root, the parent of the folders a person sees, can be reached through their top folder's
        /// PR_PARENT_ENTRYID, and a Drafts or Archive folder made in the store is designated on it. Outlook does that in a data
        /// file, and where there is an Inbox it designates the folder there too. Off unless a test asks for it.
        /// </summary>
        internal bool DesignatesOnTrueRoot { get; set; }

        /// <summary>How that PR_PARENT_ENTRYID reads when <see cref="DesignatesOnTrueRoot"/> is set.</summary>
        internal PropertyReadStatus TrueRootParentRead { get; set; } = PropertyReadStatus.Found;

        internal const string TrueRootEntryId = "0000000038A1BB1005E5101AA1BB08002B2A56C222010000";

        internal bool ArchiveCallAddsUnreturnedRootFolder { get; set; }

        internal int CreatedArchiveItemType { get; set; }

        internal HashSet<int> DesignatedOnStore { get; } = new HashSet<int>();

        /// <summary>Folder ids whose <c>GetDefaultFolder</c> call fails, the way a COM call does.</summary>
        internal HashSet<int> DefaultFolderCallFails { get; } = new HashSet<int>();

        /// <summary>Entry ids of folders that open but will not say their EntryID.</summary>
        internal HashSet<string> EntryIdUnreadable { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        internal List<int> GetDefaultFolderCalls { get; } = new List<int>();

        internal List<int> Created { get; } = new List<int>();

        internal int PropertyReads { get; private set; }

        internal int RootListings { get; private set; }

        internal int FolderCount => _byEntryId.Count;

        public int? ExchangeStoreType => ExchangeStoreTypeValue;

        /// <summary>A POP3 data file with 14 folders, and no Archive or Junk Email among them.</summary>
        internal static FakeStore MeasuredTierPst()
        {
            FakeStore store = new FakeStore(TierStore, StoreTypes.NotExchange);
            store.AddSpecial(SpecialFolders.OlFolderDeletedItems, "Deleted Items");
            store.AddSpecial(SpecialFolders.OlFolderInbox, "Inbox");
            store.AddSpecial(SpecialFolders.OlFolderOutbox, "Outbox");
            store.AddSpecial(SpecialFolders.OlFolderSentMail, "Sent Items");
            store.AddSpecial(SpecialFolders.OlFolderDrafts, "Drafts");
            foreach (string plain in new[] { "Calendar", "Contacts", "Journal", "Notes", "Tasks", "RSS Feeds", "Conversation History", "Search Folders", "Tier Plain" })
            {
                store.AddPlain(plain);
            }

            return store;
        }

        /// <summary>A data file that is no account's delivery store: Deleted Items and nothing else special.</summary>
        internal static FakeStore NonDeliveryPst()
        {
            FakeStore store = new FakeStore("Outlook Data File", StoreTypes.NotExchange);
            store.AddSpecial(SpecialFolders.OlFolderDeletedItems, "Deleted Items");
            store.AddPlain("Search Folders");
            return store;
        }

        /// <summary>A data file with no special folder at all, also no Deleted Items.</summary>
        internal static FakeStore WithoutSpecialFolders()
        {
            FakeStore store = new FakeStore("Bare Data File", StoreTypes.NotExchange);
            store.AddPlain("Search Folders");
            return store;
        }

        /// <summary>A primary Exchange mailbox: every default folder the server keeps is there.</summary>
        internal static FakeStore ExchangeMailbox()
        {
            FakeStore store = new FakeStore("someone@example.com", 0);
            foreach ((int id, string name) in new[]
            {
                (3, "Deleted Items"), (4, "Outbox"), (5, "Sent Items"), (6, "Inbox"), (16, "Drafts"), (23, "Junk Email"), (39, "Archive"),
            })
            {
                store.AddSpecial(id, name);
            }

            return store;
        }

        /// <summary>The store's top folder, above which stands the session.</summary>
        internal FakeFolder Root { get; } = new FakeFolder("0000000038A1BB1005E5101AA1BB08002B2A56C200000001", "Top", "\\\\Top", 0);

        private bool _rootUnreadable;

        private readonly HashSet<FakeFolder> _parentUnreadable = new HashSet<FakeFolder>();

        internal List<object> ParentsHandedOut { get; } = new List<object>();

        internal List<object> Released { get; } = new List<object>();

        internal FakeFolder Special(int folderId) => _special[folderId];

        /// <summary>From here on this does not read any more, of <paramref name="folder"/> or of the store.</summary>
        internal void Break(Broken what, FakeFolder folder)
        {
            _ = what switch
            {
                Broken.Parent => _parentUnreadable.Add(folder),
                Broken.EntryId => EntryIdUnreadable.Add(folder.EntryId),
                _ => _rootUnreadable = true,
            };
        }

        public string? RootEntryId => _rootUnreadable || RootSaysAnotherId ? null : Root.EntryId;

        /// <summary>The store's root folder does not give the EntryID a walk up ends with.</summary>
        internal bool RootSaysAnotherId { get; set; }

        public bool IsSession(object parent) => !_rootUnreadable && parent is string;

        public object? ParentOf(object folder)
        {
            FakeFolder of = (FakeFolder)folder;
            if (_parentUnreadable.Contains(of))
            {
                return null;
            }

            object parent = (object?)of.Above ?? "the session";
            ParentsHandedOut.Add(parent);
            return parent;
        }

        internal string? EntryIdOfSpecial(int folderId)
        {
            return _special.TryGetValue(folderId, out FakeFolder? folder) ? folder.EntryId : null;
        }

        /// <summary>Adds a special folder at the root, designated where a store of this type does that.</summary>
        internal FakeFolder AddSpecial(int folderId, string name, int defaultItemType = 0)
        {
            FakeFolder folder = AddPlain(name, defaultItemType);
            _special[folderId] = folder;
            if (folderId == ArchiveFolderResolution.OlFolderArchive && ArchiveDesignatedInPersistData)
            {
                _persistData[SpecialFolders.ArchivePersistId] = folder.EntryId;
            }
            else if (SpecialFolders.ValidFolderBit(folderId) == null)
            {
                if (DesignatesOnTrueRoot && SpecialFolders.AdditionalRenIndex(folderId) == null)
                {
                    _rootDesignations[folderId] = folder.EntryId;
                }

                if (!DesignatesOnTrueRoot || _special.ContainsKey(SpecialFolders.OlFolderInbox))
                {
                    _inboxDesignations[folderId] = folder.EntryId;
                }
            }

            return folder;
        }

        /// <summary>The Inbox's PR_ADDITIONAL_REN_ENTRYIDS_EX, as Outlook builds it: blocks, element, sentinel.</summary>
        private byte[] PersistDataBlob()
        {
            List<byte> blob = new List<byte>();
            foreach (KeyValuePair<int, string> block in _persistData)
            {
                byte[] entryId = Convert.FromHexString(block.Value);
                int size = 4 + entryId.Length;
                blob.AddRange(new[] { (byte)(block.Key & 0xFF), (byte)(block.Key >> 8), (byte)(size & 0xFF), (byte)(size >> 8) });
                blob.AddRange(new byte[] { 0x01, 0x00, (byte)(entryId.Length & 0xFF), (byte)(entryId.Length >> 8) });
                blob.AddRange(entryId);
            }

            blob.AddRange(new byte[] { 0, 0, 0, 0 });
            return blob.ToArray();
        }

        internal FakeFolder AddPlain(string name, int defaultItemType = 0, FakeFolder? under = null)
        {
            string entryId = "0000000038A1BB1005E5101AA1BB08002B2A56C2" + (_nextId++).ToString("X8", System.Globalization.CultureInfo.InvariantCulture);
            FakeFolder folder = new FakeFolder(entryId, name, "\\\\" + _displayName + "\\" + name, defaultItemType, under ?? Root);
            _byEntryId[entryId] = folder;
            if (under == null)
            {
                _rootChildren.Add(entryId);
            }

            return folder;
        }

        /// <summary>Designates an entry id on the Inbox, also one that names no folder.</summary>
        internal void DesignateOnInbox(int folderId, string entryId)
        {
            _inboxDesignations[folderId] = entryId;
        }

        public PropertyRead ReadStoreProperty(string schemaName)
        {
            PropertyReads++;
            if (schemaName == SpecialFolders.ValidFolderMaskSchema)
            {
                if (MaskRead == PropertyReadStatus.NotFound)
                {
                    return PropertyRead.Missing();
                }

                if (MaskRead == PropertyReadStatus.Failed)
                {
                    return PropertyRead.Failure();
                }

                int mask = 0x01; // FOLDER_IPM_SUBTREE_VALID
                foreach (int id in new[] { 3, 4, 5, 6 })
                {
                    if (_special.ContainsKey(id))
                    {
                        mask |= SpecialFolders.ValidFolderBit(id)!.Value;
                    }
                }

                return PropertyRead.Found(mask);
            }

            if (schemaName == ArchiveFolderResolution.ArchiveEntryIdPropertySchema
                && DesignatedOnStore.Contains(ArchiveFolderResolution.OlFolderArchive)
                && _special.TryGetValue(ArchiveFolderResolution.OlFolderArchive, out FakeFolder? archive))
            {
                return PropertyRead.Found(Convert.FromHexString(archive.EntryId));
            }

            return PropertyRead.Missing();
        }

        public PropertyRead ReadRootFolderProperty(string schemaName)
        {
            PropertyReads++;
            if (!DesignatesOnTrueRoot || schemaName != SpecialFolders.ParentEntryIdSchema || TrueRootParentRead == PropertyReadStatus.NotFound)
            {
                return PropertyRead.Missing();
            }

            return TrueRootParentRead == PropertyReadStatus.Failed
                ? PropertyRead.Failure()
                : PropertyRead.Found(Convert.FromHexString(TrueRootEntryId));
        }

        public PropertyRead ReadFolderProperty(object folder, string schemaName)
        {
            PropertyReads++;
            if (_trueRoot != null && ReferenceEquals(folder, _trueRoot))
            {
                int? rootFolderId = schemaName == SpecialFolders.DraftsEntryIdSchema
                    ? SpecialFolders.OlFolderDrafts
                    : schemaName == ArchiveFolderResolution.ArchiveEntryIdPropertySchema
                        ? ArchiveFolderResolution.OlFolderArchive
                        : null;
                return rootFolderId.HasValue && _rootDesignations.TryGetValue(rootFolderId.Value, out string? onRoot)
                    ? PropertyRead.Found(Convert.FromHexString(onRoot))
                    : PropertyRead.Missing();
            }

            if (!_special.TryGetValue(SpecialFolders.OlFolderInbox, out FakeFolder? inbox) || !ReferenceEquals(folder, inbox))
            {
                return PropertyRead.Missing();
            }

            if (InboxDesignationRead != PropertyReadStatus.Found)
            {
                return InboxDesignationRead == PropertyReadStatus.NotFound ? PropertyRead.Missing() : PropertyRead.Failure();
            }

            if (schemaName == SpecialFolders.AdditionalRenEntryIdsSchema)
            {
                bool any = false;
                object[] slots = new object[6];
                for (int index = 0; index < 5; index++)
                {
                    if (_inboxDesignations.TryGetValue(19 + index, out string? entryId))
                    {
                        slots[index] = Convert.FromHexString(entryId);
                        any = true;
                    }
                    else
                    {
                        slots[index] = Array.Empty<byte>();
                    }
                }

                slots[5] = new byte[] { 0, 0, 0, 0 };
                return any ? PropertyRead.Found(slots) : PropertyRead.Missing();
            }

            if (schemaName == SpecialFolders.AdditionalRenEntryIdsExSchema)
            {
                return _persistData.Count > 0 ? PropertyRead.Found(PersistDataBlob()) : PropertyRead.Missing();
            }

            int? folderId = schemaName == SpecialFolders.DraftsEntryIdSchema
                ? SpecialFolders.OlFolderDrafts
                : schemaName == ArchiveFolderResolution.ArchiveEntryIdPropertySchema
                    ? ArchiveFolderResolution.OlFolderArchive
                    : null;
            return folderId.HasValue && _inboxDesignations.TryGetValue(folderId.Value, out string? designated)
                ? PropertyRead.Found(Convert.FromHexString(designated))
                : PropertyRead.Missing();
        }

        public object? GetDefaultFolder(int olDefaultFolderId)
        {
            GetDefaultFolderCalls.Add(olDefaultFolderId);
            if (DefaultFolderCallFails.Contains(olDefaultFolderId))
            {
                throw new COMException("The operation failed.", unchecked((int)0x80004005));
            }

            if (olDefaultFolderId == ArchiveFolderResolution.OlFolderArchive && ArchiveCallAnswersNull)
            {
                if (ArchiveCallAddsUnreturnedRootFolder)
                {
                    AddPlain("Archive");
                }

                return null;
            }

            if (_special.TryGetValue(olDefaultFolderId, out FakeFolder? existing))
            {
                return existing;
            }

            // As Outlook: make the folder the store does not have, and designate it.
            int itemType = olDefaultFolderId == ArchiveFolderResolution.OlFolderArchive ? CreatedArchiveItemType : 0;
            FakeFolder made = AddSpecial(olDefaultFolderId, NameOfSpecial(olDefaultFolderId), itemType);
            Created.Add(olDefaultFolderId);
            return made;
        }

        public PropertyReadStatus OpenFolder(string entryIdHex, out object? folder)
        {
            if (DesignatesOnTrueRoot && string.Equals(entryIdHex, TrueRootEntryId, StringComparison.OrdinalIgnoreCase))
            {
                // The true root is no folder a person sees: it is not listed, counted or walked.
                _trueRoot ??= new FakeFolder(TrueRootEntryId, string.Empty, "\\\\" + _displayName, 0);
                folder = _trueRoot;
                return PropertyReadStatus.Found;
            }

            if (_byEntryId.TryGetValue(entryIdHex, out FakeFolder? found))
            {
                folder = found;
                return PropertyReadStatus.Found;
            }

            folder = null;
            return PropertyReadStatus.NotFound;
        }

        public IReadOnlyList<string>? ListRootChildEntryIds()
        {
            RootListings++;
            return RootListingFails ? null : _rootChildren.ToList();
        }

        private static string NameOfSpecial(int olDefaultFolderId)
        {
            return olDefaultFolderId switch
            {
                ArchiveFolderResolution.OlFolderArchive => "Archive",
                SpecialFolders.OlFolderJunk => "Junk Email",
                SpecialFolders.OlFolderDrafts => "Drafts",
                SpecialFolders.OlFolderDeletedItems => "Deleted Items",
                _ => "Special " + olDefaultFolderId.ToString(System.Globalization.CultureInfo.InvariantCulture),
            };
        }

        public string? EntryIdOf(object folder)
        {
            string? entryId = (folder as FakeFolder)?.EntryId;
            return entryId == null || EntryIdUnreadable.Contains(entryId) ? null : entryId;
        }

        public SpecialFolderFacts Describe(object folder)
        {
            FakeFolder f = (FakeFolder)folder;
            return new SpecialFolderFacts(f.EntryId, f.Name, f.FolderPath, StoreId, f.DefaultItemType);
        }

        public void Release(object? comObject)
        {
            if (comObject != null)
            {
                Released.Add(comObject);
            }
        }
    }

    /// <summary>
    /// A session for archive_mail: one mail in the store, a lookup that says which folder it made, and a move that is refused,
    /// so that the only audit line is that of the folder.
    /// </summary>
    private sealed class ArchiveSession
    {
        internal ArchiveSession()
        {
            AsSession = ForwardingSession.Create(Handle);
        }

        internal IOutlookSession AsSession { get; }

        internal List<string> Calls { get; } = new List<string>();

        internal string? CreatedFolderPath { get; set; }

        internal string? ResolveError { get; set; }

        internal string? MoveRefusal { get; set; }

        private object? Handle(MethodInfo method, object?[]? args)
        {
            Calls.Add(method.Name);
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());

                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);

                case nameof(IOutlookSession.TryGetMailInfo):
                    return new ComDraftInfo(
                        ItemId, TierStore, "store-tier", "Inbox", "folder-inbox", "A subject",
                        "someone@example.com", null, "conv-1", Array.Empty<ComRecipientInfo>(), "A subject");

                case nameof(IOutlookSession.TryResolveOrCreateArchiveFolder):
                    ProxyArgs.SetOut(method, args, "createdFolderPath", CreatedFolderPath);
                    if (ResolveError != null)
                    {
                        ProxyArgs.SetOut(method, args, "error", ResolveError);
                        return null;
                    }

                    return new ComArchiveFolderInfo(TierStore, "store-tier", "folder-archive", "Archive", "Archive", "outlookDefaultFolder");

                case nameof(IOutlookSession.TryMoveItemToFolderId):
                    ProxyArgs.SetOut(method, args, "error", MoveRefusal);
                    return null;

                default:
                    return null;
            }
        }
    }
}
