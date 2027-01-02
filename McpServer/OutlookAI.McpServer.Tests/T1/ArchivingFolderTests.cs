// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;
using static OutlookAI.McpServer.Tests.FakeStore;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The Archive folder of a move to the archive: the one lookup that may make a folder in a data file that has none. It says
/// which folder it made, also where the move then fails, and the audit log has it before any mail is moved. Against
/// <see cref="FakeStore"/>, and for archive_mail through the service with a stand-in session.
/// </summary>
public sealed class ArchivingFolderTests
{
    private const string ItemId = "01AA02BB03CC04DD05EE06FF07AA08BB09CC10DD11EE12FF13AA14BB15CC16DD17EE18FF19AA20BB"
        + "21CC22DD23EE24FF25AA26BB27CC28DD29EE30FF31AA32BB33CC34DD35EE36FF37AA38BB39CC40DD";

    private const string SecondItemId = "02AA02BB03CC04DD05EE06FF07AA08BB09CC10DD11EE12FF13AA14BB15CC16DD17EE18FF19AA20BB"
        + "21CC22DD23EE24FF25AA26BB27CC28DD29EE30FF31AA32BB33CC34DD35EE36FF37AA38BB39CC40DD";

    // ------------------------------------------------------------------ the move path: may create, must say so

    [Fact]
    public void MoveArchive_OnThePstWithoutOne_CreatesTheArchiveOnly_AndReportsIt()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();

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
    public void MoveArchive_OnAPstThatAlreadyHasOne_ResolvesIt_AndReportsNothingCreated()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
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
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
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
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        pst.RootListingFails = true;

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        Assert.Equal(ArchiveFolderResolution.ArchiveFolderStateUnreadable, answer.Error);
        Assert.Empty(pst.GetDefaultFolderCalls);
        AssertCreatedNothing(pst);
    }

    [Fact]
    public void MoveArchive_WhenOutlookReturnsNothing_ClaimsNothingCreatedOnlyIfTheRootProvesIt()
    {
        FakeStore unchanged = FakeStore.PstWithoutArchiveOrJunk();
        unchanged.ArchiveCallAnswersNull = true;
        Assert.Equal(
            ArchiveFolderResolution.NoDesignatedArchiveFolder,
            ArchiveFolderResolution.ResolveForMove(unchanged, FakeStore.StoreId).Error);

        FakeStore changed = FakeStore.PstWithoutArchiveOrJunk();
        changed.ArchiveCallAnswersNull = true;
        changed.ArchiveCallAddsUnreturnedRootFolder = true;
        Assert.Equal(
            ArchiveFolderResolution.ArchiveFolderCreationUnverified,
            ArchiveFolderResolution.ResolveForMove(changed, FakeStore.StoreId).Error);
    }

    /// <summary>A person can delete the Archive folder, and Outlook still gives it: mail archived there goes when Deleted Items is emptied.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnArchiveFolderInDeletedItems_TakesNoMail(bool exchange)
    {
        FakeStore store = exchange ? FakeStore.ExchangeMailbox() : FakeStore.PstWithoutArchiveOrJunk();
        store.AddSpecial(ArchiveFolderResolution.OlFolderArchive, "Archive", under: store.Special(SpecialFolders.OlFolderDeletedItems));

        ArchiveFolderAnswer forMove = ArchiveFolderResolution.ResolveForMove(store, FakeStore.StoreId);

        Assert.Equal((SpecialFolderGuards.TargetIsDeletedItems, false), (forMove.Error, forMove.Created));
        Assert.Equal(SpecialFolderGuards.TargetIsDeletedItems, ArchiveFolderResolution.ResolveReadOnly(store, FakeStore.StoreId).Error);
    }

    /// <summary>It is not among the top folders, before or after, so nobody made it now.</summary>
    [Fact]
    public void AnArchiveFolderThatStandsInAnotherFolder_IsNotSaidToBeMadeNow()
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        FakeFolder archive = pst.AddSpecial(ArchiveFolderResolution.OlFolderArchive, "Archive", under: pst.AddPlain("Old mail"));

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        Assert.Equal((null, archive.EntryId, false), (answer.Error, answer.EntryId, answer.Created));
    }

    /// <summary>
    /// Without the second list nobody can tell an Archive folder that was made now from one that stands in another folder. The
    /// person would be told to delete a folder that was theirs.
    /// </summary>
    [Theory]
    [InlineData("in another folder")]
    [InlineData("in Deleted Items")]
    [InlineData("nowhere")]
    public void WhenTheTopFoldersListOnlyBefore_NoFolderIsCalledMade(string was)
    {
        FakeStore pst = FakeStore.PstWithoutArchiveOrJunk();
        if (was != "nowhere")
        {
            pst.AddSpecial(
                ArchiveFolderResolution.OlFolderArchive, "Archive",
                under: was == "in Deleted Items" ? pst.Special(SpecialFolders.OlFolderDeletedItems) : pst.AddPlain("Old mail"));
        }

        pst.LaterRootListingsFail = true;

        ArchiveFolderAnswer answer = ArchiveFolderResolution.ResolveForMove(pst, FakeStore.StoreId);

        Assert.Equal((ArchiveFolderResolution.ArchiveFolderCreationUnverified, false), (answer.Error, answer.Created));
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
            Assert.DoesNotContain(nameof(IOutlookSession.TryMoveItemToFolder), session.Calls);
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
    [InlineData(SpecialFolderGuards.TargetIsDeletedItems, "is in Deleted Items")]
    [InlineData(SpecialFolderGuards.TargetGuardUnreadable, "could not be checked")]
    [InlineData(SpecialFolderGuards.TargetPathUnreadable, "could not be checked")]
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

                case nameof(IOutlookSession.TryMoveItemToFolder):
                    ProxyArgs.SetOut(method, args, "error", MoveRefusal);
                    return null;

                default:
                    return null;
            }
        }
    }
}
