// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;

using OutlookAI.ComHost.Protocol;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What an answer says about a call that failed: nothing was changed, something was, or nobody knows. An agent acts on that
/// sentence. "Nothing was changed" over a mail that was moved, sent or deleted makes it do the same thing twice, and
/// "unknown" over a call that did nothing sends it looking for changes that were not made.
/// <para>
/// One answer says it in three places: the message, the advice and the outcome field. Each is held here, because one of them
/// can contradict the other two. No Outlook and no mailbox in this file.
/// </para>
/// </summary>
public sealed class AtomicityClaimsTests
{
    /// <summary>A bare EntryID as Outlook writes one: hex, of even length, long enough to be taken for one.</summary>
    private const string DraftId = "AB01CD02EF03AB04CD05EF06AB07CD08EF09AB10CD11EF12AB13CD14EF15AB16CD17EF18AB19CD20"
        + "EF21AB22CD23EF24AB25CD26EF27AB28CD29EF30AB31CD32EF33AB34CD35EF36AB37CD38EF39AB40";

    private const string ItemId = "01AA02BB03CC04DD05EE06FF07AA08BB09CC10DD11EE12FF13AA14BB15CC16DD17EE18FF19AA20BB"
        + "21CC22DD23EE24FF25AA26BB27CC28DD29EE30FF31AA32BB33CC34DD35EE36FF37AA38BB39CC40DD";

    // ---------------------------------------------------------------- the draft tools' refusals

    [Fact]
    public void AnInterruptedUpdate_DoesNotClaimNothingChanged_InItsADVICEEither()
    {
        FailureAnswer answer = new DraftRefusedException(MailService.ComFailureRefusal, "It failed.").Answer;

        Assert.DoesNotContain("Nothing was changed", answer.Advice, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", answer.Advice, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unknown, answer.Outcome);
    }

    [Theory]
    [InlineData("not_a_mail_item")]
    [InlineData("not_an_unsent_draft")]
    [InlineData("not_in_drafts_folder")]
    [InlineData("drafts_folder_unreadable")]
    [InlineData("item_folder_unreadable")]
    [InlineData("compose_surface_unavailable")]
    [InlineData("open_with_unsaved_changes")]
    [InlineData("edit_not_kept")]
    [InlineData("signature_file_missing")]
    [InlineData("not_created_by_this_server")]
    [InlineData("outlook_failed_before_delete")]
    public void ANamedRefusal_KeepsTheClaimItEarns(string reason)
    {
        // Each of these is decided before the first write or, for edit_not_kept, by reading the saved draft and finding it
        // as it was. Without the claim an agent would look for changes that were not made.
        FailureAnswer answer = new DraftRefusedException(reason, "It was refused.").Answer;
        Assert.Contains("Nothing was changed or deleted", answer.Advice, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, answer.Outcome);
    }

    // ---------------------------------------------------------------- the shared opening sentence

    [Fact]
    public void AnInterruptedREAD_SaysNothingChanged()
    {
        Assert.Equal(MutationOutcome.Unchanged, MutationOutcome.ForInterrupted(nameof(IOutlookSession.TryReadItem)));
        Assert.Contains("READS", MutationOutcome.DescribeInterrupted(nameof(IOutlookSession.TryReadItem)), StringComparison.Ordinal);
        Assert.DoesNotContain("UNKNOWN", MutationOutcome.DescribeInterrupted(nameof(IOutlookSession.TryReadItem)), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(nameof(IOutlookSession.TrySendDraft))]
    [InlineData(nameof(IOutlookSession.TryUpdateDraft))]
    [InlineData(nameof(IOutlookSession.TryDiscardDraft))]
    [InlineData(nameof(IOutlookSession.TryMoveItemToFolder))]
    [InlineData(nameof(IOutlookSession.TryCreateNewDraft))]
    public void AnInterruptedMUTATION_SaysTheOutcomeIsUnknown(string operation)
    {
        Assert.Equal(MutationOutcome.Unknown, MutationOutcome.ForInterrupted(operation));
        Assert.Contains("UNKNOWN", MutationOutcome.DescribeInterrupted(operation), StringComparison.Ordinal);
    }

    [Fact]
    public void AnUnclassifiedOperation_ReadsAsAMutation_BecauseForgettingMustFailClosed()
    {
        // A new operation that nobody classified gets the careful answer, never a false "nothing happened".
        Assert.Equal(MutationOutcome.Unknown, MutationOutcome.ForInterrupted("TryInventANewOperation"));
        Assert.Equal(MutationOutcome.Applied, MutationOutcome.ForCompleted("TryInventANewOperation"));
    }

    [Fact]
    public void AnAnswerTooLargeToReturn_NeverSaysNothingWasChangedOverAMutation()
    {
        // The work is done by then, and only its answer does not fit.
        string mutating = MutationOutcome.DescribeAnswerLost(nameof(IOutlookSession.TryCreateNewDraft));

        Assert.DoesNotContain("nothing was changed", mutating, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("SUCCEEDED", mutating, StringComparison.Ordinal);
        Assert.Contains("do NOT repeat it", mutating, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Applied, MutationOutcome.ForCompleted(nameof(IOutlookSession.TryCreateNewDraft)));

        string reading = MutationOutcome.DescribeAnswerLost(nameof(IOutlookSession.SweepFoldersNewerThan));
        Assert.Contains("nothing was changed", reading, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, MutationOutcome.ForCompleted(nameof(IOutlookSession.SweepFoldersNewerThan)));
    }

    [Fact]
    public void ABareComFailure_StopsSayingRetry_WhenTheCallChangesMail()
    {
        Assert.Contains("retry", OutlookTools.ComFailureAdvice(nameof(IOutlookSession.TryReadItem)), StringComparison.OrdinalIgnoreCase);

        string mutating = OutlookTools.ComFailureAdvice(nameof(IOutlookSession.TrySendDraft));
        Assert.Contains("UNKNOWN", mutating, StringComparison.Ordinal);
        Assert.Contains("do not", mutating, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void AFailureThatCannotBeAttributed_StatesNoOutcomeAtAll()
    {
        // No outcome at all is something else than "unchanged": the call may have failed for a reason this server does not
        // know.
        string advice = OutlookTools.ComFailureAdvice(null);

        Assert.Contains("whether anything was changed is not known", advice, StringComparison.Ordinal);
        Assert.DoesNotContain("CHANGES something and it did not answer", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void AKilledMutation_IsNotToldThatTheNextCallStartsClean_AndNothingElse()
    {
        // "The next call starts clean" is about the COM host, and reads as if the mail were untouched.
        string mutating = new ComHostTimeoutException(nameof(IOutlookSession.TryMoveItemToFolder), 60_000).Answer.Advice!;

        Assert.Contains("UNKNOWN", mutating, StringComparison.Ordinal);
        Assert.Contains("look at the current state", mutating, StringComparison.Ordinal);

        string reading = new ComHostTimeoutException(nameof(IOutlookSession.SweepFoldersNewerThan), 60_000).Answer.Advice!;
        Assert.DoesNotContain("UNKNOWN", reading, StringComparison.Ordinal);
        Assert.DoesNotContain("look at the current state", reading, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAnswerTooLarge_StopsInvitingASecondMutation()
    {
        // "The SAME call will be refused again" is right for a search. After a change that was made, it asks for the change
        // once more.
        string mutating = new ComHostResponseTooLargeException("Too large.", nameof(IOutlookSession.TryUpdateDraft)).Answer.Advice!;

        Assert.DoesNotContain("The SAME call will be refused again", mutating, StringComparison.Ordinal);
        Assert.Contains("SUCCEEDED", mutating, StringComparison.Ordinal);

        string reading = new ComHostResponseTooLargeException("Too large.", nameof(IOutlookSession.SweepFoldersNewerThan)).Answer.Advice!;
        Assert.Contains("The SAME call will be refused again", reading, StringComparison.Ordinal);
        Assert.Contains("ask for less", reading, StringComparison.Ordinal);
    }

    [Fact]
    public void AnInterruptedRequestsOutcome_TravelsOnTheExceptionThatCarriesTheMessage()
    {
        // Only the code that raises it knows which operation it was. A host that could not be started took no request, so
        // then nothing was changed.
        Assert.Equal(
            MutationOutcome.Unknown,
            new ComHostUnavailableException("interrupted", MutationOutcome.Unknown).Outcome);
        Assert.Equal(MutationOutcome.Unchanged, new ComHostUnavailableException("could not start").Outcome);
    }

    // ---------------------------------------------------------------- a discard that broke off

    [Fact]
    public void AnInterruptedDiscard_StopsClaimingNothingWasChanged()
    {
        // The failure can come from Delete() itself, and then nobody knows whether the draft is gone.
        RecordingSession session = new RecordingSession { DiscardRefusal = "COMException 0x800706BE" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        service.DraftRegistry.Register(DraftId);
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(MailService.ComFailureRefusal, refusal.Reason);
        Assert.DoesNotContain("Nothing was changed", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("DELETED ITEMS", refusal.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(MutationOutcome.Unknown, refusal.Answer.Outcome);
    }

    // ---------------------------------------------------------------- a draft that was saved before the call failed

    [Fact]
    public void ACreateThatFailedAfterTheSave_LeavesADraftDiscardDraftCanReach()
    {
        // Steps that can fail follow the save. discard_draft takes only the drafts in this registry, so without the ID there
        // the agent could not remove what is left.
        RecordingSession session = new RecordingSession
        {
            CreateRefusal = "COMException 0x80004005",
            SavedDraftEntryId = DraftId,
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.NewDraft("me@example.com", "them@example.com", null, "A subject", "body"));

        Assert.True(service.DraftRegistry.Contains(DraftId));
        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains(DraftId, failure.Message, StringComparison.Ordinal);
        Assert.Contains("ALREADY SAVED", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ACreateThatFailedWithNoIdToReport_StillTellsTheCallerToLookInDrafts()
    {
        // Reading the ID back can fail as well. Then the answer says less, and still sends the caller to Drafts.
        RecordingSession session = new RecordingSession { CreateRefusal = "COMException 0x80004005" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.NewDraft("me@example.com", "them@example.com", null, "A subject", "body"));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("MAY HAVE BEEN SAVED", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAccountThatDoesNotExist_StillProvesNothingWasCreated()
    {
        // Decided before anything is created.
        RecordingSession session = new RecordingSession { CreateRefusal = "AccountNotFound" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.NewDraft("nobody@example.com", "them@example.com", null, "A subject", "body"));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("Nothing was created", failure.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- a target no mail may go to

    [Fact]
    public void AMoveIntoDeletedItems_IsRefusedForTheWholeCall_BeforeAnyItemIsTouched()
    {
        // The target is opened and checked once, before any item.
        RecordingSession session = new RecordingSession { DescribedRefusal = "TargetIsDeletedItems" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Deleted Items/foo")));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("cannot delete mail", failure.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was moved", failure.Message, StringComparison.Ordinal);
        Assert.Equal(0, session.MoveCalls);
    }

    /// <summary>A folder above the target did not read, so it could stand in Deleted Items: no mail goes there on a guess.</summary>
    [Fact]
    public void AMoveIntoAFolderWhosePlaceIsNotKnown_IsRefusedForTheWholeCall_AndSaysWhyOnce()
    {
        RecordingSession session = new RecordingSession { DescribedRefusal = SpecialFolderGuards.TargetPathUnreadable };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Projects/Invoices")));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.StartsWith(
            "Refused: whether 'Projects/Invoices' stands in Deleted Items could not be checked - Outlook did not give every folder above it", failure.Message, StringComparison.Ordinal);
        Assert.Equal(2, failure.Message.Split("Nothing was moved.").Length);
        Assert.Equal(0, session.MoveCalls);
    }

    [Fact]
    public void AMoveRefusedPerItem_SaysWhy_AndThatNothingMoved()
    {
        RecordingSession session = new RecordingSession { MoveRefusal = "TargetIsOutbox" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveMailOutcome outcome = service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Outbox"));

        MoveItemView item = Assert.Single(outcome.Items);
        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
        Assert.Contains("Outbox", item.Error!, StringComparison.Ordinal);
        Assert.DoesNotContain("CREATED", item.Error!, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- a move that was refused

    [Fact]
    public void AMoveRefusal_IsReportedAsUnchanged()
    {
        RecordingSession session = new RecordingSession { MoveRefusal = "AlreadyInTargetFolder" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveItemView item = Assert.Single(service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Archive")).Items);

        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
    }

    [Theory]
    [InlineData(SpecialFolderGuards.TargetGuardUnreadable)]
    [InlineData(SpecialFolderGuards.TargetPathUnreadable)]
    public void AMoveWhoseFolderCheckCouldNotBeMade_IsRefused_AndProvablyMovedNothing(string code)
    {
        // Without knowing where Deleted Items or the Outbox is, the move is refused before Move(). The answer must not send
        // the caller looking for a move that cannot have happened.
        RecordingSession session = new RecordingSession { MoveRefusal = code };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveItemView item = Assert.Single(service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Projects")).Items);

        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
        Assert.Contains("could not be checked", item.Error!, StringComparison.Ordinal);
        Assert.DoesNotContain("UNKNOWN", item.Error!, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(SpecialFolderGuards.DraftsFolderUnreadable, "drafts_folder_unreadable", "Outlook would not say which folder that is")]
    [InlineData(SpecialFolderGuards.ItemFolderUnreadable, "item_folder_unreadable", "Outlook did not give the folder it stands in, or one above that")]
    public void ADraftWhoseDraftsFolderCouldNotBeFound_IsANamedRefusal_ThatClaimsNothingItDidNotCheck(string code, string reason, string why)
    {
        // Without a reason of its own it would be the general COM failure, which says that the draft may have been deleted.
        // As not_in_drafts_folder it would claim something that was not found out.
        RecordingSession session = new RecordingSession { DiscardRefusal = code };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        service.DraftRegistry.Register(DraftId);
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(reason, refusal.Reason);
        Assert.Contains(why, refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("does not stand in a Drafts folder", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, refusal.Answer.Outcome);
    }

    // ---------------------------------------------------------------- a draft call that failed before anything was saved

    [Fact]
    public void ANewDraftWhoseDraftsLookupFailed_SaysNoDraftWasCreated_NotThatOneMayHaveBeenSaved()
    {
        // Drafts is looked up before Outlook is given anything to save, so there is no draft, and a second try cannot leave
        // two.
        RecordingSession session = new RecordingSession
        {
            CreateRefusal = ComErrorTokens.With(ComErrorTokens.DraftsFolderUnavailable, "COMException 0x80004005"),
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.NewDraft("me@example.com", "them@example.com", null, "A subject", "body", display: false));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("NO DRAFT WAS CREATED", failure.Message, StringComparison.Ordinal);
        Assert.Contains("COMException 0x80004005", failure.Message, StringComparison.Ordinal);
        Assert.Contains("me@example.com", failure.Message, StringComparison.Ordinal);
        Assert.Contains("Retrying cannot leave a second draft", failure.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("MAY HAVE BEEN SAVED", failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("check Drafts", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("new")]
    [InlineData("reply")]
    [InlineData("forward")]
    public void ADraftThatFailedBeforeTheCompose_SaysNoDraftWasSaved(string tool)
    {
        // Reply() or Forward() failed, or choosing the account did: all of that comes before anything that can save a draft.
        RecordingSession session = new RecordingSession
        {
            CreateRefusal = ComErrorTokens.With(ComErrorTokens.DraftNotStarted, "COMException 0x80004005"),
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() =>
        {
            _ = tool switch
            {
                "new" => service.NewDraft("me@example.com", "them@example.com", null, "A subject", "body", display: false),
                "reply" => service.ReplyDraft(ItemId, "body", display: false),
                _ => service.ForwardDraft(ItemId, "body", "them@example.com", display: false),
            };
        });

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("NO DRAFT WAS SAVED", failure.Message, StringComparison.Ordinal);
        Assert.Contains("COMException 0x80004005", failure.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("MAY HAVE BEEN SAVED", failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("ALREADY SAVED", failure.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- Outlook went away while the draft was made

    /// <summary>
    /// How every answer begins when Outlook went away under a draft. A failed call cannot tell a crash from a close, so it
    /// says both. Written out here and not taken from <see cref="MailService.DescribeOutlookWentAway"/>, so that a change of
    /// the words fails these tests.
    /// </summary>
    private const string OutlookWentAway = "Outlook went away (it crashed or was closed) while the draft was being made";

    [Theory]
    [InlineData("new")]
    [InlineData("reply")]
    [InlineData("forward")]
    public void ADraftWhoseOutlookWentAwayBeforeTheCompose_SaysSoPlainly_AndThatNoDraftWasSaved(string tool)
    {
        // Outlook can crash inside Reply() and Forward() themselves. "The draft could not be created" would hide that from
        // the user.
        RecordingSession session = new RecordingSession
        {
            CreateRefusal = ComErrorTokens.With(ComErrorTokens.DraftNotStarted, "COMException 0x800706BE"),
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() =>
        {
            _ = tool switch
            {
                "new" => service.NewDraft("me@example.com", "them@example.com", null, "A subject", "body", display: false),
                "reply" => service.ReplyDraft(ItemId, "body", display: false),
                _ => service.ForwardDraft(ItemId, "body", "them@example.com", display: false),
            };
        });

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.StartsWith(OutlookWentAway + " (COMException 0x800706BE).", failure.Message, StringComparison.Ordinal);
        Assert.Contains("NO DRAFT WAS SAVED", failure.Message, StringComparison.Ordinal);
        Assert.Contains("outlook_health", failure.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("could not be created", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ANewDraftWhoseOutlookWentAwayAfterTheSave_SaysSoPlainly_AndWhereTheDraftIs()
    {
        RecordingSession session = new RecordingSession
        {
            CreateRefusal = "COMException 0x800706BA",
            SavedDraftEntryId = DraftId,
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.NewDraft("me@example.com", "them@example.com", null, "A subject", "body"));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.StartsWith(OutlookWentAway + " (COMException 0x800706BA).", failure.Message, StringComparison.Ordinal);
        Assert.Contains("ALREADY SAVED", failure.Message, StringComparison.Ordinal);
        Assert.Contains(DraftId, failure.Message, StringComparison.Ordinal);
        Assert.Contains("outlook_health", failure.Message, StringComparison.Ordinal);
        Assert.True(service.DraftRegistry.Contains(DraftId));
    }

    [Fact]
    public void AReplyWhoseOutlookWentAwayPartWay_SaysSoPlainly_AndToLookInDrafts()
    {
        // This is what a call in progress gets when Outlook has ended and the exit watcher has released its objects.
        RecordingSession session = new RecordingSession { CreateRefusal = "InvalidComObjectException" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.ReplyDraft(ItemId, "body", display: false));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.StartsWith(OutlookWentAway + " (InvalidComObjectException).", failure.Message, StringComparison.Ordinal);
        Assert.Contains("MAY HAVE BEEN SAVED", failure.Message, StringComparison.Ordinal);
        Assert.Contains("outlook_health", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ADraftsFolderLookupWhoseOutlookWentAway_SaysSoPlainly_AndNamesTheAccount()
    {
        string message = MailService.DescribeDraftsFolderFailure("me@example.com", "COMException 0x80010108");

        Assert.StartsWith(OutlookWentAway + " (COMException 0x80010108).", message, StringComparison.Ordinal);
        Assert.Contains("NO DRAFT WAS CREATED", message, StringComparison.Ordinal);
        Assert.Contains("account 'me@example.com'", message, StringComparison.Ordinal);
        Assert.Contains("outlook_health", message, StringComparison.Ordinal);
    }

    [Fact]
    public void AComFailureOfALiveOutlook_DoesNotSayOutlookWentAway()
    {
        // E_FAIL is Outlook refusing a call while it runs. "It went away" would send the agent and its user after the wrong
        // thing.
        RecordingSession session = new RecordingSession { CreateRefusal = "COMException 0x80004005" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.NewDraft("me@example.com", "them@example.com", null, "A subject", "body"));
        string lookup = MailService.DescribeDraftsFolderFailure("me@example.com", "COMException 0x80004005");

        Assert.StartsWith("The draft creation did not complete", failure.Message, StringComparison.Ordinal);
        Assert.StartsWith("Outlook failed while opening the Drafts folder", lookup, StringComparison.Ordinal);
        foreach (string message in new[] { failure.Message, lookup })
        {
            Assert.DoesNotContain("went away", message, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("crashed", message, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Theory]
    [InlineData(unchecked((int)0x800706BE), true)]
    [InlineData(unchecked((int)0x800706BA), true)]
    [InlineData(unchecked((int)0x80010108), true)]
    [InlineData(unchecked((int)0x80010007), true)]
    [InlineData(unchecked((int)0x80010012), true)]
    [InlineData(unchecked((int)0x80004005), false)]
    [InlineData(unchecked((int)0x80020009), false)]
    public void AFailureSaysOutlookEnded_ByTheDisconnectFamily_AsDescribeFailureWritesIt(int hresult, bool ended)
    {
        string described = ComObjects.DescribeFailure(new COMException("x", hresult));

        Assert.Equal(ended, ComGateway.DescribesOutlookEnded(described));
        Assert.Equal(ended, ComGateway.DescribesOutlookEnded(ComErrorTokens.With(ComErrorTokens.DraftNotStarted, described)));
    }

    [Fact]
    public void ADetachedReference_SaysOutlookEnded_AndNoOtherShapeDoes()
    {
        Assert.True(ComGateway.DescribesOutlookEnded(ComObjects.DescribeFailure(new InvalidComObjectException("x"))));

        // A missing member comes from an Outlook that is closing and from one that runs, so it does not count as gone.
        Assert.False(ComGateway.DescribesOutlookEnded(ComObjects.DescribeFailure(new MissingMemberException("x"))));
        Assert.False(ComGateway.DescribesOutlookEnded(null));
        Assert.False(ComGateway.DescribesOutlookEnded("unknown"));
        Assert.False(ComGateway.DescribesOutlookEnded("COMException 0x8007"));
    }

    // ---------------------------------------------------------------- a discard that failed before its delete

    [Fact]
    public void ADiscardThatFailedBeforeTheDelete_SaysTheDraftWasNotDeleted_AndItsOutcomeIsUnchanged()
    {
        // Reading the draft, its folder or its store failed. The delete was never asked for, so the draft still stands.
        RecordingSession session = new RecordingSession
        {
            DiscardRefusal = ComErrorTokens.With(ComErrorTokens.NotStarted, "COMException 0x80004005"),
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        service.DraftRegistry.Register(DraftId);
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(MailService.DiscardNotStartedRefusal, refusal.Reason);
        Assert.Equal("outlook_failed_before_delete", refusal.Reason);
        Assert.Contains("the draft was NOT deleted", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("COMException 0x80004005", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("BEFORE the delete was issued", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, refusal.Answer.Outcome);
        Assert.Contains("Nothing was changed or deleted", refusal.Answer.Advice, StringComparison.Ordinal);
    }

    [Fact]
    public void ADiscardThatFailedFromTheDeleteOn_StaysUnknown()
    {
        // From the delete on, the bare COM failure comes back, and the delete may have run.
        RecordingSession session = new RecordingSession { DiscardRefusal = "COMException 0x800706BE" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        service.DraftRegistry.Register(DraftId);
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(MailService.ComFailureRefusal, refusal.Reason);
        Assert.Contains("WHETHER THE DRAFT WAS DELETED IS UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("NOT deleted", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unknown, refusal.Answer.Outcome);
    }

    [Fact]
    public void TheDiscardNotStartedSentence_IsWhatTheRefusalCarries()
    {
        string sentence = MailService.DescribeDiscardNotStarted("COMException 0x80004005");

        Assert.Contains("the draft was NOT deleted", sentence, StringComparison.Ordinal);
        Assert.Contains("nothing to look for in Deleted Items", sentence, StringComparison.Ordinal);
        Assert.Contains("Retrying is safe", sentence, StringComparison.Ordinal);
        Assert.Contains("(unknown)", MailService.DescribeDiscardNotStarted(null), StringComparison.Ordinal);
    }

    [Fact]
    public void TheCatchAllHelpers_TokeniseOnlyAboveTheirMarker()
    {
        // The COM session says with a token that nothing was done yet, and gives the bare failure once the change may have
        // begun. Where it takes the one or the other is held in its source (ReadOnlyFolderLookupTests): no test here can run
        // those calls.
        System.Runtime.InteropServices.COMException failure =
            new System.Runtime.InteropServices.COMException("The operation failed.", unchecked((int)0x80004005));

        Assert.Equal("NotStarted:COMException 0x80004005", OutlookComSession.FailureOfChange(started: false, failure));
        Assert.Equal("COMException 0x80004005", OutlookComSession.FailureOfChange(started: true, failure));
        Assert.Equal("DraftNotStarted:COMException 0x80004005", OutlookComSession.DraftFailure(draftMayExist: false, failure));
        Assert.Equal("COMException 0x80004005", OutlookComSession.DraftFailure(draftMayExist: true, failure));
    }

    [Theory]
    [InlineData(ComErrorTokens.DraftNotStarted)]
    [InlineData(ComErrorTokens.DraftsFolderUnavailable)]
    [InlineData(ComErrorTokens.NotStarted)]
    [InlineData(ComErrorTokens.NotMoved)]
    [InlineData(ComErrorTokens.SaveFolderRefused)]
    public void TheDraftTokens_RoundTrip_AndNeverMatchEachOtherOrTheRetryToken(string token)
    {
        string written = ComErrorTokens.With(token, "COMException 0x80004005");

        Assert.True(ComErrorTokens.TryRead(written, token, out string detail));
        Assert.Equal("COMException 0x80004005", detail);
        Assert.True(ComErrorTokens.TryRead(token, token, out string bare));
        Assert.Equal("unknown", bare);
        foreach (string other in new[] { ComErrorTokens.DraftNotStarted, ComErrorTokens.DraftsFolderUnavailable, ComErrorTokens.NotStarted, ComErrorTokens.SaveFolderRefused, ComErrorTokens.ItemNotFound })
        {
            if (other != token)
            {
                Assert.False(ComErrorTokens.TryRead(written, other, out _), token + " was read as " + other);
            }
        }

        // The search for an item in the other stores goes by ItemNotFound, by exact match. A draft token taken for it would
        // try the same call in every store after a draft was made.
        Assert.NotEqual(ComErrorTokens.ItemNotFound, written);
        Assert.False(ComErrorTokens.TryRead(token + "X:detail", token, out _));
        Assert.False(ComErrorTokens.TryRead(null, token, out _));
        Assert.False(ComErrorTokens.TryRead("COMException 0x80004005", token, out _));
    }

    [Fact]
    public async Task ADiscardThatFailedBeforeTheDelete_ReachesTheWireAsUnchanged()
    {
        RecordingSession session = new RecordingSession
        {
            DiscardRefusal = ComErrorTokens.With(ComErrorTokens.NotStarted, "COMException 0x80004005"),
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));
        service.DraftRegistry.Register(DraftId);

        ModelContextProtocol.Protocol.CallToolResult result = await OutlookTools.GuardAsync(
            CancellationToken.None, () => service.DiscardDraft(DraftId));

        using JsonDocument parsed = JsonDocument.Parse(ErrorJson(result));
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("DraftRefused", error.GetProperty("type").GetString());
        Assert.Equal("outlook_failed_before_delete", error.GetProperty("reason").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Contains("NOT deleted", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    private static string ErrorJson(ModelContextProtocol.Protocol.CallToolResult result)
    {
        Assert.True(result.IsError);
        return Assert.IsType<ModelContextProtocol.Protocol.TextContentBlock>(Assert.Single(result.Content)).Text;
    }

    [Fact]
    public void AnUnclassifiedMoveFailure_IsReportedAsUnknown_AndStopsSayingRetry()
    {
        // Every named reason is decided before Move(). This one is not: the mail may have moved, and then its old EntryID is
        // gone.
        RecordingSession session = new RecordingSession { MoveRefusal = "COMException 0x800706BE" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveItemView item = Assert.Single(service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Archive")).Items);

        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unknown, item.Outcome);
        Assert.Contains("UNKNOWN", item.Error!, StringComparison.Ordinal);
    }

    [Fact]
    public void AMoveThatFailedBeforeItBegan_SaysThatTheItemWasNotMoved()
    {
        RecordingSession session = new RecordingSession { MoveRefusal = ComErrorTokens.With(ComErrorTokens.NotStarted, "COMException 0x800706BA") };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveItemView item = Assert.Single(service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Archive")).Items);

        Assert.Equal((false, MutationOutcome.Unchanged), (item.Ok, item.Outcome));
        Assert.Contains("before the move began (COMException 0x800706BA). The item was not moved.", item.Error!, StringComparison.Ordinal);

        // The claim holds as long as the one call that moves a mail settles its own failures (FailedMoveTests runs it), and both movers go
        // through it. Contacts have a mover of their own.
        string[] source = SourceText.Lines(SourceText.OfType("McpServer/OutlookAI.Core/Com/OutlookComSession"));
        Assert.Equal(1, source.Count(line => line.Contains("mail.Move(target)", StringComparison.Ordinal)));
        Assert.Equal(2, source.Count(line => line.Contains("return ExecuteMove(", StringComparison.Ordinal)));
    }

    [Fact]
    public void AMoveThatHappenedAndCouldNotBeAudited_IsReportedAsApplied()
    {
        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome("TargetIsStoreRoot"));
        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome("CrossStoreTarget:Work"));
        Assert.Equal(MutationOutcome.Unknown, MailService.MoveFailureOutcome(null));
        Assert.Equal(MutationOutcome.Unknown, MailService.MoveFailureOutcome("COMException 0x80004005"));
    }

    // ---------------------------------------------------------------- attachments and windows

    [Fact]
    public void AFailedAttachmentSave_NamesThePathAPartialFileWouldBeAt()
    {
        // The folder is a name inside the download folder. The server only looks at it on the disk, and the session here is a
        // stand-in that writes nothing.
        string left = Path.Combine(AttachmentFileWriter.DownloadFolder, "offers", "offer.pdf");
        RecordingSession session = new RecordingSession
        {
            AttachmentRefusal = "COMException 0x80030070: There is insufficient disk space to complete operation.",
            LeftPath = left,
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.SaveAttachment(ItemId, 1, "offers"));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("insufficient disk space", failure.Message, StringComparison.Ordinal);
        Assert.Contains("PARTIAL OR COMPLETE FILE MAY EXIST at " + left, failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFailedAttachmentSaveThatLeftNoFile_SaysWhy_AndWarnsOfNone()
    {
        RecordingSession session = new RecordingSession { AttachmentRefusal = "IOException: There is not enough space on the disk." };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() => service.SaveAttachment(ItemId, 1, "offers"));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("not enough space on the disk", failure.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was written to disk", failure.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("MAY EXIST", failure.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("Re-run", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void WhyASaveFailed_IsSaidInTheWordsOfWhatRefusedIt()
    {
        foreach ((Exception refused, string said) in new (Exception, string)[]
        {
            (new IOException("There is not enough space on the disk."), "IOException: There is not enough space on the disk."),
            (new UnauthorizedAccessException("Access is denied."), "UnauthorizedAccessException: Access is denied."),
            (new System.Runtime.InteropServices.COMException("Cannot save the attachment.", unchecked((int)0x80030070)), "COMException 0x80030070: Cannot save the attachment."),
        })
        {
            Assert.Equal(said, OutlookComSession.WhyNotSaved(refused));
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData("offers")]
    public void TheFolderReachesTheComHostAsItWasAsked(string? asked)
    {
        // Never as its final path: on a network share that is \\server\share, which the COM host's own check refuses.
        RecordingSession session = new RecordingSession { AttachmentRefusal = ComErrorTokens.ItemNotFound };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        Assert.Throws<OperationOutcomeException>(() => service.SaveAttachment(ItemId, 1, asked));

        Assert.All(session.AttachmentFolders, folder => Assert.Equal(asked, folder));
        Assert.NotEmpty(session.AttachmentFolders);
    }

    [Fact]
    public void ASavedAttachment_IsInTheAuditLogByItsPath_AndAnAttachedMailWithoutItsSubject()
    {
        string folder = Path.Combine(AttachmentFileWriter.DownloadFolder, "offers");
        foreach ((string file, string logged) in new[]
        {
            ("offer.pdf", "offer.pdf"),
            ("Confidential reorganisation (2).msg", "*.msg"),
            ("Confidential reorganisation.EML", "*.EML"),
        })
        {
            string id = ItemId[..32] + Guid.NewGuid().ToString("N") + Guid.NewGuid().ToString("N");
            RecordingSession session = new RecordingSession { SavedPath = Path.Combine(folder, file) };
            using MailService service = new MailService(new DirectGateway(session.AsSession));

            SaveAttachmentOutcome saved = service.SaveAttachment(id, 1, "offers");

            Assert.Equal((file, Path.Combine(folder, file)), (saved.FileName, saved.SavedPath));
            string line = Assert.Single(AuditLines.Of(id));
            Assert.Equal(Path.Combine(folder, logged), AuditLogReader.ParseLine(line)!.Fields.Single(f => f.Key == "path").Value);
            Assert.Equal(logged == file, line.Contains(Path.GetFileNameWithoutExtension(file), StringComparison.Ordinal));
        }
    }

    [Fact]
    public void AnAttachmentIndexOutOfRange_StillProvesNothingWasWritten()
    {
        RecordingSession session = new RecordingSession { AttachmentRefusal = "AttachmentIndexOutOfRange (count=0)" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.SaveAttachment(ItemId, 1, "offers"));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("Nothing was written to disk", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderOutsideTheDownloadFolder_IsRefusedBeforeOutlookIsAsked()
    {
        // The server decides it before the COM host is asked, so no item was opened and no byte was written.
        RecordingSession session = new RecordingSession();
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        foreach (string outside in new[]
        {
            Path.GetTempPath(),
            Environment.GetFolderPath(Environment.SpecialFolder.Startup, Environment.SpecialFolderOption.DoNotVerify),
            Path.Combine(AttachmentFileWriter.DownloadFolder, "..", "..", ".."),
            @"\\server\share\inbox",
            @"\\?\" + AttachmentFileWriter.DownloadFolder,
            "sub:stream",
        })
        {
            AttachmentFolderRefusedException refused = Assert.Throws<AttachmentFolderRefusedException>(
                () => service.SaveAttachment(ItemId, 1, outside));
            Assert.Contains("Nothing was written", refused.Message, StringComparison.Ordinal);
            Assert.Contains("copy it with your own file tools", refused.Message, StringComparison.Ordinal);
        }

        Assert.Equal(0, session.AttachmentCalls);
    }

    [Fact]
    public async Task AFolderRefusedInTheComHost_ReachesTheWireAsUnchanged()
    {
        // The COM host checks the folder again before it opens the item, and the writer before it makes or writes anything.
        RecordingSession session = new RecordingSession
        {
            AttachmentRefusal = ComErrorTokens.With(
                ComErrorTokens.SaveFolderRefused, "target_dir 'x' is outside OutlookAI's download folder. Nothing was written."),
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        ModelContextProtocol.Protocol.CallToolResult result = await OutlookTools.GuardAsync(
            CancellationToken.None, () => service.SaveAttachment(ItemId, 1));

        using JsonDocument parsed = JsonDocument.Parse(ErrorJson(result));
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("SaveFolderRefused", error.GetProperty("type").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Contains("outside OutlookAI's download folder", error.GetProperty("message").GetString(), StringComparison.Ordinal);
        Assert.Contains("copy it with your own file tools", error.GetProperty("advice").GetString(), StringComparison.Ordinal);
        Assert.Equal(1, session.AttachmentCalls);
    }

    [Fact]
    public async Task AFolderRefusedByTheServer_ReachesTheWireAsUnchanged()
    {
        RecordingSession session = new RecordingSession();
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        ModelContextProtocol.Protocol.CallToolResult result = await OutlookTools.GuardAsync(
            CancellationToken.None, () => service.SaveAttachment(ItemId, 1, Path.GetTempPath()));

        using JsonDocument parsed = JsonDocument.Parse(ErrorJson(result));
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("SaveFolderRefused", error.GetProperty("type").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Equal(0, session.AttachmentCalls);
    }

    [Fact]
    public void AFailedDisplay_AdmitsTheWindowMayBeOpenAndTheMailMarkedRead()
    {
        // Display() is the last call, so it may have happened by the time something fails.
        RecordingSession session = new RecordingSession { DisplayRefusal = "COMException 0x800706BE" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() => service.OpenInOutlook(ItemId));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("MARKED READ", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AnItemThatCouldNotBeOpenedAtAll_StillProvesNothingWasDisplayed()
    {
        RecordingSession session = new RecordingSession { DisplayRefusal = ComErrorTokens.ItemNotFound };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() => service.OpenInOutlook(ItemId));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("nothing was displayed", failure.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- what Outlook shows

    [Fact]
    public void AFailedNavigation_AdmitsTheWindowMayHaveMovedAnyway()
    {
        // An Explorer may have been made and shown, the folder set and the search started by then.
        RecordingSession session = new RecordingSession { NavigationRefusal = "COMException 0x80004005" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() => service.GotoFolder(TestFolders.FolderId("Work", "Inbox")));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("MAY HAVE MOVED ANYWAY", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderOutlookCannotOpen_StillProvesTheWindowDidNotMove()
    {
        // The ID was good when it was read, and then Outlook would not open the folder.
        RecordingSession session = new RecordingSession { NavigationRefusal = "FolderNotFound" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.GotoFolder(TestFolders.FolderId("Work", "Gone")));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("nothing was opened or moved on screen", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AStoreIdThatNoStoreHas_IsRefusedBeforeTheWindowIsTouched()
    {
        RecordingSession session = new RecordingSession();
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        ArgumentException failure = Assert.Throws<ArgumentException>(
            () => service.GotoFolder(storeId: TestFolders.StoreId("Ghost")));

        Assert.Contains("No store in this Outlook profile has the ID", failure.Message, StringComparison.Ordinal);
        Assert.Equal(0, session.NavigationCalls);
    }

    [Fact]
    public void APerItemMoveTimeout_ReportsUnknownRatherThanNotMoved()
    {
        RecordingSession session = new RecordingSession { MoveTimeout = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveItemView item = Assert.Single(service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Archive")).Items);

        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unknown, item.Outcome);
        Assert.Contains("UNKNOWN", item.Error!, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnItemThatNeverGotItsTurn_ReportsUnchanged(bool archive)
    {
        // It waited behind an earlier request until its time was up and was never sent. It is the one time limit over a move
        // that proves that the mail stayed where it was.
        RecordingSession session = new RecordingSession { MoveBusy = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveItemView item = Assert.Single(archive
            ? service.ArchiveMail(new[] { ItemId }).Items
            : service.MoveMail(new[] { ItemId }, TestFolders.FolderId("Work", "Archive")).Items);

        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
        Assert.DoesNotContain("UNKNOWN", item.Error!, StringComparison.Ordinal);
        Assert.Contains("SweepFoldersNewerThan", item.Error!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ACallThatNeverGotItsTurn_SaysSoToTheAgent()
    {
        ModelContextProtocol.Protocol.CallToolResult result = await OutlookTools.GuardAsync<int>(
            CancellationToken.None, () => throw Busy(nameof(IOutlookSession.TryCreateNewDraft)));

        using JsonDocument parsed = JsonDocument.Parse(ErrorJson(result));
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("OutlookBusy", error.GetProperty("type").GetString());
        Assert.Equal(MutationOutcome.Unchanged, error.GetProperty("outcome").GetString());
        string advice = error.GetProperty("advice").GetString()!;
        Assert.StartsWith("Nothing was changed.", advice, StringComparison.Ordinal);
        Assert.Contains("those have to finish first", advice, StringComparison.Ordinal);
        Assert.Contains("outlook_health", advice, StringComparison.Ordinal);
    }

    private static OutlookBusyException Busy(string operation)
    {
        return new OutlookBusyException(operation, nameof(IOutlookSession.SweepFoldersNewerThan), 5_000);
    }

    [Fact]
    public void APerItemArchiveTimeout_ReportsUnknownToo()
    {
        // archive_mail handles the time limit of one mail in code of its own.
        RecordingSession session = new RecordingSession { ArchiveTimeout = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        MoveItemView item = Assert.Single(service.ArchiveMail(new[] { ItemId }).Items);

        Assert.False(item.Ok);
        Assert.Equal(MutationOutcome.Unknown, item.Outcome);
        Assert.Contains("UNKNOWN", item.Error!, StringComparison.Ordinal);
    }

    [Fact]
    public void ADerivedDraftWhoseSourceWasNeverOpened_ProvesNothingWasCreated()
    {
        // ItemNotFound comes from opening the source alone, before anything that can save a draft.
        RecordingSession session = new RecordingSession { CreateRefusal = ComErrorTokens.ItemNotFound };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.ReplyDraft(ItemId, "body"));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("no draft was created", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ADerivedDraftThatFailedAfterTheSave_SaysADraftMayExist()
    {
        RecordingSession session = new RecordingSession
        {
            CreateRefusal = "COMException 0x80004005",
            SavedDraftEntryId = DraftId,
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.ReplyDraft(ItemId, "body"));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.True(service.DraftRegistry.Contains(DraftId));
        Assert.Contains("ALREADY SAVED", failure.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- a send that did not go out, or may have

    [Fact]
    public void AnAbandonedSend_StopsNamingAStepItCannotKnowFailed()
    {
        // The failure can lie anywhere between the opening and Send(), so the answer names no step. That nothing was sent is
        // certain, because a failure of Send() itself comes back as another error.
        OperationOutcomeException failure = SendAndExpectFailure("COMException 0x80004005");

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.DoesNotContain("could not be re-opened", failure.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was sent", failure.Message, StringComparison.Ordinal);
        Assert.Contains("may have CHANGED the account the draft is sent from", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAbortedSend_SaysTheDraftsSendAccountWasRewritten()
    {
        // The account is written to the draft before it is read back, and nothing puts the old one back. The user has to know
        // that From may have changed.
        SendRefusedException refusal = Assert.Throws<SendRefusedException>(
            () => SendWithToken("SendIdentityVerificationFailed"));

        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("may have CHANGED the account the draft is sent from", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("ask the user to check From", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFailedSendCall_StillPointsAtTheOutbox()
    {
        // Of all failures of a send, this is the one where the mail may be in the Outbox already.
        OperationOutcomeException failure = SendAndExpectFailure("SendCallFailed:COMException 0x80004005");

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("Outbox", failure.Message, StringComparison.Ordinal);
    }

    private static OperationOutcomeException SendAndExpectFailure(string sendError)
    {
        return Assert.Throws<OperationOutcomeException>(() => SendWithToken(sendError));
    }

    /// <summary>
    /// Sends the way that asks the user first: the first call gives the confirm code, and the second sends with it and meets
    /// the failure.
    /// </summary>
    private static void SendWithToken(string sendError)
    {
        RecordingSession session = new RecordingSession { SendRefusal = sendError };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        SendOutcome issued = service.Send(ItemId);
        Assert.NotNull(issued.ConfirmToken);
        _ = service.Send(ItemId, issued.ConfirmToken);
    }

    [Fact]
    public void AKilledSend_StillSaysTheOutcomeIsUnknownAndNamesTheOutbox()
    {
        string message = MailService.DescribeSendOutcomeUnknown("Outlook did not respond");

        Assert.Contains("UNKNOWN", message, StringComparison.Ordinal);
        Assert.Contains("OUTBOX", message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Nothing was sent", message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- what the tool descriptions say

    /// <summary>
    /// The tools that can change something, written out. A list made from the same classification as the code uses would
    /// agree with every mistake in it.
    /// </summary>
    private static readonly string[] MutatingTools =
    {
        "save_attachment", "move_mail", "archive_mail", "open_in_outlook", "goto_folder",
        "show_search_results", "new_draft", "reply_draft", "replyall_draft", "forward_draft",
        "update_draft", "discard_draft", "send", "fix_search", "change_contacts", "undo_contact_changes",
    };

    [Fact]
    public void EveryToolThatCanChangeSomething_TeachesTheOutcomeField()
    {
        // An agent reads the field only when the description names it.
        List<string> missing = new List<string>();
        foreach (string tool in MutatingTools)
        {
            if (!DescriptionOf(tool).Contains("outcome:", StringComparison.Ordinal))
            {
                missing.Add(tool);
            }
        }

        Assert.True(missing.Count == 0, "the descriptions of these tools do not name the outcome field: " + string.Join(", ", missing));
    }

    [Fact]
    public void TheReadOnlyTools_DoNotCarryTheClause()
    {
        // They can only answer "unchanged", and the client cuts a description at 2048 characters, which search comes close
        // to.
        Assert.DoesNotContain("outcome:", DescriptionOf("search"), StringComparison.Ordinal);
        Assert.DoesNotContain("outcome:", DescriptionOf("read"), StringComparison.Ordinal);
    }

    [Fact]
    public void DiscardDraft_StopsPromisingThatAFailureIsAlwaysANoOp()
    {
        // A refusal always says so. A COM failure during the delete leaves the outcome unknown, and the description has to
        // say that too.
        string description = DescriptionOf("discard_draft");

        Assert.Contains("never silently does nothing", description, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", description, StringComparison.Ordinal);
        Assert.Contains("Deleted Items rather than assuming nothing happened", description, StringComparison.Ordinal);

        Assert.Contains("A failure before the delete says the draft was NOT deleted", description, StringComparison.Ordinal);
    }

    private static string DescriptionOf(string toolName)
    {
        foreach (MethodInfo method in typeof(OutlookTools).GetMethods(BindingFlags.Public | BindingFlags.Static))
        {
            foreach (object attribute in method.GetCustomAttributes(inherit: false))
            {
                if (string.Equals(attribute.GetType().Name, "McpServerToolAttribute", StringComparison.Ordinal)
                    && string.Equals(
                        (string?)attribute.GetType().GetProperty("Name")?.GetValue(attribute), toolName, StringComparison.Ordinal))
                {
                    return method
                        .GetCustomAttributes(typeof(System.ComponentModel.DescriptionAttribute), inherit: false)
                        .Cast<System.ComponentModel.DescriptionAttribute>()
                        .Single()
                        .Description;
                }
            }
        }

        throw new InvalidOperationException("No tool named '" + toolName + "', so this test proves nothing.");
    }

    // ---------------------------------------------------------------- support

    /// <summary>
    /// A session that refuses the operation a test names, in the way the COM session does: null, and a token without any
    /// content in the <c>error</c> out parameter, with the other out parameters filled as the real one fills them.
    /// </summary>
    private sealed class RecordingSession
    {
        internal RecordingSession()
        {
            AsSession = ForwardingSession.Create(Handle);
        }

        internal IOutlookSession AsSession { get; }

        internal string? CreateRefusal { get; set; }

        internal string? SavedDraftEntryId { get; set; }

        internal string? DiscardRefusal { get; set; }

        internal string? MoveRefusal { get; set; }

        internal string? DescribedRefusal { get; set; }

        internal int MoveCalls { get; private set; }

        internal int NavigationCalls { get; private set; }

        internal string? AttachmentRefusal { get; set; }

        internal string? LeftPath { get; set; }

        internal string? SavedPath { get; set; }

        internal int AttachmentCalls { get; private set; }

        internal List<string?> AttachmentFolders { get; } = new();

        internal string? DisplayRefusal { get; set; }

        internal string? NavigationRefusal { get; set; }

        internal bool MoveTimeout { get; set; }

        internal bool MoveBusy { get; set; }

        internal bool ArchiveTimeout { get; set; }

        internal string? SendRefusal { get; set; }

        private static ComDraftInfo Snapshot()
        {
            return new ComDraftInfo(
                DraftId, "Work", "store-work", "Drafts", "folder-drafts", "A subject",
                "someone@example.com", null, "conv-1", Array.Empty<ComRecipientInfo>(), "A subject");
        }

        private object? Handle(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());

                case nameof(IOutlookSession.TryDescribeFolder):
                    ComFolderDetail? described = TestFolders.Describe(args);
                    return described == null || DescribedRefusal == null
                        ? described
                        : new ComFolderDetail(
                            described.EntryId, described.Name, described.PathSegments, described.StoreDisplayName,
                            described.StoreEntryId, described.RootFolderEntryId, 0, null, null, false, DescribedRefusal);

                case nameof(IOutlookSession.TryCreateNewDraft):
                case nameof(IOutlookSession.TryCreateDerivedDraft):
                    ProxyArgs.SetOut(method, args, "savedDraftEntryId", SavedDraftEntryId);
                    if (CreateRefusal != null)
                    {
                        ProxyArgs.SetOut(method, args, "error", CreateRefusal);
                        return null;
                    }

                    return new ComDraftCreateResult(Snapshot(), true, false, false, null, false);

                case nameof(IOutlookSession.TryDiscardDraft):
                    if (DiscardRefusal != null)
                    {
                        ProxyArgs.SetOut(method, args, "error", DiscardRefusal);
                        return null;
                    }

                    return new ComDraftDiscardResult(DraftId, DraftId, "Work", "Drafts", "Deleted Items", "A subject");

                case nameof(IOutlookSession.TryMoveItemToFolder):
                    MoveCalls++;
                    if (MoveBusy)
                    {
                        throw Busy(method.Name);
                    }

                    if (MoveTimeout)
                    {
                        // What a COM host that was ended looks like to its parent: no answer, and no word of what was done.
                        throw new TimeoutException("Outlook did not respond to 'TryMoveItemToFolder' within 240000 ms.");
                    }

                    if (MoveRefusal != null)
                    {
                        ProxyArgs.SetOut(method, args, "error", MoveRefusal);
                        return null;
                    }

                    return new ComMoveItemResult(ItemId, ItemId, "Work", "Inbox", "Archive", Array.Empty<string>());

                case nameof(IOutlookSession.TrySaveAttachment):
                    AttachmentCalls++;
                    AttachmentFolders.Add((string?)args![3]);

                    // An out parameter of a value type has to be filled: DispatchProxy gives the array with null in every out
                    // slot, and null for the long sizeBytes makes the proxy throw.
                    ProxyArgs.SetOut(method, args, "sizeBytes", 0L);
                    ProxyArgs.SetOut(method, args, "leftPath", LeftPath);
                    ProxyArgs.SetOut(method, args, "error", AttachmentRefusal);
                    return SavedPath;

                case nameof(IOutlookSession.TryGetMailInfo):
                    return Snapshot();

                case nameof(IOutlookSession.TryResolveArchiveFolder):
                case nameof(IOutlookSession.TryResolveOrCreateArchiveFolder):
                    return new ComArchiveFolderInfo("Work", "store-work", "folder-archive", "Archive", "Archive", "designated");

                case nameof(IOutlookSession.TryMoveItemToFolderId):
                    if (MoveBusy)
                    {
                        throw Busy(method.Name);
                    }

                    if (ArchiveTimeout)
                    {
                        throw new TimeoutException("Outlook did not respond to 'TryMoveItemToFolderId' within 240000 ms.");
                    }

                    return new ComMoveItemResult(ItemId, ItemId, "Work", "Inbox", "Archive", Array.Empty<string>());

                case nameof(IOutlookSession.TryGetSendableDraftState):
                    return new ComSendableDraftState(
                        ItemId, "store-work", "Work", "Drafts", "A subject", false, "body",
                        "me@example.com", Array.Empty<ComRecipientInfo>());

                case nameof(IOutlookSession.TrySaveOpenDraft):
                    return false; // no window shows it

                case nameof(IOutlookSession.TrySendDraft):
                    ProxyArgs.SetOut(method, args, "error", SendRefusal);
                    return null;

                case nameof(IOutlookSession.TryDisplayItem):
                    ProxyArgs.SetOut(method, args, "error", DisplayRefusal);
                    return null;

                case nameof(IOutlookSession.TryGotoFolder):
                case nameof(IOutlookSession.TryShowSearchResults):
                    NavigationCalls++;
                    ProxyArgs.SetOut(method, args, "error", NavigationRefusal);
                    return null;

                default:
                    return null;
            }
        }
    }
}
