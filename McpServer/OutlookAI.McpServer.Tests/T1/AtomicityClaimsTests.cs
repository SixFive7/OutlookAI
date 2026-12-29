using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every sentence in this product that says something did NOT happen, pinned.
/// <para>
/// THE DEFECT THIS FILE EXISTS FOR. A read-only audit on 2026-08-19 enumerated the 31 claims
/// of atomicity or non-effect the product makes and found sixteen of them wrong - all wrong
/// the same way. A sentence written for the refusals it sat next to had been attached to a
/// catch-all that reached much further, so a call that failed AFTER changing mail reported
/// that nothing had changed. Nothing in the suite could notice, because the claim lived only
/// in prose and prose is the one thing no test checks by accident.
/// </para>
/// <para>
/// The sharpest example is the reason this file leads with it. <c>db34923</c> corrected
/// <c>update_draft</c>'s message so an unclassified COM failure stops claiming "Nothing was
/// changed", and pinned it - by asserting on <c>refusal.Message</c>. One layer up, the tool
/// surface attached a single advice string to every reason code, so the payload that reached
/// the wire said UNKNOWN in its message and "Nothing was changed or deleted." in its advice.
/// The fix had been undone before it shipped, by a field nothing asserted on.
/// </para>
/// <para>
/// No Outlook and no mailbox anywhere in this file.
/// </para>
/// </summary>
public sealed class AtomicityClaimsTests
{
    /// <summary>A plausible bare EntryID: hex, even length, long enough to be accepted as one.</summary>
    private const string DraftId = "AB01CD02EF03AB04CD05EF06AB07CD08EF09AB10CD11EF12AB13CD14EF15AB16CD17EF18AB19CD20"
        + "EF21AB22CD23EF24AB25CD26EF27AB28CD29EF30AB31CD32EF33AB34CD35EF36AB37CD38EF39AB40";

    private const string ItemId = "01AA02BB03CC04DD05EE06FF07AA08BB09CC10DD11EE12FF13AA14BB15CC16DD17EE18FF19AA20BB"
        + "21CC22DD23EE24FF25AA26BB27CC28DD29EE30FF31AA32BB33CC34DD35EE36FF37AA38BB39CC40DD";

    // ---------------------------------------------------------------- row 1: the advice that undid a shipped fix

    [Fact]
    public void AnInterruptedUpdate_DoesNotClaimNothingChanged_InItsADVICEEither()
    {
        // THE ASSERTION THAT WAS MISSING. The message was pinned and the advice was not, so
        // one payload carried both answers to the same question.
        string advice = OutlookTools.DraftRefusalAdvice(MailService.ComFailureRefusal);

        Assert.DoesNotContain("Nothing was changed", advice, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", advice, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unknown, OutlookTools.DraftRefusalOutcome(MailService.ComFailureRefusal));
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
        // The other half, and it matters just as much: every named refusal IS decided before
        // the first write - or, for edit_not_kept, by reading the saved draft and finding it as it
        // was - so removing the claim from all of them would be a different bug: an agent told to
        // go looking for changes that provably were not made.
        Assert.Contains("Nothing was changed or deleted", OutlookTools.DraftRefusalAdvice(reason), StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, OutlookTools.DraftRefusalOutcome(reason));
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
        // Inherited from ComSessionOperations and worth pinning here too: the failure mode of
        // adding a contract method without classifying it must be an over-cautious answer,
        // never a false "nothing happened".
        Assert.Equal(MutationOutcome.Unknown, MutationOutcome.ForInterrupted("TryInventANewOperation"));
        Assert.Equal(MutationOutcome.Applied, MutationOutcome.ForCompleted("TryInventANewOperation"));
    }

    [Fact]
    public void AnAnswerTooLargeToReturn_NeverSaysNothingWasChangedOverAMutation()
    {
        // Row 3: the only claim in the product that asserted a mutation both happened and did
        // not. The work runs to completion and only the FRAMING of the reply fails, so
        // "the work itself succeeded and nothing was changed" was self-contradictory.
        string mutating = MutationOutcome.DescribeAnswerLost(nameof(IOutlookSession.TryCreateNewDraft));

        Assert.DoesNotContain("nothing was changed", mutating, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("SUCCEEDED", mutating, StringComparison.Ordinal);
        Assert.Contains("do NOT repeat it", mutating, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Applied, MutationOutcome.ForCompleted(nameof(IOutlookSession.TryCreateNewDraft)));

        // A read keeps the old, true, sentence.
        string reading = MutationOutcome.DescribeAnswerLost(nameof(IOutlookSession.SweepFoldersNewerThan));
        Assert.Contains("nothing was changed", reading, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, MutationOutcome.ForCompleted(nameof(IOutlookSession.SweepFoldersNewerThan)));
    }

    [Fact]
    public void ABareComFailure_StopsSayingRetry_WhenTheCallChangesMail()
    {
        // Row 15. "Outlook rejected the operation; check outlook_health and retry" was the
        // advice for everything alike, including a send.
        Assert.Contains("retry", OutlookTools.ComFailureAdvice(nameof(IOutlookSession.TryReadItem)), StringComparison.OrdinalIgnoreCase);

        string mutating = OutlookTools.ComFailureAdvice(nameof(IOutlookSession.TrySendDraft));
        Assert.Contains("UNKNOWN", mutating, StringComparison.Ordinal);
        Assert.Contains("do not", mutating, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void AFailureThatCannotBeAttributed_StatesNoOutcomeAtAll()
    {
        // Absent is deliberately NOT the same as "unchanged": a request that dispatched no
        // COM call may still have failed for a reason this server cannot classify, and
        // guessing "unchanged" is exactly the habit the whole audit was about.
        string advice = OutlookTools.ComFailureAdvice(null);

        Assert.Contains("whether anything was changed is not known", advice, StringComparison.Ordinal);
        Assert.DoesNotContain("CHANGES mail and it did not answer", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void AKilledMutation_IsNotToldThatTheNextCallStartsClean_AndNothingElse()
    {
        // Row 7. The deadline path is the COMMON way out of a killed child and it was the one
        // without the treatment: nine tools got "the next call starts clean", a statement
        // about the HOST that reads as a statement about the mail.
        string mutating = OutlookTools.TimeoutAdvice(nameof(IOutlookSession.TryMoveItemToFolder));

        Assert.Contains("UNKNOWN", mutating, StringComparison.Ordinal);
        Assert.Contains("look at the current state", mutating, StringComparison.Ordinal);

        string reading = OutlookTools.TimeoutAdvice(nameof(IOutlookSession.SweepFoldersNewerThan));
        Assert.DoesNotContain("UNKNOWN", reading, StringComparison.Ordinal);
        Assert.DoesNotContain("look at the current state", reading, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAnswerTooLarge_StopsInvitingASecondMutation()
    {
        // Row 3's tool-layer half. "The SAME call will be refused again" is right for
        // a search and, over an operation that already ran and changed mail, is an
        // instruction to do it twice for nothing.
        string mutating = OutlookTools.ResponseTooLargeAdvice(nameof(IOutlookSession.TryUpdateDraft));

        Assert.DoesNotContain("The SAME call will be refused again", mutating, StringComparison.Ordinal);
        Assert.Contains("SUCCEEDED", mutating, StringComparison.Ordinal);

        string reading = OutlookTools.ResponseTooLargeAdvice(nameof(IOutlookSession.SweepFoldersNewerThan));
        Assert.Contains("The SAME call will be refused again", reading, StringComparison.Ordinal);
        Assert.Contains("ask for less", reading, StringComparison.Ordinal);
    }

    [Fact]
    public void AnInterruptedRequestsOutcome_TravelsOnTheExceptionThatCarriesTheMessage()
    {
        // Row 24 is the site the audit called the model and its wording is untouched. What it
        // gained is the machine-readable half, because only the raising site knows the
        // operation. A host that could not be started took no request, so the other constructor
        // says that nothing was changed.
        Assert.Equal(
            MutationOutcome.Unknown,
            new ComHostUnavailableException("interrupted", MutationOutcome.Unknown).Outcome);
        Assert.Equal(MutationOutcome.Unchanged, new ComHostUnavailableException("could not start").Outcome);
    }

    // ---------------------------------------------------------------- row 2: the discard claim

    [Fact]
    public void AnInterruptedDiscard_StopsClaimingNothingWasChanged()
    {
        // The route that is open is Delete() itself, sitting bare in TryDiscardDraft's outer
        // try - NOT the post-delete re-locate, which has its own catch for every COM-failure
        // type. Either way the sentence "Nothing was changed" was unassertable.
        RecordingSession session = new RecordingSession { DiscardRefusal = "COMException 0x800706BE" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        service.DraftRegistry.Register(DraftId);
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(MailService.ComFailureRefusal, refusal.Reason);
        Assert.DoesNotContain("Nothing was changed", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("DELETED ITEMS", refusal.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(MutationOutcome.Unknown, OutlookTools.DraftRefusalOutcome(refusal.Reason));
    }

    // ---------------------------------------------------------------- row 5: the orphan draft

    [Fact]
    public void ACreateThatFailedAfterTheSave_LeavesADraftDiscardDraftCanReach()
    {
        // THE BEHAVIOURAL HALF. Save() commits the draft and four COM steps follow it; a
        // failure in any of them used to end with the caller never learning the id, so the
        // orphan was out of reach of the only cleanup tool the product has - discard_draft
        // refuses anything not in this registry.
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
        // The COM layer could not read the id back, which is itself a COM failure - so the
        // weaker sentence is the honest one, and it must still send the caller looking.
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
        // Decided before anything is created, so this one keeps the strong claim. Removing it
        // everywhere would be the opposite failure.
        RecordingSession session = new RecordingSession { CreateRefusal = "AccountNotFound" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.NewDraft("nobody@example.com", "them@example.com", null, "A subject", "body"));

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("Nothing was created", failure.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- row 6: a refused target moves nothing

    [Fact]
    public void AMoveIntoDeletedItems_IsRefusedForTheWholeCall_BeforeAnyItemIsTouched()
    {
        // Row 6 was a move by PATH with create_folder:true, which made 'foo' inside Deleted Items and
        // then refused the move. Since Q134 (i) move_mail creates nothing and its target is a folder ID,
        // opened and checked ONCE before any item: a refused target refuses the call with nothing moved.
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

    // ---------------------------------------------------------------- rows 4 and 16: Ok is a boolean over three states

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
        // Decision A's fail-closed rule: the guard could not establish where Deleted Items or
        // the Outbox is, so it refused - before Move() - and the reply must say so rather than
        // send the caller looking for a move that cannot have happened.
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
        // The Drafts gate's own unreadable answer. Unnamed, it would fall into the catch-all and
        // tell the caller the draft MAY have been deleted; named as not_in_drafts_folder, it
        // would claim something the gate never established.
        RecordingSession session = new RecordingSession { DiscardRefusal = code };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        service.DraftRegistry.Register(DraftId);
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(reason, refusal.Reason);
        Assert.Contains(why, refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("does not stand in a Drafts folder", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, OutlookTools.DraftRefusalOutcome(refusal.Reason));
    }

    // ---------------------------------------------------------------- Q96: what a failed draft call may claim

    [Fact]
    public void ANewDraftWhoseDraftsLookupFailed_SaysNoDraftWasCreated_NotThatOneMayHaveBeenSaved()
    {
        // Q96 (iii). The Drafts lookup comes before Outlook is given anything to save, so "a
        // draft may have been saved - check Drafts before retrying" was a claim that cannot be
        // true there. What is known is said instead: no draft, so a retry cannot leave a second.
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
        // Q96 (iii), "check the other draft tools for the same wording": Reply()/Forward()
        // failing, or the account pin, came before anything that can save a draft, and the
        // reply and forward tools said "a draft may have been saved" over it too.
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

    // ---------------------------------------------------------------- Q234 (b): Outlook went away while the draft was made

    /// <summary>
    /// The opening every route gives a draft whose Outlook went away under it: the chat's wording of 2026-12-15, decided
    /// under the maintainer's rule, because a failed call cannot tell a crash from a close. Written out here, not taken
    /// from <see cref="MailService.DescribeOutlookWentAway"/>, so a change to the words fails this file.
    /// </summary>
    private const string OutlookWentAway = "Outlook went away (it crashed or was closed) while the draft was being made";

    [Theory]
    [InlineData("new")]
    [InlineData("reply")]
    [InlineData("forward")]
    public void ADraftWhoseOutlookWentAwayBeforeTheCompose_SaysSoPlainly_AndThatNoDraftWasSaved(string tool)
    {
        // Q234 (b), decided on the maintainer's behalf 2026-11-30. The hunts of November saw Outlook crash inside Reply()
        // and Forward() themselves (runbook section 4.15), and the agent was told only that "the draft could not be created".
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
        // The detached reference the exit watcher leaves when it releases a dead Outlook's objects mid-call.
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
        // E_FAIL is Outlook refusing a call while it runs: Outlook did not go away, and saying so would send the agent
        // and its user after the wrong thing.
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

        // A missing member was seen with Outlook exiting, and also comes from a live Outlook: no crash is claimed on it.
        Assert.False(ComGateway.DescribesOutlookEnded(ComObjects.DescribeFailure(new MissingMemberException("x"))));
        Assert.False(ComGateway.DescribesOutlookEnded(null));
        Assert.False(ComGateway.DescribesOutlookEnded("unknown"));
        Assert.False(ComGateway.DescribesOutlookEnded("COMException 0x8007"));
    }

    // ---------------------------------------------------------------- Q96 question 4 (b): a discard that failed before its delete

    [Fact]
    public void ADiscardThatFailedBeforeTheDelete_SaysTheDraftWasNotDeleted_AndItsOutcomeIsUnchanged()
    {
        // Reading the draft, its folder or its store failed - the delete was never issued, so
        // "whether the draft was deleted is UNKNOWN - look in Deleted Items" was a claim that
        // cannot be true there. What is known is said instead, and the outcome field agrees.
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
        Assert.Equal(MutationOutcome.Unchanged, OutlookTools.DraftRefusalOutcome(refusal.Reason));
        Assert.Contains("Nothing was changed or deleted", OutlookTools.DraftRefusalAdvice(refusal.Reason), StringComparison.Ordinal);
    }

    [Fact]
    public void ADiscardThatFailedFromTheDeleteOn_StaysUnknown()
    {
        // The control: a bare COM failure is the catch-all past the marker, where the delete may
        // have run - so it keeps the UNKNOWN wording and the unknown outcome.
        RecordingSession session = new RecordingSession { DiscardRefusal = "COMException 0x800706BE" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        service.DraftRegistry.Register(DraftId);
        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(MailService.ComFailureRefusal, refusal.Reason);
        Assert.Contains("WHETHER THE DRAFT WAS DELETED IS UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("NOT deleted", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unknown, OutlookTools.DraftRefusalOutcome(refusal.Reason));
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
        // The COM half that feeds the two markers (Q96 (iii) and question 4 (b)): below the
        // marker the bare COM description, as it always was; above it the token that lets the
        // service say nothing happened. The markers themselves are pinned in the source
        // (ReadOnlyFolderLookupTests), because no T1 test can run the COM sequence.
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

        // The cross-store retry keys on ItemNotFound by exact match; a draft token must never
        // look like "the item was not opened", or a failure after a draft was made would fan out.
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
        // Row 16. Every named code is decided before Move() runs; the catch-all is not, so
        // "check outlook_health and retry" was advice to repeat a move that may already have
        // happened - against an EntryID a successful move has already invalidated.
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

        // The claim holds as long as the mark is set right at the one call that moves, and both movers go through it.
        string[] source = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.Core", "Com", "OutlookComSession.cs")));
        string move = SourceText.CodeOnly(SourceText.MemberBody(source, "private static ComMoveItemResult ExecuteMove(", "        ", "OutlookComSession.cs"));
        int mark = move.IndexOf("started = true;", StringComparison.Ordinal);
        Assert.True(mark >= 0);
        Assert.StartsWith("moved = mail.Move(target);", move[(mark + "started = true;".Length)..].Trim(), StringComparison.Ordinal);
        Assert.Equal(1, source.Count(line => line.Contains(".Move(target)", StringComparison.Ordinal)));
        Assert.Equal(2, source.Count(line => line.Contains("capturedError = FailureOfChange(started, ex);", StringComparison.Ordinal)));
    }

    [Fact]
    public void AMoveThatHappenedAndCouldNotBeAudited_IsReportedAsApplied()
    {
        // The case no wording could repair: Ok=false over an item that MOVED. The message has
        // always said so and it travelled through a field documented as "nothing was moved
        // for this item".
        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome("TargetIsStoreRoot"));
        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome("CrossStoreTarget:Work"));
        Assert.Equal(MutationOutcome.Unknown, MailService.MoveFailureOutcome(null));
        Assert.Equal(MutationOutcome.Unknown, MailService.MoveFailureOutcome("COMException 0x80004005"));
    }

    // ---------------------------------------------------------------- rows 11 and 14

    [Fact]
    public void AFailedAttachmentSave_NamesThePathAPartialFileWouldBeAt()
    {
        // The folder is a name inside the download folder (Q198 (a)): it is checked on the disk,
        // read-only, and never made - the session here is a stand-in that writes nothing.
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
        // Never its final path: that is a \\server\share path when the download folder stands on a network share, which
        // the COM host's own check refuses, so that every save there failed.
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
        // Q198 (a): the server decides it, on the disk and before the COM host is asked anything -
        // so the refusal cannot have opened an item, fanned out to another store or written a byte.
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
        // The other place a refusal comes from: the COM host, which checks the folder again before
        // it opens the item, and the writer, which checks it before it makes or writes anything.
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
        // Display() is the LAST call in the sequence, so a failure reported over it is
        // precisely the case where it may already have happened.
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

    // ---------------------------------------------------------------- the function the audit left unread

    [Fact]
    public void AFailedNavigation_AdmitsTheWindowMayHaveMovedAnyway()
    {
        // BuildNavigationError was the one function section 5 of the audit deprioritised and
        // never read. Read: its catch-all sits after an Explorer may have been CREATED and
        // shown, after CurrentFolder was set, and for show_search_results after Search() was
        // issued - so "Outlook could not show the requested view" was the same defect.
        RecordingSession session = new RecordingSession { NavigationRefusal = "COMException 0x80004005" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() => service.GotoFolder(TestFolders.FolderId("Work", "Inbox")));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("MAY HAVE MOVED ANYWAY", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderOutlookCannotOpen_StillProvesTheWindowDidNotMove()
    {
        // The folder's ID was good a moment ago (it was read), and Outlook then would not open it.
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
        // Row 26's message has said the outcome is UNKNOWN since the batch-budget work; it
        // travelled through a field documented as "nothing was moved for this item". The
        // message and the field now agree.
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
        // It waited behind an earlier request until its time was up, and was never sent: the one way out of a
        // time limit over a move that proves the mail stayed where it was.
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
        // archive_mail keeps its own copy of the per-item timeout arm, on its own COM call,
        // and a test that drove only move_mail left it unguarded. Proved by mutation rather
        // than assumed: reverting archive's outcome to "unchanged" passed the whole suite
        // while reverting move's did not.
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
        // ItemNotFound is set at GetItemFromID and nowhere else, so it proves the negative - and
        // since Q96 (iii) it is not the only one: DraftNotStarted marks every failure before the
        // compose. Everything after that may have saved a draft by the time it fails.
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

    // ---------------------------------------------------------------- rows 9 and 10: the send path's two wrinkles

    [Fact]
    public void AnAbandonedSend_StopsNamingAStepItCannotKnowFailed()
    {
        // Row 9. "The draft could not be re-opened for sending" named ONE step out of the
        // whole sequence and named the wrong one: this is the catch-all, so the failure can
        // be anywhere between the open and the moment before Send(). "Nothing was sent"
        // survives the audit and is why the outcome is unchanged - Send() has its own catch,
        // which is what makes the negative provable rather than hoped for.
        OperationOutcomeException failure = SendAndExpectFailure("COMException 0x80004005");

        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.DoesNotContain("could not be re-opened", failure.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was sent", failure.Message, StringComparison.Ordinal);
        Assert.Contains("may have CHANGED the account the draft is sent from", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAbortedSend_SaysTheDraftsSendAccountWasRewritten()
    {
        // Row 10. "Nothing was sent" was true and was never the misleading half. What was
        // missing is that the abort is not a no-op on the DRAFT: SendUsingAccount is written
        // to the item BEFORE the readback that failed, and no path restores it.
        SendRefusedException refusal = Assert.Throws<SendRefusedException>(
            () => SendWithToken("SendIdentityVerificationFailed"));

        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("may have CHANGED the account the draft is sent from", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("ask the user to check From", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFailedSendCall_StillPointsAtTheOutbox()
    {
        // Unchanged by this pass and pinned so it stays that way: Outlook answering with an
        // error from Send() is the one send failure where the mail may already be queued.
        OperationOutcomeException failure = SendAndExpectFailure("SendCallFailed:COMException 0x80004005");

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("Outbox", failure.Message, StringComparison.Ordinal);
    }

    private static OperationOutcomeException SendAndExpectFailure(string sendError)
    {
        return Assert.Throws<OperationOutcomeException>(() => SendWithToken(sendError));
    }

    /// <summary>
    /// Drives the real send flow against a stand-in, the way that asks the user first: the
    /// first call gives the confirm code, the second sends with it and reaches the failure
    /// the test is about.
    /// </summary>
    private static void SendWithToken(string sendError)
    {
        RecordingSession session = new RecordingSession { SendRefusal = sendError };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        SendOutcome issued = service.Send(ItemId);
        Assert.NotNull(issued.ConfirmToken);
        _ = service.Send(ItemId, issued.ConfirmToken);
    }

    // ---------------------------------------------------------------- row 25: the send path, confirmed

    [Fact]
    public void AKilledSend_StillSaysTheOutcomeIsUnknownAndNamesTheOutbox()
    {
        // The send path comes out of the audit CONFIRMED rather than fixed - Send() is the
        // last call in the sequence and has its own catch, which is what makes "Nothing was
        // sent" provable elsewhere on that path rather than hoped for. Pinned here so the
        // sweep that changed its neighbours leaves a record that this one was checked.
        string message = MailService.DescribeSendOutcomeUnknown("Outlook did not respond");

        Assert.Contains("UNKNOWN", message, StringComparison.Ordinal);
        Assert.Contains("OUTBOX", message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Nothing was sent", message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- the descriptions that teach it

    /// <summary>
    /// The tools that can change something. Named rather than derived, deliberately:
    /// deriving the list from the same classification the code uses would make this test
    /// agree with any mistake that classification makes.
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
        // A field nothing reads is cost with no benefit, and the only thing that makes an
        // agent read it is the description. Without this, removing the clause is invisible:
        // DescriptionBudgetCiTests measures sizes and asserts nothing about content.
        List<string> missing = new List<string>();
        foreach (string tool in MutatingTools)
        {
            if (!DescriptionOf(tool).Contains("outcome:", StringComparison.Ordinal))
            {
                missing.Add(tool);
            }
        }

        Assert.True(missing.Count == 0, "these tools no longer teach the outcome field: " + string.Join(", ", missing));
    }

    [Fact]
    public void TheReadOnlyTools_DoNotCarryTheClause()
    {
        // The other half: they can only ever answer "unchanged", and search is the one
        // description already close to the client's measured 2048-code-unit cut.
        Assert.DoesNotContain("outcome:", DescriptionOf("search"), StringComparison.Ordinal);
        Assert.DoesNotContain("outcome:", DescriptionOf("read"), StringComparison.Ordinal);
    }

    [Fact]
    public void DiscardDraft_StopsPromisingThatAFailureIsAlwaysANoOp()
    {
        // "it never silently does nothing" is true of REFUSALS and was silently untrue of
        // failures: a COM failure during the delete leaves the outcome unknown.
        string description = DescriptionOf("discard_draft");

        Assert.Contains("never silently does nothing", description, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", description, StringComparison.Ordinal);
        Assert.Contains("Deleted Items rather than assuming nothing happened", description, StringComparison.Ordinal);

        // Q96 question 4 (b): the one case where the negative IS known is taught too.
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

        throw new InvalidOperationException("No tool named '" + toolName + "' - this test can no longer prove anything.");
    }

    // ---------------------------------------------------------------- support

    /// <summary>
    /// A session that refuses whichever operation the test is about, in exactly the shape the
    /// COM layer refuses it: a null return plus a content-free token in the <c>error</c> out
    /// parameter, with the other out parameters filled in the way the real one fills them.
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

                    return new ComDraftCreateResult(Snapshot(), true, false, 0, 0, false, null, false);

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
                        // What a killed COM host looks like from the parent: no answer, and
                        // no report of what was applied.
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

                    // A VALUE-TYPE out parameter has to be filled explicitly: DispatchProxy
                    // hands the args array to Invoke with null in every out slot, so leaving
                    // sizeBytes alone unboxes null into a long and the proxy throws.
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
