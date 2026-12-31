// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Phase-5 T2 live tests of send (v3.MD D4/L5; Q257, decided by the maintainer 2026-12-21): the two ways
/// through, and what keeps a draft from going out twice.
/// <list type="bullet">
/// <item>A call with neither a confirm code nor the user's words sends nothing and shows the mail - its
/// recipients, subject and text - with a code; the code fits only its own draft, as it is, and a changed
/// draft refuses it.</item>
/// <item>The code still sends after more than two minutes - the token it replaced expired at 120 s - and
/// a call repeated after the send sends nothing.</item>
/// <item>One call with the user's words sends; the same call repeated sends nothing, and one copy
/// arrives.</item>
/// <item>A draft open on screen keeps its code past Outlook's own autosave, three minutes by default, and
/// no compose window stays open after the send.</item>
/// <item>What stands unsaved in a draft's open window is saved first, shown in the preview, which says so, and is what goes
/// out; what changed after the preview needs another one.</item>
/// <item>A draft discard_draft put in Deleted Items is shown as thrown away, a call with the user's words is
/// held back once, and the same call sends it (277, decided by the maintainer 2026-12-28).</item>
/// </list>
/// Every mail goes from the test hub to the test hub, through the guest's loopback mail sink (S2/D20), and
/// every artifact is tagged, marker'd and deleted after the asserts (S3).
/// </summary>
[Collection(LiveCollections.Phase5)]
[Trait("Category", "Live")]
public sealed class LiveSendTests
{
    /// <summary>The user's words the one-call tests pass, as a user would write them.</summary>
    private const string UserWords = "Send it yourself when it is done, don't ask me.";

    /// <summary>Longer than the 120 s the confirm token used to live, with room for a slow guest.</summary>
    private static readonly TimeSpan PastTheOldTokenLife = TimeSpan.FromSeconds(130);

    /// <summary>
    /// Longer than Outlook's AutoSave interval for an open compose window, three minutes by default
    /// (File, Options, Mail, "Automatically save items that have not been sent after this many minutes").
    /// </summary>
    private static readonly TimeSpan PastOutlooksAutosave = TimeSpan.FromSeconds(200);

    /// <summary>How long a second copy is waited for once the first has arrived.</summary>
    private static readonly TimeSpan SecondCopyWait = TimeSpan.FromSeconds(45);

    private readonly LivePhase5Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSendTests(LivePhase5Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    public void APreview_SendsNothing_ShowsTheMail_AndItsCodeFitsOnlyThatDraftAsItIs()
    {
        int auditBefore = CountAuditLines();
        var draftIds = new List<string>();
        try
        {
            string subjectA = _fixture.TaggedSubject("neg-a");
            DraftOutcome draftA = NewDraft(subjectA, "Negative-test draft A body " + Marker, display: false);
            draftIds.Add(draftA.EntryId);
            DraftOutcome draftB = NewDraft(_fixture.TaggedSubject("neg-b"), "Negative-test draft B body " + Marker, display: false);
            draftIds.Add(draftB.EntryId);

            // --- The preview: nothing sent, the mail shown, and the code.
            SendOutcome previewA = Service.Send(draftA.EntryId);
            Assert.Equal("confirmation_required", previewA.Status);
            Assert.False(previewA.Sent);
            Assert.Equal(MailService.SendPreviewWarning, previewA.Warning);
            Assert.StartsWith(SendApproval.CodePrefix, previewA.ConfirmToken!, StringComparison.Ordinal);
            Assert.Equal(draftA.EntryId, previewA.EntryId, ignoreCase: true);
            Assert.Equal(Hub, previewA.Store, ignoreCase: true);
            Assert.Equal(Hub, previewA.Account, ignoreCase: true);
            Assert.Equal(subjectA, previewA.Subject);
            Assert.Contains(previewA.Recipients!, r => string.Equals(r.Address, Hub, StringComparison.OrdinalIgnoreCase));
            Assert.Contains("Negative-test draft A body " + Marker, previewA.Body!, StringComparison.Ordinal);
            Assert.Equal(previewA.Body!.Length, previewA.BodyTotalChars);
            Assert.Null(previewA.BodyTruncated);
            _output.WriteLine($"preview: code {previewA.ConfirmToken}, {previewA.BodyTotalChars} chars of text shown, account={previewA.Account}");

            // The code is the draft's own: asked again, the same code - nothing was used up.
            Assert.Equal(previewA.ConfirmToken, Service.Send(draftA.EntryId).ConfirmToken);

            // --- A's code on draft B, and a code nobody gave: neither is B's.
            Assert.NotEqual(previewA.ConfirmToken, Service.Send(draftB.EntryId).ConfirmToken);
            Assert.Equal("wrong_confirm_token", Assert.Throws<SendRefusedException>(
                () => Service.Send(draftB.EntryId, previewA.ConfirmToken)).Reason);
            Assert.Equal("wrong_confirm_token", Assert.Throws<SendRefusedException>(
                () => Service.Send(draftA.EntryId, "confirm-ffffffff-ffffffffffffffff")).Reason);

            // --- A changed draft refuses the code it was shown with, and its new preview shows the change.
            LiveOutlookTestMailer.AppendToDraftBody(Hub, draftA.EntryId, Marker, "\r\nModified after the preview.");
            SendRefusedException changed = Assert.Throws<SendRefusedException>(
                () => Service.Send(draftA.EntryId, previewA.ConfirmToken));
            Assert.Equal("draft_changed", changed.Reason);
            Assert.Contains("Nothing was sent", changed.Message, StringComparison.Ordinal);
            SendOutcome reshown = Service.Send(draftA.EntryId);
            Assert.NotEqual(previewA.ConfirmToken, reshown.ConfirmToken);
            Assert.Contains("Modified after the preview.", reshown.Body!, StringComparison.Ordinal);
            _output.WriteLine("negatives: another draft's code, a made-up code and a changed draft all refused");

            // --- Audit: the previews and refusals are there, and nothing was started or sent.
            IReadOnlyList<string> lines = ReadAuditLinesAfter(auditBefore);
            Assert.True(CountLines(lines, " op=send_token_issued ", draftA.EntryId) >= 3, "every preview must be audited");
            AssertRefusalLine(lines, draftB.EntryId, "wrong_confirm_token");
            AssertRefusalLine(lines, draftA.EntryId, "wrong_confirm_token");
            AssertRefusalLine(lines, draftA.EntryId, "draft_changed");
            Assert.DoesNotContain(lines, l => l.Contains(" op=send_started ", StringComparison.Ordinal));
            Assert.DoesNotContain(lines, l => l.Contains(" op=send ", StringComparison.Ordinal));
            _output.WriteLine($"audit: {lines.Count} new lines, refusals audited, nothing started or sent");
        }
        finally
        {
            foreach (string entryId in draftIds)
            {
                CleanupDraft(entryId);
            }
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void TheCode_StillSends_AfterMoreThanTwoMinutes_AndARepeatSendsNothing()
    {
        int auditBefore = CountAuditLines();
        string subject = _fixture.TaggedSubject("code-late");
        try
        {
            DraftOutcome draft = NewDraft(subject, "Code-after-two-minutes body " + Marker, display: false);
            SendOutcome preview = Service.Send(draft.EntryId);
            Assert.Equal("confirmation_required", preview.Status);

            // The user takes their time.
            Thread.Sleep(PastTheOldTokenLife);

            AssertSendIsToTheHubOnly("send with a code after two minutes");
            DateTime sentUtc = DateTime.UtcNow;
            SendOutcome sent = Service.Send(draft.EntryId, preview.ConfirmToken);
            Assert.Equal("sent", sent.Status);
            Assert.True(sent.Sent);
            Assert.True(sent.AccountVerified);
            Assert.Null(sent.UserDirection);
            _output.WriteLine($"code used {PastTheOldTokenLife.TotalSeconds:F0} s after the preview: sent");
            DescribeTheDraftAfterItsSend(draft.EntryId);

            SendOutcome repeat = Service.Send(draft.EntryId, preview.ConfirmToken);
            Assert.Equal("already_sent", repeat.Status);
            Assert.Contains("Nothing was sent by this call", repeat.Warning!, StringComparison.Ordinal);

            AssertExactlyOneCopyArrives(subject, sentUtc);

            IReadOnlyList<string> lines = ReadAuditLinesAfter(auditBefore);
            Assert.Contains(lines, l => l.Contains(" op=send_started ", StringComparison.Ordinal)
                && l.Contains("approvedBy=\"confirm_token\"", StringComparison.Ordinal)
                && HasEntryId(l, draft.EntryId));
            Assert.Equal(1, CountLines(lines, " op=send ", draft.EntryId));
            AssertRefusalLine(lines, draft.EntryId, "already_sent");
        }
        finally
        {
            CleanUpSelfSend();
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void TheUsersWords_SendInOneCall_AndTheSameCallRepeated_SendsNothing()
    {
        int auditBefore = CountAuditLines();
        string subject = _fixture.TaggedSubject("words");
        try
        {
            DraftOutcome draft = NewDraft(subject, "One-call send body " + Marker, display: false);

            AssertSendIsToTheHubOnly("send with the user's words");
            DateTime sentUtc = DateTime.UtcNow;
            SendOutcome sent = Service.Send(draft.EntryId, userDirection: "  " + UserWords + "\r\n");
            Assert.Equal("sent", sent.Status);
            Assert.True(sent.Sent);
            Assert.True(sent.AccountVerified);
            Assert.Equal(UserWords, sent.UserDirection);
            Assert.Null(sent.ConfirmToken);

            // The app never got that answer and asks again, at once: nothing more goes out.
            SendOutcome repeat = Service.Send(draft.EntryId, userDirection: UserWords);
            Assert.Equal("already_sent", repeat.Status);
            Assert.True(repeat.Sent);
            Assert.Contains("Nothing was sent by this call", repeat.Warning!, StringComparison.Ordinal);
            _output.WriteLine("one call with the user's words: sent; the same call again: " + repeat.Status);
            DescribeTheDraftAfterItsSend(draft.EntryId);

            AssertExactlyOneCopyArrives(subject, sentUtc);

            IReadOnlyList<string> lines = ReadAuditLinesAfter(auditBefore);
            Assert.Equal(0, CountLines(lines, " op=send_token_issued ", draft.EntryId));
            string started = Assert.Single(lines, l => l.Contains(" op=send_started ", StringComparison.Ordinal) && HasEntryId(l, draft.EntryId));
            Assert.Contains("approvedBy=\"user_direction\"", started, StringComparison.Ordinal);
            Assert.Contains("userDirection=\"" + UserWords + "\"", started, StringComparison.Ordinal);
            string sendLine = Assert.Single(lines, l => l.Contains(" op=send ", StringComparison.Ordinal) && HasEntryId(l, draft.EntryId));
            Assert.Contains("userDirection=\"" + UserWords + "\"", sendLine, StringComparison.Ordinal);
            AssertRefusalLine(lines, draft.EntryId, "already_sent");
        }
        finally
        {
            CleanUpSelfSend();
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void ADraftOpenOnScreen_KeepsItsCode_PastOutlooksAutosave_AndItsWindowCloses()
    {
        string subject = _fixture.TaggedSubject("code-shown");

        // An Outlook whose last window closes ends itself (D43), and the send closes this one: a hub-scoped
        // Explorer first, as LiveDraftTests' display case does, so the compose window is never the last.
        Service.GotoFolder(storeId: LiveIds.StoreId(Service, Hub));
        string? shownEntryId = null;
        try
        {
            DraftOutcome draft = NewDraft(subject, "Open-on-screen body " + Marker, display: true);
            shownEntryId = draft.EntryId;
            Assert.NotNull(LiveDraftChecks.PollForInspector(_fixture.VerifySession, draft.EntryId, present: true, TimeSpan.FromSeconds(30)));
            SendOutcome preview = Service.Send(draft.EntryId);

            // Long enough for Outlook to save the open compose window by itself at least once.
            Thread.Sleep(PastOutlooksAutosave);

            SendOutcome? sent = null;
            SendRefusedException? refused = null;
            AssertSendIsToTheHubOnly("send of a draft open on screen");
            DateTime sentUtc = DateTime.UtcNow;
            try
            {
                sent = Service.Send(draft.EntryId, preview.ConfirmToken);
            }
            catch (SendRefusedException ex)
            {
                refused = ex;
            }

            // Measured, then asserted: an autosave that rewrote the draft would turn the user's yes into a
            // refusal, which is exactly the mechanical stop Q257 rules out.
            _output.WriteLine($"open on screen, code used {PastOutlooksAutosave.TotalSeconds:F0} s after the preview: "
                + (sent != null ? sent.Status : "refused " + refused!.Reason));
            Assert.Null(refused);
            Assert.Equal("sent", sent!.Status);

            ComInspectorInfo? window = LiveDraftChecks.PollForInspector(_fixture.VerifySession, draft.EntryId, present: false, TimeSpan.FromSeconds(30));
            Assert.Null(window);
            shownEntryId = null;
            AssertExactlyOneCopyArrives(subject, sentUtc);
        }
        finally
        {
            if (shownEntryId != null)
            {
                // The send did not close it: closed here without saving (olDiscard), before the draft goes.
                bool closed = _fixture.VerifySession.TryCloseInspectorByEntryId(shownEntryId, out string? closeError);
                _output.WriteLine($"inspector close requested: ok={closed} err={closeError ?? "-"}");
            }

            CleanUpSelfSend();
        }
    }

    /// <summary>
    /// The change is made in the window's text and not in its mail, as another program makes one: Outlook counts that as no
    /// change (<see cref="DraftEdit"/>), and the stored draft holds nothing of it.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void WhatStandsUnsavedInTheDraftsWindow_IsShown_AndIsWhatGoesOut()
    {
        int auditBefore = CountAuditLines();
        string subject = _fixture.TaggedSubject("unsaved-window");
        Service.GotoFolder(storeId: LiveIds.StoreId(Service, Hub));
        string? shownEntryId = null;
        try
        {
            DraftOutcome draft = NewDraft(subject, "Text of the draft " + Marker, display: true);
            shownEntryId = draft.EntryId;
            Assert.NotNull(LiveDraftChecks.PollForInspector(_fixture.VerifySession, draft.EntryId, present: true, TimeSpan.FromSeconds(30)));
            Assert.DoesNotContain(MailService.WindowHeldChanges, Service.Send(draft.EntryId).Warning ?? string.Empty, StringComparison.Ordinal);

            InTheWindow(draft.EntryId, "First correction. ");
            SendOutcome preview = Service.Send(draft.EntryId);
            _output.WriteLine("preview: " + preview.Warning);
            Assert.Equal("confirmation_required", preview.Status);
            Assert.StartsWith("First correction. ", preview.Body, StringComparison.Ordinal);
            Assert.Contains(MailService.WindowHeldChanges, preview.Warning, StringComparison.Ordinal);

            // Nothing changed since, so the code stays the same, and nothing is said of a change again.
            SendOutcome again = Service.Send(draft.EntryId);
            Assert.Equal(preview.ConfirmToken, again.ConfirmToken);
            Assert.DoesNotContain(MailService.WindowHeldChanges, again.Warning, StringComparison.Ordinal);

            // Changed after the preview: the old code is not for this text.
            InTheWindow(draft.EntryId, "Second correction. ");
            SendRefusedException refused = Assert.Throws<SendRefusedException>(() => Service.Send(draft.EntryId, preview.ConfirmToken));
            _output.WriteLine("the old code: " + refused.Reason + ": " + refused.Message);
            Assert.Equal("draft_changed", refused.Reason);
            SendOutcome newer = Service.Send(draft.EntryId);
            Assert.StartsWith("Second correction. First correction. ", newer.Body, StringComparison.Ordinal);

            AssertSendIsToTheHubOnly("send of a draft whose window held unsaved text");
            DateTime sentUtc = DateTime.UtcNow;
            Assert.Equal("sent", Service.Send(draft.EntryId, newer.ConfirmToken).Status);
            Assert.Null(LiveDraftChecks.PollForInspector(_fixture.VerifySession, draft.EntryId, present: false, TimeSpan.FromSeconds(30)));
            shownEntryId = null;
            AssertExactlyOneCopyArrives(subject, sentUtc);
            ComMailBrief arrived = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);
            Assert.StartsWith("Second correction. First correction. Text of the draft", Service.Read(arrived.EntryId).Body.TrimStart(), StringComparison.Ordinal);
            Assert.Equal(2, CountLines(ReadAuditLinesAfter(auditBefore), " op=draft_window_saved ", draft.EntryId));
        }
        finally
        {
            if (shownEntryId != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, shownEntryId, Marker);
            }

            CleanUpSelfSend();
        }
    }

    private void InTheWindow(string draft, string typed)
    {
        Assert.True(
            LiveOutlookTestMailer.WorkOnOpenDraftItem(Hub, draft, Marker, (item, document) =>
            {
                ((dynamic)document).Range(0, 0).InsertBefore(typed);
                _output.WriteLine("\"" + typed + "\" is in the window; Outlook calls its mail saved: " + (bool)((dynamic)item).Saved);
            }),
            "no open window shows the draft");
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void ADraftInDeletedItems_IsShownAsThrownAway_AndHeldBackOnce_ThenTheSameCallSendsIt()
    {
        int auditBefore = CountAuditLines();
        string subject = _fixture.TaggedSubject("thrown-away");
        try
        {
            DraftOutcome draft = NewDraft(subject, "Thrown-away body " + Marker, display: false);
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Delete, "discard_draft");
            DiscardDraftOutcome discarded = Service.DiscardDraft(draft.EntryId);
            string entryId = discarded.NewEntryId ?? discarded.EntryId;

            SendOutcome preview = Service.Send(entryId);
            _output.WriteLine("preview: " + preview.Warning);
            Assert.Equal("confirmation_required", preview.Status);
            Assert.Contains("lies in Deleted Items (folder '", preview.Warning!, StringComparison.Ordinal);
            Assert.Contains("discard_draft put it there at ", preview.Warning!, StringComparison.Ordinal);

            // The preview was the moment to think, so what is held back is the draft as it is after a change.
            LiveOutlookTestMailer.AppendToDraftBody(Hub, entryId, Marker, "\r\nWanted after all.");
            HeldBackException held = Assert.Throws<HeldBackException>(() => Service.Send(entryId, userDirection: UserWords));
            _output.WriteLine("held back: " + held.Message);
            Assert.Equal(MutationOutcome.Unchanged, held.Outcome);

            AssertSendIsToTheHubOnly("send of a draft from Deleted Items");
            DateTime sentUtc = DateTime.UtcNow;
            Assert.Equal("sent", Service.Send(entryId, userDirection: UserWords).Status);
            AssertExactlyOneCopyArrives(subject, sentUtc);

            IReadOnlyList<string> lines = ReadAuditLinesAfter(auditBefore);
            Assert.Equal(1, CountLines(lines, " op=send_held_back ", entryId));
            Assert.Equal(1, CountLines(lines, " op=send ", entryId));
        }
        finally
        {
            CleanUpSelfSend();
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    public void Send_DeletedDraft_FailsClosed_WithoutSending()
    {
        int auditBefore = CountAuditLines();
        DraftOutcome draft = NewDraft(_fixture.TaggedSubject("neg-del"), "Deleted-draft test body " + Marker, display: false);
        string entryId = draft.EntryId;
        CleanupDraft(entryId);

        // The EntryID no longer resolves anywhere, and nothing ever sent it: the send flow must fail closed,
        // with the user's words as without them.
        Assert.ThrowsAny<InvalidOperationException>(() => Service.Send(entryId));
        Assert.ThrowsAny<InvalidOperationException>(() => Service.Send(entryId, userDirection: UserWords));

        IReadOnlyList<string> lines = ReadAuditLinesAfter(auditBefore);
        Assert.DoesNotContain(lines, l => l.Contains(" op=send ", StringComparison.Ordinal));
        Assert.DoesNotContain(lines, l => l.Contains(" op=send_started ", StringComparison.Ordinal));
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("deleted draft: send failed closed, nothing sent, 0 artifacts remain");
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    public void ArtifactSweep_AllThreeAccounts_ZeroTaggedRemain()
    {
        // S3 post-suite proof, shared with LiveDraftTests: LiveArtifactSweep says what it covers and why.
        LiveArtifactSweep.ProveNoTaggedArtifactRemains(_fixture.Settings, _output.WriteLine);
    }

    // ------------------------------------------------------------------ helpers

    /// <summary>A tagged draft from the hub to the hub - the only mail these tests make.</summary>
    private DraftOutcome NewDraft(string subject, string body, bool display)
    {
        return Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject, body, display: display);
    }

    /// <summary>The two guards every send of these tests passes first: the hub may send, and only to itself.</summary>
    private void AssertSendIsToTheHubOnly(string operation)
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Send, operation);
        LiveRecipientGuard.Assert(new[] { Hub }, operation);
    }

    /// <summary>
    /// Logs what the draft's EntryID resolves to right after its send - the answer that decides which path a
    /// repeated call takes on this store: gone, or found reading as sent or submitted.
    /// </summary>
    private void DescribeTheDraftAfterItsSend(string entryId)
    {
        ComSendableDraftState? after = _fixture.VerifySession.TryGetSendableDraftState(entryId, _fixture.GetStoreId(Hub), out string? error);
        _output.WriteLine(after == null
            ? "after the send the draft's EntryID no longer opens: " + (error ?? "no error")
            : $"after the send the draft's EntryID still opens, in '{after.ParentFolderName}', reading sent or submitted: {after.IsSent}");
    }

    /// <summary>
    /// Waits for the mail to come back through the sink, then keeps looking for a second copy for
    /// <see cref="SecondCopyWait"/>: one copy in the hub's Inbox, and no more.
    /// </summary>
    private void AssertExactlyOneCopyArrives(string subject, DateTime sentUtc)
    {
        _ = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);
        LiveWaitBudget wait = LiveWaitBudget.Of(SecondCopyWait);
        int polls = 0;
        int copies = 0;
        while (wait.HasTimeLeft)
        {
            LiveInboxArrival.NudgeIfDue(polls++);
            copies = InboxCopies(subject, sentUtc);
            Assert.True(copies <= 1, $"{copies} copies of '{subject}' arrived; one was sent");
            Thread.Sleep(LiveInboxArrival.PollIntervalMs);
        }

        Assert.Equal(1, copies);
        _output.WriteLine($"arrivals: exactly one copy in the hub's Inbox after {SecondCopyWait.TotalSeconds:F0} s more");
    }

    private int InboxCopies(string subject, DateTime sentUtc)
    {
        ComSweepResult sweep = _fixture.VerifySession.SweepFoldersNewerThan(
            sentUtc.AddMinutes(-LiveInboxArrival.WindowLeadMinutes),
            perFolderCap: 100,
            includeBodies: false,
            onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));
        return sweep.Items.Count(i => i.FolderKind == "inbox" && string.Equals(i.Subject, subject, StringComparison.Ordinal));
    }

    /// <summary>Deletes the run's sent, received and draft copies, waiting out the ones that arrive late (D20).</summary>
    private void CleanUpSelfSend()
    {
        int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        _output.WriteLine($"cleanup: {deleted} tagged artifact(s) deleted");
        LiveDraftCleanup.AssertNoTaggedArtifactsRemain(Hub, Marker, _output);
    }

    private void CleanupDraft(string entryId) => LiveDraftCleanup.DeleteDraft(Hub, Marker, entryId);

    // The log THIS process appends to. The service runs in-process here, so since Q86 its lines
    // go to the test run's throwaway directory (AuditIsolation), never the machine's real log.
    private static int CountAuditLines() => AuditLines.Count(AuditLog.EffectiveLogPath);

    private static IReadOnlyList<string> ReadAuditLinesAfter(int skipCount) => AuditLines.After(AuditLog.EffectiveLogPath, skipCount);

    private static bool HasEntryId(string line, string entryId)
    {
        return line.Contains("entryId=\"" + entryId + "\"", StringComparison.OrdinalIgnoreCase);
    }

    private static int CountLines(IReadOnlyList<string> lines, string opFragment, string entryId)
    {
        return lines.Count(l => l.Contains(opFragment, StringComparison.Ordinal) && HasEntryId(l, entryId));
    }

    private static void AssertRefusalLine(IReadOnlyList<string> lines, string entryId, string reason)
    {
        Assert.Contains(lines, l => l.Contains(" op=send_refused ", StringComparison.Ordinal)
            && HasEntryId(l, entryId)
            && l.Contains("reason=\"" + reason + "\"", StringComparison.Ordinal));
    }
}
