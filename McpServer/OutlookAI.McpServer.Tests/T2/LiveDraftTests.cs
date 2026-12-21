using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Phase-4 T2 live acceptance (v3.MD section 0.6 Phase 4). Full draft matrix on the
/// designated test hub (S2): new_draft lands in the hub's Drafts with the hub identity
/// and signature state recorded; reply/replyall/forward derive from a self-sent seed
/// (D20) with ConversationIndex EXTENDING the original, quoted history present and
/// agent text above the quote; ONE display case opens an Inspector and takes the S5
/// screenshot (agent-authored content only), then the Inspector is closed via the
/// Phase-3 helper. Identity-only checks create one tagged, never-displayed draft in
/// each business account (Q-it2-3a), property-asserted content-free (S4) and deleted
/// immediately. Every artifact carries tag + run marker and is deleted after assert
/// (S3); each test ends by proving 0 marker artifacts remain in the folders it touched.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftTests
{
    private const int OlFolderDrafts = 16;

    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDraftTests(LivePhase4Fixture fixture, ITestOutputHelper output)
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
    [Trait("Requires", "Transport")]
    public void NewDraft_Hub_LandsInHubDrafts_IdentityAndSignatureRecorded()
    {
        ComDefaultFolderInfo hubDrafts = RequireDefaultFolder(Hub, OlFolderDrafts);
        string hubStoreId = _fixture.GetStoreId(Hub);
        string agentBody = "Agent-authored Phase-4 body " + Marker + "\r\nSecond line for break handling.";
        string subject = _fixture.TaggedSubject("new-draft");

        DraftOutcome outcome = Service.NewDraft(LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject, agentBody, display: false);
        try
        {
            Assert.Equal("new", outcome.Kind);
            Assert.True(outcome.EntryId.Length >= 48, "draft must carry a real EntryID");
            Assert.Equal(Hub, outcome.Store, ignoreCase: true);
            Assert.True(outcome.AccountResolved, "SendUsingAccount must be pinned from the Account object");
            Assert.False(outcome.Displayed);

            // The product's read first: the test opens the draft through its own session only after the product's last
            // call on it (stream K2, question 8 (b) - a second open between OutlookAI's calls sets off the Outlook crash).
            ReadOutcome read = Service.Read(outcome.EntryId);
            Assert.Contains(agentBody.Substring(0, 30), read.Body, StringComparison.Ordinal);

            // Persisted state through the INDEPENDENT session (the acceptance asserts).
            ComDraftInfo reopened = RequireMailInfo(outcome.EntryId, hubStoreId);
            Assert.Equal(hubDrafts.EntryId, reopened.ParentFolderEntryId, ignoreCase: true);
            string? persistedAccount = reopened.SendUsingAccountSmtp ?? outcome.Account;
            Assert.Equal(Hub, persistedAccount, ignoreCase: true);
            _output.WriteLine(
                $"new_draft: inHubDrafts=true accountPersisted={reopened.SendUsingAccountSmtp != null} account={persistedAccount}");

            // Signature findings (empirical primary; config probe for names - S4: names
            // only, never signature content of any account).
            SignaturesOutcome listing = Service.ListSignatures();
            (string? newSig, string? replySig, string? profile) = SignatureConfigProbe.AssignedSignatures(listing, Hub);
            _output.WriteLine(
                $"signature[hub new]: injected={outcome.SignatureInjected} source={outcome.SignatureSource ?? "-"} "
                + $"bodyTotalChars={read.BodyTotalChars} profile='{profile ?? "-"}' assignedNew='{newSig ?? "-"}' "
                + $"assignedReply='{replySig ?? "-"}' files={string.Join("|", SignatureConfigProbe.SignatureFileBaseNames(listing))}");
            if (outcome.SignatureInjected)
            {
                Assert.True(read.BodyTotalChars > agentBody.Length, "injected signature must add body text");
            }

            // Recipient echo: the single To recipient is the hub itself.
            Assert.NotNull(outcome.Recipients);
            Assert.Contains(outcome.Recipients!, r => r.Address != null
                && r.Address.IndexOf(Hub, StringComparison.OrdinalIgnoreCase) >= 0);
        }
        finally
        {
            CleanupDraft(Hub, outcome.EntryId);
        }

        AssertGone(outcome.EntryId, hubStoreId);
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("new_draft: artifact deleted, 0 marker artifacts remain in hub");
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void DerivedDrafts_Hub_ThreadingQuotedHistoryAndPlacement()
    {
        ComDefaultFolderInfo hubDrafts = RequireDefaultFolder(Hub, OlFolderDrafts);
        string hubStoreId = _fixture.GetStoreId(Hub);
        string quoteToken = "QT" + Marker;
        string seedSubject = _fixture.TaggedSubject("seed");
        string seedBody = "Seed body for derived drafts.\r\nUnique quote token: " + quoteToken + "\r\nEnd of seed.";

        // D20 grant: hub -> itself; the reply target is the ARRIVED Inbox copy.
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, seedBody, attachmentPath: null);
        ComMailBrief seed = WaitForInboxArrival(seedSubject, sentUtc);
        _output.WriteLine($"seed arrived: folderKind={seed.FolderKind} afterSeconds={(DateTime.UtcNow - sentUtc).TotalSeconds:F1}");

        ComDraftInfo seedInfo = RequireMailInfo(seed.EntryId, seed.StoreId ?? hubStoreId);
        Assert.False(string.IsNullOrEmpty(seedInfo.ConversationIndex), "seed must carry a ConversationIndex");

        var draftIds = new List<string>();
        try
        {
            // All three drafts first, then the checks of each: the test opens the product's drafts through its own
            // session only once the product has made them all (stream K2, question 8 (b) - on 2026-12-15 a suite run
            // crashed Outlook at the product's forward, right after the test had read its reply directly; runbook 4.15).
            // --- reply_draft
            DraftOutcome reply = Service.ReplyDraft(seed.EntryId, "Reply agent text " + Marker, replyAll: false, display: false);
            draftIds.Add(reply.EntryId);

            // --- replyall_draft
            DraftOutcome replyAll = Service.ReplyDraft(seed.EntryId, "ReplyAll agent text " + Marker, replyAll: true, display: false);
            draftIds.Add(replyAll.EntryId);

            // --- forward_draft
            DraftOutcome forward = Service.ForwardDraft(seed.EntryId, "Forward agent text " + Marker, to: Hub, display: false);
            draftIds.Add(forward.EntryId);

            AssertDerivedDraft(reply, "reply", seedInfo, hubDrafts, hubStoreId, quoteToken, "Reply agent text " + Marker);
            Assert.NotNull(reply.Recipients);
            Assert.All(
                reply.Recipients!.Where(r => r.Kind == "to"),
                r => Assert.True(r.Address != null && r.Address.IndexOf(Hub, StringComparison.OrdinalIgnoreCase) >= 0,
                    "reply recipient must be the hub (self-sent seed)"));

            AssertDerivedDraft(replyAll, "replyall", seedInfo, hubDrafts, hubStoreId, quoteToken, "ReplyAll agent text " + Marker);
            Assert.True(replyAll.Recipients!.Count >= 1, "replyall must carry recipients");
            Assert.All(
                replyAll.Recipients!,
                r => Assert.True(r.Address == null || r.Address.IndexOf(Hub, StringComparison.OrdinalIgnoreCase) >= 0,
                    "self-sent replyall recipients must all be the hub"));

            AssertDerivedDraft(forward, "forward", seedInfo, hubDrafts, hubStoreId, quoteToken, "Forward agent text " + Marker);
            Assert.Contains(forward.Recipients!, r => r.Kind == "to" && r.Address != null
                && r.Address.IndexOf(Hub, StringComparison.OrdinalIgnoreCase) >= 0);

            (string? newSig, string? replySig, string? _) = SignatureConfigProbe.AssignedSignatures(Service.ListSignatures(), Hub);
            _output.WriteLine(
                $"signature[hub derived]: reply={reply.SignatureInjected} replyall={replyAll.SignatureInjected} "
                + $"forward={forward.SignatureInjected} assignedReply='{replySig ?? "-"}' assignedNew='{newSig ?? "-"}'");
        }
        finally
        {
            foreach (string draftId in draftIds)
            {
                CleanupDraft(Hub, draftId);
            }

            // Seed copies (Inbox + Sent) can MATERIALIZE AFTER a one-shot cleanup
            // (self-send delivery lag, Phase-4 live finding) - loop until stable zero.
            int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            _output.WriteLine($"cleanup: taggedArtifactsDeleted={deleted} (stable zero)");
        }

        foreach (string draftId in draftIds)
        {
            AssertGone(draftId, hubStoreId);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("derived drafts: threading verified (ConversationIndex child-of), 0 marker artifacts remain");
    }

    /// <summary>
    /// THE ONE TEST OF THE PROMOTED READ (the coordinator's direction of 2026-11-20). Since that day every reader of a
    /// draft's layout reads the editor directly, its inspector never activated (runbook 4.15): re-opening the product's
    /// drafts and promoting their inspectors is the step the mso40uiwin32client.dll crash needs. The product still
    /// promotes the first draft of every Outlook that has no window, so this keeps the promotion,
    /// <c>ComposeSurface.PromoteForWordEditor</c>, exercised in a windowed one, once: one reply of the product's, read
    /// directly and then through the promotion, and the two reads must see the same paragraphs, the agent's text above
    /// the quoted header block in both. A derived draft made after it in the same Outlook may meet the crash.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void ReplyDraft_ReadThroughThePromotion_LooksAsItDoesReadDirectly()
    {
        string hubStoreId = _fixture.GetStoreId(Hub);
        string seedSubject = _fixture.TaggedSubject("promoted-read-seed");
        string seedBody = "Seed body for the promoted read.\r\nUnique quote token: QP" + Marker + "\r\nEnd of seed.";
        string agentText = "Promoted-read agent text " + Marker;
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, seedBody, attachmentPath: null);
        ComMailBrief seed = WaitForInboxArrival(seedSubject, sentUtc);

        string? replyId = null;
        try
        {
            DraftOutcome reply = Service.ReplyDraft(seed.EntryId, agentText, replyAll: false, display: false);
            replyId = reply.EntryId;
            IReadOnlyList<WordParagraphLook> direct = LiveOutlookTestMailer.ReadDraftLook(Hub, reply.EntryId, Marker);
            IReadOnlyList<WordParagraphLook> promoted = LiveOutlookTestMailer.ReadDraftLookPromoted(Hub, reply.EntryId, Marker);
            _output.WriteLine($"promoted read: {promoted.Count} paragraph(s), direct read: {direct.Count}");
            QuotedDraftLayout.AssertTextAboveTheHeaderBlock(direct, agentText, signatureText: null, "reply, read directly", _output.WriteLine);
            QuotedDraftLayout.AssertTextAboveTheHeaderBlock(promoted, agentText, signatureText: null, "reply, read through the promotion", _output.WriteLine);
            Assert.Equal(direct, promoted);
        }
        finally
        {
            if (replyId != null)
            {
                CleanupDraft(Hub, replyId);
            }

            int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            _output.WriteLine($"cleanup: taggedArtifactsDeleted={deleted} (stable zero)");
        }

        if (replyId != null)
        {
            AssertGone(replyId, hubStoreId);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void NewDraft_Hub_DisplayCase_InspectorShown_ScreenshotTaken_ThenClosed()
    {
        string hubStoreId = _fixture.GetStoreId(Hub);
        string subject = _fixture.TaggedSubject("display-case");
        string agentBody = "Display-case draft, agent-authored content only. " + Marker;

        // Displaying and then closing an Inspector on an Outlook that has NO other window
        // makes the instance EXIT (D43 idle-self-exit hazard), which kills the rest of the
        // live tier with RPC_S_SERVER_UNAVAILABLE. Give it a hub-scoped Explorer first
        // (S5-safe) so the close can never be the last window.
        Service.GotoFolder(storeId: LiveIds.StoreId(Service, Hub));

        // The .Display() case (D4 default behavior; S5: the window shows only
        // agent-authored content plus the hub's own signature).
        DraftOutcome outcome = Service.NewDraft(LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject, agentBody, display: true);
        try
        {
            Assert.True(outcome.Displayed);

            ComInspectorInfo? inspector = PollForInspector(outcome.EntryId, present: true, TimeSpan.FromSeconds(15));
            Assert.True(inspector != null, "no Inspector appeared for the displayed draft within 15 s");
            _output.WriteLine($"display case: inspector entryIdMatches=true itemClass={inspector!.ItemClass}");

            // S5 evidence is best-effort: if Outlook will not take the foreground the
            // helper refuses rather than capturing whatever sits on top (soak fix 19).
            // The contract under test is the displayed Inspector, asserted above.
            try
            {
                string path = ScreenCapture.CaptureOutlookWindowByCaptionFragment(
                    Marker,
                    _fixture.ScreenshotsDirectory,
                    $"phase4-new-draft-display-{DateTime.Now:yyyyMMdd-HHmmss}.png");
                var file = new FileInfo(path);
                Assert.True(file.Exists && file.Length > 0, "screenshot must exist and be non-empty");
                _output.WriteLine($"screenshot saved: {path} bytes={file.Length}");
            }
            catch (ScreenCaptureSkippedException ex)
            {
                _output.WriteLine($"S5 evidence skipped (no polluted capture written): {ex.Message}");
            }
        }
        finally
        {
            // Close the window the test opened (Phase-3 helper; olDiscard - the saved
            // draft itself is untouched), then delete the draft.
            bool closed = _fixture.VerifySession.TryCloseInspectorByEntryId(outcome.EntryId, out string? closeError);
            _output.WriteLine($"inspector close requested: ok={closed} err={closeError ?? "-"}");
            CleanupDraft(Hub, outcome.EntryId);
        }

        ComInspectorInfo? stillOpen = PollForInspector(outcome.EntryId, present: false, TimeSpan.FromSeconds(10));
        Assert.True(stillOpen == null, "Inspector still open after the test closed it");
        AssertGone(outcome.EntryId, hubStoreId);
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("display case: inspector closed, draft deleted, 0 marker artifacts remain");
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "IdentityAccount")]
    public void IdentityDrafts_BusinessAccounts_RightStore_NeverDisplayed_DeletedImmediately()
    {
        // Q-it2-3a: ONE tagged identity-verification draft per business account -
        // created, property-asserted CONTENT-FREE (S4: only booleans/ids in output),
        // deleted immediately, never displayed.
        //
        // The account list announces itself: on a machine whose configured primaries are all
        // declared BYSTANDERS - the documented three-store VM layout - it is EMPTY, and this
        // loop would otherwise run zero times and report green. It refuses on a Production
        // profile and prints PROVED NOTHING on a Portable one (see IdentityDraftCoverage).
        foreach (string account in _fixture.IdentityAccounts(
            _output.WriteLine, "the per-account identity draft"))
        {
            ComDefaultFolderInfo drafts = RequireDefaultFolder(account, OlFolderDrafts);
            string storeId = _fixture.GetStoreId(account);
            string subject = _fixture.TaggedSubject("identity");

            DraftOutcome outcome = Service.NewDraft(
                LiveStoreWriteGuard.Writable(account, StoreWriteKind.Draft, "new_draft"), account, cc: null, subject,
                "Identity verification draft (agent-authored). " + Marker, display: false);
            bool deleted = false;
            try
            {
                Assert.False(outcome.Displayed);
                Assert.True(outcome.AccountResolved, "identity draft must pin SendUsingAccount from the Account object");
                Assert.Equal(account, outcome.Store, ignoreCase: true);

                ComDraftInfo reopened = RequireMailInfo(outcome.EntryId, storeId);
                string? persistedAccount = reopened.SendUsingAccountSmtp ?? outcome.Account;
                bool accountMatches = string.Equals(persistedAccount, account, StringComparison.OrdinalIgnoreCase);
                bool inOwnDrafts = string.Equals(reopened.ParentFolderEntryId, drafts.EntryId, StringComparison.OrdinalIgnoreCase);
                Assert.True(accountMatches, "identity must resolve to the requested account");
                Assert.True(inOwnDrafts, "identity draft must land in that account's own Drafts folder");

                // Never displayed: no Inspector for the EntryID and no visible Outlook
                // window carrying the run marker in its caption.
                bool inspectorSeen = _fixture.VerifySession.GetOpenInspectors()
                    .Any(i => i.EntryId != null && string.Equals(i.EntryId, outcome.EntryId, StringComparison.OrdinalIgnoreCase));
                Assert.False(inspectorSeen, "identity draft must never get an Inspector");
                Assert.False(
                    ScreenCapture.AnyVisibleOutlookWindowWithCaptionFragment(Marker),
                    "no visible Outlook window may show the identity draft");

                // Content-free output (S4): booleans + account identifier only.
                _output.WriteLine(
                    $"identity[{account}]: accountResolved={outcome.AccountResolved} accountMatches={accountMatches} "
                    + $"inOwnDrafts={inOwnDrafts} signatureInjected={outcome.SignatureInjected} displayed=false");

                deleted = LiveOutlookTestMailer.DeleteItemByEntryId(account, outcome.EntryId, Marker);
                Assert.True(deleted, "identity draft must delete cleanly");
            }
            finally
            {
                if (!deleted)
                {
                    CleanupDraft(account, outcome.EntryId);
                }

                // Purge pass: remove the just-deleted draft from that store's Deleted
                // Items so nothing tagged remains anywhere in the business store.
                LiveOutlookTestMailer.DeleteTaggedArtifacts(account, Marker);
            }

            AssertGone(outcome.EntryId, storeId);
            Assert.Equal(
                0,
                LiveOutlookTestMailer.CountTaggedArtifacts(account, Marker, new[] { OlFolderDrafts, 3 }));
            _output.WriteLine($"identity[{account}]: deleted, 0 marker artifacts remain (Drafts+Deleted)");
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void ArtifactSweep_AllThreeAccounts_ZeroTaggedRemain()
    {
        // S3 post-suite proof (also run explicitly after the full suite), shared with LiveSendTests:
        // LiveArtifactSweep says what it covers and why.
        LiveArtifactSweep.ProveNoTaggedArtifactRemains(_fixture.Settings, _output.WriteLine);
    }

    // ------------------------------------------------------------------ helpers

    private void AssertDerivedDraft(
        DraftOutcome outcome,
        string expectedKind,
        ComDraftInfo seedInfo,
        ComDefaultFolderInfo hubDrafts,
        string hubStoreId,
        string quoteToken,
        string agentText)
    {
        Assert.Equal(expectedKind, outcome.Kind);
        Assert.True(outcome.AccountResolved, expectedKind + ": account must derive from the source store");
        Assert.Equal(Hub, outcome.Store, ignoreCase: true);
        Assert.False(outcome.Displayed);

        // Quoted history present + agent text ABOVE the quote - through the product's read, its last call on the draft:
        // the test opens the draft through its own session only after it (stream K2, question 8 (b)).
        ReadOutcome read = Service.Read(outcome.EntryId, maxBodyChars: 100000);
        int agentIndex = read.Body.IndexOf(agentText, StringComparison.Ordinal);
        int quoteIndex = read.Body.IndexOf(quoteToken, StringComparison.Ordinal);
        Assert.True(agentIndex >= 0, expectedKind + ": agent text must be in the draft body");
        Assert.True(quoteIndex >= 0, expectedKind + ": quoted seed content must be in the draft body");
        Assert.True(agentIndex < quoteIndex, expectedKind + ": agent text must sit ABOVE the quoted history");

        ComDraftInfo reopened = RequireMailInfo(outcome.EntryId, hubStoreId);

        // ACCEPTANCE: the draft's ConversationIndex EXTENDS the original's (child-of).
        Assert.False(string.IsNullOrEmpty(reopened.ConversationIndex), expectedKind + ": draft must carry a ConversationIndex");
        Assert.StartsWith(seedInfo.ConversationIndex!, reopened.ConversationIndex!, StringComparison.OrdinalIgnoreCase);
        Assert.True(
            reopened.ConversationIndex!.Length > seedInfo.ConversationIndex!.Length,
            expectedKind + ": ConversationIndex must be LONGER than the original (child entry appended)");

        // Placement: the hub store's Drafts folder.
        Assert.Equal(hubDrafts.EntryId, reopened.ParentFolderEntryId, ignoreCase: true);
        string? persistedAccount = reopened.SendUsingAccountSmtp ?? outcome.Account;
        Assert.Equal(Hub, persistedAccount, ignoreCase: true);

        // Q209 (a): above the quoted message's header block, not inside it under its separator line - read off Word's
        // own layout, where that line is the block's top border. With no signature (the hub has no default), this is
        // the case the 2026-11-17 measurement did not cover.
        QuotedDraftLayout.AssertTextAboveTheHeaderBlock(
            LiveOutlookTestMailer.ReadDraftLook(Hub, outcome.EntryId, Marker), agentText, signatureText: null, expectedKind, _output.WriteLine);

        // Q208 B: the compose committed through the inspector's form page and the draft was saved again after it - still
        // an ordinary message, with no one-off form in it.
        (string messageClass, IReadOnlyList<string> formProperties) = LiveOutlookTestMailer.ReadFormFacts(Hub, outcome.EntryId, Marker);
        Assert.Equal("IPM.Note", messageClass, ignoreCase: true);
        Assert.True(formProperties.Count == 0, expectedKind + ": the draft carries form-definition properties: " + string.Join(", ", formProperties));

        _output.WriteLine(
            $"{expectedKind}: conversationIndexExtends=true (len {seedInfo.ConversationIndex!.Length} -> {reopened.ConversationIndex!.Length}) "
            + $"inHubDrafts=true agentAboveQuote=true signatureInjected={outcome.SignatureInjected}");
    }

    private ComMailBrief WaitForInboxArrival(string seedSubject, DateTime sentUtc)
    {
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);
    }

    /// <summary>
    /// A store's default folder, which since Q84 is looked up WITHOUT being created: on a PST the
    /// old lookup made a missing folder instead of reporting it. So the two new answers mean
    /// different things, and the failure says which - <c>DefaultFolderAbsent</c> is the store's
    /// own designation saying it has no such folder, <c>DefaultFolderUnreadable</c> is a store
    /// that would not say, which on a PST points at the Q84 resolver rather than at the store.
    /// </summary>
    private ComDefaultFolderInfo RequireDefaultFolder(string store, int folderId)
    {
        ComDefaultFolderInfo? info = _fixture.VerifySession.TryGetDefaultFolderInfo(store, folderId, out string? error);
        Assert.True(info != null, $"default folder {folderId} of '{store}' unavailable: {error}" + DescribeDefaultFolderError(error));
        return info!;
    }

    private static string DescribeDefaultFolderError(string? error)
    {
        switch (error)
        {
            case "DefaultFolderAbsent":
                return " - the store's own designation says it has no such folder, and the lookup no longer creates one "
                    + "(Q84). If Outlook shows the folder, the designation is not where the resolver reads it on this "
                    + "store type: report it with the store's type.";
            case "DefaultFolderUnreadable":
                return " - the store would not say whether it has the folder, so it could not be looked up without "
                    + "risking its creation (Q84). On a PST that points at the resolver's reads, not at the store.";
            default:
                return string.Empty;
        }
    }

    private ComDraftInfo RequireMailInfo(string entryId, string? storeId) =>
        LiveDraftChecks.RequireMailInfo(_fixture.VerifySession, entryId, storeId);

    private void AssertGone(string entryId, string? storeId)
    {
        ComDraftInfo? info = _fixture.VerifySession.TryGetMailInfo(entryId, storeId, out _);
        Assert.True(info == null, "deleted item must no longer open by EntryID");
    }

    private void CleanupDraft(string store, string entryId) => LiveDraftCleanup.DeleteDraft(store, Marker, entryId);

    private ComInspectorInfo? PollForInspector(string entryId, bool present, TimeSpan timeout) =>
        LiveDraftChecks.PollForInspector(_fixture.VerifySession, entryId, present, timeout);
}
