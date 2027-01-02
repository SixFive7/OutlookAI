// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The draft tools in the hub, the test mailbox. A new draft lands in the hub's Drafts with the hub's account on it. A
/// reply, a reply to all and a forward of a mail the hub sent itself extend its ConversationIndex, hold the quoted mail
/// and have the agent's text above it. One draft is displayed, and its window is pictured and closed. One tagged draft in
/// each business account, never displayed, lands in that account's own Drafts; nothing of its content is printed, and it
/// is deleted at once. Every item carries the tag and the run's marker and is deleted after its checks, and each test
/// ends by showing that none is left in the folders it touched.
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

            // The product's read comes first: the test opens the draft through its own session only after the product's
            // last call on it. A second open between OutlookAI's calls can make Outlook crash.
            ReadOutcome read = Service.Read(outcome.EntryId);
            Assert.Contains(agentBody.Substring(0, 30), read.Body, StringComparison.Ordinal);

            // As it was saved, read through the test's own session.
            ComDraftInfo reopened = RequireMailInfo(outcome.EntryId, hubStoreId);
            Assert.Equal(hubDrafts.EntryId, reopened.ParentFolderEntryId, ignoreCase: true);
            string? persistedAccount = reopened.SendUsingAccountSmtp ?? outcome.Account;
            Assert.Equal(Hub, persistedAccount, ignoreCase: true);
            _output.WriteLine(
                $"new_draft: inHubDrafts=true accountPersisted={reopened.SendUsingAccountSmtp != null} account={persistedAccount}");

            // Which signatures the hub's account has in the registry: names only, never the text of one.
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

        // The hub writes to itself, and the reply answers the copy that arrived in the Inbox.
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, seedBody, attachmentPath: null);
        ComMailBrief seed = WaitForInboxArrival(seedSubject, sentUtc);
        _output.WriteLine($"seed arrived: folderKind={seed.FolderKind} afterSeconds={(DateTime.UtcNow - sentUtc).TotalSeconds:F1}");

        ComDraftInfo seedInfo = RequireMailInfo(seed.EntryId, seed.StoreId ?? hubStoreId);
        Assert.False(string.IsNullOrEmpty(seedInfo.ConversationIndex), "seed must carry a ConversationIndex");

        var draftIds = new List<string>();
        try
        {
            // All three drafts first, then the checks of each: the test opens the product's drafts through its own
            // session only once the product has made them all. Opening one in between can make Outlook crash at the
            // product's next draft.
            DraftOutcome reply = Service.ReplyDraft(seed.EntryId, "Reply agent text " + Marker, replyAll: false, display: false);
            draftIds.Add(reply.EntryId);

            DraftOutcome replyAll = Service.ReplyDraft(seed.EntryId, "ReplyAll agent text " + Marker, replyAll: true, display: false);
            draftIds.Add(replyAll.EntryId);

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

            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
        }

        foreach (string draftId in draftIds)
        {
            AssertGone(draftId, hubStoreId);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("derived drafts: threading verified (ConversationIndex child-of), 0 marker artifacts remain");
    }

    /// <summary>
    /// The one test that reads a draft's layout through <c>ComposeSurface.PromoteForWordEditor</c>, which activates the
    /// draft's window and hides it again, as the product does when an Outlook refuses a draft's editor. One reply of the
    /// product's, read directly and then that way, shows the same paragraphs, with the agent's text above the quoted
    /// header block in both. Every other reader of the tests reads the editor directly: a window activated on a draft of
    /// the product's can make Outlook crash at a reply or a forward made after it, and one made after this test may meet
    /// that.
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

            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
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

        // An Outlook with no other window exits when the displayed draft's window closes, and every live test after this
        // one would fail with RPC_S_SERVER_UNAVAILABLE. So Outlook gets a main window first, which shows the hub's
        // folder.
        Service.GotoFolder(storeId: LiveIds.StoreId(Service, Hub));

        // The window shows only the test's own text and the hub's own signature.
        DraftOutcome outcome = Service.NewDraft(LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject, agentBody, display: true);
        try
        {
            Assert.True(outcome.Displayed);

            ComInspectorInfo? inspector = PollForInspector(outcome.EntryId, present: true, TimeSpan.FromSeconds(15));
            Assert.True(inspector != null, "no Inspector appeared for the displayed draft within 15 s");
            _output.WriteLine($"display case: inspector entryIdMatches=true itemClass={inspector!.ItemClass}");

            // The picture is extra evidence. If Outlook does not come to the foreground, the helper refuses, because it
            // would picture whatever lies on top. What is tested is the displayed window, asserted above.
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
            // Closes the window the test opened without saving, which leaves the saved draft as it is, then deletes the
            // draft.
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
        // One tagged draft per business account: made, checked with only booleans and ids in the output, never displayed
        // and deleted at once. On a machine whose every configured account is a declared bystander the list is empty, and
        // this loop runs zero times. IdentityAccounts then refuses on a Production profile and prints PROVED NOTHING on a
        // Portable one.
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

                // Never displayed: no window for its EntryID, and no visible window of Outlook's with the run's marker in
                // its caption.
                bool inspectorSeen = _fixture.VerifySession.GetOpenInspectors()
                    .Any(i => i.EntryId != null && string.Equals(i.EntryId, outcome.EntryId, StringComparison.OrdinalIgnoreCase));
                Assert.False(inspectorSeen, "identity draft must never get an Inspector");
                Assert.False(
                    ScreenCapture.AnyVisibleOutlookWindowWithCaptionFragment(Marker),
                    "no visible Outlook window may show the identity draft");

                // Nothing of the draft's content: booleans and the account's name.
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

                // The deleted draft is in that store's Deleted Items now. This takes it out of there too, so nothing
                // tagged stays in the business account.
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
        // LiveArtifactSweep says what this covers and why. LiveSendTests runs it too.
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

        // The quoted mail is there, and the agent's text stands above it. Through the product's read, its last call on
        // the draft: the test opens the draft through its own session only after it.
        ReadOutcome read = Service.Read(outcome.EntryId, maxBodyChars: 100000);
        int agentIndex = read.Body.IndexOf(agentText, StringComparison.Ordinal);
        int quoteIndex = read.Body.IndexOf(quoteToken, StringComparison.Ordinal);
        Assert.True(agentIndex >= 0, expectedKind + ": agent text must be in the draft body");
        Assert.True(quoteIndex >= 0, expectedKind + ": quoted seed content must be in the draft body");
        Assert.True(agentIndex < quoteIndex, expectedKind + ": agent text must sit ABOVE the quoted history");

        ComDraftInfo reopened = RequireMailInfo(outcome.EntryId, hubStoreId);

        // The draft's ConversationIndex extends the original's, so it is an answer to it.
        Assert.False(string.IsNullOrEmpty(reopened.ConversationIndex), expectedKind + ": draft must carry a ConversationIndex");
        Assert.StartsWith(seedInfo.ConversationIndex!, reopened.ConversationIndex!, StringComparison.OrdinalIgnoreCase);
        Assert.True(
            reopened.ConversationIndex!.Length > seedInfo.ConversationIndex!.Length,
            expectedKind + ": ConversationIndex must be LONGER than the original (child entry appended)");

        Assert.Equal(hubDrafts.EntryId, reopened.ParentFolderEntryId, ignoreCase: true);
        string? persistedAccount = reopened.SendUsingAccountSmtp ?? outcome.Account;
        Assert.Equal(Hub, persistedAccount, ignoreCase: true);

        // Above the quoted mail's header block, and not inside it under its separator line. Read off Word's own layout,
        // where that line is the top border of the block.
        QuotedDraftLayout.AssertTextAboveTheHeaderBlock(
            LiveOutlookTestMailer.ReadDraftLook(Hub, outcome.EntryId, Marker), agentText, signatureText: null, expectedKind, _output.WriteLine);

        // An ordinary message, with no custom form in it: Outlook sends one that has one as a winmail.dat.
        MailFormFacts facts = LiveOutlookTestMailer.ReadFormFacts(Hub, outcome.EntryId, Marker);
        Assert.Equal("IPM.Note", facts.MessageClass, ignoreCase: true);
        Assert.True(facts.Form.NoneThere, expectedKind + ": the draft is not shown to be free of a custom form: " + facts.Form);

        _output.WriteLine(
            $"{expectedKind}: conversationIndexExtends=true (len {seedInfo.ConversationIndex!.Length} -> {reopened.ConversationIndex!.Length}) "
            + $"inHubDrafts=true agentAboveQuote=true signatureInjected={outcome.SignatureInjected}");
    }

    private ComMailBrief WaitForInboxArrival(string seedSubject, DateTime sentUtc)
    {
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);
    }

    /// <summary>
    /// A store's default folder, looked up without making it: in a data file, Outlook's own lookup makes a folder that is
    /// missing. The failure says which of two it is: <c>DefaultFolderAbsent</c> is the store saying that it has no such
    /// folder, and <c>DefaultFolderUnreadable</c> is a store that would not say, which in a data file points at the
    /// lookup and not at the store.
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
