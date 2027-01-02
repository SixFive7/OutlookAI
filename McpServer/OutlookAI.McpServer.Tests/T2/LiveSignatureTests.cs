// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The signature tools against the test mailbox: a signature is listed and read, put on a new mail, a reply and a forward, and
/// then exchanged, taken out and added again. The signatures are the tests' own. They stand in the person's real Signatures
/// folder under names that begin with "OutlookAI-McpTest-", and each test deletes its own, as it does its drafts.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveSignatureTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSignatureTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "LocalSignatures")]
    public void ListSignatures_SeesTestSignature_InEveryFormat_AndEveryProfileWithItsAccounts()
    {
        using TestSignature sig = TestSignature.Create(Marker);

        SignaturesOutcome outcome = Service.ListSignatures();

        SignatureView listed = Assert.Single(outcome.Signatures, s => s.Name == sig.Name);
        Assert.NotNull(listed.Excerpt);
        Assert.Contains("testhandtekening", listed.Excerpt, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(new[] { "html", "text" }, listed.Formats);
        Assert.Equal(1, listed.Pictures);
        Assert.Equal(SignatureCatalog.DefaultSignatureDirectory, outcome.Folder.Path, ignoreCase: true);

        // Every row is a mail account. An empty list would pass Assert.All with nothing looked at, so it fails the test on a
        // Production profile and is announced on a Portable one.
        Assert.NotEmpty(outcome.Profiles);
        IReadOnlyList<SignatureAccountView> rows = LivePopulationCoverage.Require(
            _fixture.Settings,
            outcome.Profiles.SelectMany(p => p.Accounts).ToList(),
            "a mail account row in a profile's signature registry",
            "the per-account signature-assignment shape check",
            "To exercise it, run on a profile with at least one mail account; a machine with none should leave this "
                + "test out of the filter, which is what Requires=OutlookInstance is for.",
            _output.WriteLine);
        Assert.All(rows, a => Assert.Contains("@", a.Account, StringComparison.Ordinal));

        // Outlook runs, so the answer names the profile it has open, and that one is marked as running.
        Assert.NotNull(outcome.RunningProfile);
        Assert.Single(outcome.Profiles, p => p.Running == true && p.Name == outcome.RunningProfile);

        _output.WriteLine($"signatures={outcome.Signatures.Count} profiles={outcome.Profiles.Count} running={outcome.RunningProfile ?? "-"} "
            + $"default={outcome.DefaultProfile ?? "-"} accounts={rows.Count} folder={outcome.Folder.Source} roaming={outcome.Roaming.State}");

        // Read in full: each format of it, and its picture by path.
        SignatureDetailView detail = Service.ListSignatures(sig.Name).Signature!;
        Assert.Contains(sig.BodyMarker, detail.Html, StringComparison.Ordinal);
        Assert.Contains(sig.BodyMarker, detail.Text, StringComparison.Ordinal);
        SignaturePictureView picture = Assert.Single(detail.Pictures!);
        Assert.Equal("sigimg.png", picture.File);
        Assert.True(picture.ReferencedByHtml);
        Assert.True(File.Exists(picture.Path));
        Assert.Null(detail.MissingPictures);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "LocalSignatures")]
    public void ReplyDraft_WithSignature_InsertsAboveQuote_ThenUpdateSwapsItForAnother_ThenNoneRemovesIt()
    {
        using TestSignature sig = TestSignature.Create(Marker);
        using TestSignature second = TestSignature.Create(Marker, "B");
        string hubStoreId = _fixture.GetStoreId(Hub);
        string quoteToken = "QSIG" + Marker;
        string seedSubject = _fixture.TaggedSubject("sig-seed");
        string seedBody = "Seed for the signature override test.\r\nQuote token: " + quoteToken + "\r\nEnd of seed.";
        string agentText = "Signature-steered reply " + Marker;

        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, seedBody, attachmentPath: null);
        ComMailBrief seed = WaitForInboxArrival(seedSubject, sentUtc);
        ComDraftInfo seedInfo = RequireMailInfo(seed.EntryId, seed.StoreId ?? hubStoreId);

        string? draftId = null;
        string? forwardId = null;
        try
        {
            DraftOutcome reply = Service.ReplyDraft(seed.EntryId, agentText, replyAll: false, display: false, signature: sig.Name);
            draftId = reply.EntryId;

            Assert.Equal(sig.Name, reply.Signature);
            Assert.True(reply.SignatureApplied, $"override must apply (error: {reply.SignatureError ?? "-"})");
            Assert.Null(reply.SignatureError);
            Assert.Equal("requested", reply.SignatureSource);
            Assert.NotNull(reply.SignatureProfile);

            // Until the product's last call on both drafts, the test reads them through the product's read tool only. A second
            // program that opened a signed draft between OutlookAI's calls crashed Outlook, in the middle of update_draft (Office
            // LTSC 2024). So what only Outlook itself can say about the drafts is read at the end.

            // The text stands above the signature, and the signature above the quoted mail.
            ReadOutcome read = Service.Read(reply.EntryId);
            int agentAt = read.Body.IndexOf(agentText, StringComparison.Ordinal);
            int sigAt = read.Body.IndexOf(sig.BodyMarker, StringComparison.Ordinal);
            int quoteAt = read.Body.IndexOf(quoteToken, StringComparison.Ordinal);
            Assert.True(agentAt >= 0, "agent text must be present");
            Assert.True(sigAt > agentAt, $"signature must follow the agent text (agent@{agentAt} sig@{sigAt})");
            Assert.True(quoteAt > sigAt, $"quoted seed must follow the signature (sig@{sigAt} quote@{quoteAt})");
            _output.WriteLine($"insert branch: agent@{agentAt} sig@{sigAt} quote@{quoteAt} (ordered ok)");

            // A forward is laid out the same way; its layout is read at the end.
            string forwardText = "Signature-steered forward " + Marker;
            DraftOutcome forward = Service.ForwardDraft(seed.EntryId, forwardText, to: Hub, display: false, signature: sig.Name);
            forwardId = forward.EntryId;
            Assert.True(forward.SignatureApplied, $"the forward's signature must apply (error: {forward.SignatureError ?? "-"})");

            // Another signature takes the place of the first one. Putting in the same one again would pass when nothing happened.
            UpdateDraftOutcome swapped = Service.UpdateDraft(reply.EntryId, signature: second.Name, display: false);
            draftId = swapped.EntryId;
            Assert.Equal(second.Name, swapped.Signature);
            Assert.True(swapped.SignatureApplied, "the swap must be applied");
            Assert.Contains("signature", swapped.Changed!);

            ReadOutcome reread = Service.Read(swapped.EntryId);
            int newSig = reread.Body.IndexOf(second.BodyMarker, StringComparison.Ordinal);
            Assert.True(newSig >= 0, "the second signature must be in the draft");
            Assert.Equal(newSig, reread.Body.LastIndexOf(second.BodyMarker, StringComparison.Ordinal));
            Assert.DoesNotContain(sig.BodyMarker, reread.Body, StringComparison.Ordinal);
            int agentAt2 = reread.Body.IndexOf(agentText, StringComparison.Ordinal);
            int quoteAt2 = reread.Body.IndexOf(quoteToken, StringComparison.Ordinal);
            Assert.True(agentAt2 >= 0 && agentAt2 < newSig, "agent text must stay above the signature");
            Assert.True(quoteAt2 > newSig, "quote must stay below the signature");
            _output.WriteLine($"replace branch: the first signature gone, the second once (sig@{newSig}), agent+quote intact");

            // "none" takes the signature out; the text and the quote stay.
            UpdateDraftOutcome removed = Service.UpdateDraft(swapped.EntryId, signature: "none", display: false);
            draftId = removed.EntryId;
            Assert.True(removed.SignatureRemoved, "signature=\"none\" must remove the draft's signature region");
            ReadOutcome after = Service.Read(removed.EntryId);
            Assert.DoesNotContain(second.BodyMarker, after.Body, StringComparison.Ordinal);
            Assert.DoesNotContain(sig.BodyMarker, after.Body, StringComparison.Ordinal);
            Assert.Contains(agentText, after.Body, StringComparison.Ordinal);
            Assert.Contains(quoteToken, after.Body, StringComparison.Ordinal);
            _output.WriteLine("none: signature region removed, agent text and quote intact");

            // A draft without a signature gets one between the text and the quote, where the draft tools put it.
            UpdateDraftOutcome added = Service.UpdateDraft(removed.EntryId, signature: second.Name, display: false);
            draftId = added.EntryId;
            Assert.Equal(second.Name, added.Signature);
            Assert.True(added.SignatureApplied == true, $"the signature must be added to a draft that has none ({added.SignatureReason ?? "-"})");
            Assert.Contains("signature", added.Changed!);
            ReadOutcome readded = Service.Read(added.EntryId);
            int addedAt = readded.Body.IndexOf(second.BodyMarker, StringComparison.Ordinal);
            int agentAt3 = readded.Body.IndexOf(agentText, StringComparison.Ordinal);
            int quoteAt3 = readded.Body.IndexOf(quoteToken, StringComparison.Ordinal);
            Assert.True(addedAt >= 0, "the added signature must be in the draft");
            Assert.Equal(addedAt, readded.Body.LastIndexOf(second.BodyMarker, StringComparison.Ordinal));
            Assert.True(agentAt3 >= 0 && agentAt3 < addedAt, $"agent text must stay above the added signature (agent@{agentAt3} sig@{addedAt})");
            Assert.True(quoteAt3 > addedAt, $"the quote must stay below the added signature (sig@{addedAt} quote@{quoteAt3})");
            _output.WriteLine($"add branch: the signature added to a draft with none (sig@{addedAt}), agent+quote intact");

            // The product has made its last call on both drafts, so from here on the test opens them itself.
            // The reply still belongs to its conversation: its ConversationIndex begins with that of the mail it answers.
            ComDraftInfo draftInfo = RequireMailInfo(added.EntryId, hubStoreId);
            Assert.NotNull(draftInfo.ConversationIndex);
            Assert.StartsWith(seedInfo.ConversationIndex!, draftInfo.ConversationIndex!, StringComparison.OrdinalIgnoreCase);

            // The text has the draft's own Normal style, as typed text has, and not the signature's "Normal (Web)". Exchanging and
            // adding a signature write no text, so they may not change its style.
            (IReadOnlyList<WordParagraphLook> addedLook, WordStyleFacts addedNormal) = LiveOutlookTestMailer.ReadDraftLayout(Hub, added.EntryId, Marker);
            QuotedDraftLayout.AssertTextInTheNormalStyle(addedLook, addedNormal, agentText, second.BodyMarker, "reply after its signature was swapped, removed and added", _output.WriteLine);

            // The forward's text and signature stand above the header block of the quoted mail, and not under that block's
            // line; the text is in the Normal style. Read from Word's layout of the stored draft.
            (IReadOnlyList<WordParagraphLook> forwardLook, WordStyleFacts forwardNormal) = LiveOutlookTestMailer.ReadDraftLayout(Hub, forward.EntryId, Marker);
            QuotedDraftLayout.AssertTextAboveTheHeaderBlock(forwardLook, forwardText, sig.BodyMarker, "forward with a signature", _output.WriteLine);
            QuotedDraftLayout.AssertTextInTheNormalStyle(forwardLook, forwardNormal, forwardText, sig.BodyMarker, "forward with a signature", _output.WriteLine);
        }
        finally
        {
            if (draftId != null)
            {
                TryDeleteArtifact(draftId);
            }

            if (forwardId != null)
            {
                TryDeleteArtifact(forwardId);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("artifacts deleted, 0 marker artifacts remain in hub");
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void NewDraft_WithSignatureOverride_AppliedOnAccountWithoutDefault()
    {
        using TestSignature sig = TestSignature.Create(Marker);
        string agentText = "New mail with steered signature " + Marker + "\r\nSecond line.";
        string subject = _fixture.TaggedSubject("sig-new");

        DraftOutcome outcome = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject, agentText, display: false, signature: sig.Name);
        try
        {
            Assert.Equal(sig.Name, outcome.Signature);
            Assert.True(outcome.SignatureApplied, $"override must apply (error: {outcome.SignatureError ?? "-"})");
            Assert.Equal("requested", outcome.SignatureSource);
            Assert.False(outcome.SignatureInjected, "a named signature is not a default");

            ReadOutcome read = Service.Read(outcome.EntryId);
            int agentAt = read.Body.IndexOf("New mail with steered signature", StringComparison.Ordinal);
            int sigAt = read.Body.IndexOf(sig.BodyMarker, StringComparison.Ordinal);
            Assert.True(agentAt >= 0, "agent text must be present");
            Assert.True(sigAt > agentAt, $"signature must follow the agent text (agent@{agentAt} sig@{sigAt})");

            // The signature's picture is in the mail itself, and the HTML names it by cid:. Word's InsertFile leaves a picture as a
            // link to the file on disk, which shows on this PC alone and which update_draft cannot carry over.
            Assert.True(read.Attachments.Count > 0, "the signature's image must be embedded as an inline attachment");
            string html = _fixture.VerifySession.TryGetHtmlBody(outcome.EntryId, _fixture.GetStoreId(Hub), out string? htmlError)
                ?? throw new InvalidOperationException("draft HTML unavailable: " + (htmlError ?? "empty"));
            Assert.Contains("src=\"cid:", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("src=\"file:///", html, StringComparison.OrdinalIgnoreCase);

            // The answer lists the picture with its real size. Outlook gives 0 bytes for a picture that it adds while the draft is
            // being written, and an agent that reads 0 concludes that the logo is broken.
            AssertInlineImageEchoedWithRealBytes(outcome.Attachments, outcome.AttachmentsTotalBytes, html);

            _output.WriteLine($"new-draft override: agent@{agentAt} sig@{sigAt} attachments={read.Attachments.Count} "
                + $"bodyTotal={read.BodyTotalChars}; signature image embedded (cid:, no file:/// link), "
                + $"draft echo bytes={outcome.AttachmentsTotalBytes}; profile={outcome.SignatureProfile ?? "-"}");
        }
        finally
        {
            TryDeleteArtifact(outcome.EntryId);
            LiveOutlookTestMailer.DeleteTaggedArtifacts(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void NewDraft_SignatureNone_HasNoSignature_AndTheResultSaysWhy()
    {
        string subject = _fixture.TaggedSubject("sig-none");
        DraftOutcome outcome = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject,
            "No signature wanted " + Marker, display: false, signature: "none");
        try
        {
            Assert.Null(outcome.Signature);
            Assert.Equal("none", outcome.SignatureSource);
            Assert.Contains("\"none\"", outcome.SignatureReason, StringComparison.Ordinal);
            Assert.False(outcome.SignatureInjected);
            Assert.DoesNotContain("_MailAutoSig", RequireHtml(outcome.EntryId), StringComparison.Ordinal);
        }
        finally
        {
            TryDeleteArtifact(outcome.EntryId);
            LiveOutlookTestMailer.DeleteTaggedArtifacts(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "LocalSignatures")]
    public void TestSignatureLifecycle_LeavesZeroLeftovers()
    {
        string directory = SignatureCatalog.DefaultSignatureDirectory;
        using (TestSignature sig = TestSignature.Create(Marker))
        {
            Assert.True(File.Exists(sig.FilePath));
        }

        // No file and no picture folder with the test prefix stays in the person's Signatures folder.
        Assert.Empty(Directory.GetFileSystemEntries(directory, SignatureCatalog.TestSignaturePrefix + "*"));
    }

    // ------------------------------------------------------------------ helpers

    /// <summary>
    /// What a draft tool says of the signature's picture is what the recipient gets: an attachment with a size, under the name
    /// the HTML points at by cid:. <c>LiveDraftOptionsTests</c> asks the same of the signatures of the configured accounts.
    /// </summary>
    internal static void AssertInlineImageEchoedWithRealBytes(
        IReadOnlyList<AttachmentView>? echoed,
        long? totalBytes,
        string html)
    {
        string cidName = RequireCidLocalName(html);
        Assert.True(echoed != null && echoed.Count > 0,
            "the draft result must echo the signature's inline attachment (a caller that sees none concludes the image is missing)");
        AttachmentView? match = echoed!.FirstOrDefault(a =>
            string.Equals(a.FileName, cidName, StringComparison.OrdinalIgnoreCase));
        Assert.True(match != null,
            $"the echoed attachments must include the one the HTML references by cid ('{cidName}'); echoed: "
            + string.Join(", ", echoed!.Select(a => a.FileName ?? "?")));
        Assert.True(match!.SizeBytes is > 0,
            $"the echoed inline image must carry real bytes, not zero (sizeBytes={match.SizeBytes?.ToString(CultureInfo.InvariantCulture) ?? "null"})");
        Assert.True(totalBytes is > 0, "attachmentsTotalBytes must be positive when an inline image is attached");
    }

    /// <summary>
    /// The file name that <c>src="cid:name@domain"</c> points at: Outlook puts the attachment's file name before the @.
    /// </summary>
    internal static string RequireCidLocalName(string html)
    {
        Match m = Regex.Match(html, "src=\"cid:([^\"@]+)", RegexOptions.IgnoreCase);
        Assert.True(m.Success, "the composed HTML must reference the signature image by cid:");
        return m.Groups[1].Value;
    }

    private string RequireHtml(string entryId)
    {
        return _fixture.VerifySession.TryGetHtmlBody(entryId, _fixture.GetStoreId(Hub), out string? error)
            ?? throw new InvalidOperationException("draft HTML unavailable: " + (error ?? "empty"));
    }

    private ComMailBrief WaitForInboxArrival(string seedSubject, DateTime sentUtc)
    {
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);
    }

    private ComDraftInfo RequireMailInfo(string entryId, string? storeId) =>
        LiveDraftChecks.RequireMailInfo(_fixture.VerifySession, entryId, storeId);

    private void TryDeleteArtifact(string entryId) => LiveDraftCleanup.DeleteItem(Hub, Marker, entryId);
}
