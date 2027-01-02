// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;
using static OutlookAI.McpServer.Tests.T2.LiveDraftChecks;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A draft takes a formatted letter as HTML, and a read gives it back.
/// <para>
/// <c>body_html</c> arrives as real HTML: headings, bold, a bulleted list, a table and a link are markup in the saved
/// <c>HTMLBody</c>, inside Outlook's own WordSection1 container, and the signature and a reply's quoted original are
/// whole and below the body. A body given as plain text stays plain.
/// </para>
/// <para>
/// <c>read include_html=true</c> gives that same HTML back for a draft just made, by its EntryID and with no search
/// first, with true totals and truncation flags.
/// </para>
/// Everything is written in the hub only, tagged with the run marker and deleted through the tested helpers. The one
/// screenshot shows only what the test wrote.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveHtmlDraftTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveHtmlDraftTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    /// <summary>
    /// A formal letter, with accents and a currency symbol in it: the HTML reaches Word through a temporary file, and a
    /// wrong encoding there would garble every accented character of a Dutch or German letter without an error.
    /// </summary>
    private string RichLetterHtml(string token)
    {
        return "<h1>Formal notice " + token + "</h1>"
            + "<h2>Reference " + token + "</h2>"
            + "<p>Geachte mevrouw Jansen,</p>"
            + "<p>Wij bevestigen de <strong>afspraken</strong> hieronder, geldig vóór 1 september:</p>"
            + "<ul><li>First point " + token + "</li><li>Tweede punt – coördinatie</li></ul>"
            + "<table border=\"1\"><thead><tr><th>Item</th><th>Amount</th></tr></thead>"
            + "<tbody><tr><td>Licence</td><td>€ 120</td></tr></tbody></table>"
            + "<p>Details are on <a href=\"https://example.com/terms\">our terms page</a>.</p>";
    }

    /// <summary>
    /// An accented character may be stored as itself or as an entity, by the charset Outlook chooses. Any of those means
    /// it survived; garbled text does not.
    /// </summary>
    private void AssertNonAsciiSurvived(string html, string label)
    {
        string[] accentForms = ["vóór", "v&oacute;&oacute;r", "v&#243;&#243;r"];
        string[] euroForms = ["€", "&euro;", "&#8364;"];

        Assert.True(
            accentForms.Any(f => html.IndexOf(f, StringComparison.Ordinal) >= 0),
            label + ": accented text must survive the temp-file round trip");
        Assert.True(
            euroForms.Any(f => html.IndexOf(f, StringComparison.Ordinal) >= 0),
            label + ": the euro sign must survive the temp-file round trip");

        // What UTF-8 looks like when it is read as Windows-1252.
        Assert.DoesNotContain("Ã³", html, StringComparison.Ordinal);
        _output.WriteLine($"[{label}]: non-ASCII preserved (no mojibake)");
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void NewDraft_BodyHtml_RichStructuresSurviveInTheDraftRegion_AboveAnIntactSignature()
    {
        using TestSignature sig = TestSignature.Create(Marker);
        string token = "B1RICH" + Marker;

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome outcome = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("b1-rich"), body: null, display: false,
            signature: sig.Name, bcc: null, importance: null, requestReadReceipt: null,
            bodyHtml: RichLetterHtml(token));
        try
        {
            Assert.Equal("html", outcome.BodyFormat);
            Assert.Equal("wordEditor", outcome.BodyPlacement);
            Assert.True(outcome.SignatureApplied, $"override must apply (error: {outcome.SignatureError ?? "-"})");
            Assert.Null(outcome.HtmlAdjustments);

            string html = RequireHtmlBody(outcome.EntryId);

            // Everything in the letter as real markup: not escaped text, and not wrapped in a pre tag.
            Assert.DoesNotContain("&lt;h1", html, StringComparison.OrdinalIgnoreCase);
            AssertRendered(html, "<h1", "heading 1");
            AssertRendered(html, "<h2", "heading 2");
            AssertRendered(html, "<table", "table");
            AssertRendered(html, "<td", "table cell");
            AssertRendered(html, "href=\"https://example.com/terms\"", "link");

            // Word writes bold and lists through its own HTML converter, so the names of the tags may differ in what is
            // saved. What must hold is that there is bold and a real list, and no tag as text.
            Assert.True(
                html.IndexOf("<strong", StringComparison.OrdinalIgnoreCase) >= 0
                || html.IndexOf("<b>", StringComparison.OrdinalIgnoreCase) >= 0
                || html.IndexOf("bold", StringComparison.OrdinalIgnoreCase) >= 0,
                "bold must survive as formatting");
            Assert.True(
                html.IndexOf("<li", StringComparison.OrdinalIgnoreCase) >= 0
                || html.IndexOf("MsoListParagraph", StringComparison.OrdinalIgnoreCase) >= 0
                || html.IndexOf("l0 level1", StringComparison.OrdinalIgnoreCase) >= 0,
                "the bulleted list must survive as a list");

            AssertNonAsciiSurvived(html, "b1-rich");
            AssertBodyAboveIntactSignature(html, token, "testhandtekening", "b1-rich");
            _output.WriteLine("B1: h1/h2/table/td/link present as markup; body above the signature region");
        }
        finally
        {
            CleanupDraft(outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void ReplyDraft_BodyHtml_LeavesTheQuotedOriginalIntactAndBelowTheBody()
    {
        string quoteToken = "B1Q" + Marker;
        string seedSubject = _fixture.TaggedSubject("b1seed");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(
            Hub, seedSubject, "Reply seed for the HTML body suite.\r\nToken " + quoteToken, attachmentPath: null);
        ComMailBrief seed = WaitForInboxArrival(seedSubject, sentUtc);

        string token = "B1REPLY" + Marker;
        string? draftId = null;
        try
        {
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "reply_draft");
            DraftOutcome reply = Service.ReplyDraft(
                seed.EntryId, body: null, replyAll: false, display: false, signature: null,
                cc: null, bcc: null, subject: null, importance: null, requestReadReceipt: null,
                bodyHtml: RichLetterHtml(token));
            draftId = reply.EntryId;

            Assert.Equal("html", reply.BodyFormat);
            Assert.Equal("wordEditor", reply.BodyPlacement);

            string html = RequireHtmlBody(reply.EntryId);
            int bodyAt = RequireIndexOf(html, token, "agent body");
            int quoteAt = RequireIndexOf(html, quoteToken, "quoted original");

            Assert.True(bodyAt < quoteAt, $"agent body must precede the quoted original (body@{bodyAt} quote@{quoteAt})");
            AssertRendered(html, "<table", "table");
            AssertRendered(html, "<h1", "heading 1");
            AssertBodyInsideWordSection(html, bodyAt);
            _output.WriteLine($"B1 reply: bodyAt={bodyAt} quoteAt={quoteAt} structuresPreserved=true");
        }
        finally
        {
            if (draftId != null)
            {
                CleanupDraft(draftId);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void PlainTextBody_IsUnchanged_ByTheHtmlOption()
    {
        using TestSignature sig = TestSignature.Create(Marker);
        string token = "B1TEXT" + Marker;

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome outcome = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("b1-text"),
            body: token + " first line.\r\nSecond line.", display: false, signature: sig.Name);
        try
        {
            Assert.Equal("text", outcome.BodyFormat);
            Assert.Equal("wordEditor", outcome.BodyPlacement);
            Assert.Null(outcome.HtmlAdjustments);

            string html = RequireHtmlBody(outcome.EntryId);
            AssertBodyAboveIntactSignature(html, token, "testhandtekening", "b1-text");

            // Plain text stays plain: no structure the agent did not give.
            Assert.DoesNotContain("<h1", html, StringComparison.OrdinalIgnoreCase);
            _output.WriteLine("B1: plain-text path unchanged (body above the intact signature, no injected structure)");
        }
        finally
        {
            CleanupDraft(outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void MalformedBodyHtml_IsRepaired_AndTheAdjustmentsAreReported()
    {
        using TestSignature sig = TestSignature.Create(Marker);
        string token = "B1FIX" + Marker;

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome outcome = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("b1-malformed"), body: null, display: false,
            signature: sig.Name, bcc: null, importance: null, requestReadReceipt: null,
            bodyHtml: "<html><body><script>alert(1)</script><p id=\"_MailAutoSig\">" + token
                + "<b>never closed<ul><li>stray");
        try
        {
            Assert.NotNull(outcome.HtmlAdjustments);
            Assert.Contains(outcome.HtmlAdjustments!, a => a.Contains("<script>", StringComparison.Ordinal));
            Assert.Contains(outcome.HtmlAdjustments!, a => a.Contains("id attribute", StringComparison.Ordinal));
            Assert.Contains(outcome.HtmlAdjustments!, a => a.Contains("unclosed", StringComparison.Ordinal));

            string html = RequireHtmlBody(outcome.EntryId);
            Assert.DoesNotContain("alert(1)", html, StringComparison.Ordinal);

            // An id forged in the body could move the signature's edge. There must still be one real signature, below the
            // body.
            AssertBodyAboveIntactSignature(html, token, "testhandtekening", "b1-malformed");
            _output.WriteLine($"B1: malformed input repaired; adjustments={outcome.HtmlAdjustments!.Count}");
        }
        finally
        {
            CleanupDraft(outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void Read_IncludeHtml_ReturnsTheStoredHtmlOfAFreshDraftByEntryId_WithTruncationFlags()
    {
        string token = "B2READ" + Marker;

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome outcome = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("b2-read"), body: null, display: false,
            signature: null, bcc: null, importance: null, requestReadReceipt: null,
            bodyHtml: RichLetterHtml(token));
        try
        {
            // By the EntryID the draft tool gave, without a search before it. The default limit must be large enough for
            // a real draft behind Outlook's stylesheet of about 40 KB, which comes first.
            ReadOutcome full = Service.Read(outcome.EntryId, includeHtml: true);

            Assert.Equal("directEntryId", full.LocatedVia);
            Assert.NotNull(full.BodyHtml);
            Assert.NotNull(full.BodyHtmlTotalChars);
            Assert.False(full.BodyHtmlTruncated);
            Assert.Equal(full.BodyHtmlTotalChars, full.BodyHtml!.Length);
            AssertRendered(full.BodyHtml!, "<table", "table");
            AssertRendered(full.BodyHtml!, "<h1", "heading 1");
            Assert.Contains(token, full.BodyHtml!, StringComparison.Ordinal);

            // The plain text hides exactly this, and that is what include_html is for.
            Assert.DoesNotContain("<table", full.Body, StringComparison.OrdinalIgnoreCase);

            // The HTML has a limit of its own, and the true total is given whether or not that limit cut it.
            ReadOutcome capped = Service.Read(outcome.EntryId, includeHtml: true, maxHtmlChars: 200);
            Assert.True(capped.BodyHtmlTruncated);
            Assert.Equal(200, capped.BodyHtml!.Length);
            Assert.Equal(full.BodyHtmlTotalChars, capped.BodyHtmlTotalChars);

            // The limit for the text does not go for the HTML.
            ReadOutcome tinyText = Service.Read(outcome.EntryId, maxBodyChars: 100, includeHtml: true);
            Assert.False(tinyText.BodyHtmlTruncated);
            Assert.Contains(token, tinyText.BodyHtml!, StringComparison.Ordinal);

            // A read that goes on further down takes the text from what the server kept, without Outlook. The HTML must
            // come back then too.
            ReadOutcome paged = Service.Read(outcome.EntryId, maxBodyChars: 50, bodyOffset: 20, includeHtml: true);
            Assert.NotNull(paged.BodyHtml);
            Assert.Equal(full.BodyHtmlTotalChars, paged.BodyHtmlTotalChars);

            // No HTML unless it was asked for.
            ReadOutcome plain = Service.Read(outcome.EntryId);
            Assert.Null(plain.BodyHtml);
            Assert.Null(plain.BodyHtmlTotalChars);
            Assert.Null(plain.BodyHtmlTruncated);

            _output.WriteLine(
                $"B2: bodyHtmlTotalChars={full.BodyHtmlTotalChars} truncatedAt200=true locatedVia={full.LocatedVia}");
        }
        finally
        {
            CleanupDraft(outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void NewDraft_BodyHtml_DisplayCase_ScreenshotOfTheRenderedLetter_ThenClosed()
    {
        string token = "B1SHOT" + Marker;

        // Outlook must have a window of its own before this test opens one: an Outlook whose last window closes can end,
        // and the next test then fails with RPC_S_SERVER_UNAVAILABLE (0x800706BA). This window shows the hub alone.
        _fixture.Service.GotoFolder(storeId: LiveIds.StoreId(_fixture.Service, Hub));

        // The hub, and nothing in the window that the test did not write.
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome outcome = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("b1-render"), body: null, display: true,
            signature: null, bcc: null, importance: null, requestReadReceipt: null,
            bodyHtml: RichLetterHtml(token));
        try
        {
            Assert.True(outcome.Displayed);
            Assert.True(
                WaitForInspector(outcome.EntryId, TimeSpan.FromSeconds(20)),
                "no Inspector appeared for the displayed HTML draft within 20 s");

            // The picture is extra: when another window comes to the front there is no file, and never a file of somebody
            // else's window. The other tests here check the HTML itself.
            try
            {
                string path = ScreenCapture.CaptureOutlookWindowByCaptionFragment(
                    Marker,
                    _fixture.ScreenshotsDirectory,
                    $"soakfixB-html-draft-{DateTime.Now:yyyyMMdd-HHmmss}.png");
                FileInfo file = new(path);
                Assert.True(file.Exists && file.Length > 0, "screenshot must exist and be non-empty");
                _output.WriteLine($"B1 screenshot saved: {path} bytes={file.Length}");
            }
            catch (ScreenCaptureSkippedException ex)
            {
                _output.WriteLine($"S5 evidence skipped (no polluted capture written): {ex.Message}");
            }
        }
        finally
        {
            bool closed = _fixture.VerifySession.TryCloseInspectorByEntryId(outcome.EntryId, out string? closeError);
            _output.WriteLine($"inspector close requested: ok={closed} err={closeError ?? "-"}");
            CleanupDraft(outcome.EntryId);
        }

        // Outlook must have survived the close, because the tests after this one need it. An Outlook that ended shows
        // here as RPC_S_SERVER_UNAVAILABLE, and not in whichever test runs next.
        Assert.NotNull(_fixture.VerifySession.GetOpenInspectors());
        AssertNoTaggedArtifactsRemain();
    }

    // ------------------------------------------------------------------ helpers

    private static void AssertRendered(string html, string needle, string what)
    {
        Assert.True(
            html.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0,
            what + " must appear as real markup in the saved HTML");
    }

    private void AssertBodyAboveIntactSignature(string html, string bodyMarker, string signatureMarker, string label) =>
        LiveDraftChecks.AssertBodyAboveIntactSignature(html, bodyMarker, signatureMarker, label, _output.WriteLine);

    private string RequireHtmlBody(string entryId) =>
        LiveDraftChecks.RequireHtmlBody(_fixture.VerifySession, entryId, _fixture.GetStoreId(Hub));

    private bool WaitForInspector(string entryId, TimeSpan timeout)
    {
        LiveWaitBudget wait = LiveWaitBudget.Of(timeout);
        while (wait.HasTimeLeft)
        {
            if (_fixture.VerifySession.GetOpenInspectors().Any(i =>
                string.Equals(i.EntryId, entryId, StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }

            Thread.Sleep(500);
        }

        return false;
    }

    private ComMailBrief WaitForInboxArrival(string seedSubject, DateTime sentUtc)
    {
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);
    }

    private void CleanupDraft(string entryId) => LiveDraftCleanup.DeleteDraft(Hub, Marker, entryId);

    private void AssertNoTaggedArtifactsRemain() => LiveDraftCleanup.AssertNoTaggedArtifactsRemain(Hub, Marker, _output);
}
