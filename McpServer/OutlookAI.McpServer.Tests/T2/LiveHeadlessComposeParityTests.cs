// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A draft composed while Outlook has no visible window is as good as one composed with a window, and composing it puts
/// nothing on the user's screen.
/// <para>
/// Without Word in the compose the answer still looks like a draft, and less is in it: the body is spliced into the HTML,
/// a signature that was asked for is left out, its images are not embedded, the recipients come back empty and
/// <c>update_draft</c> fails. So this asserts the same of whatever state it finds Outlook in, and prints that state,
/// because a test that holds in one window state says nothing of the other.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveHeadlessComposeParityTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveHeadlessComposeParityTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    /// <summary>
    /// A word of the test signature's own text, and nowhere else. Without a space: Word breaks the lines of its HTML at
    /// about 78 columns, so a phrase can be split over two lines and not be found in the markup.
    /// </summary>
    private const string SignatureToken = "testhandtekening";

    private string RequireHtmlBody(string entryId) =>
        LiveDraftChecks.RequireHtmlBody(_fixture.VerifySession, entryId, _fixture.GetStoreId(Hub));

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void ComposedWithNoVisibleWindow_TheDraftIsFullyCapable_AndNothingIsPutOnScreen()
    {
        bool? headlessAtStart = HealthReporting.TryGetOutlookHeadless();
        int visibleBefore = ComposeSurface.CountUserVisibleWindows();
        IReadOnlyList<UserVisibleWindows.Window> windowsBefore = UserVisibleWindows.Take();
        string windowsAtStart = UserVisibleWindows.List("at the start", windowsBefore, visibleBefore);
        _output.WriteLine(windowsAtStart);

        using TestSignature sig = TestSignature.Create(Marker);
        string subject = _fixture.TaggedSubject("headless-parity");
        // The tokens to look for have no spaces either, for the same reason.
        string heading = "Kwartaalrapportage" + Marker;
        string cell = "CELL" + Marker;
        string bodyHtml =
            "<h1>" + heading + "</h1>"
            + "<p>Geachte <strong>heer</strong>,</p>"
            + "<table><thead><tr><th>Post</th></tr></thead><tbody><tr><td>" + cell + "</td></tr></tbody></table>";

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome outcome = Service.NewDraft(
            Hub, Hub, cc: null, subject, body: null, display: false, signature: sig.Name, bodyHtml: bodyHtml);

        // 1. The tool's own answer reports nothing missing.
        Assert.Equal("wordEditor", outcome.BodyPlacement);
        Assert.Null(outcome.ComposeSurfaceError);
        Assert.Null(outcome.ComposeSurfaceAdvice);
        Assert.Equal("html", outcome.BodyFormat);

        Assert.True(outcome.SignatureApplied, $"signature override must apply (error: {outcome.SignatureError ?? "-"})");
        Assert.Null(outcome.SignatureError);

        Assert.NotNull(outcome.Recipients);
        Assert.NotEmpty(outcome.Recipients!);

        // With no window at the start, everything above was shown with nothing on the user's screen. Whether this draft
        // had to have its window activated is printed and not asserted: the effect outlives the window that had it, so a
        // later draft in the same Outlook can find Word there already.
        if (headlessAtStart == true)
        {
            Assert.True(visibleBefore == 0, $"Outlook was window-less at the start, and {visibleBefore} user-visible window(s) were counted{windowsAtStart}");
        }

        // 2. The stored HTML, the only place where these faults show. Read through the product's own read tool: the draft
        // is updated below, and Outlook can crash when another program opens a signed draft between the product's calls.
        string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, outcome.EntryId);

        int wordSectionAt = html.IndexOf("WordSection1", StringComparison.OrdinalIgnoreCase);
        int bodyAt = html.IndexOf(heading, StringComparison.Ordinal);
        int sigAnchorAt = html.IndexOf("_MailAutoSig", StringComparison.OrdinalIgnoreCase);
        int sigContentAt = html.IndexOf(SignatureToken, StringComparison.OrdinalIgnoreCase);

        _output.WriteLine(
            $"headlessAtStart={headlessAtStart} promoted={outcome.ComposeSurfacePromoted} "
            + $"wordSection@{wordSectionAt} body@{bodyAt} sigAnchor@{sigAnchorAt} sigContent@{sigContentAt} len={html.Length}");

        // An HTML body is real markup, not escaped text, and not a bare div put into the page.
        Assert.Contains("<h1", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<table", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(cell, html, StringComparison.Ordinal);
        Assert.DoesNotContain("&lt;h1", html, StringComparison.OrdinalIgnoreCase);

        // Inside Outlook's own message container. A body put right after the body tag is outside it and loses the
        // message's style.
        Assert.True(wordSectionAt >= 0, "Outlook's WordSection1 container must be present");
        Assert.True(bodyAt > wordSectionAt, $"body must sit inside WordSection1 (wordSection@{wordSectionAt} body@{bodyAt})");

        // The body above the signature, and the signature's marker still around the signature alone, not around the whole
        // message.
        Assert.True(bodyAt >= 0, "the agent body must be present");
        Assert.True(sigAnchorAt > bodyAt, $"the signature anchor must follow the body (body@{bodyAt} anchor@{sigAnchorAt})");
        Assert.True(sigContentAt > sigAnchorAt, $"signature content must follow its anchor (anchor@{sigAnchorAt} content@{sigContentAt})");

        // A real inline attachment, a cid: that leads to it, no link to a file and no path of this PC in what a recipient
        // gets.
        Assert.Contains("src=\"cid:", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("src=\"file:///", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("C:\\Users", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<v:rect", html, StringComparison.OrdinalIgnoreCase);

        AttachmentView image = Assert.Single(outcome.Attachments!);
        Assert.True(
            image.SizeBytes > 0,
            $"the embedded signature image must echo real bytes, got {image.SizeBytes?.ToString() ?? "null"}");

        // 3. update_draft.
        string revisedHeading = "HerzieneRapportage" + Marker;
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
        UpdateDraftOutcome updated = Service.UpdateDraft(
            outcome.EntryId, bodyHtml: "<h2>" + revisedHeading + "</h2><p>Tweede versie.</p>", display: false);

        Assert.Equal("updated", updated.Status);
        Assert.Equal("wordEditor", updated.BodyPlacement);

        // The product's last call on the draft, its read. The test's own reads come after it.
        Assert.NotEmpty(Service.Read(updated.EntryId, maxBodyChars: 0).Attachments!);

        string after = RequireHtmlBody(updated.EntryId);
        Assert.Contains(revisedHeading, after, StringComparison.Ordinal);
        Assert.DoesNotContain(heading, after, StringComparison.Ordinal);

        // The signature and its embedded image survive the change.
        Assert.Contains(SignatureToken, after, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("src=\"cid:", after, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("src=\"file:///", after, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<v:rect", after, StringComparison.OrdinalIgnoreCase);
        Assert.Null(updated.InlineImagesDropped);

        // An ordinary message, with no custom form in it: one that has a form leaves Outlook as a winmail.dat. Read after
        // the update, so a form that an update saved is found too.
        MailFormFacts facts = LiveOutlookTestMailer.ReadFormFacts(Hub, updated.EntryId, Marker);
        Assert.Equal("IPM.Note", facts.MessageClass, ignoreCase: true);
        Assert.True(facts.Form.NoneThere, "the draft is not shown to be free of a custom form after new_draft and update_draft: " + facts.Form);

        // 4. The user's screen is as it was.
        int visibleAfter = ComposeSurface.CountUserVisibleWindows();
        string windows = UserVisibleWindows.Describe(windowsBefore, UserVisibleWindows.Take(), visibleBefore, visibleAfter);
        _output.WriteLine(windows);

        Assert.True(
            visibleAfter <= visibleBefore,
            $"composing must not put a window on screen (user-visible windows {visibleBefore} -> {visibleAfter}){windows}");

        _output.WriteLine(
            $"parity ok: placement={outcome.BodyPlacement} signatureApplied={outcome.SignatureApplied} "
            + $"imageBytes={image.SizeBytes} recipients={outcome.Recipients!.Count} visibleWindows={visibleBefore}->{visibleAfter}");
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void APlainTextDraftIsAlsoFullyComposed_WithNoDegradationReported()
    {
        int visibleBefore = ComposeSurface.CountUserVisibleWindows();
        IReadOnlyList<UserVisibleWindows.Window> windowsBefore = UserVisibleWindows.Take();
        _output.WriteLine(UserVisibleWindows.List("at the start", windowsBefore, visibleBefore));
        string subject = _fixture.TaggedSubject("headless-parity-text");
        string agentText = "PlatteTekstHeadless" + Marker; // no space: Word breaks the lines of its HTML

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome outcome = Service.NewDraft(Hub, Hub, cc: null, subject, agentText, display: false);

        // Nothing is reported as missing when nothing is missing. Advice that always stands there is advice an agent
        // learns to ignore.
        Assert.Equal("wordEditor", outcome.BodyPlacement);
        Assert.Null(outcome.ComposeSurfaceError);
        Assert.Null(outcome.ComposeSurfaceAdvice);
        Assert.Equal("text", outcome.BodyFormat);
        Assert.NotEmpty(outcome.Recipients!);

        string html = RequireHtmlBody(outcome.EntryId);
        int wordSectionAt = html.IndexOf("WordSection1", StringComparison.OrdinalIgnoreCase);
        int bodyAt = html.IndexOf(agentText, StringComparison.Ordinal);
        Assert.True(wordSectionAt >= 0 && bodyAt > wordSectionAt, $"wordSection@{wordSectionAt} body@{bodyAt}");

        int visibleAfter = ComposeSurface.CountUserVisibleWindows();
        string windows = UserVisibleWindows.Describe(windowsBefore, UserVisibleWindows.Take(), visibleBefore, visibleAfter);
        _output.WriteLine(windows);

        Assert.True(visibleAfter <= visibleBefore, $"user-visible windows {visibleBefore} -> {visibleAfter}{windows}");

        _output.WriteLine($"text parity ok: body@{bodyAt} wordSection@{wordSectionAt} visible={visibleBefore}->{visibleAfter}");
    }
}
