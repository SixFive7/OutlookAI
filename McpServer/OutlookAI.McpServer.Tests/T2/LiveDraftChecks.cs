// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the live draft tests check about a draft: its mail facts and its HTML, read or the test fails; where the text
/// stands in Outlook's own HTML; and a window that opens or closes. Everything here reads; nothing writes. A check
/// between the product's calls on a draft reads its HTML through the product
/// (<see cref="RequireHtmlBodyThroughTheProduct"/>).
/// </summary>
internal static class LiveDraftChecks
{
    /// <summary>The draft's mail facts, or the test fails saying why they could not be read.</summary>
    public static ComDraftInfo RequireMailInfo(OutlookComSession session, string entryId, string? storeId)
    {
        ComDraftInfo? info = session.TryGetMailInfo(entryId, storeId, out string? error);
        Assert.True(info != null, $"mail info unavailable: {error ?? "unknown"}");
        return info!;
    }

    /// <summary>Whether the store is an Exchange mailbox. One whose type cannot be read counts as one.</summary>
    public static bool IsExchangeStore(OutlookComSession session, string storeDisplayName)
    {
        ComStoreDetail? detail = session.GetStoreDetails()
            .FirstOrDefault(s => string.Equals(s.DisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase));
        return detail?.ExchangeStoreType is not int type || SpecialFolders.IsExchangeStore(type);
    }

    /// <summary>The draft's HTML body, or the test fails saying why it could not be read.</summary>
    public static string RequireHtmlBody(OutlookComSession session, string entryId, string storeId)
    {
        string? html = session.TryGetHtmlBody(entryId, storeId, out string? error);
        Assert.True(!string.IsNullOrEmpty(html), $"draft HTML unavailable: {error ?? "empty"}");
        return html!;
    }

    /// <summary>
    /// The draft's HTML body through the product's own read tool (<c>include_html</c>), whole, or the test fails: the
    /// same stored <c>HTMLBody</c> that <see cref="RequireHtmlBody"/> reads. For a check between the product's calls on a
    /// draft. A test that opens a signed draft through its own session between those calls can make Outlook crash in the
    /// next one, so it does that only after the product's last call on the draft.
    /// </summary>
    public static string RequireHtmlBodyThroughTheProduct(MailService service, string entryId)
    {
        ReadOutcome read = service.Read(entryId, maxBodyChars: 0, includeHtml: true, maxHtmlChars: MailService.BodyCharsCap);
        Assert.True(read.BodyHtmlTruncated != true, $"the product's read cut the draft HTML at {MailService.BodyCharsCap} of {read.BodyHtmlTotalChars} characters");
        Assert.True(!string.IsNullOrEmpty(read.BodyHtml), "draft HTML unavailable through the product's read: empty");
        return read.BodyHtml!;
    }

    /// <summary>Where <paramref name="needle"/> first stands in the draft HTML, or the test fails naming <paramref name="what"/>.</summary>
    public static int RequireIndexOf(string html, string needle, string what)
    {
        int at = html.IndexOf(needle, StringComparison.Ordinal);
        Assert.True(at >= 0, what + " must be present in the draft HTML");
        return at;
    }

    /// <summary>
    /// The text stands inside Outlook's own document container. Put straight after &lt;body&gt;, it would not have the
    /// message's style.
    /// </summary>
    public static void AssertBodyInsideWordSection(string html, int bodyAt)
    {
        int section = html.IndexOf("WordSection1", StringComparison.OrdinalIgnoreCase);
        Assert.True(section >= 0, "Outlook's WordSection container must be present");
        Assert.True(bodyAt > section, $"agent body must sit INSIDE WordSection1 (section@{section} body@{bodyAt})");
    }

    /// <summary>
    /// In the raw HTML the text comes first, then the bookmark of the signature, then the signature's own content. Text
    /// inside that bookmark would be replaced together with the signature.
    /// </summary>
    public static void AssertBodyAboveIntactSignature(
        string html, string bodyMarker, string signatureMarker, string label, Action<string> output)
    {
        int bodyAt = RequireIndexOf(html, bodyMarker, "agent body");
        int anchorAt = RequireIndexOf(html, "_MailAutoSig", "signature region");
        int signatureAt = RequireIndexOf(html, signatureMarker, "signature content");

        Assert.True(bodyAt < anchorAt, $"{label}: agent body must precede the signature region (body@{bodyAt} sig@{anchorAt})");
        Assert.True(bodyAt < signatureAt, $"{label}: agent body must precede the signature content");

        // The signature keeps its own HTML: the test signature's picture is still an <img> element, not flattened to
        // text.
        Assert.Contains("<img", html, StringComparison.OrdinalIgnoreCase);
        AssertBodyInsideWordSection(html, bodyAt);
        output($"[{label}]: bodyAt={bodyAt} signatureAnchorAt={anchorAt} signatureContentAt={signatureAt} imgPreserved=true");
    }

    /// <summary>
    /// The open inspector showing <paramref name="entryId"/>, polled until it is there
    /// (<paramref name="present"/>) or gone, within <paramref name="timeout"/>; the last reading either way.
    /// </summary>
    public static ComInspectorInfo? PollForInspector(OutlookComSession session, string entryId, bool present, TimeSpan timeout)
    {
        LiveWaitBudget wait = LiveWaitBudget.Of(timeout);
        ComInspectorInfo? last = null;
        while (wait.HasTimeLeft)
        {
            last = session.GetOpenInspectors()
                .FirstOrDefault(i => i.EntryId != null && string.Equals(i.EntryId, entryId, StringComparison.OrdinalIgnoreCase));
            if ((last != null) == present)
            {
                return last;
            }

            Thread.Sleep(500);
        }

        return last;
    }
}
