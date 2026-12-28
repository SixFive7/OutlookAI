using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A draft's stored HTML, read by its letters and digits (<see cref="StoredBody"/>, <see cref="DraftCharacters"/>; question
/// 223, 2026-12-28). The stored bodies here have the shape Word was measured to store; the words are made up.
/// </summary>
public sealed class StoredBodyTests
{
    /// <summary>What Word puts before a stored body: styles, a comment, a title - none of it the mail's text.</summary>
    internal const string Head = "<html xmlns:o=\"urn:schemas-microsoft-com:office:office\"><head><meta name=Generator content=\"Microsoft Word 15 (filtered medium)\">"
        + "<title>Not the mail</title><style><!-- p.MsoNormal {font-size:11.0pt;} --></style><!--[if gte mso 9]><xml><o:shapedefaults/></xml><![endif]--></head>";

    internal const string SignatureAnchor = "<p class=MsoNormal><a name=\"_MailAutoSig\"><span style='mso-no-proof:yes'>Met vriendelijke groet,</span></a></p>"
        + "<p class=MsoNormal><span style='mso-bookmark:_MailAutoSig'>J. Voorbeeld</span></p>";

    internal const string QuoteAnchor = "<div style='border:none;border-top:solid #E1E1E1 1.0pt'><p class=MsoNormal><a name=\"_MailOriginal\"><b>From:</b></a>"
        + "<span style='mso-bookmark:_MailOriginal'> A. Sender<br><b>Subject:</b> The question</span></p></div>"
        + "<p class=MsoNormal><span style='mso-bookmark:_MailOriginal'>Could you say when?</span></p>";

    [Fact]
    public void AStoredBody_IsCutAtTheFirstMarker()
    {
        StoredBody body = StoredBody.OfHtml(Head + "<body><p>One</p>" + SignatureAnchor + QuoteAnchor + "</body>");

        Assert.Equal("ONE", body.Before);
        Assert.StartsWith("METVRIENDELIJKEGROET", body.After, StringComparison.Ordinal);
        Assert.EndsWith("COULDYOUSAYWHEN", body.After, StringComparison.Ordinal);
        Assert.True(body.Marked && body.Signature && body.Quote);
        StoredBody bare = StoredBody.OfHtml("<p>One</p>");
        Assert.False(bare.Marked || bare.Signature || bare.Quote);
        Assert.Equal("ONE", bare.All);
    }

    [Theory]
    [InlineData("a < b and c > d", "ABANDCD")] // bare signs are text
    [InlineData("<p title=\"x > y\">z</p>", "Z")] // a sign inside a value does not end the tag
    [InlineData("<p title=\"never closed>z</p>", "Z")]
    [InlineData("a<!-- not this --><style>p{}</style><script>var x;</script>b", "AB")]
    [InlineData("caf&eacute; &#233;", "CAF\u00C9\u00C9")]
    [InlineData("", "")]
    public void HtmlIsReadAsAPersonSeesIt(string html, string characters)
    {
        Assert.Equal(characters, DraftCharacters.OfHtml(html));
    }
}
