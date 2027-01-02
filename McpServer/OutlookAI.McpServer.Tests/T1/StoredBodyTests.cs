// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A draft's stored HTML, read by its letters and digits (<see cref="StoredBody"/>, <see cref="DraftCharacters"/>). The stored
/// bodies here have the shape in which Word stores them; the words are made up.
/// </summary>
public sealed class StoredBodyTests
{
    /// <summary>What Word puts before a stored body: styles, a comment, a title. None of it is the mail's text.</summary>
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

    /// <summary>The mark of a sender's signature is not the draft's, as <see cref="OutlookAI.Core.AddIn.ComposeDocument"/> has it in the open document.</summary>
    [Fact]
    public void ASignatureInTheQuotedMail_IsNotTheDrafts()
    {
        StoredBody senders = StoredBody.OfHtml("<body><p>One</p>" + QuoteAnchor + SignatureAnchor + "</body>");
        Assert.Equal((true, false, true, "ONE"), (senders.Marked, senders.Signature, senders.Quote, senders.Before));

        // A draft that version 3.1.0.325 or an older one made has its signature at the very start of the quoted mail, with either mark first.
        StoredBody old = StoredBody.OfHtml("<body><p>One</p><p><a name=\"_MailOriginal\"></a><a name=\"_MailAutoSig\">Sig</a></p>" + QuoteAnchor + "</body>");
        Assert.True(old.Signature && old.Quote);
    }

    /// <summary>A picture that Word did not store stays a link to a file, which shows nothing to who gets the mail.</summary>
    [Theory]
    [InlineData("<p>See <img width=40 src=\"file:///C:/Pictures/plan.png\"></p>", 1)]
    [InlineData("<p><IMG SRC = 'FILE://server/share/plan.png'><img\r\nsrc=file:///C:/Pictures/plan.png></p>", 2)]
    [InlineData("<blockquote>Said</blockquote>" + SignatureAnchor + "<p><img src=\"file:///C:/Pictures/logo.png\"></p>" + QuoteAnchor, 1)]
    [InlineData("<p><img src=\"cid:image001.png@01DA\" alt=\"file:plan.png\"><img src=\"https://www.example.com/a.png\"></p>", 0)]
    [InlineData("<p><a href=\"file:///C:/Pictures/plan.png\">src=file:</a><!-- <img src=\"file:///C:/Pictures/plan.png\"> --></p>", 0)]
    [InlineData(QuoteAnchor + "<p><img src=\"file:///C:/Theirs/plan.png\"></p>", 0)]
    [InlineData("<div class=\"gmail_quote\"><img src=\"file:///C:/Theirs/plan.png\"></div>", 0)]
    public void APictureThatIsOnlyALinkToAFile_IsCounted_AboveTheQuotedMail(string html, int linked)
    {
        Assert.Equal(linked, StoredBody.OfHtml(Head + "<body>" + html + "</body>").LinkedPictures);
    }

    [Theory]
    [InlineData("a < b and c > d", "ABANDCD")] // bare signs are text
    [InlineData("<p title=\"x > y\">z</p>", "Z")] // a sign inside a value does not end the tag
    [InlineData("<p title=\"never closed>z</p>", "Z")]
    [InlineData("a<!-- not this --><style>p{}</style><script>var x;</script>b", "AB")]
    [InlineData("caf&eacute; &#233;", "CAF\u00C9\u00C9")]
    [InlineData("&#x9C;uvre &#138;koda &#0000000000156;", "\u0152UVRE\u0160KODA\u0152")] // a letter by its number in windows-1252
    [InlineData("Jan &AMP; Co", "JANCO")]
    [InlineData("", "")]
    public void HtmlIsReadAsAPersonSeesIt(string html, string characters)
    {
        Assert.Equal(characters, DraftCharacters.OfHtml(html));
    }
}
