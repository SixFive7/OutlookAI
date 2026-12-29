using OutlookAI.Core.AddIn;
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

    /// <summary>As <see cref="OutlookAI.Core.AddIn.ComposeDocument"/> has it in the open document: the mark of a sender's signature is not the draft's.</summary>
    [Fact]
    public void ASignatureInTheQuotedMail_IsNotTheDrafts()
    {
        StoredBody senders = StoredBody.OfHtml("<body><p>One</p>" + QuoteAnchor + SignatureAnchor + "</body>");
        Assert.Equal((true, false, true, "ONE"), (senders.Marked, senders.Signature, senders.Quote, senders.Before));

        // OutlookAI put its signature at the very start of the quoted mail until version 3.1.0.325, with either mark first.
        StoredBody old = StoredBody.OfHtml("<body><p>One</p><p><a name=\"_MailOriginal\"></a><a name=\"_MailAutoSig\">Sig</a></p>" + QuoteAnchor + "</body>");
        Assert.True(old.Signature && old.Quote);
    }

    /// <summary>
    /// Word stores a drawing that floats beside the text in a comment for itself, with its place on the page, and a picture in
    /// the line there too, without one. The shape is what a saved draft of 2026-12-29 had (runbook 4.22).
    /// </summary>
    [Fact]
    public void TheDrawingsBesideTheDraftsOwnText_AreNamed()
    {
        const string arrow = "<!--[if gte vml 1]><v:shapetype id=\"_x0000_t13\" coordsize=\"21600,21600\" path=\"m@0,l@0@1xe\"><v:handles><v:h position=\"#0,#1\"/></v:handles></v:shapetype>"
            + "<v:shape id=\"Arrow_x003a__x0020_Right_x0020_2\" o:spid=\"_x0000_s1027\" type=\"#_x0000_t13\" style='position:absolute;margin-left:-62pt;width:60pt' o:gfxdata=\"A>B\"/><![endif]-->"
            + "<![if !vml]><span style='mso-ignore:vglayout;position:relative'><img width=83 src=\"cid:image001.png@01\"></span><![endif]>";
        const string box = "<!--[if gte vml 1]><v:shape id=\"Text_x0020_Box_x0020_1\" type=\"#_x0000_t202\" style='position:absolute;width:80pt'><v:textbox/></v:shape><![endif]-->";
        const string inLine = "<!--[if gte vml 1]><v:shape id=\"Picture_x0020_3\" style='width:75pt;height:75pt;visibility:visible'><v:imagedata src=\"cid:image002.png@01\"/></v:shape><![endif]-->";
        const string group = "<!--[if gte vml 1]><v:group id=\"Group_x0020_4\" style='position:absolute;width:90pt'><v:rect id=\"Rectangle_x0020_5\" style='position:absolute;width:9pt'/>"
            + "<v:oval style='position:absolute;width:9pt'/></v:group><v:line id=\"_x0000_s1031\" style=\"position:absolute\" from=\"1,1\" to=\"2,2\"/><![endif]-->";

        StoredBody body = StoredBody.OfHtml(Head + "<body><p>" + arrow + "One</p><p>" + inLine + "Two" + box + "</p><p>" + group + "</p>" + SignatureAnchor + arrow + QuoteAnchor + box + "</body>");
        Assert.Equal(new[] { "Arrow: Right 2", "Text Box 1", "Group 4", "a drawing" }, body.Drawings);
        Assert.Equal("ONETWO", body.Before);
        Assert.Empty(StoredBody.OfHtml("<body><!-- v:shape style='position:absolute' --><p>One</p>" + inLine + QuoteAnchor + box + "</body>").Drawings);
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
