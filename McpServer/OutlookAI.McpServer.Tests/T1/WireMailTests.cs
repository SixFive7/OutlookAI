using System.Text;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The reader of a mail as it left Outlook (<see cref="MailOnTheWire"/>) and the rule a draft of the product's is held to
/// (<see cref="DraftsOnTheWire.WhatIsWrong"/>), on mails of the two shapes Outlook sent on 2026-12-28: the one every mail
/// program reads, and the one with a winmail.dat that only Outlook does.
/// </summary>
public sealed class WireMailTests
{
    private const string Token = "WIRE001abc";

    [Fact]
    public void AMailEveryProgramReads_IsFoundRight_AndEveryPartOfItIsNamed()
    {
        MailOnTheWire mail = Read(Normal());

        Assert.Null(DraftsOnTheWire.WhatIsWrong(mail, DraftsOnTheWire.New, Token));
        Assert.False(mail.HasTnef);
        Assert.True(mail.HasHtml);
        Assert.True(mail.TextHolds("met é"));
        Assert.Equal("[OutlookAI-McpTest] abc folded over two lines", mail.Header("subject"));
        Assert.Equal(
            "multipart/related(multipart/alternative(text/plain[" + Length(mail, "text/plain") + " bytes], text/html[" + Length(mail, "text/html")
                + " bytes]), image/png[name image001.png; cid; 5 bytes])",
            mail.Root.Describe());
        Assert.Equal(new byte[] { 1, 2, 3, 4, 5 }, Assert.Single(mail.Pictures).Bytes);
    }

    [Fact]
    public void AMailWithAWinmailDat_IsFoundWrong_ThoughItsPlainTextIsWhole()
    {
        string raw = Headers("multipart/mixed; boundary=\"b\"")
            + "--b\r\nContent-Type: text/plain; charset=\"us-ascii\"\r\n\r\nTekst " + Token + "\r\ntesthandtekening\r\n"
            + "--b\r\nContent-Type: application/ms-tnef; name=\"winmail.dat\"\r\nContent-Transfer-Encoding: base64\r\nContent-Disposition: attachment; filename=\"winmail.dat\"\r\n\r\nAQID\r\n--b--\r\n";
        MailOnTheWire mail = Read(raw);

        string wrong = Assert.IsType<string>(DraftsOnTheWire.WhatIsWrong(mail, DraftsOnTheWire.New, Token));
        Assert.Contains("it carries a winmail.dat", wrong, StringComparison.Ordinal);
        Assert.Contains("it has no HTML text", wrong, StringComparison.Ordinal);
        Assert.Contains("picture does not stand in the HTML text", wrong, StringComparison.Ordinal);
        Assert.Contains("application/ms-tnef[name winmail.dat; attachment; 3 bytes]", wrong, StringComparison.Ordinal);

        // A plain-text draft needs no HTML and no picture, but a winmail.dat is wrong there as well.
        MailOnTheWire reply = Read(raw.Replace("testhandtekening", "testhandtekening\r\n" + DraftsOnTheWire.QuotedWords, StringComparison.Ordinal));
        Assert.StartsWith("it carries a winmail.dat - ", DraftsOnTheWire.WhatIsWrong(reply, DraftsOnTheWire.PlainReply, Token), StringComparison.Ordinal);
    }

    [Fact]
    public void APlainTextMail_IsRightForAPlainTextDraft_AndWrongForAnyOther()
    {
        MailOnTheWire mail = Read(Headers("text/plain; charset=\"us-ascii\"") + "Tekst " + Token + "\r\nOutlookAI MCP testhandtekening\r\n" + DraftsOnTheWire.QuotedWords + "\r\n");

        Assert.Null(DraftsOnTheWire.WhatIsWrong(mail, DraftsOnTheWire.PlainReply, Token));
        Assert.Contains("it has no HTML text", DraftsOnTheWire.WhatIsWrong(mail, DraftsOnTheWire.Reply, Token), StringComparison.Ordinal);
    }

    [Fact]
    public void AnUpdatedReplyToAPlainTextMail_ThatLostItsSignature_IsNamedAsTheKnownFault_AndHeldToTheRest()
    {
        MailOnTheWire lost = Read(Headers("text/plain; charset=\"us-ascii\"") + "Tekst " + Token + "\r\n" + DraftsOnTheWire.QuotedWords + "\r\n");

        Assert.Contains("the signature is not in it", DraftsOnTheWire.WhatIsWrong(lost, DraftsOnTheWire.PlainReply, Token), StringComparison.Ordinal);
        Assert.Null(DraftsOnTheWire.WhatIsWrong(lost, DraftsOnTheWire.PlainReply, Token, signed: false));
        Assert.Contains("the text is not in it", DraftsOnTheWire.WhatIsWrong(lost, DraftsOnTheWire.PlainReply, "elsewhere", signed: false), StringComparison.Ordinal);
        Assert.EndsWith("which is MISSING here", DraftsOnTheWire.KnownFault(lost), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("{0}\r\ntesthandtekening\r\n", "the quoted mail is not in it")]
    [InlineData("{0}\r\nOrigineel bericht\r\ntesthandtekening\r\n", "do not stand in that order")]
    [InlineData("testhandtekening\r\n{0}\r\nOrigineel bericht\r\n", "do not stand in that order")]
    public void AReplyWithoutItsQuotedMail_AndOneOutOfOrder_AreFoundWrong(string text, string said)
    {
        MailOnTheWire mail = Read(Headers("text/plain; charset=\"us-ascii\"") + text.Replace("{0}", Token, StringComparison.Ordinal));

        foreach (string kind in new[] { DraftsOnTheWire.PlainReply, DraftsOnTheWire.PlainForward })
        {
            Assert.StartsWith(said, DraftsOnTheWire.WhatIsWrong(mail, kind, Token)!.Replace("the text, the signature and the quoted mail ", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void APictureBesideTheText_AMissingTextAndAMissingSignature_AreEachNamed()
    {
        Assert.Contains("a picture is an attachment beside the text (image/png[name image001.png; cid; 5 bytes])",
            DraftsOnTheWire.WhatIsWrong(Read(Normal().Replace("cid:image001.png@01DD", "cid:other", StringComparison.Ordinal)), DraftsOnTheWire.New, Token),
            StringComparison.Ordinal);
        Assert.Contains("the text is not in it", DraftsOnTheWire.WhatIsWrong(Read(Normal()), DraftsOnTheWire.New, "elsewhere"), StringComparison.Ordinal);
        Assert.Contains("the signature is not in it",
            DraftsOnTheWire.WhatIsWrong(Read(Normal().Replace("testhandtekening", "x", StringComparison.Ordinal)), DraftsOnTheWire.New, Token),
            StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("MIME-Version: 1.0", "MIME-Version: 1.0\r\nX-OutlookAI-Signature: chosen", "the header X-OutlookAI-Signature")]
    [InlineData("MIME-Version: 1.0", "MIME-Version: 1.0\r\nX-Mark: outlookai chosen by the agent", "the header X-Mark")]
    [InlineData("<body>", "<body><!-- OutlookAI signature: chosen -->", "the part text/html")]
    [InlineData("<body>", "<body><span data-mark=3DOutlookAI>", "the part text/html")]
    [InlineData("name=\"image001.png\"", "name=\"OutlookAI.png\"", "the part image/png")]
    [InlineData("AQIDBAU=", "TwB1AHQAbABvAG8AawBBAEkA", "the part image/png")]
    [InlineData("AQIDBAU=", "AE8AdQB0AGwAbwBvAGsAQQBJAA==", "the part image/png")]
    public void AWordOfOutlookAIsOwn_IsFoundWhereverItStands(string instead, string mark, string place)
    {
        string raw = Normal();
        Assert.Contains(instead, raw, StringComparison.Ordinal);

        string wrong = Assert.IsType<string>(DraftsOnTheWire.WhatIsWrong(Read(raw.Replace(instead, mark, StringComparison.Ordinal)), DraftsOnTheWire.New, Token));

        Assert.Contains("OutlookAI is named in " + place, wrong, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("new own one sender", null)]
    [InlineData("new own sender", "one is not in it")]
    [InlineData("new one own sender", "one stands too high")]
    [InlineData("new own one own sender", "own is in it twice")]
    [InlineData("own one", "new is not in it, sender is not in it")]
    public void WhatEachOfAMailsWritersWrote_IsAskedForOnce_AndInItsPlace(string text, string? wrong)
    {
        Assert.Equal(wrong, DraftsOnTheWire.NotOnceInOrder(text, "new", "own", "one", "sender"));
    }

    [Fact]
    public void ASectionThatIsCutOff_AndBase64ThatIsNone_AreReadAsFarAsTheyGo()
    {
        MailOnTheWire cut = Read("Content-Type: multipart/mixed; boundary=b\n\n--b\nContent-Type: text/plain\n\nhalf");
        Assert.Equal("half", Assert.Single(cut.Root.Parts).Text);

        MailOnTheWire bad = Read("Content-Type: application/octet-stream\r\nContent-Transfer-Encoding: base64\r\n\r\nA\r\n");
        Assert.Empty(bad.Root.Bytes);
    }

    private static int Length(MailOnTheWire mail, string contentType) => mail.Root.All().Single(p => p.ContentType == contentType).Bytes.Length;

    private static MailOnTheWire Read(string raw) => MailOnTheWire.Parse(Encoding.Latin1.GetBytes(raw));

    private static string Headers(string contentType)
    {
        return "Received: from test by sink\r\nFrom: \"OutlookAI Tier\" <tier@vm.invalid>\r\nTo: \"'OutlookAI Tier'\" <tier@vm.invalid>\r\n"
            + "Subject: [OutlookAI-McpTest] abc folded\r\n over two lines\r\nMIME-Version: 1.0\r\nContent-Type: " + contentType + "\r\n\r\n";
    }

    /// <summary>A reply as Outlook sends one that carries no form of its own: plain text and HTML, and the signature's picture beside them.</summary>
    private static string Normal()
    {
        return Headers("multipart/related;\r\n\tboundary=\"outer\"") + "This is a multipart message in MIME format.\r\n\r\n"
            + "--outer\r\nContent-Type: multipart/alternative; boundary=\"inner\"\r\n\r\n"
            + "--inner\r\nContent-Type: text/plain; charset=\"us-ascii\"\r\nContent-Transfer-Encoding: 7bit\r\n\r\nTekst " + Token
            + "\r\nOutlookAI MCP testhandtekening\r\nVan: OutlookAI Tier\r\n--inner\r\n"
            + "Content-Type: text/html; charset=\"utf-8\"\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n"
            + "<html><body><p>Tekst " + Token + " met =C3=A9</p><p><span class=3DSpellE>OutlookAI</span> MCP=\r\n <span class=3DSpellE>testhandtekening</span></p>"
            + "<img src=3D\"cid:image001.png@01DD\"><p>From: <span class=3DSpellE>OutlookAI</span> Tier</p></body></html>\r\n--inner--\r\n\r\n"
            + "--outer\r\nContent-Type: image/png; name=\"image001.png\"\r\nContent-Transfer-Encoding: base64\r\nContent-ID: <image001.png@01DD>\r\n\r\nAQIDBAU=\r\n--outer--\r\n";
    }
}
