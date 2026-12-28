using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The quoted mail Outlook marks nothing at: a reply to a plain-text mail, and any draft saved in a format that stores no
/// markers (<see cref="UnmarkedQuote"/>; question 223, 2026-12-28). Until then the new text took the quoted mail's place.
/// And the signature of such a saved draft, which is told by its words (<see cref="UnmarkedSignature"/>).
/// Where the quote starts is a pure function; that the text then goes above it is shown on a stand-in for Word's document
/// here (<see cref="PlainDocument"/>), and in Outlook by <c>T2/LivePlainTextDraftTests</c>.
/// </summary>
public sealed class UnmarkedQuoteTests
{
    private const string English = "-----Original Message-----\r\nFrom: A. Sender <a.sender@example.com> \r\nSent: Monday, 28 December 2026 10:00\r\nTo: B. Reader\r\nSubject: The question\r\n\r\nCould you say when?\r\n";

    // ------------------------------------------------------------------ the line above a stored quote

    [Fact]
    public void TheQuoteStartsAtOutlooksOwnLine()
    {
        const string mine = "On Monday.\r\n\r\nJ. Voorbeeld\r\n\r\n";
        Assert.Equal(mine.Length, UnmarkedQuote.FindHeader(mine + English));
        Assert.Equal(0, UnmarkedQuote.FindHeader(English));
    }

    [Theory]
    [InlineData("-----Oorspronkelijk bericht-----\r\nVan: A. Sender\r\nVerzonden: maandag\r\n")] // Dutch
    [InlineData("-----Urspr\u00FCngliche Nachricht-----\r\nVon: A. Sender\r\nGesendet: Montag\r\n")] // German
    [InlineData("-----Message d'origine-----\r\nDe : A. Sender\r\nEnvoy\u00E9 : lundi\r\n")] // French: a space before the colon
    [InlineData("-----\u5143\u306E\u30E1\u30C3\u30BB\u30FC\u30B8-----\r\n\u5DEE\u51FA\u4EBA\uFF1A A\r\n\u9001\u4FE1\u65E5\u6642\uFF1A x\r\n")] // Japanese, with the full-width colon
    [InlineData("> -----Original Message-----\r\n> From: A. Sender\r\n> Sent: Monday\r\n")] // Outlook set to prefix each line
    [InlineData("-----Original Message-----\rFrom: A. Sender\vSent: Monday\r")] // as Word's document has it
    [InlineData("-----Original Message-----\r\n\r\nFrom: A. Sender\r\n\r\nSent: Monday\r\n")]
    public void TheLineIsFoundInAnyLanguageAndForm(string quote)
    {
        Assert.Equal(6, UnmarkedQuote.FindHeader("Mine\r\n" + quote));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("On Monday.\r\nJ. Voorbeeld")]
    [InlineData("----- Planning -----\r\nWe start in May.\r\nThen we see.\r\n")] // a person's own ruled-off heading
    [InlineData("----- Planning -----\r\nStart: May\r\nand then we see\r\nEnd: June\r\n")] // one name and value is not a mail's header
    [InlineData("--------------------\r\nFrom: A\r\nTo: B\r\n")] // a rule without a caption
    [InlineData("--Original Message--\r\nFrom: A\r\nTo: B\r\n")]
    [InlineData("--- Details ---\r\nDate: Friday\r\nTime: 10:00\r\n")] // two of them under a heading of his own
    [InlineData("----- Details -----\r\nDate: Friday\r\nTime: 10:00\r\n")] // Outlook puts no space there
    [InlineData("------Details------\r\nDate: Friday\r\nTime: 10:00\r\n")] // nor six hyphens
    [InlineData("-----Original Message-----\r\n")]
    public void WhatIsNoQuote_IsNotTakenForOne(string? text)
    {
        Assert.Equal(-1, UnmarkedQuote.FindHeader(text));
    }

    [Theory]
    [InlineData("\r\r\u00A0\rQuoted\r", 0, 4)]
    [InlineData("Signature\r\rQuoted\r", 9, 11)]
    [InlineData("\r\r", 0, -1)]
    [InlineData(null, 0, -1)]
    public void TheFirstLineWithText_IsWhereAFreshQuoteStarts(string? text, int from, int start)
    {
        Assert.Equal(start, UnmarkedQuote.FirstText(text, from));
    }

    // ------------------------------------------------------------------ and the text goes above it

    [Fact]
    public void AFreshReplyToAPlainTextMail_KeepsTheWholeQuote()
    {
        // As Outlook makes it: empty lines, then the mail, whatever its form.
        PlainDocument document = new("\r\r" + English.Replace("\r\n", "\r", StringComparison.Ordinal));
        string quote = document.Text.TrimStart('\r');

        Assert.True(UnmarkedQuote.MarkWhatIsThere(document));
        Assert.True(ComposeDocument.WriteDraftText(document, "On Monday.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: false).Inserted);

        Assert.StartsWith("On Monday.\r", document.Text, StringComparison.Ordinal);
        Assert.EndsWith(quote, document.Text, StringComparison.Ordinal);
        Assert.Equal("On Monday.", ComposeDocument.ReadDraftText(document));
        Assert.Equal(quote.Trim('\r'), ComposeDocument.ReadThreadText(document).Trim('\r'));
    }

    [Fact]
    public void ASavedReply_HasOnlyItsOwnTextReplaced()
    {
        PlainDocument document = new("The first text.\r\r" + English.Replace("\r\n", "\r", StringComparison.Ordinal));

        Assert.True(UnmarkedQuote.MarkFromItsHeader(document));
        Assert.True(ComposeDocument.WriteDraftText(document, "The second.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: false).Inserted);

        Assert.DoesNotContain("The first text.", document.Text, StringComparison.Ordinal);
        Assert.StartsWith("The second.\r", document.Text, StringComparison.Ordinal);
        Assert.Contains("\r-----Original Message-----\rFrom: A. Sender", document.Text, StringComparison.Ordinal);
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(document.Text, "Could you say when"));
    }

    [Fact]
    public void ADraftOutlookMarkedItself_AndOneWithNoQuote_AreLeftAlone()
    {
        PlainDocument marked = new("Mine\rQuoted mail\r");
        marked.Bookmarks.Add(ComposeDocument.OriginalBookmark, marked.Range(5, 17));
        Assert.False(UnmarkedQuote.MarkWhatIsThere(marked));
        Assert.Equal((5, 17), marked.Marks[ComposeDocument.OriginalBookmark]);

        PlainDocument fresh = new("\r");
        Assert.False(UnmarkedQuote.MarkWhatIsThere(fresh));
        PlainDocument mine = new("Only my own text\r");
        Assert.False(UnmarkedQuote.MarkFromItsHeader(mine));
        Assert.Empty(mine.Marks);
    }

    [Fact]
    public void AnInjectedSignature_StaysOutOfTheQuote()
    {
        PlainDocument document = new("\rJ. Voorbeeld\r\rQuoted mail\r");
        document.Bookmarks.Add(ComposeDocument.SignatureBookmark, document.Range(1, 14));

        Assert.True(UnmarkedQuote.MarkWhatIsThere(document));
        Assert.Equal(15, document.Marks[ComposeDocument.OriginalBookmark].Start);
    }

    [Fact]
    public void AFieldAboveTheQuote_MovesThePositions_AndTheLineIsStillFound()
    {
        // Word makes a typed address a link: its field takes positions the text does not show.
        PlainDocument document = new("See the page.\r\r" + English.Replace("\r\n", "\r", StringComparison.Ordinal), hiddenAt: 4, hidden: 30);

        Assert.True(UnmarkedQuote.MarkFromItsHeader(document));
        Assert.Equal(15 + 30, document.Marks[ComposeDocument.OriginalBookmark].Start);
    }

    // ------------------------------------------------------------------ the signature of a saved draft

    private static readonly string[] Signatures =
    {
        DraftCharacters.Of("J. Voorbeeld"),
        DraftCharacters.Of("Met vriendelijke groet, J. Voorbeeld www.example.com"),
        DraftCharacters.Of("Somebody else"),
    };

    [Fact]
    public void ASignature_IsKnownByItsWords_TheLongerOneOfTwo()
    {
        const string mine = "On Monday.\r\n\r\n";
        const string signature = "Met vriendelijke groet,\r\nJ. Voorbeeld\r\n\r\nwww.example.com <http://www.example.com/>";
        string text = mine + signature + " \r\n\r\n" + English;

        (int Start, int End)? found = UnmarkedSignature.Find(text, UnmarkedQuote.FindHeader(text), Signatures);

        Assert.Equal(mine.Length, found!.Value.Start);
        Assert.Equal(signature + " ", text[found.Value.Start..found.Value.End]);
        Assert.Equal((0, 12), UnmarkedSignature.Find("J. Voorbeeld", 12, Signatures));
        Assert.Equal((5, 17), UnmarkedSignature.Find("Yes.\rJ. Voorbeeld\r\r", 19, Signatures));
    }

    [Theory]
    [InlineData("On Monday, J. Voorbeeld\r\n")] // his name in a sentence
    [InlineData("J. Voorbeeld\r\nis on leave\r\n")] // and above other text
    [InlineData("")]
    [InlineData(null)]
    public void WhatIsNotASignature_IsNotTakenForOne(string? text)
    {
        Assert.Null(UnmarkedSignature.Find(text, text?.Length ?? 0, Signatures));
        Assert.Null(UnmarkedSignature.Find("J. Voorbeeld", 12, Array.Empty<string>()));
    }

    /// <summary>
    /// A signature with a picture, and a draft with it as its mail left Outlook on 2026-12-28 (mail 47 of run
    /// 20261228-083605-indexed-50bc5e0d3bf8): in plain text empty lines are all that is left of the picture. An update that
    /// did not know it for a signature replaced it, 3 of 3.
    /// </summary>
    [Fact]
    public void ASignatureWithAPicture_IsKnownInPlainText_WhereThePictureIsGone()
    {
        string known = DraftCharacters.OfHtml(
            "<html><body><p>Met vriendelijke groet,</p><p>J. Voorbeeld</p>"
            + "<p><img width=\"1\" height=\"1\" src=\"J_files/logo.png\" alt=\"logo\"></p></body></html>");
        PlainDocument document = new("Line one.\rLine two.\r\rMet vriendelijke groet,\rJ. Voorbeeld\r\r\r");

        Assert.True(UnmarkedSignature.Mark(document, new[] { known }));
        Assert.True(ComposeDocument.WriteDraftText(document, "The second.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true).Inserted);

        Assert.StartsWith("The second.\r\rMet vriendelijke groet,\rJ. Voorbeeld\r", document.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void ASavedReplyWithASignature_KeepsItAndTheQuote_WhenItsTextIsReplaced()
    {
        PlainDocument document = new("The first text.\r\rJ. Voorbeeld\r\r" + English.Replace("\r\n", "\r", StringComparison.Ordinal));

        Assert.True(UnmarkedQuote.MarkFromItsHeader(document));
        Assert.True(UnmarkedSignature.Mark(document, Signatures));
        Assert.Equal("J. Voorbeeld", ComposeDocument.ReadSignatureText(document));
        Assert.True(ComposeDocument.WriteDraftText(document, "The second.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true).Inserted);

        Assert.StartsWith("The second.\r\rJ. Voorbeeld\r\r-----Original Message-----\r", document.Text, StringComparison.Ordinal);
        Assert.EndsWith("Could you say when?\r", document.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void ASavedDraftsSignature_IsMarkedAtItsEnd_AndAMarkedOneIsLeftAlone()
    {
        PlainDocument document = new("See the page.\r\rJ. Voorbeeld\r", hiddenAt: 4, hidden: 30);
        Assert.True(UnmarkedSignature.Mark(document, Signatures));
        Assert.Equal((45, 57), document.Marks[ComposeDocument.SignatureBookmark]);
        Assert.False(UnmarkedSignature.Mark(document, Signatures));
    }

    // ------------------------------------------------------------------ the marks that came along with the quoted mail

    /// <summary>
    /// The mail that is answered was written in Outlook too, and its sender's signature has Outlook's mark. No signature of
    /// the draft's may take its place.
    /// </summary>
    [Fact]
    public void TheSendersSignatureInAFreshReply_IsNotTheDrafts()
    {
        PlainDocument document = new("\r\rFrom: A. Sender\rCould you say when?\rA. Sender\r");
        document.Marks[ComposeDocument.OriginalBookmark] = (2, 48);
        document.Marks[ComposeDocument.SignatureBookmark] = (38, 47);
        Assert.Equal("A. Sender", ComposeDocument.ReadSignatureText(document));

        ComposeDocument.ForgetSignatureInTheQuote(document);

        Assert.Equal((true, false, null), ComposeDocument.RemoveSignature(document));
        Assert.EndsWith("A. Sender\r", document.Text, StringComparison.Ordinal);
        Assert.Equal((2, 48), Assert.Single(document.Marks).Value);
    }

    [Fact]
    public void ASignatureOutlookPutAboveTheQuoteItself_StaysTheDrafts()
    {
        PlainDocument document = new("\rJ. Voorbeeld\r\rQuoted mail\r");
        document.Marks[ComposeDocument.SignatureBookmark] = (1, 13);
        document.Marks[ComposeDocument.OriginalBookmark] = (15, 27);
        ComposeDocument.ForgetSignatureInTheQuote(document);
        Assert.Equal((1, 13), document.Marks[ComposeDocument.SignatureBookmark]);

        // And so does the only one there is, in a draft that quotes nothing.
        _ = document.Marks.Remove(ComposeDocument.OriginalBookmark);
        ComposeDocument.ForgetSignatureInTheQuote(document);
        Assert.Equal((1, 13), document.Marks[ComposeDocument.SignatureBookmark]);
    }
}
