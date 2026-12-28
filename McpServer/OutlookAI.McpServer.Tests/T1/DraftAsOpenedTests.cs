using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What an update finds in a draft's open document before it writes in it (<see cref="DraftAsOpened"/>), beside what the
/// stored draft held (<see cref="DraftBefore"/>; question 223, 2026-12-28): what it has to leave there. On a
/// <see cref="FakeWordDocument"/>.
/// </summary>
public sealed class DraftAsOpenedTests
{
    private const string Quote = "-----Original Message-----\r\nFrom: A. Sender <a.sender@example.com> \r\nSent: Monday, 28 December 2026 10:00\r\nTo: B. Reader\r\nSubject: The question\r\n\r\nCould you say when?\r\n";

    private static readonly string[] Signatures = { DraftCharacters.Of("J. Voorbeeld") };

    /// <summary>A signature in the quoted mail or below it is not the draft's: it is read with what it stands in.</summary>
    [Fact]
    public void ASignatureBelowTheQuotesStart_IsNoneOfTheDrafts()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Mine|Quoted|Sig|more");
        Mark(document, ComposeDocument.OriginalBookmark, 5, 11);
        Mark(document, ComposeDocument.SignatureBookmark, 12, 15);

        DraftAsOpened opened = DraftAsOpened.Read(document, onScreen: true);
        Assert.Equal(("Mine\r", null, string.Empty), (opened.Text, opened.Signature, opened.BelowSignature));
        Assert.Equal(("Quoted", "\rSig\rmore\r"), (opened.Quote, opened.BelowQuote));

        Mark(document, ComposeDocument.OriginalBookmark, 5, 21);
        opened = DraftAsOpened.Read(document, onScreen: true);
        Assert.Equal(("Mine\r", null, "Quoted\rSig\rmore\r", string.Empty), (opened.Text, opened.Signature, opened.Quote, opened.BelowQuote));

        // One that starts where the quoted mail does was put there by OutlookAI, until version 3.1.0.325.
        Mark(document, ComposeDocument.SignatureBookmark, 5, 11);
        opened = DraftAsOpened.Read(document, onScreen: true);
        Assert.Equal(("Mine\r", "Quoted", string.Empty), (opened.Text, opened.Signature, opened.BelowSignature));
    }

    private static void Mark(FakeWordDocument document, string name, int start, int end) =>
        _ = document.Bookmarks.Add(name, document.Range(start, end));

    /// <summary>What the stored draft has and its editor does not show is about to be written over: that is refused before it happens.</summary>
    [Fact]
    public void APartTheEditorDoesNotShow_IsNamed()
    {
        DraftAsOpened all = Opened("Mine\r\nJ. Voorbeeld\r\n" + Quote, onScreen: false);
        DraftAsOpened noSignature = Opened("Mine\r\n" + Quote, onScreen: false);
        DraftAsOpened nothing = Opened("Mine\r\n", onScreen: false);
        const string quoted = "<p><a name=\"_MailOriginal\">Quoted</a></p>";
        const string signature = "<p><a name=\"_MailAutoSig\">Sig</a></p>";
        DraftBefore Stored(string html) => new(null, "S", "<body><p>Mine</p>" + html + "</body>", plainText: null, format: 2, Signatures);

        Assert.Null(Stored(signature + quoted).NotShownIn(all));
        Assert.Equal("signature", Stored(signature + quoted).NotShownIn(noSignature));
        Assert.Equal("quoted mail", Stored(signature + quoted).NotShownIn(nothing));
        Assert.Equal("signature", Stored(signature).NotShownIn(nothing));
        Assert.Null(Stored(string.Empty).NotShownIn(nothing));

        // The mark of a signature inside the quoted mail is its sender's.
        Assert.Null(Stored(quoted + signature).NotShownIn(noSignature));

        // In a window of his own the person may have taken a part out himself.
        DraftAsOpened hisOwn = Opened("Mine\r\n", onScreen: true);
        Assert.Null(Stored(signature + quoted).NotShownIn(hisOwn));

        DraftBefore plain = new(null, "S", html: null, "Mine\r\nJ. Voorbeeld\r\n" + Quote, format: 1, Signatures);
        Assert.Null(plain.NotShownIn(all));
        Assert.Equal("signature", plain.NotShownIn(noSignature));
        Assert.Equal("quoted mail", plain.NotShownIn(nothing));
    }

    /// <summary>A reply started on a phone or in a browser: Word shows nothing of the mark its program put on the quoted mail.</summary>
    [Theory]
    [InlineData("<hr><div id=\"divRplyFwdMsg\" dir=\"ltr\">Quoted</div>")]
    [InlineData("<div class=\"gmail_quote gmail_quote_container\">Quoted</div>")]
    [InlineData("<blockquote type=\"cite\" cite=\"mid:1@example.com\">Quoted</blockquote>")]
    public void AQuotedMailAnotherProgramMarked_IsNamed_AlsoInAWindowOfThePersons(string quoted)
    {
        DraftBefore Stored(string html) => new(null, "S", "<body><p>Mine</p>" + html + "</body>", plainText: null, format: 2, Signatures);

        Assert.Equal("quoted mail", Stored(quoted).NotShownIn(Opened("Mine\r\nQuoted\r\n", onScreen: false)));
        Assert.Equal("quoted mail", Stored(quoted).NotShownIn(Opened("Mine\r\nQuoted\r\n", onScreen: true)));

        // Inside a mail that Outlook quotes itself it is that mail's own.
        Assert.Null(Stored("<p><a name=\"_MailOriginal\">From</a></p>" + quoted).NotShownIn(Opened("Mine\r\n" + Quote, onScreen: false)));
    }

    [Fact]
    public void WhatAPlainDraftHeldBefore_IsToldApart()
    {
        string text = "On Monday.\r\n\r\nJ. Voorbeeld\r\n\r\n" + Quote;
        DraftBefore before = new(null, "The question", html: null, plainText: text, format: 1, Signatures);

        Assert.Equal("On Monday.\r\n\r\n", before.OwnText);
        Assert.Equal(text, before.Everything);
        Assert.Null(before.CountsWith(1, 0, 0));

        DraftAsOpened opened = Opened(text, onScreen: false);
        Assert.Equal("On Monday.\r\r", opened.Text);
        Assert.Equal("J. Voorbeeld", opened.Signature);
        Assert.Equal("\r\r", opened.BelowSignature);
        Assert.StartsWith("-----Original Message-----\rFrom: ", opened.Quote, StringComparison.Ordinal);

        DraftExpectation asked = DraftExpectation.OfAnUpdate("ONTUESDAY", signaturePutIn: false, signatureTakenOut: false, before, opened);
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = text.Replace("Monday.", "Tuesday.", StringComparison.Ordinal) }));
        Assert.Equal(new[] { "signature" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\n\r\n" + Quote }));
        Assert.Equal(new[] { "quoted mail" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\n\r\nJ. Voorbeeld\r\n" }));

        asked = DraftExpectation.OfAnUpdate(newText: null, signaturePutIn: false, signatureTakenOut: true, before, opened);
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Monday.\r\n\r\n" + Quote }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Mondasdfay.\r\n\r\n" + Quote }));
    }

    [Fact]
    public void WhatAnHtmlDraftHeldBefore_IsToldApartByOutlooksMarkers()
    {
        const string html = "<body><p>Mine</p><p><a name=\"_MailAutoSig\">Sig</a></p><p><a name=\"_MailOriginal\">Quoted</a></p></body>";
        DraftBefore before = new(new[] { 1, 0, 0 }, "S", html, plainText: null, format: 2, Signatures);

        Assert.Equal("MINE", before.OwnText);
        Assert.Equal("MINESIGQUOTED", before.Everything);
        Assert.Equal(new[] { 2, 1, 0 }, before.CountsWith(1, 1, 0));
        Assert.Equal(new[] { 1, 3, 0 }, before.CountsReplacing(null, 3, null));
    }

    [Fact]
    public void ANewTextInAPlainDraft_IsRight_WithTheSignatureItKept_AndNoQuote()
    {
        const string text = "On Monday.\r\n\r\nJ. Voorbeeld\r\n";
        DraftBefore before = new(null, "S", html: null, plainText: text, format: 1, Signatures);

        DraftExpectation asked = DraftExpectation.OfAnUpdate("ONTUESDAY", signaturePutIn: false, signatureTakenOut: false, before, Opened(text, onScreen: true));
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\n\r\nJ. Voorbeeld <https://www.example.com/>\r\n" }));
        Assert.Equal(new[] { "signature" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\n" }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\nasdf\r\nJ. Voorbeeld\r\n" }));
    }

    [Fact]
    public void ARichTextDraft_HasTheSignatureAndTheQuoteItsDocumentHas()
    {
        // No line of Outlook's above the quote, and a signature that is in no file: neither is known by its words here, and
        // the document has a marker for both.
        const string text = "On Monday.\r\n\r\nA. Nother\r\n\r\nQuoted\r\n";
        DraftBefore before = new(null, "S", html: null, plainText: text, format: 3, Signatures);
        Assert.Null(before.OwnText);
        Assert.Equal(text, before.Everything);

        FakeWordDocument document = FakeWordDocument.Draft("On Monday.||", "A. Nother||", "Quoted");
        DraftExpectation asked = DraftExpectation.OfAnUpdate("ONTUESDAY", signaturePutIn: false, signatureTakenOut: false, before, DraftAsOpened.Read(document, onScreen: false));
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\n\r\nA. Nother\r\n\r\nQuoted\r\n" }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = text }));
        Assert.Equal(new[] { "signature" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\n\r\nQuoted\r\n" }));
        Assert.Equal(new[] { "quoted mail" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Tuesday.\r\n\r\nA. Nother\r\n" }));
    }

    /// <summary>In rich text the parts are told by their words.</summary>
    [Fact]
    public void ARichTextDraft_IsRight_WhateverStandsInIt()
    {
        // The sender's own signature, marked in the mail he wrote: another signature above it, and then a new text.
        DraftBefore before = new(null, "S", html: null, plainText: "Mine\r\nQuoted\r\nSig\r\n", format: 3, Signatures);
        FakeWordDocument document = FakeWordDocument.Draft("Mine|Quoted|", "Sig");
        Mark(document, ComposeDocument.OriginalBookmark, 5, 16);
        DraftAsOpened opened = DraftAsOpened.Read(document, onScreen: false);
        DraftExpectation asked = DraftExpectation.OfAnUpdate(newText: null, signaturePutIn: true, signatureTakenOut: false, before, opened);
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "Mine\r\nAnother\r\nQuoted\r\nSig\r\n" }));
        Assert.Equal(new[] { "quoted mail" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "Mine\r\nQuoted\r\nAnother\r\n" }));
        asked = DraftExpectation.OfAnUpdate("NEW", signaturePutIn: false, signatureTakenOut: false, before, opened);
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "New\r\nQuoted\r\nSig\r\n" }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "New\r\nMine\r\nQuoted\r\nSig\r\n" }));

        // A picture alone, with a line of the person's own below it.
        before = new(null, "S", html: null, plainText: "Mine\r\n \r\nP.S. Bye\r\n", format: 3, Signatures);
        document = FakeWordDocument.Draft("Mine|{P}|P.S. Bye");
        Mark(document, ComposeDocument.SignatureBookmark, 5, 6);
        asked = DraftExpectation.OfAnUpdate("NEW", signaturePutIn: false, signatureTakenOut: false, before, DraftAsOpened.Read(document, onScreen: false));
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "New\r\n \r\nP.S. Bye\r\n" }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "New\r\nMine\r\n \r\nP.S. Bye\r\n" }));

        // The smiley Outlook makes of ":)": a character of a symbol font to Word, the letter in its place to who reads the text.
        before = new(null, "S", html: null, plainText: "Mine\r\nQuoted J\r\n", format: 3, Signatures);
        document = FakeWordDocument.Draft("Mine|", null, "Quoted \uF04A");
        asked = DraftExpectation.OfAnUpdate("NEW", signaturePutIn: false, signatureTakenOut: false, before, DraftAsOpened.Read(document, onScreen: false));
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "New\r\nQuoted J\r\n" }));
    }

    private static DraftAsOpened Opened(string text, bool onScreen)
    {
        FakeWordDocument document = FakeWordDocument.Draft(text[..^2].Replace("\r\n", "|", StringComparison.Ordinal)); // its last line end is Word's own
        _ = UnmarkedQuote.MarkFromItsHeader(document);
        _ = UnmarkedSignature.Mark(document, Signatures);
        return DraftAsOpened.Read(document, onScreen);
    }
}
