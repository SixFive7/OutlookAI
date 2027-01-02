// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What an update finds in a draft's open document before it writes there (<see cref="DraftAsOpened"/>), beside what the
/// stored draft held (<see cref="DraftBefore"/>). It is what the update has to leave in the draft. On a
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

        // One that starts where the quoted mail does is the draft's own: OutlookAI up to 3.1.0.325 put a signature there.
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

        // In a window of their own the person may have taken a part out.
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

        // In plain text those programs put a ">" before each line, and one in the person's own line is none.
        DraftBefore Plain(string text) => new(null, "S", html: null, text, format: 1, Signatures);
        const string wrote = "Mine\r\n\r\nOn Monday, A. Sender wrote:\r\n> Could you say when?\r\n";
        Assert.Equal("quoted mail", Plain(wrote).NotShownIn(Opened(wrote, onScreen: false)));
        Assert.Equal("quoted mail", Plain(wrote).NotShownIn(Opened(wrote, onScreen: true)));
        Assert.Null(Plain("Mine, if 5 > 3\r\n").NotShownIn(Opened("Mine, if 5 > 3\r\n", onScreen: false)));
        Assert.Null(Plain("Mine\r\n> " + Quote).NotShownIn(Opened("Mine\r\n> " + Quote, onScreen: false)));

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
        Assert.Equal(new int?[] { null, null, null }, before.CountsWith(1, 0, 0));
        Assert.Equal(new int?[] { null, 2, null }, before.CountsReplacing(null, 2, null));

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
        Assert.Equal(new int?[] { 2, 1, 0 }, before.CountsWith(1, 1, 0));
        Assert.Equal(new int?[] { 1, 3, 0 }, before.CountsReplacing(null, 3, null));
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
        // The sender's own signature, marked in the mail they wrote: another signature above it, and then a new text.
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

    private const string SignatureInHtml = "<p><a name=\"_MailAutoSig\">J. Voorbeeld</a></p></body>";

    private const string TableInHtml = "<table><tr><td>Item</td><td>Cost</td></tr><tr><td>Rent</td><td>100</td></tr></table>";

    /// <summary>
    /// A table that stays beside a new text is part of what the saved draft has to hold, so its words are asked for with the
    /// text's, and what is gone or came too is still seen.
    /// </summary>
    [Fact]
    public void ANewTextAroundATable_IsRight_WhenBothAreThere_ToTheLetter()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Old|{T Item;Cost/Rent;100}|Bye|{P}|", "J. Voorbeeld|");
        (DraftExpectation asked, _) = Rewrite(document, "<body><p>Old</p>" + TableInHtml + "<p>Bye</p>" + SignatureInHtml, "New\n[[table:1]]\nLast");

        Assert.False(asked.TextMayHaveMore);
        Assert.Equal("NEWITEMCOSTRENT100LAST", asked.Text);
        Assert.Empty(Html(asked, "<body><p>New</p>" + TableInHtml + "<p>Last</p>" + SignatureInHtml));
        Assert.Equal(new[] { "text" }, Html(asked, "<body><p>New</p><p>Last</p>" + SignatureInHtml));
        Assert.Equal(new[] { "text" }, Html(asked, "<body><p>New</p>" + TableInHtml + "<p>Last</p><p>Bye</p>" + SignatureInHtml));
        Assert.Equal(new[] { "text" }, Html(asked, "<body>" + TableInHtml + SignatureInHtml));
    }

    /// <summary>
    /// A text box has words in the stored draft that Word gives to nobody, and a window what was typed in it since the last
    /// save: there only the new text is looked for.
    /// </summary>
    [Theory]
    [InlineData("Old|{F}|{T a;b}|", "<div>in the box</div>")]
    [InlineData("Old, and typed since|{T a;b}|", "")]
    public void ANewTextBesideWordsNobodyKnowsToTheLetter_IsRight_WhenItIsThere(string draft, string box)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, "J. Voorbeeld|");
        const string table = "<table><tr><td>a</td><td>b</td></tr></table>";
        (DraftExpectation asked, _) = Rewrite(document, "<body><p>Old</p>" + box + table + SignatureInHtml, "New", onScreen: draft.Contains("typed", StringComparison.Ordinal));

        Assert.True(asked.TextMayHaveMore);
        Assert.Empty(Html(asked, "<body><p>New</p>" + box + table + SignatureInHtml));
        Assert.Equal(new[] { "text" }, Html(asked, "<body><p>Ne</p>" + box + table + SignatureInHtml));
        Assert.Equal(new[] { "signature" }, Html(asked, "<body><p>New</p>" + box + table + "</body>"));
    }

    [Fact]
    public void ATextThatStays_WhenATableIsTakenOut_HasToStay_WithoutTheTable()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Mine {E x=2}|{T Item;Cost/Rent;100}|Bye|", "J. Voorbeeld|");
        (DraftExpectation asked, DraftWriteReport report) = Rewrite(
            document, "<body><p>Mine</p>" + TableInHtml + "<p>Bye</p>" + SignatureInHtml, newText: null, remove: "table:2");

        Assert.Equal(new[] { "[[table:2 holding: Item | Cost / Rent | 100]]" }, report.Removed);
        Assert.Empty(Html(asked, "<body><p>Mine</p><p>Bye</p>" + SignatureInHtml));
        Assert.Equal(new[] { "text" }, Html(asked, "<body><p>Mine</p>" + SignatureInHtml));
        Assert.Equal(new[] { "text", "signature" }, Html(asked, "<body><p>Bye</p></body>"));
    }

    /// <summary>
    /// An update writes at the places it read before, one call after the other, and a person who types in the draft's window
    /// meanwhile moves them. The signature's mark would then be a few letters off, and the next edit would take those out of
    /// it. So such an update is taken back, with the keys that came in the middle of it.
    /// </summary>
    [Fact]
    public void AnUpdateThePersonTypedInTheMiddleOf_IsTakenBack_AndNoneMovesTheSignaturesMark()
    {
        // The first change is the mark that the whole of it is undone by. What was typed by then is a part of the text that goes.
        List<int> refused = new();
        for (int change = 1; change <= 7; change++)
        {
            FakeWordDocument document = FakeWordDocument.Draft("Dear all,|Bye|", "J. Voorbeeld|Voorbeeld B.V.|", "From: A. Sender|The question|");
            DraftAsOpened opened = DraftAsOpened.Read(document, onScreen: true);
            string before = document.Everything;
            document.CountFrom();
            document.TypedMeanwhile = (change, 0, "typed");

            (string? error, _, _, _) = OutlookComSession.AsOneStep(
                document, opened, signatureStays: true,
                () => (ComposeDocument.WriteDraftText(document, "New", DraftTextLayout.LineBreaks).Error, false, false, DraftWriteReport.Nothing),
                save: () => null);

            DraftAsOpened now = DraftAsOpened.Read(document, onScreen: true);
            Assert.Equal((opened.Signature, opened.Quote), (now.Signature, now.Quote));
            if (error != null)
            {
                Assert.Contains("the user typed", error, StringComparison.Ordinal);
                Assert.EndsWith("; the draft's open window shows the text of before again, without what was typed there during the change", error, StringComparison.Ordinal);
                Assert.Equal(before, document.Everything);
                refused.Add(change);
            }
            else
            {
                Assert.Contains("New", now.Text, StringComparison.Ordinal);
            }
        }

        Assert.Contains(2, refused);
        Assert.True(refused.Count < 6, "an update nobody typed in was refused");
    }

    /// <summary>
    /// The save is part of the step, so a draft that cannot be saved has its text back in the window; and where the change does
    /// not go back, nothing older comes in its place and the answer says that the change stands.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnUpdateThatCannotBeSaved_IsTakenBack_OrSaysThatItStandsInTheWindow(bool wordUndoes)
    {
        FakeWordDocument document = FakeWordDocument.Draft("Oldest,|", "J. Voorbeeld|", "From: A. Sender|The question|");
        Assert.Null(ComposeDocument.WriteDraftText(document, "Kept", DraftTextLayout.LineBreaks).Error);
        string kept = document.Everything;
        DraftAsOpened opened = DraftAsOpened.Read(document, onScreen: true);
        if (!wordUndoes)
        {
            _ = document.FailReads.Add("Undo");
        }

        string asked = string.Empty;
        (string? error, _, _, _) = OutlookComSession.AsOneStep(
            document, opened, signatureStays: true,
            () => (ComposeDocument.WriteDraftText(document, "Asked", DraftTextLayout.LineBreaks).Error, false, false, DraftWriteReport.Nothing),
            save: () =>
            {
                asked = document.Everything;
                return "NoCurrentItem";
            });

        Assert.Equal(
            wordUndoes
                ? "NoCurrentItem; the draft's open window shows the text of before again, without what was typed there during the change"
                : "NoCurrentItem; the draft's open window still shows the change, or a part of it",
            error);
        Assert.Contains("Asked", asked, StringComparison.Ordinal);
        Assert.Equal(wordUndoes ? kept : asked, document.Everything);
    }

    /// <summary>
    /// Word takes its own text back, and not the importance of the mail, which an edit changes and puts back. Where that one did
    /// not go back, the window has a part of the change, and it goes with the next save there.
    /// </summary>
    [Fact]
    public void AnUpdateThatLeftTheImportanceChanged_SaysThatAPartOfItStands()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Before.|", "J. Voorbeeld|", "From: A. Sender|The question|");
        string before = document.Everything;

        (string? error, _, _, _) = OutlookComSession.AsOneStep(
            document, DraftAsOpened.Read(document, onScreen: true), signatureStays: true,
            () => (ComposeDocument.WriteDraftText(document, "Asked", DraftTextLayout.LineBreaks).Error, false, false, DraftWriteReport.Nothing),
            save: () => "ImportanceNotRestored: when the user has this draft open, its importance there has to be set back to normal");

        Assert.Equal(before, document.Everything);
        Assert.StartsWith("ImportanceNotRestored: ", error, StringComparison.Ordinal);
        Assert.EndsWith("; the draft's open window still shows the change, or a part of it", error, StringComparison.Ordinal);
        Assert.Equal(error, OutlookComSession.RevisionFailure(saveStarted: false, error!));
    }

    /// <summary>
    /// A person who types in another mail ends Word's undo record, which is the one of all of Word. An update of this draft that
    /// then fails is taken back all the same.
    /// </summary>
    [Fact]
    public void AnUpdateThatFailsAfterAnotherMailEndedTheUndoRecord_IsTakenBack()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Oldest,|", "J. Voorbeeld|", "From: A. Sender|The question|");
        string before = document.Everything;

        (string? error, _, _, _) = OutlookComSession.AsOneStep(
            document, DraftAsOpened.Read(document, onScreen: true), signatureStays: true,
            () =>
            {
                Assert.True(ComposeDocument.WriteDraftText(document, "Asked", DraftTextLayout.LineBreaks).Inserted);
                document.Application.UndoRecord.EndCustomRecord();
                return ("no more", false, false, DraftWriteReport.Nothing);
            },
            save: () => null);

        Assert.Equal("no more; the draft's open window shows the text of before again, without what was typed there during the change", error);
        Assert.Equal(before, document.Everything);
    }

    /// <summary>What <c>update_draft</c> does with a document, and what it then looks for in the saved draft.</summary>
    private static (DraftExpectation Asked, DraftWriteReport Report) Rewrite(
        FakeWordDocument document, string storedHtml, string? newText, bool onScreen = false, string? remove = null)
    {
        DraftBefore before = new(null, "S", storedHtml, plainText: null, format: 2, Signatures);
        DraftAsOpened opened = DraftAsOpened.Read(document, onScreen);
        DraftWriteOptions options = new(remove == null ? Array.Empty<string>() : new[] { remove }, Array.Empty<string>());
        DraftWriteReport report;
        (bool written, string? error) = newText == null
            ? ComposeDocument.TakeOutOfDraft(document, options, out report)
            : ComposeDocument.WriteDraftText(document, newText, DraftTextLayout.LineBreaks, options, out report);
        Assert.True(written, error);
        opened.TextAfter = DraftAsOpened.Read(document, onScreen).TextAsStored;
        return (DraftExpectation.OfAnUpdate(
            newText == null ? null : DraftCharacters.Of(ObjectTokens.Any.Replace(newText, string.Empty)),
            signaturePutIn: false, signatureTakenOut: false, before, opened, report), report);
    }

    private static IReadOnlyList<string> Html(DraftExpectation asked, string html) => DraftReadBack.Differences(asked, new StoredDraft { Html = html });

    private static DraftAsOpened Opened(string text, bool onScreen)
    {
        FakeWordDocument document = FakeWordDocument.Draft(text[..^2].Replace("\r\n", "|", StringComparison.Ordinal)); // its last line end is Word's own
        _ = UnmarkedQuote.MarkFromItsHeader(document);
        _ = UnmarkedSignature.Mark(document, () => Signatures);
        return DraftAsOpened.Read(document, onScreen);
    }
}
