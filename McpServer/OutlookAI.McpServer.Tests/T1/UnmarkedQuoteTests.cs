using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The quoted mail Outlook marks nothing at, in a reply to a plain-text mail (<see cref="UnmarkedQuote"/>). Until 2026-12-28
/// the AI pane's answer and the text of a draft tool took its place. Where the quote starts is a pure function; that the text
/// then goes above it is shown on a <see cref="FakeWordDocument"/>.
/// </summary>
public sealed class UnmarkedQuoteTests
{
    private const string English = "-----Original Message-----\r\nFrom: A. Sender <a.sender@example.com> \r\nSent: Monday, 28 December 2026 10:00\r\nTo: B. Reader\r\nSubject: The question\r\n\r\nCould you say when?\r\n";

    /// <summary>The same as the stand-in's drafts are written.</summary>
    private static readonly string Quoted = English.Replace("\r\n", "|", StringComparison.Ordinal);

    // ------------------------------------------------------------------ the line above the quote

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
    [InlineData("----- Details -----\r\nDate: Friday\r\nTime: 10:00\r\n")] // Outlook puts no space there
    [InlineData("------Details------\r\nDate: Friday\r\nTime: 10:00\r\n")] // nor six hyphens
    [InlineData("-----Original Message-----\r\n")]
    public void WhatIsNoQuote_IsNotTakenForOne(string? text)
    {
        Assert.Equal(-1, UnmarkedQuote.FindHeader(text));
    }

    // ------------------------------------------------------------------ and the answer goes above it

    private static bool WriteAnswer(FakeWordDocument reply) =>
        ComposeDocument.WriteDraftText(reply, "On Tuesday.", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true).Inserted;

    [Theory]
    [InlineData("||", "On Tuesday.\r\r")]                     // the empty lines Outlook leaves above the quoted mail
    [InlineData("On Monday, I think.||", "On Tuesday.\r\r")]
    [InlineData("On Monday, I think.|", "On Tuesday.\r")]     // typed right above it, where an edit puts no empty line in
    public void TheAnswer_TakesThePlaceOfTheDraft_AndNotOfTheQuotedMail(string draft, string written)
    {
        FakeWordDocument reply = FakeWordDocument.Draft(draft + Quoted);
        string quote = Quoted.Replace('|', '\r');

        Assert.True(UnmarkedQuote.MarkFromItsHeader(reply));
        Assert.Equal(draft.Trim('|'), ComposeDocument.ReadDraftText(reply));
        Assert.Equal(quote.TrimEnd('\r'), ComposeDocument.ReadThreadText(reply));
        Assert.True(WriteAnswer(reply));

        Assert.Equal(written + quote + "\r", reply.Content.Text);
        Assert.Equal("On Tuesday.", ComposeDocument.ReadDraftText(reply));
    }

    [Fact]
    public void WithoutTheMark_TheAnswerTookThePlaceOfBoth()
    {
        FakeWordDocument reply = FakeWordDocument.Draft("On Monday, I think.||" + Quoted);

        Assert.True(WriteAnswer(reply));

        Assert.Equal("On Tuesday.\r\r", reply.Content.Text);
    }

    [Fact]
    public void ALinkAboveTheQuote_MovesThePositions_AndTheLineIsStillFound()
    {
        // Word makes a typed address a link: its field takes positions the text does not show.
        FakeWordDocument reply = FakeWordDocument.Draft("See {L https://www.example.com/ the page}.||" + Quoted);

        Assert.True(UnmarkedQuote.MarkFromItsHeader(reply));

        Assert.StartsWith("-----Original Message-----\rFrom: A. Sender", ComposeDocument.ReadThreadText(reply), StringComparison.Ordinal);
        Assert.Equal("See [the page](https://www.example.com/).", ComposeDocument.ReadDraftText(reply));
    }

    [Fact]
    public void ADraftOutlookMarkedItself_AndOneWithNoQuote_AreLeftAlone()
    {
        foreach (FakeWordDocument draft in new[] { FakeWordDocument.Draft("Mine||", null, Quoted), FakeWordDocument.Draft("Only my own text") })
        {
            string before = draft.Everything;
            Assert.False(UnmarkedQuote.MarkFromItsHeader(draft));
            Assert.Equal(before, draft.Everything);
        }
    }

    // ------------------------------------------------------------------ the draft tools: a reply Outlook has just made

    private const string Signature = "Kind regards,\rJane";

    /// <summary>What Outlook may put above a quoted mail; only the first is known (<see cref="English"/>), so none is asked for.</summary>
    public static TheoryData<string> FreshQuotes { get; } = new()
    {
        Quoted,
        "________________________________|From: A. Sender|Sent: Monday|To: B. Reader||Could you say when?||The last line.|",
        "From: A. Sender|Sent: Monday||Could you say when?|",
        "> Could you say when?|> The last line.|",
        "See {L https://www.example.com/a/long/address the page}, please.|Could you say when?|",
    };

    /// <summary>The steps of the mail server on a reply it has just made: the mark, the signature if there is one, the text.</summary>
    private static void Compose(FakeWordDocument draft, bool signed, string text = "On Tuesday.")
    {
        if (signed)
        {
            Sign(draft);
        }

        Assert.Equal((true, null), ComposeDocument.WriteDraftText(draft, text, DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true));
    }

    private static void Sign(FakeWordDocument draft)
    {
        string file = Path.Combine(Path.GetTempPath(), "oai-t1-" + Guid.NewGuid().ToString("N") + ".htm");
        File.WriteAllText(file, "<html><body><p>Kind regards,</p><p>Jane</p></body></html>");
        try
        {
            Assert.Equal((true, null), ComposeDocument.ApplySignature(draft, file));
        }
        finally
        {
            File.Delete(file);
        }
    }

    [Theory]
    [MemberData(nameof(FreshQuotes))]
    public void AFreshReply_KeepsAllThatOutlookPutInIt_BelowTheTextAndTheSignature(string quoted)
    {
        foreach (string above in new[] { "||", "|", string.Empty })
        {
            foreach (bool signed in new[] { true, false })
            {
                FakeWordDocument reply = FakeWordDocument.Draft(above + quoted);
                string whole = reply.Content.Text;
                string quote = whole.TrimStart('\r');

                Assert.True(UnmarkedQuote.MarkWhatIsThere(reply));
                Assert.Equal(whole, reply.Content.Text); // a mark is no change of the text, which the look at the saved draft compares
                Compose(reply, signed);

                string written = reply.Content.Text;
                Assert.StartsWith("On Tuesday.\r", written, StringComparison.Ordinal);
                Assert.EndsWith("\r" + quote, written, StringComparison.Ordinal);
                Assert.Equal(
                    signed ? "On Tuesday." + Signature.Replace("\r", string.Empty, StringComparison.Ordinal) : "On Tuesday.",
                    written[..^quote.Length].Replace("\r", string.Empty, StringComparison.Ordinal));
            }
        }
    }

    [Fact]
    public void WithoutTheMark_AFreshReplyLostItsQuote_WithASignatureAndWithout()
    {
        foreach (bool signed in new[] { true, false })
        {
            FakeWordDocument reply = FakeWordDocument.Draft("||" + Quoted);
            Compose(reply, signed);
            Assert.DoesNotContain("Could you say when?", reply.Content.Text, StringComparison.Ordinal);
        }
    }

    /// <summary>A link in the signature takes positions its text does not show, and the quote still starts at its first line.</summary>
    [Theory]
    [InlineData("J. Voorbeeld|")]
    [InlineData("J. Voorbeeld|{L https://www.example.com/a/long/address our site}||")]
    public void ASignatureOutlookPutInAndMarkedItself_StaysWhatTheTextGoesAbove_AndOutOfTheQuote(string signature)
    {
        FakeWordDocument reply = WithoutTheQuotesMark("|", signature, "|" + Quoted);

        Assert.True(UnmarkedQuote.MarkWhatIsThere(reply));

        Assert.StartsWith("-----Original Message-----\rFrom: A. Sender", ComposeDocument.ReadThreadText(reply), StringComparison.Ordinal);
        Assert.StartsWith("J. Voorbeeld", ComposeDocument.ReadSignatureText(reply), StringComparison.Ordinal);
        Compose(reply, signed: false);
        Assert.StartsWith("On Tuesday.\r\rJ. Voorbeeld\r", reply.Content.Text, StringComparison.Ordinal);
        Assert.Contains("\r-----Original Message-----\rFrom: A. Sender", reply.Content.Text, StringComparison.Ordinal);
        Assert.Contains("Could you say when?", reply.Content.Text, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the mail that is answered was signed in Outlook too

    /// <summary>
    /// The quoted mail, whose sender wrote in Outlook and answered a mail himself: Outlook sends both of its hidden marks
    /// along in the HTML, and one over his signature or over what he quoted is not the draft's.
    /// </summary>
    private const string FromTheSender = "From: A. Sender|Sent: Monday||Could you say when?|";
    private const string SignedBySender = "Met groet,|A. Sender|";
    private const string QuotedBySender = "From: C. Third|Sent: Sunday||The first question.|";

    /// <summary>A draft of a person above such a mail, with the marks where the test says: over the sender's signature always.</summary>
    private static FakeWordDocument AnswerToASignedMail(string draft, string? own = null, bool quoteMarked = true, bool onlySendersQuoteMarked = false)
    {
        FakeWordDocument reply = FakeWordDocument.Draft(draft + own + FromTheSender, SignedBySender, QuotedBySender);
        int quote = draft.Length + (own?.Length ?? 0);
        if (own != null)
        {
            // A name marks one place in a document: Outlook's own signature has it, and the sender's no longer does.
            _ = reply.Bookmarks.Add(ComposeDocument.SignatureBookmark, reply.Range(draft.Length, quote));
        }

        if (!quoteMarked)
        {
            reply.Bookmarks.Item(ComposeDocument.OriginalBookmark).Delete();
        }
        else if (!onlySendersQuoteMarked)
        {
            _ = reply.Bookmarks.Add(ComposeDocument.OriginalBookmark, reply.Range(quote, reply.Content.End));
        }

        return reply;
    }

    private static readonly string AllOfTheSignedMail = (FromTheSender + SignedBySender + QuotedBySender).Replace('|', '\r');

    /// <summary>
    /// Whichever marks come along: with Outlook's own at the start of the quoted mail (HTML), with none there (rich text), and
    /// with only the one the sender's own answer had, deep in it.
    /// </summary>
    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void AFreshReplyToASignedMail_KeepsAllOfIt_WithASignatureWithoutAndWithNone(bool quoteMarked, bool onlySendersQuoteMarked)
    {
        foreach (string how in new[] { "a signature", "no signature named", "none" })
        {
            FakeWordDocument reply = AnswerToASignedMail("||", quoteMarked: quoteMarked, onlySendersQuoteMarked: onlySendersQuoteMarked);
            string whole = reply.Content.Text;

            Assert.Equal(!quoteMarked || onlySendersQuoteMarked, UnmarkedQuote.MarkWhatIsThere(reply));
            Assert.Equal(whole, reply.Content.Text);
            if (how == "none")
            {
                Assert.Equal((true, false, null), ComposeDocument.RemoveSignature(reply));
            }

            Compose(reply, signed: how == "a signature");

            Assert.StartsWith("On Tuesday.\r", reply.Content.Text, StringComparison.Ordinal);
            Assert.EndsWith("\r" + AllOfTheSignedMail + "\r", reply.Content.Text, StringComparison.Ordinal);
            Assert.Equal(how == "a signature" ? Signature : string.Empty, ComposeDocument.ReadSignatureText(reply));
            Assert.Equal("On Tuesday.", ComposeDocument.ReadDraftText(reply));
        }
    }

    [Fact]
    public void AFreshReplyToASignedMail_ThatOutlookSignedItself_KeepsBothSignatures()
    {
        FakeWordDocument reply = AnswerToASignedMail("|", own: "J. Voorbeeld||");

        Assert.False(UnmarkedQuote.MarkWhatIsThere(reply));
        Compose(reply, signed: false);

        Assert.Equal("On Tuesday.\r\rJ. Voorbeeld\r\r" + AllOfTheSignedMail + "\r", reply.Content.Text);
        Assert.Equal((true, true, null), ComposeDocument.RemoveSignature(reply));
        Assert.EndsWith("\r" + AllOfTheSignedMail + "\r", reply.Content.Text, StringComparison.Ordinal);
    }

    /// <summary>
    /// update_draft on a reply a person started, and the add-in's pane in one that is open: nothing takes the sender's mark
    /// away there, and each step leaves what it marks.
    /// </summary>
    [Fact]
    public void InAReplyAPersonStarted_TheSendersSignature_IsNeverTheDrafts()
    {
        foreach (string how in new[] { "a text", "a signature", "none", "both, twice" })
        {
            FakeWordDocument reply = AnswerToASignedMail("On Monday.||");
            Assert.Equal("On Monday.", ComposeDocument.ReadDraftText(reply));
            Assert.Equal(string.Empty, ComposeDocument.ReadSignatureText(reply));

            switch (how)
            {
                case "a text":
                    Compose(reply, signed: false);
                    Assert.StartsWith("On Tuesday.\r", reply.Content.Text, StringComparison.Ordinal);
                    break;
                case "a signature":
                    Sign(reply);
                    Assert.StartsWith("On Monday.\r", reply.Content.Text, StringComparison.Ordinal);
                    Assert.Equal(Signature, ComposeDocument.ReadSignatureText(reply));
                    break;
                case "none":
                    Assert.Equal((true, false, null), ComposeDocument.RemoveSignature(reply));
                    Assert.StartsWith("On Monday.\r", reply.Content.Text, StringComparison.Ordinal);
                    break;
                default:
                    Compose(reply, signed: true);
                    Compose(reply, signed: true);
                    Assert.Equal(Signature, ComposeDocument.ReadSignatureText(reply));
                    Assert.Equal(2, reply.Content.Text.Split("Kind regards,").Length);
                    break;
            }

            Assert.EndsWith("\r" + AllOfTheSignedMail + "\r", reply.Content.Text, StringComparison.Ordinal);
        }
    }

    /// <summary>OutlookAI put a signature in at the very start of the quoted mail until version 3.1.0.325, and such drafts are still there.</summary>
    [Fact]
    public void ASignatureThatStartsWhereTheQuoteDoes_IsTheDrafts()
    {
        FakeWordDocument reply = FakeWordDocument.Draft("On Monday.|", "J. Voorbeeld|", FromTheSender);
        int start = "On Monday.|".Length;
        _ = reply.Bookmarks.Add(ComposeDocument.OriginalBookmark, reply.Range(start, reply.Content.End));

        Assert.Equal("J. Voorbeeld", ComposeDocument.ReadSignatureText(reply));
        Assert.Equal((true, true, null), ComposeDocument.RemoveSignature(reply));
        Assert.Equal(("On Monday.|" + FromTheSender).Replace('|', '\r') + "\r", reply.Content.Text);
    }

    /// <summary>One rule for the server and the pane: nothing else in the product decides by the mark alone.</summary>
    [Fact]
    public void WhoseSignatureItIs_IsAskedInOnePlace()
    {
        string addIn = Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.Core");
        string[] asking = Directory.EnumerateFiles(addIn, "*.cs", SearchOption.AllDirectories)
            .Concat(Directory.EnumerateFiles(Path.Combine(RepoPaths.RepoRoot(), "TaskPane"), "*.cs", SearchOption.AllDirectories))
            .Where(f => !f.Contains(Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar, StringComparison.Ordinal))
            .SelectMany(f => System.Text.RegularExpressions.Regex.Matches(
                SourceText.CodeOnly(File.ReadAllText(f)), @"Exists\((ComposeDocument\.)?SignatureBookmark\)").Select(_ => Path.GetFileName(f)))
            .OrderBy(f => f, StringComparer.Ordinal)
            .ToArray();

        // HasItsOwnSignature, and BelowOutlooksSignature for a reply Outlook has just made.
        Assert.Equal(new[] { "ComposeDocument.cs", "UnmarkedQuote.cs" }, asking);
    }

    [Fact]
    public void ADraftWithNothingInIt_AndOneOutlookMarkedItself_GetNoMark()
    {
        foreach (FakeWordDocument draft in new[] { FakeWordDocument.Draft("||"), FakeWordDocument.Draft("||", null, Quoted) })
        {
            string before = draft.Everything;
            Assert.False(UnmarkedQuote.MarkWhatIsThere(draft));
            Assert.Equal(before, draft.Everything);
        }
    }

    /// <summary>
    /// update_draft on a saved one, where the person's own text stands above Outlook's line. The signature has no mark there and
    /// goes with the text: the known limit in TODO.md, which question 223 repairs.
    /// </summary>
    [Fact]
    public void AnUpdate_KeepsTheQuote_AndStillTakesASignatureNothingMarks()
    {
        FakeWordDocument reply = FakeWordDocument.Draft("On Monday.||Kind regards,|Jane||" + Quoted);

        Assert.True(UnmarkedQuote.MarkFromItsHeader(reply));
        Compose(reply, signed: false);

        Assert.Equal("On Tuesday.\r\r" + Quoted.Replace('|', '\r') + "\r", reply.Content.Text);
    }

    /// <summary>A draft with a signature Outlook marked and a quoted mail it did not.</summary>
    private static FakeWordDocument WithoutTheQuotesMark(string draft, string signature, string quote)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, signature, quote);
        document.Bookmarks.Item(ComposeDocument.OriginalBookmark).Delete();
        return document;
    }

    /// <summary>
    /// The add-in is built only on the maintainer's workstation, never on the build VM, so this reads its source. In an HTML
    /// draft Outlook marks the quote itself, and a mark of the pane's would be stored with the mail.
    /// </summary>
    [Fact]
    public void ThePane_MarksTheQuoteWhereverItAsksForTheDocument_ExceptInAnHtmlDraft()
    {
        string source = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));

        Assert.Matches(@"object doc = FindWordDocument\(\);\s*try\s*\{\s*if \(doc != null && !IsHtmlDraft\(\)\)\s*UnmarkedQuote\.MarkFromItsHeader\(doc\);", source);
        Assert.Equal(3, source.Split("FindWordDocument()").Length); // its declaration and that one call
    }
}
