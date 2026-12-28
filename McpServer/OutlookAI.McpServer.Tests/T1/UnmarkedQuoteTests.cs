using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The quoted mail Outlook marks nothing at, in a reply to a plain-text mail (<see cref="UnmarkedQuote"/>). Until 2026-12-28
/// the AI pane's answer took its place. Where the quote starts is a pure function; that the answer then goes above it is
/// shown on a <see cref="FakeWordDocument"/>.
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
    [InlineData("||")]                     // the empty lines Outlook leaves above the quoted mail
    [InlineData("On Monday, I think.||")]
    [InlineData("On Monday, I think.|")]   // typed right above it
    public void TheAnswer_TakesThePlaceOfTheDraft_AndNotOfTheQuotedMail(string draft)
    {
        FakeWordDocument reply = FakeWordDocument.Draft(draft + Quoted);
        string quote = Quoted.Replace('|', '\r');

        Assert.True(UnmarkedQuote.MarkFromItsHeader(reply));
        Assert.Equal(draft.Trim('|'), ComposeDocument.ReadDraftText(reply));
        Assert.Equal(quote.TrimEnd('\r'), ComposeDocument.ReadThreadText(reply));
        Assert.True(WriteAnswer(reply));

        Assert.Equal("On Tuesday.\r\r" + quote + "\r", reply.Content.Text);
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
        Assert.Equal("See the page.", ComposeDocument.ReadDraftText(reply));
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
