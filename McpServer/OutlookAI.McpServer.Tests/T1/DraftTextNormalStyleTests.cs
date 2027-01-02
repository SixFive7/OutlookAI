// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Draft text written above a signature takes the document's Normal style, as text typed in Outlook's own compose window has
/// it, with no space before or after. Otherwise it keeps the look of the signature's first paragraph, "Normal (Web)" as a
/// rule, with 5 pt before and after. These ask the stand-in for Word what each paragraph is after a write
/// (<see cref="FakeWordDocument.Looks"/>); the live tests read it off real drafts
/// (<c>QuotedDraftLayout.AssertTextInTheNormalStyle</c>), because only Word knows what it copies.
/// </summary>
public sealed class DraftTextNormalStyleTests
{
    private const string OfTheWeb = ": Normal (Web), spaced";

    private static void Write(FakeWordDocument draft, string text, DraftTextLayout layout = DraftTextLayout.LineBreaks) =>
        Assert.Equal((true, null), ComposeDocument.WriteDraftText(draft, text, layout, replaceToEndWhenNoBoundary: true));

    [Fact]
    public void TextAboveASignature_IsNormal_AndTheSignatureKeepsItsLookAndItsMark()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("old|", "{w}Jane|{w}Example Ltd|");

        Write(draft, "new\nline");

        Assert.Equal(new[] { "new\vline: Normal", ": Normal", "Jane" + OfTheWeb, "Example Ltd" + OfTheWeb, ": Normal" }, draft.Looks);
        Assert.Equal("Jane\rExample Ltd", ComposeDocument.ReadSignatureText(draft));
    }

    [Fact]
    public void ATableThatStays_KeepsTheLookOfItsCells()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("above|{T x;y}below|", "{w}Jane|");
        string[] cells = Cells(draft);
        Assert.Equal(3, cells.Length);

        Write(draft, "new");

        Assert.Equal(cells, Cells(draft));
        Assert.Contains("new: Normal", draft.Looks);
        Assert.Equal("Jane" + OfTheWeb, Assert.Single(draft.Looks, look => look.EndsWith(OfTheWeb, StringComparison.Ordinal)));

        static string[] Cells(FakeWordDocument document) => document.Looks.Where(look => look.Contains(": Cell", StringComparison.Ordinal)).ToArray();
    }

    /// <summary>Word's converter gives HTML its headings, lists and tables, and text below which no signature stands is where a person types.</summary>
    [Fact]
    public void AnHtmlBody_AndTextWithoutASignature_KeepTheLookTheyHave()
    {
        FakeWordDocument html = FakeWordDocument.Draft("old|", "{w}Jane|");
        Assert.Equal((true, null), ComposeDocument.WriteDraftHtml(html, "<p>new</p>", replaceToEndWhenNoBoundary: true));
        Assert.Equal("new" + OfTheWeb, html.Looks[0]);

        FakeWordDocument alone = FakeWordDocument.Draft("{w}old");
        Write(alone, "new");
        Assert.Equal("new" + OfTheWeb, alone.Looks[0]);
    }

    /// <summary>The text is in the draft by then, and its spacing is not worth a failed write.</summary>
    [Fact]
    public void AStyleThatWordRefuses_FailsNoWrite()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("old|", "{w}Jane|");
        _ = draft.FailReads.Add("Style");

        Write(draft, "new");

        Assert.Equal("new", ComposeDocument.ReadDraftText(draft));
        Assert.Equal("Jane", ComposeDocument.ReadSignatureText(draft));
    }

    [Theory]
    [InlineData(DraftTextLayout.LineBreaks)]
    [InlineData(DraftTextLayout.Paragraphs)]
    public void TextAboveASignatureFromRightToLeft_RunsThatWayToo(DraftTextLayout layout)
    {
        FakeWordDocument draft = FakeWordDocument.Draft(string.Empty, "{r}{w}Jane|");

        Write(draft, "new", layout);

        Assert.Equal("new: Normal, right to left, at the right", draft.Looks[0]);
        Assert.Contains("Jane" + OfTheWeb + ", right to left, at the right", draft.Looks);
    }

    /// <summary>The middle is the signature's own look, and a mail's text does not stand there.</summary>
    [Fact]
    public void TextAboveACentredSignatureFromRightToLeft_IsNotCentred()
    {
        FakeWordDocument draft = FakeWordDocument.Draft(string.Empty, "{c}{r}Jane|");

        Write(draft, "new");

        Assert.Equal("new: Normal, right to left", draft.Looks[0]);
        Assert.StartsWith("new\n", draft.Formatted, StringComparison.Ordinal);
    }

    [Fact]
    public void TextAboveAQuotedMailFromRightToLeft_RunsThatWayToo()
    {
        FakeWordDocument draft = FakeWordDocument.Draft(string.Empty, quote: "{r}{w}From: A.|");

        Write(draft, "new");

        Assert.Equal("new: Normal (Web), right to left, at the right", draft.Looks[0]);
        Assert.Equal("From: A." + OfTheWeb + ", right to left, at the right", draft.Looks[2]);
    }
}
