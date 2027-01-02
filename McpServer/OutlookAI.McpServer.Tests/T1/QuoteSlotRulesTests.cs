// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A reply's or forward's own text and signature go into the empty paragraphs that <c>Reply()</c> and <c>Forward()</c> leave
/// above the quoted mail's header block. The block's first paragraph has the separator line as its top border, and Word's
/// bookmark <c>_MailOriginal</c> begins inside it, so text put in there stands under the line, as if it were the other
/// person's. How Word lays out real drafts is read by the live tests (<c>LiveSignatureTests</c>, <c>LiveDraftTests</c>).
/// </summary>
public sealed class QuoteSlotRulesTests
{
    [Theory]
    [InlineData("\r")]
    [InlineData(" \r")]
    [InlineData("\u00A0\r")]
    [InlineData("\t \u00A0\v\r")]
    [InlineData("")]
    public void AParagraphHoldingNothingAPersonWrote_IsBlank(string text)
    {
        Assert.True(QuoteSlotRules.IsBlankParagraphText(text));
    }

    [Theory]
    [InlineData("a\r")]
    [InlineData(" Met vriendelijke groet\r")]
    [InlineData("\u00A0.\r")]
    public void AParagraphWithText_IsNotBlank(string text)
    {
        Assert.False(QuoteSlotRules.IsBlankParagraphText(text));
    }

    [Fact]
    public void NoText_IsNotBlank_BecauseItCouldNotBeRead()
    {
        Assert.False(QuoteSlotRules.IsBlankParagraphText(null));
    }

    [Fact]
    public void AFreshReplyOrForward_UsesTheEmptyParagraphAboveTheHeaderBlock()
    {
        // Reply() and Forward() with no inspector: two empty paragraphs, then the header block with its border.
        Assert.Equal(QuoteSlotAction.UseLastParagraph, QuoteSlotRules.Decide(headerParagraphStart: 2, paragraphAbove: "\u00A0\r"));
    }

    [Fact]
    public void TextRightAboveTheHeaderBlock_GetsAnEmptyParagraphSplitOffItsEnd()
    {
        Assert.Equal(QuoteSlotAction.SplitLastParagraph, QuoteSlotRules.Decide(headerParagraphStart: 40, paragraphAbove: "Agreed.\r"));
    }

    [Fact]
    public void AHeaderBlockAtTheTop_GetsAnUnformattedParagraphPutBeforeIt()
    {
        Assert.Equal(QuoteSlotAction.InsertAboveTheBlock, QuoteSlotRules.Decide(headerParagraphStart: 0, paragraphAbove: null));
    }

    [Fact]
    public void ATableRightAboveTheHeaderBlock_GetsAnUnformattedParagraphPutBehindIt()
    {
        Assert.Equal(QuoteSlotAction.InsertAboveTheBlock, QuoteSlotRules.Decide(headerParagraphStart: 12, paragraphAbove: "\r\a"));
    }
}
