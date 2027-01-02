// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The body of a draft put together as HTML: the AI's text becomes an escaped fragment at the top of the body, above the
/// signature and above the quoted mail.
/// </summary>
public sealed class HtmlBodyComposerTests
{
    [Fact]
    public void ToHtmlFragment_EscapesHtmlAndConvertsLineBreaks()
    {
        string fragment = HtmlBodyComposer.ToHtmlFragment("a<b & \"c\">\r\nnext\nlast\rend");

        Assert.Equal("<div>a&lt;b &amp; &quot;c&quot;&gt;<br>next<br>last<br>end</div>", fragment);
    }

    [Fact]
    public void ToHtmlFragment_KeepsAWrittenEntityAsItsLetters_AndBreaksALineOnceForEachEnd()
    {
        Assert.Equal("<div>&amp;amp; &amp;lt;<br><br><br>x</div>", HtmlBodyComposer.ToHtmlFragment("&amp; &lt;\r\r\n\nx"));
    }

    [Fact]
    public void ToHtmlFragment_EmptyTextYieldsEmptyDiv()
    {
        Assert.Equal("<div></div>", HtmlBodyComposer.ToHtmlFragment(string.Empty));
    }

    [Fact]
    public void InsertAtBodyTop_InsertsRightAfterOutlookStyleBodyTag()
    {
        string html = "<html><head><style>p{}</style></head>"
            + "<body lang=EN-US link=blue style='word-wrap:break-word'><p>signature</p><p>quote</p></body></html>";

        string result = HtmlBodyComposer.InsertAtBodyTop(html, "<div>agent</div>");

        Assert.Equal(
            "<html><head><style>p{}</style></head>"
            + "<body lang=EN-US link=blue style='word-wrap:break-word'><div>agent</div><p>signature</p><p>quote</p></body></html>",
            result);

        // The new text stands above what was there.
        Assert.True(result.IndexOf("agent", StringComparison.Ordinal) < result.IndexOf("signature", StringComparison.Ordinal));
    }

    [Fact]
    public void InsertAtBodyTop_MatchesBodyTagCaseInsensitively()
    {
        string result = HtmlBodyComposer.InsertAtBodyTop("<HTML><BODY><p>x</p></BODY></HTML>", "<div>a</div>");

        Assert.Equal("<HTML><BODY><div>a</div><p>x</p></BODY></HTML>", result);
    }

    [Fact]
    public void InsertAtBodyTop_DoesNotMatchTagsMerelyStartingWithBody()
    {
        // <bodyguard> is not a body tag; with no real body tag the fragment is prepended.
        string result = HtmlBodyComposer.InsertAtBodyTop("<bodyguard><p>x</p></bodyguard>", "<div>a</div>");

        Assert.Equal("<div>a</div><bodyguard><p>x</p></bodyguard>", result);
    }

    [Fact]
    public void InsertAtBodyTop_NoBodyTagPrepends()
    {
        Assert.Equal("<div>a</div><p>x</p>", HtmlBodyComposer.InsertAtBodyTop("<p>x</p>", "<div>a</div>"));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void InsertAtBodyTop_BlankExistingYieldsMinimalDocument(string? existing)
    {
        Assert.Equal("<html><body><div>a</div></body></html>", HtmlBodyComposer.InsertAtBodyTop(existing, "<div>a</div>"));
    }

    // ================================== the pictures in a body, counted for update_draft

    [Theory]
    [InlineData(null, 0)]
    [InlineData("", 0)]
    [InlineData("<p>no pictures here</p>", 0)]
    [InlineData("<img src=\"cid:image001.png@01D\" alt=logo>", 1)]
    [InlineData("<IMG SRC=x><img/><img\r\nsrc=y>", 3)]
    [InlineData("<image src=x><imgfoo>", 0)]
    [InlineData("<img", 0)]
    // Word writes a linked picture that it cannot keep as a shape with its alt text, without an <img>.
    [InlineData("<p><!--[if gte vml 1]><v:rect id=\"Picture_x0020_1\" alt=\"logo\"/><![endif]--></p>", 0)]
    public void CountInlineImages_CountsImgElementsOnly(string? html, int expected)
    {
        Assert.Equal(expected, HtmlBodyComposer.CountInlineImages(html));
    }
}
