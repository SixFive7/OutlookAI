// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Linq;
using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What an AI writes in <c>body_html</c> is the mail a person sends: no word of it goes missing and no two words run together, also where
/// the HTML is broken or holds an element that does not go into a mail.
/// </summary>
public sealed class HtmlKeepsItsTextTests
{
    [Theory]
    [InlineData("<td><b>Name:</b> <i>John</i></td>")]
    [InlineData("<th><b>Name:</b> <i>John</i></th>")]
    public void ASpaceBetweenTwoWordsInACell_Stays(string cell)
    {
        string table = "<table><tr>" + cell + "</tr></table>";

        Assert.Equal(table, HtmlFragmentNormalizer.Normalize("<table> <tr>\r\n  " + cell + "\r\n</tr> </table>").Html);
        Assert.Equal(
            "<table><caption><b>One</b> <i>two</i></caption></table>",
            HtmlFragmentNormalizer.Normalize("<table><caption><b>One</b> <i>two</i></caption>\n</table>").Html);
    }

    [Theory]
    [InlineData("meta")]
    [InlineData("link")]
    [InlineData("base")]
    [InlineData("embed")]
    [InlineData("area")]
    [InlineData("source")]
    [InlineData("track")]
    [InlineData("frame")]
    public void AnElementWithoutAnEndTag_TakesNoTextWithIt(string name)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p>Hi</p><" + name + " charset=\"utf-8\"><p>rest</p>");

        Assert.Equal("<p>Hi</p><p>rest</p>", result.Html);
        Assert.Equal("removed <" + name + ">", Assert.Single(result.Adjustments));
    }

    [Theory]
    [InlineData("<svg/><p>rest</p>", "<p>rest</p>")]
    [InlineData("<iframe src=\"https://example.com\" /><p>rest</p>", "<p>rest</p>")]
    [InlineData("<head><title>t</title><body><p>rest</p></body>", "<p>rest</p>")]
    [InlineData("<noscript><p>rest</p>", "<p>rest</p>")]
    [InlineData("<!-- note <p>rest</p>", "rest")]
    [InlineData("<!--><p>rest</p>", "<p>rest</p>")]
    [InlineData("<a href=\"https://example.com>link</a> <p>rest</p>", "<a href=\"https://example.com\">link</a> <p>rest</p>")]
    [InlineData("<a href=\"https://example.com>link</a> <a href=\"https://example.com/b\">rest</a>", "<a href=\"https://example.com\">link</a> <a href=\"https://example.com/b\">rest</a>")]
    [InlineData("<p lang=it's>It's</p><p>rest</p>", "<p lang=\"it's\">It's</p><p>rest</p>")]
    public void WhatStandsBehindAPartThatIsNotClosed_Stays(string html, string expected)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(html);

        Assert.Equal(expected, result.Html);
        Assert.NotEmpty(result.Adjustments);
    }

    [Fact]
    public void AnAddressThatEndsInASlash_KeepsItsText()
    {
        Assert.Equal("<a href=\"https://example.com/\">text</a>", HtmlFragmentNormalizer.Normalize("<a href=https://example.com/>text</a>").Html);
        Assert.Equal("<a href=\"https://example.com/\"></a>text", HtmlFragmentNormalizer.Normalize("<a href=https://example.com/ />text").Html);
    }

    [Theory]
    [InlineData("<section>One</section><section>Two</section>", "<div>One</div><div>Two</div>")]
    [InlineData("<header>One</header><main><p>Two</p></main>", "<div>One</div><div><p>Two</p></div>")]
    [InlineData("One</br>Two", "One<br>Two")]
    [InlineData("<del>old</del> <ins>new</ins>", "<s>old</s> <u>new</u>")]
    public void TwoTextsApart_StayApart(string html, string expected)
    {
        Assert.Equal(expected, HtmlFragmentNormalizer.Normalize(html).Html);
    }

    /// <summary>A search for an end that is not there runs to the end of the text, and is done once, not for every tag.</summary>
    [Theory]
    [InlineData("<script>")]
    [InlineData("<!-- ")]
    [InlineData("<a b=\">")]
    [InlineData("<div>")]
    public void ALongBrokenText_IsDoneInAMoment(string part)
    {
        string html = string.Concat(Enumerable.Repeat(part, HtmlFragmentNormalizer.MaxInputChars / part.Length));
        Stopwatch time = Stopwatch.StartNew();

        _ = HtmlFragmentNormalizer.Normalize(html);

        Assert.True(time.Elapsed < TimeSpan.FromSeconds(10), "it took " + time.Elapsed);
    }
}
