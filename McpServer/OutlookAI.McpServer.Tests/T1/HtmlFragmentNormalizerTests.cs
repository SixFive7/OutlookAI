// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Linq;
using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What becomes of the HTML an AI gives in <c>body_html</c>: what is kept, what is dropped and how broken input is repaired.
/// It goes into real mail, so a tag the AI left open must never change what the recipient sees, or take in the signature or
/// the quoted mail.
/// </summary>
public sealed class HtmlFragmentNormalizerTests
{
    private static string Normalize(string html)
    {
        return HtmlFragmentNormalizer.Normalize(html).Html;
    }

    // ---------------------------------------------------------------- allowed constructs

    [Theory]
    [InlineData("<h1>Title</h1>")]
    [InlineData("<h2>A</h2><h3>B</h3><h4>C</h4><h5>D</h5><h6>E</h6>")]
    [InlineData("<p>Dear Sir,</p>")]
    [InlineData("<p>one<br>two</p>")]
    [InlineData("<hr>")]
    [InlineData("<strong>bold</strong> and <b>bold</b>")]
    [InlineData("<em>it</em> and <i>it</i> and <u>u</u>")]
    [InlineData("<ul><li>a</li><li>b</li></ul>")]
    [InlineData("<ol><li>a</li></ol>")]
    [InlineData("<blockquote><p>quoted</p></blockquote>")]
    [InlineData("<sub>x</sub><sup>y</sup><small>z</small>")]
    [InlineData("<pre><code>x</code></pre>")]
    [InlineData("<dl><dt>t</dt><dd>d</dd></dl>")]
    [InlineData("<a href=\"https://example.com/x\">site</a>")]
    [InlineData("<a href=\"mailto:a@b.example\">mail</a>")]
    [InlineData("<a href=\"tel:+3110\">call</a>")]
    [InlineData("<p style=\"color: #123456; font-weight: bold\">x</p>")]
    [InlineData("<span style=\"font-family:Calibri\">x</span>")]
    [InlineData("a &amp; b")]
    [InlineData("&#8364;5 &#x20AC;5 &nbsp;")]
    public void WhatABodyMayHold_StaysAsItIs(string html)
    {
        Assert.Equal(html, Normalize(html));
    }

    [Fact]
    public void SimpleTable_SurvivesWithItsStructureAndCellAttributes()
    {
        const string Input = "<table border=\"1\"><thead><tr><th>Item</th><th>Price</th></tr></thead>"
            + "<tbody><tr><td colspan=\"2\" align=\"right\">Total</td></tr></tbody></table>";

        Assert.Equal(Input, Normalize(Input));
    }

    // ---------------------------------------------------------------- dropped constructs

    [Fact]
    public void Wrappers_AreStripped_AndHeadContentGoesWithThem()
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(
            "<html><head><title>t</title><meta charset=\"utf-8\"></head><body><p>Hi</p></body></html>");

        Assert.Equal("<p>Hi</p>", result.Html);
        Assert.Contains(result.Adjustments, a => a.Contains("<html>", StringComparison.Ordinal));
        Assert.Contains(result.Adjustments, a => a.Contains("<body>", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("<script>alert('x')</script><p>Hi</p>", "<p>Hi</p>", "script")]
    [InlineData("<style>p{color:red}</style><p>Hi</p>", "<p>Hi</p>", "style")]
    [InlineData("<p>Hi</p><iframe src=\"http://evil\">fallback</iframe>", "<p>Hi</p>", "iframe")]
    [InlineData("<object data=\"x\">o</object><p>Hi</p>", "<p>Hi</p>", "object")]
    [InlineData("<p>Hi</p><link rel=\"stylesheet\" href=\"http://x\">", "<p>Hi</p>", "link")]
    [InlineData("<p>See <img src=\"https://x/y.png\"> here</p>", "<p>See  here</p>", "img")]
    public void CodeAndRemoteLoadingElements_AreDroppedWithTheirContent(string input, string expected, string reported)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(input);

        Assert.Equal(expected, result.Html);
        Assert.Contains(result.Adjustments, a => a.Contains("<" + reported + ">", StringComparison.Ordinal));
    }

    [Fact]
    public void UnsupportedTags_AreUnwrapped_ContentIsNeverLost()
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<font size=\"3\">kept text</font><marquee>also kept</marquee><button>and this</button>");

        Assert.Equal("keptTextAlsoKeptAndThis", result.Html.Replace(" ", string.Empty), ignoreCase: true);
        Assert.Contains(result.Adjustments, a => a.Contains("unwrapped unsupported <button>", StringComparison.Ordinal));
        Assert.Contains(result.Adjustments, a => a.Contains("unwrapped unsupported <font>", StringComparison.Ordinal));
        Assert.Contains(result.Adjustments, a => a.Contains("unwrapped unsupported <marquee>", StringComparison.Ordinal));
    }

    [Fact]
    public void IdAndName_AreRemoved_SoOutlooksRegionMarkersCannotBeForged()
    {
        // An id of "_MailAutoSig" in a body would move the border between the draft and the signature, on which composing and the
        // add-in's pane rest.
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(
            "<div id=\"_MailAutoSig\"><a name=\"_MailOriginal\">x</a></div>");

        Assert.DoesNotContain("_MailAutoSig", result.Html, StringComparison.Ordinal);
        Assert.DoesNotContain("_MailOriginal", result.Html, StringComparison.Ordinal);
        Assert.Equal("<div><a>x</a></div>", result.Html);
    }

    [Fact]
    public void ClassAttributesAndComments_AreRemoved()
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<!-- note --><p class=\"MsoNormal\">Hi</p>");

        Assert.Equal("<p>Hi</p>", result.Html);
        Assert.Contains(result.Adjustments, a => a.Contains("comment", StringComparison.Ordinal));
        Assert.Contains(result.Adjustments, a => a.Contains("class", StringComparison.Ordinal));
    }

    // ---------------------------------------------------------------- broken input is repaired

    /// <summary>An open tag would go on into the signature below the body.</summary>
    [Theory]
    [InlineData("<p onclick=\"steal()\" onmouseover=\"x\">Hi</p>", "<p>Hi</p>", "onclick")]
    [InlineData("<a href=\"javascript:steal()\">click</a>", "<a>click</a>", "unsupported URL scheme")]
    [InlineData("<p style=\"color:red; background:url(http://evil/x.png); font-size:12pt\">x</p>", "<p style=\"color:red; font-size:12pt\">x</p>", "loads or executes")]
    [InlineData("<p><b>bold text", "<p><b>bold text</b></p>", "unclosed <b>")]
    [InlineData("</div><p>Hi</p></span>", "<p>Hi</p>", "stray </div>")]
    [InlineData("<p>5 < 6 and 10 <= 20</p>", "<p>5 &lt; 6 and 10 &lt;= 20</p>", "stray")]
    public void WhatIsTakenOutOrRepaired_IsNamed(string input, string expected, string named)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(input);

        Assert.Equal(expected, result.Html);
        Assert.Contains(result.Adjustments, a => a.Contains(named, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("<p>a<p>b", "<p>a</p><p>b</p>")]
    [InlineData("<ul><li>a<li>b</ul>", "<ul><li>a</li><li>b</li></ul>")]
    [InlineData("<table><tr><td>a<td>b</tr></table>", "<table><tr><td>a</td><td>b</td></tr></table>")]
    [InlineData("<p>a<h1>b</h1>", "<p>a</p><h1>b</h1>")]
    [InlineData("<b>a<i>b</b></i>", "<b>a<i>b</i></b>")]
    // "a<b" is an opening <b> to every HTML parser, so it is one here.
    [InlineData("<p>a<b</p>", "<p>a<b></b></p>")]
    [InlineData("<li>a</li>", "<ul><li>a</li></ul>")]
    [InlineData("<tr><td>a</td></tr>", "<table><tr><td>a</td></tr></table>")]
    [InlineData("<td>a</td>", "<table><tr><td>a</td></tr></table>")]
    [InlineData("<ul>loose</ul>", "<ul><li>loose</li></ul>")]
    [InlineData("<table>loose</table>", "<table><tr><td>loose</td></tr></table>")]
    [InlineData("<p>a<br/>b</p>", "<p>a<br>b</p>")]
    [InlineData("<div/>", "<div></div>")]
    [InlineData("a & b", "a &amp; b")]
    public void HtmlThatIsNotWellFormed_ComesOutWellFormed(string input, string expected)
    {
        Assert.Equal(expected, Normalize(input));
    }

    [Fact]
    public void AttributeQuotingVariants_AreReSerializedSafely()
    {
        Assert.Equal("<td colspan=\"2\">x</td>", Normalize("<table><tr><td colspan=2>x</td></tr></table>")
            .Replace("<table><tr>", string.Empty).Replace("</tr></table>", string.Empty));
        Assert.Equal("<a href=\"https://x/?a=1&amp;b=2\">l</a>", Normalize("<a href='https://x/?a=1&b=2'>l</a>"));
        Assert.Equal("<a href=\"https://x/?a=1&amp;b=2\">l</a>", Normalize("<a href=\"https://x/?a=1&amp;b=2\">l</a>"));
        Assert.Equal("<a href=\"https://x/?a=1&amp;copy=2\">l</a>", Normalize("<a href=\"https://x/?a=1&copy=2\">l</a>"));
        Assert.Equal(
            "<p style=\"font-family: &quot;Aptos&quot;; color: red\">x</p>",
            Normalize("<p style=\"font-family: &quot;Aptos&quot;; color: red\">x</p>"));
    }

    [Theory]
    [InlineData("javascript&#58;alert(1)")]
    [InlineData("java&#115;cript:alert(1)")]
    [InlineData("&#x6A;avascript&#x3a;alert(1)")]
    [InlineData("java&#9;script:alert(1)")]
    [InlineData("&#35;part")]
    public void AnAddressWrittenInCharacterCodes_IsCheckedByWhatItSays(string address)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<a href=\"" + address + "\">l</a>");

        Assert.DoesNotContain("script", result.Html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("href", result.Html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void AStyleWrittenInCharacterCodes_IsCheckedByWhatItSays()
    {
        Assert.DoesNotContain("url", Normalize("<p style=\"background&#58;u&#114;l(https&#58;//x/y)\">x</p>"), StringComparison.OrdinalIgnoreCase);
    }

    // ---------------------------------------------------------------- reporting + limits

    [Fact]
    public void NothingChanged_MeansNoAdjustmentsToReport()
    {
        Assert.Empty(HtmlFragmentNormalizer.Normalize("<p>Hello</p>").Adjustments);
    }

    [Fact]
    public void RepeatedAdjustments_AreAggregatedWithACount()
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p id=\"a\">1</p><p id=\"b\">2</p><p id=\"c\">3</p>");

        string reported = Assert.Single(result.Adjustments, a => a.Contains("id attribute", StringComparison.Ordinal));
        Assert.Contains("(x3)", reported, StringComparison.Ordinal);
    }

    [Fact]
    public void AdjustmentListIsCapped_AndSaysHowManyItOmitted()
    {
        string input = string.Concat(Enumerable.Range(0, HtmlFragmentNormalizer.MaxReportedAdjustments + 5)
            .Select(i => "<x" + i + ">t</x" + i + ">"));

        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(input);

        Assert.Equal(HtmlFragmentNormalizer.MaxReportedAdjustments + 1, result.Adjustments.Count);
        Assert.Contains("further adjustment", result.Adjustments[result.Adjustments.Count - 1], StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("<script>alert(1)</script>")]
    [InlineData("<p>   </p>")]
    [InlineData("<p>&nbsp;</p>")]
    [InlineData("<p>&#160;<br></p><p>\u00A0</p>")]
    [InlineData("<div>&#8203;&zwnj;</div>")]
    [InlineData("<p>&#1;</p>")]
    [InlineData("<p>&#160; &#xA0;</p>")]
    [InlineData("<p>\u0001</p>")]
    [InlineData("<p>&#x200B;</p>")]
    public void InputWithNothingVisible_IsReportedAsEmpty(string input)
    {
        Assert.False(HtmlFragmentNormalizer.Normalize(input).HasVisibleContent);
    }

    [Theory]
    [InlineData("<p>x</p>")]
    [InlineData("<hr>")]
    [InlineData("<table><tr><td></td></tr></table>")]
    public void InputWithSomethingVisible_IsReportedAsSuch(string input)
    {
        Assert.True(HtmlFragmentNormalizer.Normalize(input).HasVisibleContent);
    }

    [Fact]
    public void OversizeInput_IsRejectedBeforeAnythingElse()
    {
        string huge = new string('a', HtmlFragmentNormalizer.MaxInputChars + 1);

        ArgumentException ex = Assert.Throws<ArgumentException>(() => HtmlFragmentNormalizer.Normalize(huge));

        Assert.Contains("body_html", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void NullInput_IsTreatedAsEmpty_NotAsACrash()
    {
        Assert.False(HtmlFragmentNormalizer.Normalize(null).HasVisibleContent);
    }

    [Fact]
    public void AFullFormalLetter_SurvivesEndToEnd()
    {
        const string Letter = "<h1>Notice of termination</h1>"
            + "<p>Dear <strong>Mrs. Jansen</strong>,</p>"
            + "<p>Per the agreement we confirm the following:</p>"
            + "<ul><li>Contract <em>XY-12</em> ends on 1 September.</li><li>Final invoice follows.</li></ul>"
            + "<table><thead><tr><th>Item</th><th>Amount</th></tr></thead>"
            + "<tbody><tr><td>Licence</td><td>EUR 120</td></tr></tbody></table>"
            + "<p>See <a href=\"https://example.com/terms\">the terms</a>.</p>"
            + "<p style=\"color:#555\">Kind regards,</p>";

        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(Letter);

        Assert.Equal(Letter, result.Html);
        Assert.Empty(result.Adjustments);
        Assert.True(result.HasVisibleContent);
    }
}
