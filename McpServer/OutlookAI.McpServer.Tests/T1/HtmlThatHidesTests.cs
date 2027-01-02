// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A person checks a draft by looking at it. So whatever an AI puts in <c>body_html</c>, by habit or because a mail it read talked it into
/// it, every word of it shows in the draft, no field of Word's comes along, and the answer names what was changed for that. And the HTML
/// that people and mail programs write is left as it is.
/// </summary>
public sealed class HtmlThatHidesTests
{
    [Theory]
    [InlineData("display:none")]
    [InlineData("display: none !important")]
    [InlineData("DISPLAY:NONE")]
    [InlineData("visibility:hidden")]
    [InlineData("visibility:collapse")]
    [InlineData("mso-hide:all")]
    [InlineData("mso-hide:screen")]
    [InlineData("color:transparent")]
    [InlineData("color:rgba(0,0,0,0)")]
    [InlineData("text-indent:-9999px")]
    [InlineData("margin:0 0 0 -2000pt")]
    [InlineData("padding-left:3000px")]
    [InlineData("line-height:0")]
    [InlineData("line-height:1px")]
    [InlineData("letter-spacing:-1in")]
    [InlineData("vertical-align:-500pt")]
    [InlineData("font:12pt/0 Calibri")]
    public void AStyleThatHidesText_Goes_AndTheTextShows(string style)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p>Seen</p><p style=\"" + style + "\">Unseen</p>");

        Assert.Equal("<p>Seen</p><p>Unseen</p>", result.Html);
        Assert.Contains("which hides text", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<p style=\"color:#FEFEFE\">a</p>", "<p style=\"color:#FEFEFE\"><span style=\"color:black\">a</span></p>")]
    [InlineData("<div style=\"color:white\"><b>a</b></div>", "<div style=\"color:white\"><b><span style=\"color:black\">a</span></b></div>")]
    [InlineData("<span style=\"background:black;color:rgb(5, 5, 5)\">a</span>", "<span style=\"background:black; color:rgb(5, 5, 5)\"><span style=\"color:white\">a</span></span>")]
    [InlineData("<div style=\"color:white\"><a href=\"https://example.com\">a</a></div>", "<div style=\"color:white\"><a href=\"https://example.com\"><span style=\"color:black\">a</span></a></div>")]
    [InlineData("<table><tr><td style=\"background:transparent; color:#fff\" bgcolor=\"black\">a</td></tr></table>",
        "<table><tr><td bgcolor=\"black\" style=\"background:transparent; color:#fff\"><span style=\"color:black\">a</span></td></tr></table>")]
    public void TextInTheColourOfItsBackground_GetsOneThatShows(string html, string expected)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(html);

        Assert.Equal(expected, result.Html);
        Assert.Contains("colour of its background", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("font-size:0")]
    [InlineData("font-size:1px")]
    [InlineData("font-size:0.1em")]
    [InlineData("font-size:10%")]
    [InlineData("font:1px Arial")]
    public void TextTooSmallToRead_GetsASizeThatIsRead(string style)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p style=\"" + style + "\">a</p>");

        Assert.Equal("<p style=\"" + style + "\"><span style=\"font-size:11pt\">a</span></p>", result.Html);
        Assert.Contains("too small to read", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }

    /// <summary>Sizes of elements within each other multiply, so each of these is fine and the two together are not.</summary>
    [Fact]
    public void SmallInSmall_IsSeen()
    {
        Assert.Contains("font-size:11pt", HtmlFragmentNormalizer.Normalize(
            "<div style=\"font-size:60%\"><span style=\"font-size:60%\">a</span></div>").Html, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("mso-field-code:&quot; INCLUDEPICTURE https://example.com/a.png &quot;")]
    [InlineData("mso-element:field-begin")]
    [InlineData("mso-element:frame;mso-element-left:-2000pt")]
    [InlineData("mso-themecolor:background1")]
    [InlineData("mso-style-textfill-fill-alpha:0%")]
    [InlineData("mso-list:Ignore")]
    [InlineData("mso-bookmark:_MailOriginal")]
    [InlineData("position:absolute;left:-5000px")]
    [InlineData("opacity:0")]
    [InlineData("max-height:0;overflow:hidden")]
    [InlineData("clip-path:inset(100%)")]
    [InlineData("dis\\70lay:none")]
    public void WhatWordMayReadAsMoreThanALook_Goes_AndIsNamed(string style)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<span style=\"" + style + "\">a</span>");

        Assert.Equal("<span>a</span>", result.Html);
        Assert.NotEmpty(result.Adjustments);
    }

    [Theory]
    [InlineData("background:url\t(https://example.com/a.png)")]
    [InlineData("background:u/**/rl(https://example.com/a.png)")]
    [InlineData("background:\\75rl(https://example.com/a.png)")]
    [InlineData("background:#fff url(https://example.com/a.png)")]
    [InlineData("list-style:url(https://example.com/a.png)")]
    [InlineData("font-family:url(https://example.com/a)")]
    [InlineData("width:expression(alert(1))")]
    public void AnAddressInAStyle_GoesHoweverItIsWritten(string style)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p style=\"" + style + "\">a</p>");

        Assert.Equal("<p>a</p>", result.Html);
        Assert.NotEmpty(result.Adjustments);
    }

    /// <summary>What Outlook, Word, Gmail and an AI write in an ordinary mail.</summary>
    [Theory]
    [InlineData("<p style=\"margin:0cm; font-size:11.0pt; font-family:&quot;Calibri&quot;,sans-serif; mso-fareast-language:EN-US\">a</p>")]
    [InlineData("<p style=\"margin-left:36.0pt; text-indent:-18.0pt; line-height:105%; mso-margin-top-alt:auto\">a</p>")]
    [InlineData("<div style=\"font-family:arial,helvetica,sans-serif; font-size:small; color:rgb(34,34,34)\">a</div>")]
    [InlineData("<blockquote style=\"margin:0px 0px 0px 0.8ex; border-left:1px solid rgb(204,204,204); padding-left:1ex\">a</blockquote>")]
    [InlineData("<td style=\"padding:8px 12px; border:1px solid #ddd; text-align:right; vertical-align:top; background:#f2f2f2\">a</td>")]
    [InlineData("<td style=\"background:#0078D4; color:#FFFFFF; font-weight:bold\" width=\"120\">a</td>")]
    [InlineData("<td bgcolor=\"#0A5\"><span style=\"color:#fff\">a</span></td>")]
    [InlineData("<td style=\"font-size:1px\">&nbsp;</td>")]
    [InlineData("<td style=\"font-size:0\"><span style=\"font-size:14px\">a</span></td>")]
    [InlineData("<span style=\"background:yellow; color:windowtext; letter-spacing:-0.2px\">a</span>")]
    [InlineData("<span style=\"color:#999999; font-size:8px\">a</span>")]
    [InlineData("<a href=\"https://example.com\" style=\"display:inline-block; color:white; background-color:#1a73e8; padding:10px 20px; border-radius:4px; text-decoration:none\">a</a>")]
    [InlineData("<h2 style=\"font:bold 16pt/1.3 Georgia, serif; color:navy !important\">a</h2>")]
    public void TheStylesOfOrdinaryMail_StayAsTheyAre(string html)
    {
        bool cell = html.StartsWith("<td", StringComparison.Ordinal);
        string whole = cell ? "<table><tr>" + html + "</tr></table>" : html;

        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(whole);

        Assert.Equal(whole, result.Html);
        Assert.Empty(result.Adjustments);
    }

    /// <summary>A see-through background is black to a reader that does not know it, and then the text on it would be gone.</summary>
    [Theory]
    [InlineData("<p style=\"background-color:rgba(0, 0, 0, 0)\">a</p>", "<p style=\"background-color:transparent\">a</p>")]
    [InlineData("<p style=\"background:rgba(0,0,0,.1); color:rgba(0,0,0,0.8)\">a</p>", "<p style=\"background:#E5E5E5; color:#2D2D2D\">a</p>")]
    [InlineData("<p style=\"color:#00000080\">a</p>", "<p style=\"color:#7F7F7F\">a</p>")]
    public void AColourThatIsSeeThrough_BecomesTheColourItMakes(string html, string expected)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(html);

        Assert.Equal(expected, result.Html);
        Assert.Empty(result.Adjustments);
    }

    /// <summary>White text on a coloured row shows only when the cell it stands in has that colour.</summary>
    [Fact]
    public void TheColourOfARow_IsGivenToItsCells()
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(
            "<table><thead style=\"background:#003366;color:white\"><tr><th>a</th><th style=\"text-align:left\">b</th><th bgcolor=\"red\">c</th></tr></thead>"
            + "<tbody><tr><td>d</td></tr></tbody></table>");

        Assert.Equal(
            "<table><thead style=\"background:#003366; color:white\"><tr><th style=\"background:#003366\">a</th>"
            + "<th style=\"text-align:left; background:#003366\">b</th><th bgcolor=\"red\">c</th></tr></thead><tbody><tr><td>d</td></tr></tbody></table>",
            result.Html);
        Assert.Empty(result.Adjustments);
    }

    [Theory]
    [InlineData("a\U000E0068\U000E0069b", "ab")]
    [InlineData("a&#xE0068;&#917609;b", "ab")]
    [InlineData("a\u0013 INCLUDEPICTURE \u0015b", "a INCLUDEPICTURE b")]
    [InlineData("a&#19;b&#x15;c", "abc")]
    public void CharactersThatShowNothing_Go_AndThatIsSaid(string text, string expected)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p>" + text + "</p>");

        Assert.Equal("<p>" + expected + "</p>", result.Html);
        Assert.Contains("does not show", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }

    /// <summary>The flag of Scotland is a black flag and the letters gbsct in that alphabet; the others are ordinary signs.</summary>
    [Theory]
    [InlineData("\U0001F3F4\U000E0067\U000E0062\U000E0073\U000E0063\U000E0074\U000E007F up")]
    [InlineData("\U0001F469\u200D\U0001F4BB caf\u00e9 \u05e9\u05dc\u05d5\u05dd \tb")]
    [InlineData("&#8364; &#146; &euro; &nbsp;")]
    public void SignsThatShow_Stay(string text)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p>" + text + "</p>");

        Assert.Equal("<p>" + text + "</p>", result.Html);
        Assert.Empty(result.Adjustments);
    }

    /// <summary>A flag may be written in numbers, or half in numbers.</summary>
    [Theory]
    [InlineData("&#x1F3F4;\U000E0067\U000E0062\U000E0073\U000E0063\U000E0074\U000E007F")]
    [InlineData("\U0001F3F4&#xE0067;&#917602;\U000E0073&#xE0063;\U000E0074&#xE007F;")]
    [InlineData("&#127988;&#xE0067;&#xE0062;&#xE0073;&#xE0063;&#xE0074;&#xE007F;")]
    public void TheFlagOfScotland_StaysThatFlag_HoweverItIsWritten(string flag)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<p>" + flag + "</p>");

        Assert.Equal("<p>" + flag + "</p>", result.Html);
        Assert.Empty(result.Adjustments);
    }

    /// <summary>A declaration that is left out of the style does not count for how the text looks either.</summary>
    [Fact]
    public void AColourThatDidNotFitInTheStyle_SavesNoTextFromTheColourOfItsBackground()
    {
        string html = HtmlFragmentNormalizer.Normalize("<span style=\"color:white;color:" + new string(' ', 1024) + "black\">Fee</span>").Html;

        Assert.Equal("<span style=\"color:white\"><span style=\"color:black\">Fee</span></span>", html);
        Assert.Equal(html, HtmlFragmentNormalizer.Normalize(html).Html);
    }

    /// <summary>With "exactly" Word shows of letters that are taller than the line only what fits in it, and the letters can be made taller anywhere inside.</summary>
    [Theory]
    [InlineData("<p style=\"line-height:6pt; mso-line-height-rule:exactly\"><span style=\"font-size:40pt\">a</span></p>", "<p style=\"line-height:6pt\"><span style=\"font-size:40pt\">a</span></p>")]
    [InlineData("<p style=\"mso-line-height-rule:exactly; line-height:6pt; font-size:40pt\">a</p>", "<p style=\"line-height:6pt; font-size:40pt\">a</p>")]
    public void ALineThatCutsItsLetters_GrowsWithThem(string html, string expected)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(html);

        Assert.Equal(expected, result.Html);
        Assert.Contains("mso-line-height-rule", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }

    /// <summary>Each of these is fine alone, and together they put the text beside the window.</summary>
    [Theory]
    [InlineData("<div style=\"margin-left:-90pt\"><div style=\"margin:0 0 0 -90pt\">a</div></div>", "<div style=\"margin-left:-90pt\"><div>a</div></div>")]
    [InlineData("<div style=\"margin-left:-90pt; text-indent:-50pt\">a</div>", "<div style=\"margin-left:-90pt\">a</div>")]
    [InlineData("<div style=\"padding:0 300pt\"><p style=\"margin-left:200pt\">a</p></div>", "<div style=\"padding:0 300pt\"><p>a</p></div>")]
    public void PlacesThatAddUpToOneOutsideTheWindow_AreSeen(string html, string expected)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize(html);

        Assert.Equal(expected, result.Html);
        Assert.Contains("which hides text", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<p style=\"font-family:Wingdings\">{0}</p>")]
    [InlineData("<p style=\"font:12pt 'Wingdings 2', serif\">{0}</p>")]
    [InlineData("<font face=\"Symbol\">{0}</font>")]
    [InlineData("<p style=\"mso-ascii-font-family:Webdings\"><b>{0}</b></p>")]
    public void WordsInAFontOfSigns_GetOneThatIsRead_AndASignStays(string html)
    {
        HtmlNormalizationResult words = HtmlFragmentNormalizer.Normalize(html.Replace("{0}", "pay now", StringComparison.Ordinal));
        Assert.Contains("<span style=\"font-family:Calibri,sans-serif\">pay now</span>", words.Html, StringComparison.Ordinal);
        Assert.Contains("draws signs for letters", Assert.Single(words.Adjustments), StringComparison.Ordinal);

        HtmlNormalizationResult sign = HtmlFragmentNormalizer.Normalize(html.Replace("{0}", "\u00FC", StringComparison.Ordinal));
        Assert.DoesNotContain("Calibri", sign.Html, StringComparison.Ordinal);
        Assert.Empty(sign.Adjustments);

        // And so do words that have a font of their own again.
        Assert.DoesNotContain("Calibri", HtmlFragmentNormalizer.Normalize(
            html.Replace("{0}", "<span style=\"font-family:Arial\">pay now</span>", StringComparison.Ordinal)).Html, StringComparison.Ordinal);
    }

    [Fact]
    public void ATextThatShowsOnlyUnderTheMouse_Goes()
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<a href=\"https://example.com\" title=\"secret\">a</a>");

        Assert.Equal("<a href=\"https://example.com\">a</a>", result.Html);
        Assert.Contains("attribute title", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(@"\\host\share\file.docx")]
    [InlineData("//host/share")]
    [InlineData(@"\/host/share")]
    [InlineData("&#47;&#92;host/share")]
    public void ALinkToAnotherComputer_LosesItsAddressAndKeepsItsText(string address)
    {
        HtmlNormalizationResult result = HtmlFragmentNormalizer.Normalize("<a href=\"" + address + "\">a</a>");

        Assert.Equal("<a>a</a>", result.Html);
        Assert.Contains("another computer", Assert.Single(result.Adjustments), StringComparison.Ordinal);
    }
}
