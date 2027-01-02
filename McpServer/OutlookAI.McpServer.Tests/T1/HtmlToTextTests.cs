// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The text of an HTML mail, for <c>read</c> where Outlook gives no plain text.</summary>
public sealed class HtmlToTextTests
{
    [Fact]
    public void NullAndEmpty_ReturnEmpty()
    {
        Assert.Equal(string.Empty, HtmlToText.Convert(null));
        Assert.Equal(string.Empty, HtmlToText.Convert(string.Empty));
    }

    [Fact]
    public void StripsTags_KeepsText()
    {
        string text = HtmlToText.Convert("<html><body><b>Hello</b> <i>world</i></body></html>");
        Assert.Equal("Hello world", text);
    }

    [Fact]
    public void RemovesScriptStyleAndComments_Entirely()
    {
        string html = "<style>p{color:red}</style><script>alert('x')</script><!-- hidden -->Visible";
        Assert.Equal("Visible", HtmlToText.Convert(html));
    }

    /// <summary>What only changes how letters look stands in the middle of a word or an address. What begins a new place keeps its words apart.</summary>
    [Theory]
    [InlineData("<p>sales@<b>example</b>.com</p>", "sales@example.com")]
    [InlineData("<p><span style=\"color:red\">Ja</span><span lang=NL>n</span> <i>Modaal</i></p>", "Jan Modaal")]
    [InlineData("<p>T<o:p></o:p>el<st1:City w:st=\"on\">efoon</st1:City> 1</p>", "Telefoon 1")]
    [InlineData("<td>Amount</td><td>5</td>", "Amount 5")]
    [InlineData("a<img src=x>b<hr>c", "a b c")]
    [InlineData("<bold>a</bold><body>b", "a b")]
    public void ATagInsideAWord_PutsNoSpaceInIt(string html, string text) => Assert.Equal(text, HtmlToText.Convert(html));

    /// <summary>A ">" in a quoted value does not end its tag, and a "&lt;" before no name starts none.</summary>
    [Theory]
    [InlineData("<p><a title=\"A > B\" href='x>y'>link</a> there</p>", "link there")]
    [InlineData("<p>1 < 2 and 3 > 2</p>", "1 < 2 and 3 > 2")]
    public void OnlyATag_IsATag(string html, string text) => Assert.Equal(text, HtmlToText.Convert(html));

    [Fact]
    public void BreakAndParagraphTags_BecomeNewlines()
    {
        string text = HtmlToText.Convert("line1<br>line2<p>para</p>done");
        Assert.Contains("line1\nline2", text.Replace("\r", ""), StringComparison.Ordinal);
        Assert.Contains("para\n", text.Replace("\r", "") + "\n", StringComparison.Ordinal);
    }

    [Fact]
    public void ListItems_GetDashes()
    {
        string text = HtmlToText.Convert("<ul><li>alpha</li><li>beta</li></ul>");
        Assert.Contains("- alpha", text, StringComparison.Ordinal);
        Assert.Contains("- beta", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Entities_AreDecoded()
    {
        string text = HtmlToText.Convert("a&nbsp;&amp;&nbsp;b &lt;tag&gt; &quot;q&quot; &#65; &#x42; &euro;100");
        Assert.Equal("a & b <tag> \"q\" A B €100", text);
    }

    [Fact]
    public void UnknownAndMalformedEntities_PassThrough()
    {
        string text = HtmlToText.Convert("AT&T &unknownentity; &#xZZ; end");
        Assert.Contains("AT&T", text, StringComparison.Ordinal);
        Assert.Contains("&unknownentity;", text, StringComparison.Ordinal);
    }

    /// <summary>
    /// Without these names <c>caf&amp;eacute;</c> would stay code in what <c>read</c> gives of an HTML mail, in the first lines
    /// of a signature and in tables. They are the letters that the comparison of a saved draft reads
    /// (<see cref="DraftCharacters"/>).
    /// </summary>
    [Theory]
    [InlineData("caf&eacute;", "caf\u00E9")]
    [InlineData("na&iuml;ve", "na\u00EFve")]
    [InlineData("se&ntilde;or", "se\u00F1or")]
    [InlineData("Stra&szlig;e", "Stra\u00DFe")]
    [InlineData("&Uuml;ber", "\u00DCber")]
    [InlineData("&OElig;uvre", "\u0152uvre")]
    [InlineData("&Scaron;koda", "\u0160koda")]
    [InlineData("&alpha;&Omega;", "\u03B1\u03A9")]
    [InlineData("it&rsquo;s", "it\u2019s")]
    [InlineData("&ldquo;so&rdquo;", "\u201Cso\u201D")]
    [InlineData("&laquo;so&raquo;", "\u00ABso\u00BB")]
    [InlineData("&bull; one", "\u2022 one")]
    [InlineData("a &middot; b", "a \u00B7 b")]
    [InlineData("call &rarr; me", "call \u2192 me")]
    [InlineData("Word&trade; &reg;", "Word\u2122 \u00AE")]
    [InlineData("20 &deg;C &plusmn; 1", "20 \u00B0C \u00B1 1")]
    [InlineData("2 &times; 3 &frac12;", "2 \u00D7 3 \u00BD")]
    [InlineData("&pound;5 &euro;6", "\u00A35 \u20AC6")]
    [InlineData("it&apos;s", "it's")]
    [InlineData("&hearts;", "\u2665")]
    [InlineData("&#128512;", "\U0001F600")]
    public void EveryLetterThatHtmlCanName_IsThatLetter(string html, string letters)
    {
        Assert.Equal(letters, HtmlToText.Convert("<p>" + html + "</p>"));
        Assert.Equal(DraftCharacters.OfHtml(html), DraftCharacters.Of(HtmlToText.Convert(html)));
    }

    [Theory]
    [InlineData("a&nbsp;b")]
    [InlineData("a&#160;b")]
    [InlineData("a&#xA0;b")]
    [InlineData("a\u00A0b")]
    [InlineData("a &nbsp; b")]
    public void ANoBreakSpace_IsAPlainOne(string html)
    {
        Assert.Equal("a b", HtmlToText.Convert(html));
    }

    [Theory]
    [InlineData("&unknown;")]
    [InlineData("&EACUTE;")] // a name counts as it is written: &Eacute; and &eacute; are two letters
    [InlineData("&NBSP;")]
    [InlineData("&Amp;")]
    [InlineData("caf&eacute")] // and with its semicolon
    [InlineData("&;")]
    [InlineData("&#;")]
    [InlineData("&#0;")]
    [InlineData("&#xD800;")] // half an emoji
    public void WhatNamesNoLetter_StaysAsItIsWritten(string html)
    {
        Assert.Equal(html, HtmlToText.Convert(html));
    }

    [Theory]
    [InlineData("&#128;", "\u20AC")]
    [InlineData("it&#146;s &#147;so&#148;", "it\u2019s \u201Cso\u201D")]
    [InlineData("a &#150; b &#151; c&#133;", "a \u2013 b \u2014 c\u2026")]
    [InlineData("&#149; one", "\u2022 one")]
    [InlineData("&#x8A;koda &#X9c;uvre", "\u0160koda \u0153uvre")]
    [InlineData("&#153; &#0159;", "\u2122 \u0178")]
    [InlineData("&#129;&#141;&#143;&#144;&#157;", "\u0081\u008D\u008F\u0090\u009D")] // the five that windows-1252 leaves empty
    [InlineData("&#127;&#161;", "\u007F\u00A1")] // the numbers around them are HTML's own
    public void ANumberOfWindows1252_IsTheLetterABrowserShows(string html, string letters)
    {
        Assert.Equal(letters, HtmlToText.Convert(html));
    }

    [Theory]
    [InlineData("Jan &AMP; Co", "Jan & Co")]
    [InlineData("&LT;Jan&GT;", "<Jan>")]
    [InlineData("&QUOT;Co&QUOT;", "\"Co\"")]
    [InlineData("&COPY; 2026 &REG;", "\u00A9 2026 \u00AE")]
    public void TheSixNamesThatHtmlHasInCapitalsToo_AreRead(string html, string letters)
    {
        Assert.Equal(letters, HtmlToText.Convert(html));
    }

    [Fact]
    public void ATableInADraft_IsTheOneWordShows_AlsoWithLettersWrittenAsNames()
    {
        const string table = "<table><tr><td>Caf&eacute;</td><td>&bull;&nbsp;&euro;&nbsp;5&frac12;</td></tr></table>";

        Assert.Equal(TableContent.Of("Caf\u00E9\r\a\u2022\u00A0\u20AC\u00A05\u00BD\r\a\r\a"), Assert.Single(TableContent.InHtml(table)));
    }

    [Theory]
    [InlineData("&#65;", "A")]
    [InlineData("&#0065;", "A")]
    [InlineData("&#x41;", "A")]
    [InlineData("&#X41;", "A")]
    [InlineData("&#x1F600;", "\U0001F600")]
    [InlineData("&#x0000001F600;", "\U0001F600")]
    [InlineData("&#0000000000000000000000000065;", "A")]
    public void ANumericEntity_OfDigitsAlone_IsDecoded(string entity, string decoded)
    {
        Assert.Equal("x" + decoded + "y", HtmlToText.Convert("x" + entity + "y"));
    }

    [Theory]
    [InlineData("&# 65;")]
    [InlineData("&#65 ;")]
    [InlineData("&#+65;")]
    [InlineData("&#-65;")]
    [InlineData("&#x 41;")]
    [InlineData("&#x41 ;")]
    [InlineData("&#x+41;")]
    [InlineData("&#x-41;")]
    public void ANumericEntity_WithASpaceOrASign_StaysText(string entity)
    {
        // Digits and nothing else: decimal after &#, hexadecimal after &#x. .NET's own number parsing lets spaces and signs
        // through, and "&# 65;" would read as "A".
        Assert.Contains(entity, HtmlToText.Convert("x" + entity + "y"), StringComparison.Ordinal);
    }

    [Fact]
    public void BlankLineRuns_CollapseToOneBlankLine()
    {
        string text = HtmlToText.Convert("a<br><br><br><br>b");
        Assert.DoesNotContain("\n\n\n", text.Replace("\r", ""), StringComparison.Ordinal);
    }

    [Fact]
    public void RealisticNewsletterFragment_YieldsReadableText()
    {
        string html = "<html><head><title>x</title><style>a{b:c}</style></head><body>"
            + "<div><h1>Invoice 42</h1><table><tr><td>Amount:</td><td>&euro;12,50</td></tr></table>"
            + "<p>Thanks &amp; regards,<br>The Team</p></div></body></html>";
        string text = HtmlToText.Convert(html);
        Assert.Contains("Invoice 42", text, StringComparison.Ordinal);
        Assert.Contains("€12,50", text, StringComparison.Ordinal);
        Assert.Contains("Thanks & regards,", text, StringComparison.Ordinal);
        Assert.DoesNotContain("<", text, StringComparison.Ordinal);
        Assert.DoesNotContain("a{b:c}", text, StringComparison.Ordinal);
    }
}
