// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The Markdown the pane's AI reads a draft in and writes its answer in (<see cref="DraftMarkdown"/>).</summary>
public sealed class DraftMarkdownTests
{
    /// <summary>A line as <c>b{bold} i{italic} bi{both} l{text|address}</c>, a list item with its level and mark first.</summary>
    private static string Shown(DraftLine line) =>
        (line.List == DraftListKind.None ? string.Empty : new string('>', line.Level) + (line.List == DraftListKind.Bulleted ? "o " : line.Number + ") "))
        + string.Concat(line.Runs.Select(r =>
        {
            string mark = (r.Bold ? "b" : string.Empty) + (r.Italic ? "i" : string.Empty) + (r.Link != null ? "l" : string.Empty);
            return mark.Length == 0 ? r.Text : mark + "{" + r.Text + (r.Link != null ? "|" + r.Link : string.Empty) + "}";
        }));

    private static string Read(string text) => string.Join("\n", DraftMarkdown.Read(text).Select(Shown));

    [Theory]
    [InlineData("Nothing here", "Nothing here")]
    [InlineData("", "")]
    [InlineData("**Bold** and *italic* and _italic_ too", "b{Bold} and i{italic} and i{italic} too")]
    [InlineData("__Bold__ and ***both***", "b{Bold} and bi{both}")]
    [InlineData("**bold *and both* in one**", "b{bold }bi{and both}b{ in one}")]
    [InlineData("(**bold**), *word*.", "(b{bold}), i{word}.")]
    [InlineData("**bold", "**bold")]
    [InlineData("** not bold **", "** not bold **")]
    [InlineData("5*3*2 = 30 and 2 * 3 * 4", "5*3*2 = 30 and 2 * 3 * 4")]
    [InlineData("the file my_long_name.txt", "the file my_long_name.txt")]
    [InlineData("\\*not\\* italic \\[x\\]", "*not* italic [x]")]
    [InlineData("D:\\temp\\new and \\\\server\\share", "D:\\temp\\new and \\\\server\\share")]
    [InlineData("**In C:\\_temp\\a_b** and \"\\\\nas\\_x_\"", "b{In C:\\_temp\\a_b} and \"\\\\nas\\_x_\"")]
    [InlineData("one\\\\two", "one\\two")]
    [InlineData("From 1234****5678 to 4321****8765", "From 1234****5678 to 4321****8765")]
    [InlineData("From 1234**5678** to **4321**8765", "From 1234**5678** to **4321**8765")]
    [InlineData("**Note:**text", "b{Note:}text")]
    [InlineData("Delete C:\\temp\\*.txt and C:\\temp\\*.log today", "Delete C:\\temp\\*.txt and C:\\temp\\*.log today")]
    [InlineData("Copy C:\\temp\\*.txt to \\\\srv\\new (*) today", "Copy C:\\temp\\*.txt to \\\\srv\\new (*) today")]
    [InlineData("**In C:\\temp\\*.txt**", "b{In C:\\temp\\*.txt}")]
    public void Emphasis_IsRead_AndAPersonsOwnMarksStayText(string text, string expected) => Assert.Equal(expected, Read(text));

    [Theory]
    [InlineData("See [the offer](https://example.com/a?b=1&c=2).", "See l{the offer|https://example.com/a?b=1&c=2}.")]
    [InlineData("[**bold** link](https://example.com)", "bl{bold|https://example.com}l{ link|https://example.com}")]
    [InlineData("At https://example.com/x_y_z, or www.example.com.", "At l{https://example.com/x_y_z|https://example.com/x_y_z}, or l{www.example.com|http://www.example.com}.")]
    [InlineData("**https://example.com**", "bl{https://example.com|https://example.com}")]
    [InlineData("Mail anna.b@example.com!", "Mail l{anna.b@example.com|mailto:anna.b@example.com}!")]
    [InlineData("(see https://example.com/Mercury_(planet)).", "(see l{https://example.com/Mercury_(planet)|https://example.com/Mercury_%28planet%29}).")]
    [InlineData("Ask j.o'brien@example.com or 'anna@example.com'", "Ask j.o'brien@example.com or 'l{anna@example.com|mailto:anna@example.com}'")]
    [InlineData("See [Mercury](https://example.com/Mercury_(planet)), and ([x](https://example.com/y)).",
        "See l{Mercury|https://example.com/Mercury_%28planet%29}, and (l{x|https://example.com/y}).")]
    [InlineData("**see [the offer](https://example.com) now**", "b{see }bl{the offer|https://example.com}b{ now}")]
    [InlineData("[C:\\new\\](https://example.com)", "l{C:\\new\\|https://example.com}")]
    [InlineData("[note] (see below)", "[note] (see below)")]
    [InlineData("[run](javascript:alert(1)) [open](file:///d:/x)", "[run](javascript:alert(1)) [open](file:///d:/x)")]
    [InlineData("[[picture:1]]", "[[picture:1]]")]
    public void ALink_IsRead_ToTheWebOrAMailAddressOnly(string text, string expected) => Assert.Equal(expected, Read(text));

    [Theory]
    [InlineData("Shop:\n- milk\n- **eggs**\nThanks", "Shop:\no milk\no b{eggs}\nThanks")]
    [InlineData("- a\n  - b\n    - c\n- d", "o a\n>o b\n>>o c\no d")]
    [InlineData("1. a\n   - b\n   - c\n2. d", "1) a\n>o b\n>o c\n2) d")]
    [InlineData("1) a\n2) b", "1) a\n2) b")]
    [InlineData("- a\n\n- b", "o a\n\no b")]
    [InlineData("* a\n* b", "o a\no b")]
    [InlineData("\u2022 a\n\u2022 b", "o a\no b")]
    [InlineData("- Anna", "- Anna")]
    [InlineData("2. We start late\n4. We stop early", "2. We start late\n4. We stop early")]
    [InlineData("3. x\n4. y", "3. x\n4. y")]
    [InlineData("1. only one", "1. only one")]
    [InlineData("-5 degrees\n-6 degrees", "-5 degrees\n-6 degrees")]
    [InlineData("2027. A year\n2028. Another", "2027. A year\n2028. Another")]
    [InlineData("\u0661. a\n\u0662. b", "\u0661. a\n\u0662. b")]
    public void AList_IsRead_WhenItIsOne(string text, string expected) => Assert.Equal(expected, Read(text));

    [Theory]
    [InlineData("b", "**x**")]
    [InlineData("i", "*x*")]
    [InlineData("bi", "***x***")]
    [InlineData("l", "[x](https://example.com)")]
    [InlineData("bl", "[**x**](https://example.com)")]
    public void ARun_IsWritten(string format, string expected)
    {
        DraftRun run = new("x", format.Contains('b'), format.Contains('i'), format.Contains('l') ? "https://example.com" : null);

        Assert.Equal("a " + expected + " b", DraftMarkdown.Write(new DraftLine(new[] { Plain("a "), run, Plain(" b") })));
    }

    [Fact]
    public void WhatAPersonTyped_ReadsBackAsItself()
    {
        foreach (string typed in new[]
        {
            "Plain", "**not bold**", "*x*", "a_b_c", "_x_", "[x](https://example.com)", "D:\\new\\x.txt", "- Anna", "1. one", "5*3", "* * *",
            "- a * b", "\\", "\\\\server\\[x]", "[[picture:1]]", "2) b", "+ x", "\u2022 y", "a\\-b", "*NB* C:\\a_b\\", "x\\\\y *z*", "-",
            "Delete C:\\temp\\*.txt and C:\\temp\\*.log today", "Copy C:\\temp\\*.txt to \\\\srv\\new (*) today", "*.txt in C:\\a_b\\", "\u0661. one",
        })
        {
            string written = DraftMarkdown.Write(new DraftLine(new[] { Plain(typed) }));

            DraftLine read = Assert.Single(DraftMarkdown.Read(written));
            Assert.True(read.List == DraftListKind.None && read.Runs.All(r => !r.Bold && !r.Italic), typed + " was written as " + written);
            Assert.Equal(typed, read.Text);
        }
    }

    [Fact]
    public void EveryMixOfFormats_ReadsBackAsItself()
    {
        string?[] links = { null, "https://example.com/(a)", "mailto:a@example.com" };
        string[] words = { "one ", " two ", "f(o)ur ", "f*ve " };
        List<DraftRun> formats = (from word in words
                                  from link in links
                                  from bold in new[] { false, true }
                                  from italic in new[] { false, true }
                                  select new DraftRun(word, bold, italic, link)).ToList();
        foreach ((DraftRun first, DraftRun second, DraftRun third) in
            from a in formats from b in formats from c in formats.Where((_, i) => i % 5 == 0) select (a, b, c))
        {
            DraftLine line = new(new[] { first, second, third });

            string written = DraftMarkdown.Write(line);

            Assert.Equal(Shown(line), Shown(Assert.Single(DraftMarkdown.Read(written))));
        }
    }

    [Fact]
    public void TwoLinksToOneAddress_WithASpaceBetweenThem_StayTwo()
    {
        const string Page = "https://example.com";
        DraftLine line = new(new[] { new DraftRun("Offer", false, false, Page), Plain(" "), new DraftRun("and terms", false, false, Page) });

        Assert.Equal("[Offer](https://example.com) [and terms](https://example.com)", DraftMarkdown.Write(line));
        Assert.Equal(Shown(line), Shown(Assert.Single(DraftMarkdown.Read(DraftMarkdown.Write(line)))));
        Assert.Equal("l{Offer|https://example.com} l{and terms|https://example.com}", Shown(line));
    }

    /// <summary>Closed before a link and opened again behind it, two marks would stand where neither can close or open.</summary>
    [Fact]
    public void AFormatThatGoesOnThroughALinkOrAnAddress_StaysOpenAcrossIt()
    {
        const string Page = "https://example.com";
        DraftRun Bold(string text, string? link = null) => new(text, true, false, link);
        DraftRun Italic(string text, string? link = null) => new(text, false, true, link);

        Assert.Equal(
            "**see [the offer](https://example.com) now**", DraftMarkdown.Write(new DraftLine(new[] { Bold("see "), Bold("the offer", Page), Bold(" now") })));
        Assert.Equal(
            "*At https://example.com and anna@example.com*",
            DraftMarkdown.Write(new DraftLine(new[] { Italic("At "), Italic(Page, Page), Italic(" and "), Italic("anna@example.com", "mailto:anna@example.com") })));
        Assert.Equal("**Note:**text", DraftMarkdown.Write(new DraftLine(new[] { Bold("Note:"), Plain("text") })));
    }

    [Fact]
    public void AFormatMarkdownCannotSay_IsLeftOut_AndTheLineKnowsIt()
    {
        DraftLine line = new(new[] { Plain("half"), new DraftRun("way", false, true, null), Plain(" and "), new DraftRun("all", true, false, null) });

        DraftLine shown = DraftMarkdown.Showable(line);

        Assert.Equal("halfway and b{all}", Shown(shown));
        Assert.Equal("halfway and **all**", DraftMarkdown.Write(line));
        Assert.Equal((false, true), (shown.HidesBold, shown.HidesItalic));
        Assert.Equal((false, false), (line.HidesBold, line.HidesItalic));
    }

    /// <summary>
    /// The AI is shown *NB* with backslashes and often answers without them; and an address nobody made a link of is text
    /// until the answer brings one that was not there.
    /// </summary>
    [Theory]
    [InlineData("*NB* the date", "*NB* the new date", "*NB* the new date")]
    [InlineData("*NB* the date", "\\*NB\\* the new date", "*NB* the new date")]
    [InlineData("*NB* the date", "*NB* the *new* date", "*NB* the i{new} date")]
    [InlineData("See *this one* now", "See *this one* *then*", "See *this one* i{then}")]
    [InlineData("Mail anna@example.com on Monday", "Mail anna@example.com on Friday", "Mail anna@example.com on Friday")]
    [InlineData("Mail anna@example.com", "Mail anna@example.com or bob@example.com", "Mail anna@example.com or l{bob@example.com|mailto:bob@example.com}")]
    [InlineData("Mail anna@example.com", "Mail [Anna](mailto:anna@example.com)", "Mail l{Anna|mailto:anna@example.com}")]
    [InlineData("See www.example.com/a_b_c now", "See www.example.com/a_b_c *now*", "See www.example.com/a_b_c i{now}")]
    public void WhatStoodAsTextInTheDraft_IsTextInTheAnswer(string typed, string answer, string expected)
    {
        DraftLine[] draft = { new(new[] { Plain(typed) }) };

        Assert.Equal(expected, Shown(Assert.Single(DraftMarkdown.Read(answer, draft))));
    }

    /// <summary>Not where the draft has the same in italics as well, or the same address as a link: which one is meant cannot be told.</summary>
    [Fact]
    public void WhatStoodInTheDraftBothWays_IsReadAsMarkdown()
    {
        const string Address = "www.example.com";
        DraftLine[] draft =
        {
            new(new[] { Plain("*NB* " + Address) }),
            new(new[] { new DraftRun("NB", false, true, null), Plain(" "), new DraftRun(Address, false, false, "http://" + Address) }),
        };

        Assert.Equal("i{NB} l{www.example.com|http://www.example.com} too", Shown(Assert.Single(DraftMarkdown.Read("*NB* www.example.com too", draft))));
    }

    /// <summary>
    /// Reading and writing run on Outlook's own thread, so a long line may not take long. Looking for every mark and address in
    /// all of the rest of the line takes this one 43 seconds; looking only at its own place takes half a second.
    /// </summary>
    [Fact]
    public void ALongLine_IsReadAndWrittenAtOnce()
    {
        DraftLine line = new(new[] { Plain(string.Concat(Enumerable.Repeat("a_", 10_000)) + "x") });
        System.Diagnostics.Stopwatch time = System.Diagnostics.Stopwatch.StartNew();

        string written = DraftMarkdown.Write(DraftMarkdown.Showable(line));

        Assert.Equal(line.Text, Assert.Single(DraftMarkdown.Read(written, new[] { line })).Text);
        Assert.InRange(time.Elapsed, TimeSpan.Zero, TimeSpan.FromSeconds(15));
    }

    [Fact]
    public void AnAddressBehindItsOwnText_IsWrittenAsTheAddress()
    {
        DraftLine line = new(new[] { Plain("At "), new DraftRun("https://example.com", false, false, "https://example.com") });

        Assert.Equal("At https://example.com", DraftMarkdown.Write(line));
    }

    /// <summary>In a line that needs backslashes the address has none: the AI would repeat them, and the link would go nowhere.</summary>
    [Fact]
    public void AnAddress_IsNeverWrittenWithABackslash()
    {
        DraftLine line = new(new[] { Plain("*NB* "), new DraftRun("https://example.com/a_b", false, false, "https://example.com/a_b") });

        Assert.Equal("\\*NB\\* https://example.com/a_b", DraftMarkdown.Write(line));
    }

    [Theory]
    [InlineData("- Anna", "\\- Anna")]
    [InlineData("15. August suits me", "15\\. August suits me")]
    [InlineData("2) yes", "2\\) yes")]
    [InlineData("-", "\\-")]
    [InlineData("-5 degrees", "-5 degrees")]
    public void ALineThatOnlyLooksLikeAnItem_SaysSo(string typed, string expected)
    {
        DraftLine line = new(new[] { Plain(typed) });

        Assert.Equal(expected, DraftMarkdown.Write(line));
        Assert.Equal("Hello\n" + expected, DraftMarkdown.Write(new[] { new DraftLine(new[] { Plain("Hello") }), line }));
        Assert.Equal(typed, Read(expected));
    }

    /// <summary>Where a person made lists of dashes, the AI sees them as typed, and what it adds is typed as well.</summary>
    [Fact]
    public void ADraftWithTypedLists_IsShownAsTyped()
    {
        DraftLine[] draft = { new(new[] { Plain("- milk") }), new(new[] { Plain("- eggs") }) };

        Assert.Equal("- milk\n- eggs", DraftMarkdown.Write(draft));
        Assert.All(DraftMarkdown.Read("- milk\n- rye\n- eggs", draft), l => Assert.Equal(DraftListKind.None, l.List));
    }

    [Fact]
    public void AListItem_IsWrittenWithItsMarkAndLevel()
    {
        Assert.Equal("- x", DraftMarkdown.Write(new DraftLine(new[] { Plain("x") }, DraftListKind.Bulleted)));
        Assert.Equal("        - x", DraftMarkdown.Write(new DraftLine(new[] { Plain("x") }, DraftListKind.Bulleted, level: 2)));
        Assert.Equal("    3. **x**", DraftMarkdown.Write(new DraftLine(new[] { new DraftRun("x", true, false, null) }, DraftListKind.Numbered, 1, 3)));
    }

    private static DraftRun Plain(string text) => new(text, false, false, null);
}
