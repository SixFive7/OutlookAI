// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What becomes of a draft's format when the pane's AI edits it (<see cref="DraftRewrite"/>, <see cref="DraftRegion"/>, on a
/// <see cref="FakeWordDocument"/>): the AI reads bold, italics, links and lists, its answer brings them in as Word's own, and
/// what it did not change is not written.
/// </summary>
public sealed class DraftRewriteTests
{
    private const string Listed = "{B Dear} all,|{o1}one|{o2}{I two} more|{o1}three|Then {L https://example.com/x our page}.|{n1}first|{n1}second|Bye|";

    private const string ListedAsRead =
        "**Dear** all,\n- one\n    - *two* more\n- three\nThen [our page](https://example.com/x).\n1. first\n2. second\nBye";

    private static string After(string draft, string answer, string? signature = "Name|", string? quote = null)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, signature, quote);
        string before = document.Everything;

        (bool inserted, string? error) = Write(document, answer);

        Assert.True(inserted, error);
        string after = document.Formatted;
        Assert.True(document.Undo(1));
        Assert.Equal(before, document.Everything);
        return after;
    }

    private static (bool Inserted, string? Error) Write(FakeWordDocument document, string answer) => ComposeDocument.WriteDraftText(
        document, answer, DraftTextLayout.Paragraphs);

    [Fact]
    public void TheAI_ReadsTheFormatOfADraft()
    {
        Assert.Equal(ListedAsRead, ComposeDocument.ReadDraftText(FakeWordDocument.Draft(Listed, "Name|")));
        Assert.Equal(
            "Look: **a [[picture:1]] b**\n[[table:2 holding: c]]\n- d",
            ComposeDocument.ReadDraftText(FakeWordDocument.Draft("|Look: {B a }{P}{B  b}|{T c}{o1}d||", "Name|")));
        Assert.Equal("Up\n[[table:1 holding: a]]", ComposeDocument.ReadDraftText(FakeWordDocument.Draft("|Up|{T a}|", "Name|")));
        Assert.Equal(string.Empty, ComposeDocument.ReadDraftText(FakeWordDocument.Draft("\u00A0| |", "Name|")));
    }

    /// <summary>
    /// No reading depends on what Word answers for a list and other paragraphs together, and a list is read by its own level
    /// or by its type, whichever of the two says what it is.
    /// </summary>
    [Theory]
    [InlineData(0, false)]
    [InlineData(2, true)]
    [InlineData(5, false)]
    [InlineData(5, true)]
    public void TheListsOfADraft_AreRead_WhateverWordSaysOfAllItsParagraphsTogether(int listType, bool sayTheirKind)
    {
        FakeWordDocument document = FakeWordDocument.Draft(Listed, "Name|");
        document.MixedListType = listType;
        document.ListsSayTheirKind = sayTheirKind;

        Assert.Equal(ListedAsRead, ComposeDocument.ReadDraftText(document));
    }

    [Theory]
    [InlineData("Dear all,|{B Rent}: 100|Bye|", "Dear all,\n**Rent**: 200\nBye", "Dear all,\n<b>Rent</b>: 200\nBye\nName\n\n")]
    [InlineData("Dear all,|Bye|", "Dear **all**,\n*Thanks*\nBye", "Dear <b>all</b>,\n<i>Thanks</i>\nBye\nName\n\n")]
    [InlineData("{B Dear all}|Bye|", "Dear all\nBye", "Dear all\nBye\nName\n\n")]
    [InlineData("We need|Bye|", "We need\n- milk\n- eggs\n    - six\nBye", "We need\no1 milk\no1 eggs\no2 six\nBye\nName\n\n")]
    [InlineData("{o1}milk|{o1}eggs|Bye|", "- milk\n- **two** eggs\n- salt\nBye", "o1 milk\no1 <b>two</b> eggs\no1 salt\nBye\nName\n\n")]
    [InlineData("{o1}milk|{o1}eggs|{o1}salt|Bye|", "- milk\n- salt\nBye", "o1 milk\no1 salt\nBye\nName\n\n")]
    [InlineData("{o1}milk|{o1}eggs|Bye|", "Milk and eggs.\nBye", "Milk and eggs.\nBye\nName\n\n")]
    [InlineData("{o1}milk|{o1}eggs|", "1. milk\n2. eggs", "n1 milk\nn1 eggs\nName\n\n")]
    [InlineData("{n1}a|{n1}c|Bye|", "1. a\n2. b\n3. c\nBye", "n1 a\nn1 b\nn1 c\nBye\nName\n\n")]
    [InlineData("{n1}a|{n1}b|{n1}c|Bye|", "- a\n1. b\n2. c\nBye", "o1 a\nn1 b\nn1 c\nBye\nName\n\n")]
    [InlineData("{n1}a|{n1}b|{n1}c|Bye|", "a\n\n1. b\n2. c\nBye", "a\n\nn1 b\nn1 c\nBye\nName\n\n")]
    [InlineData("{o1}a|{o2}b|{o1}c|Bye|", "- a\n    1. b\n- c\nBye", "o1 a\nn2 b\no1 c\nBye\nName\n\n")]
    [InlineData("{o1}only one|Bye|", "- only this one\nBye", "o1 only this one\nBye\nName\n\n")]
    [InlineData("- typed|- too|", "- typed\n- by hand\n- too", "- typed\n- by hand\n- too\nName\n\n")]
    [InlineData("Milk, eggs|- Anna|", "- milk\n- eggs\n\\- Anna", "o1 milk\no1 eggs\n- Anna\nName\n\n")]
    [InlineData("{o1}Budget|{o1}Planning|15. August suits me.|", "- Budget\n- Planning\n15. August suits me well.", "o1 Budget\no1 Planning\n15. August suits me well.\nName\n\n")]
    [InlineData("{o1}Budget|1. First|so|2. Second|", "- Budget\n1. First then\nso\n2. Second then", "o1 Budget\n1. First then\nso\n2. Second then\nName\n\n")]
    [InlineData("{o1}Budget|Bye|- Anna|", "- Budget\nBye\n- Anna B.", "o1 Budget\nBye\n- Anna B.\nName\n\n")]
    [InlineData("{o1}Budget|Bye|", "- Budget\n15. August suits me.\nBye", "o1 Budget\n15. August suits me.\nBye\nName\n\n")]
    [InlineData("{n1}a|{n1}b|Bye|", "1. a\n2. b\n3. c\nBye", "n1 a\nn1 b\nn1 c\nBye\nName\n\n")]
    [InlineData("{o1}{P} b|", "[[picture:1]] b", "/ b\nName\n\n")]
    [InlineData("See {L https://example.com/x our page}.|", "Please see [our page](https://example.com/x).", "Please see [our page|https://example.com/x].\nName\n\n")]
    [InlineData("See {L https://example.com/x our page}.|", "See [the page](https://example.com/x).", "See [the page|https://example.com/x].\nName\n\n")]
    [InlineData("See {L https://example.com/x our page}.|", "See our page.", "See our page.\nName\n\n")]
    [InlineData("See our page.|", "See **[our page](https://example.com/x)**.", "See [<b>our page|https://example.com/x]</b>.\nName\n\n")]
    [InlineData("A {P} b|", "**A** [[picture:1]] c", "<b>A</b> / c\nName\n\n")]
    [InlineData("{o1}{P} b|{o1}c|", "- [[picture:1]] b\n- d", "o1 / b\no1 d\nName\n\n")]
    [InlineData("100\u00A0euro, {B now}|\u00A0|Bye|", "100 euro, **soon**\n\nBye", "100\u00A0euro, <b>soon</b>\n\u00A0\nBye\nName\n\n")]
    [InlineData("5*3 = 15|", "5*3 = 15, and *that* is it", "5*3 = 15, and <i>that</i> is it\nName\n\n")]
    [InlineData("*NB* the {B date}|", "*NB* the **date** changed", "*NB* the <b>date</b> changed\nName\n\n")]
    [InlineData("Mail anna@example.com on Monday|", "Mail anna@example.com on Friday", "Mail anna@example.com on Friday\nName\n\n")]
    [InlineData("Mail anna@example.com on Monday|", "Mail anna@example.com or bob@example.com on Monday",
        "Mail anna@example.com or [bob@example.com|mailto:bob@example.com] on Monday\nName\n\n")]
    [InlineData("half{I way home now}|and {B more}|", "halfway home **soon**\nand **more**", "half<i>way home <b>soon</b></i>\nand <b>more</b>\nName\n\n")]
    public void WhatTheAnswerSays_BecomesOutlooksOwnFormat(string draft, string answer, string expected) =>
        Assert.Equal(expected, After(draft, answer));

    /// <summary>
    /// A drawing, a picture or a text box beside the text stays at its anchor, which is a position that shows nothing: the AI
    /// reads it as a marker, and one its answer leaves out needs no line of its own.
    /// </summary>
    [Theory]
    [InlineData("{F}Dear all,|Bye|", "[[drawing:1 80x40]]Dear all,\nBye", "[[drawing:1]]Dear Anna,\nBye", "~Dear Anna,\nBye\nName\n\n")]
    [InlineData("One|Two {F}words|", "One\nTwo [[drawing:1 80x40]]words", "One\nTwo more [[drawing:1 80x40]]words", "One\nTwo more ~words\nName\n\n")]
    [InlineData("One|Two {F}words|", "One\nTwo [[drawing:1 80x40]]words", "All new\nBye", "All new\nBye~\nName\n\n")]
    [InlineData("{F}One|{F}Two|{P}|", "[[drawing:1 80x40]]One\n[[drawing:2 80x40]]Two\n[[picture:3]]", "New\n[[picture:3]]", "New~~\n/\nName\n\n")]
    [InlineData("One|{T a;b}{F}Two|{P}|", "One\n[[table:1 holding: a | b]]\n[[drawing:2 80x40]]Two\n[[picture:3]]", "One\n[[table:1]]\n[[picture:3]]", "One\na;b;;~/\nName\n\n")]
    [InlineData("One|{T a;b}{F}Two|", "One\n[[table:1 holding: a | b]]\n[[drawing:2 80x40]]Two", "One\n[[table:1]]\n[[drawing:2]]Three", "One\na;b;;~Three\nName\n\n")]
    public void ADrawingBesideTheText_StaysWhereItIsAnchored(string draft, string read, string answer, string expected)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, "Name|");
        Assert.Equal(read, ComposeDocument.ReadDraftText(document));
        string before = document.Everything;
        document.CountFrom();
        Assert.Equal((true, null), Write(document, read));
        Assert.Equal((before, 0), (document.Everything, document.Changes));

        Assert.Equal(expected, After(draft, answer));
    }

    [Fact]
    public void ADrawingBesideTheText_GoesWhenItIsNamed_AndWithTheWholeDraft()
    {
        FakeWordDocument document = FakeWordDocument.Draft("One|{F}Two|", "Name|");
        DraftAnswer answer = DraftAnswer.Read("[[remove drawing:1]]\nOne\nTwo", ComposeDocument.ReadDraftText(document), request: null);

        Assert.True(ComposeDocument.WriteDraftText(
            document, answer.Text, DraftTextLayout.Paragraphs, answer.Options, out DraftWriteReport report).Inserted);

        Assert.Equal("One\nTwo\nName\n\n", document.Formatted);
        Assert.Equal(new[] { "[[drawing:1 80x40]]" }, report.Removed);
        Assert.True(document.Undo(1));
        Assert.True(ComposeDocument.WriteDraftText(
            document, "New", DraftTextLayout.Paragraphs, DraftWriteOptions.StartOver(Array.Empty<string>(), Array.Empty<string>()), out report).Inserted);
        Assert.Equal("New\nName\n\n", document.Formatted);
        Assert.Equal(new[] { "[[drawing:1 80x40]]" }, report.Removed);
    }

    /// <summary>
    /// A link over two paragraphs, one without a word and one with another field in it are no words of a line: the AI reads each
    /// as a marker, and it stays as it is. The rest of the draft keeps its format all the same.
    /// </summary>
    [Theory]
    [InlineData("{B Dear} all,|See {L https://example.com/x our|page}.|{o1}milk|", "**Dear** all,\nSee [[link:1 holding: our page]].\n- milk",
        "**Dear** all,\nPlease see [[link:1]].\n- milk\n- eggs", "<b>Dear</b> all,\nPlease see [our\npage|https://example.com/x].\no1 milk\no1 eggs\nName\n\n")]
    [InlineData("{B Dear} all{L https://example.com/x },|Bye|", "**Dear** all[[link:1]],\nBye", "**Dear** Anna[[link:1]],\nBye", "<b>Dear</b> Anna[|https://example.com/x],\nBye\nName\n\n")]
    [InlineData("{P}|{L https://example.com/x our|page}|{L https://example.com/y this} {I one}|", "[[picture:1]]\n[[link:2 holding: our page]]\n[this](https://example.com/y) *one*",
        "[[picture:1]]\nTwo\n[this](https://example.com/y) *one*", "/\nTwo\n[this|https://example.com/y] <i>one</i>\n[our\npage|https://example.com/x]\nName\n\n")]
    public void ALinkThatIsNoPartOfALine_StaysAsItIs_AndTheRestKeepsItsFormat(string draft, string read, string answer, string expected)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, "Name|");
        Assert.Equal(read, ComposeDocument.ReadDraftText(document));
        string before = document.Everything;
        document.CountFrom();
        Assert.Equal((true, null), Write(document, read));
        Assert.Equal((before, 0), (document.Everything, document.Changes));

        Assert.Equal(expected, After(draft, answer));
    }

    /// <summary>One goes when it is named, and stays when a person selected the line it is in.</summary>
    [Fact]
    public void ALinkThatIsNoPartOfALine_GoesWhenItIsNamed()
    {
        FakeWordDocument document = FakeWordDocument.Draft("{B One}|See {L https://example.com/x our|page} now|", "Name|");
        DraftAnswer answer = DraftAnswer.Read("[[remove link:1]]\n**One**\nSee it now", ComposeDocument.ReadDraftText(document), request: null);

        Assert.True(ComposeDocument.WriteDraftText(
            document, answer.Text, DraftTextLayout.Paragraphs, answer.Options, out DraftWriteReport report).Inserted);

        Assert.Equal("<b>One</b>\nSee it now\nName\n\n", document.Formatted);
        Assert.Equal(new[] { "[[link:1 holding: our page]]" }, report.Removed);
        Assert.Contains("took 1 link out of your draft", answer.Done(report), StringComparison.Ordinal);
        Assert.True(document.Undo(1));

        document.Select(4, ComposeDocument.FindDraftEnd(document));
        using DraftSelection selection = DraftSelection.Take(document, out _)!;
        Assert.Equal("See [[link:1 holding: our page]] now", selection.Text);
        Assert.True(selection.Replace(document, "Look at [[link:1]]", DraftWriteOptions.KeepEverything, out _).Written);
        Assert.Equal("<b>One</b>\nLook at [our\npage|https://example.com/x]\nName\n\n", document.Formatted);
    }

    /// <summary>The mail tools put a whole new body in a draft, its links with it: an old link is a part of the text that goes.</summary>
    [Fact]
    public void AWholeNewBody_TakesTheOldLinksWithIt()
    {
        FakeWordDocument document = FakeWordDocument.Draft("See {L https://example.com/x our|page} {P}|", "Name|");

        Assert.True(ComposeDocument.WriteDraftText(
            document, "New", DraftTextLayout.LineBreaks, DraftWriteOptions.KeepEverything, out DraftWriteReport report).Inserted);

        Assert.Equal(new[] { "[[picture:1]]" }, report.Kept);
        Assert.DoesNotContain("example.com", document.Formatted, StringComparison.Ordinal);
    }

    /// <summary>A line that goes or comes leaves its neighbours their paragraph, and a field stays when none of its words changed.</summary>
    [Theory]
    [InlineData("Dear all,|{c}CONFIDENTIAL|", "Dear all,", "Dear all,\nName\n\n")]
    [InlineData("Dear all,|{c}CONFIDENTIAL|{c}Bye|", "Dear all,\nBye", "Dear all,\nc Bye\nName\n\n")]
    [InlineData("Dear all,|{c}CONFIDENTIAL|", "Dear all,\nSee below.\nCONFIDENTIAL", "Dear all,\nSee below.\nc CONFIDENTIAL\nName\n\n")]
    [InlineData("{c}one two three|four five six|", "one two 3\nfour 5 six", "c one two 3\nfour 5 six\nName\n\n")]
    [InlineData("one two three|{c}four five six|", "four 5 six", "c four 5 six\nName\n\n")]
    [InlineData("See {L file:///S:/plan.docx the plan} of Monday|", "See the plan of Friday", "See [the plan|file:///S:/plan.docx] of Friday\nName\n\n")]
    [InlineData("See {L file:///S:/plan.docx the old plan now} of Monday|", "See the new plan then of Friday", "See the new plan then of Friday\nName\n\n")]
    [InlineData("See {L https://example.com/x our page }now|", "See [the page](https://example.com/x) now", "See [the page|https://example.com/x] now\nName\n\n")]
    [InlineData("{o1}Milk\vsemi-skimmed|Thanks|", "- Milk\nThanks", "o1 Milk\nThanks\nName\n\n")]
    [InlineData("{o1}Milk\vsemi-skimmed|Thanks|", "- Milk\nor soy\nsemi-skimmed\nThanks", "o1 Milk\vor soy\vsemi-skimmed\nThanks\nName\n\n")]
    [InlineData("\U0001F389 yes|", "\U0001F38A\U0001F389 yes", "\U0001F38A\U0001F389 yes\nName\n\n")]
    [InlineData("{o1}one\vtwo|three|four|", "- one\nfour", "o1 one\nfour\nName\n\n")]
    [InlineData("{o1}one\vtwo|three|", "- one", "o1 one\nName\n\n")]
    [InlineData("{c}Title\vsubtitle||Text|", "Title\nText", "c Title\nText\nName\n\n")]
    [InlineData("{o1}a\vb\vc|", "- a\n- b\nc", "o1 a\no1 b\vc\nName\n\n")]
    [InlineData("{o1}milk\vSee below|Text|", "See below\nText", "See below\nText\nName\n\n")]
    [InlineData("Dear all,|{c}Beta||Gamma|Bye|", "Dear all,\n\nBeta\nGamma\nBye", "Dear all,\n\nc Beta\nGamma\nBye\nName\n\n")]
    public void WhatTheAnswerLeft_KeepsItsParagraphAndItsFields(string draft, string answer, string expected) =>
        Assert.Equal(expected, After(draft, answer));

    /// <summary>
    /// An item the answer emptied beside a table or a picture goes with its bullet, and an empty line above a table stays. A new
    /// empty line goes above the table too, also when nothing else there changed, and not into the table's first cell.
    /// </summary>
    [Theory]
    [InlineData("Dear all,|{T a;b}Bye|", "Dear all,\n\n[[table:1]]\nBye", "Dear all,\n\na;b;;Bye\nName\n\n")]
    [InlineData("Dear all,|{T a;b}Bye|", "Dear all,\n\n\n[[table:1]]\nBye now", "Dear all,\n\n\na;b;;Bye now\nName\n\n")]
    [InlineData("Dear all,||{T a;b}Bye|", "Dear all,\n[[table:1]]\nBye", "Dear all,\na;b;;Bye\nName\n\n")]
    [InlineData("Dear all,|{T a}|{T b}Bye|", "Dear all,\n[[table:1]]\n\n\n[[table:2]]\nBye", "Dear all,\na;;\n\nb;;Bye\nName\n\n")]
    [InlineData("Up|{T a}{T b}Bye|", "Up\n[[table:1]]\nBetween\n[[table:2]]\nBye", "Up\na;;Between\nb;;Bye\nName\n\n")]
    [InlineData("Up|{T a}{T b}Bye|", "Up\n[[table:1]]\n\n[[table:2]]\nBye", "Up\na;;\nb;;Bye\nName\n\n")]
    [InlineData("{T a}{T b}Bye|", "Top\n[[table:1]]\nBetween\n[[table:2]]\nBye", "Top\na;;Between\nb;;Bye\nName\n\n")]
    [InlineData("Up|{T a}{h}{T b}Bye|", "Up\n[[table:1]]\nBetween\n[[table:2]]\nBye", "Up\na;;Between\nb;;Bye\nName\n\n")]
    [InlineData("Up|{T a}{h}{T b}Bye|", "Up now\n[[table:1]]\n\n[[table:2]]\nBye", "Up now\na;;h \nb;;Bye\nName\n\n")]
    [InlineData("Up|{T a}{o1}milk|", "Up\n[[table:1]]\n- ", "Up\na;;\nName\n\n")]
    [InlineData("x|{P}|{o1}milk|", "x\n[[picture:1]]\n- ", "x\n/\nName\n\n")]
    [InlineData("x|{P}|{o1}milk|", "x\n[[picture:1]]", "x\n/\nName\n\n")]
    [InlineData("Dear all,||{T a;b}Bye|", "Hello all,\n\n[[table:1]]\nBye", "Hello all,\n\na;b;;Bye\nName\n\n")]
    [InlineData("Dear all,|{T a}|{T b}Bye|", "Hello,\n[[table:1]]\n\n[[table:2]]\nBye", "Hello,\na;;\nb;;Bye\nName\n\n")]
    [InlineData("Up|{T a}{T b}Bye|", "Up now\n[[table:1]]\n[[table:2]]\nBye", "Up now\na;;b;;Bye\nName\n\n")]
    [InlineData("Up|{T a}{T b}Bye|", "All new", "All new\na;;b;;\nName\n\n")]
    public void BesideATableOrAPicture_ThereAreTheEmptyLinesTheAnswerHas_AndNoMore(string draft, string answer, string expected) =>
        Assert.Equal(expected, After(draft, answer));

    /// <summary>A person may type on in the paragraph right above the mail they reply to. No edit may leave an empty one below it.</summary>
    [Theory]
    [InlineData("Text|", "Text!", "Text!\nFrom: x\n\n")]
    [InlineData("Text|", "Text!\nMore", "Text!\nMore\nFrom: x\n\n")]
    [InlineData("Text||", "Text!", "Text!\n\nFrom: x\n\n")]
    [InlineData("|{o1}milk|{o1}eggs|", "- milk", "\no1 milk\nFrom: x\n\n")]
    [InlineData("|{o1}milk|{o1}eggs|", "- milk\n- eggs\n- rye", "\no1 milk\no1 eggs\no1 rye\nFrom: x\n\n")]
    public void ADraftRightAboveAQuotedMail_GetsNoEmptyParagraph(string draft, string answer, string expected) =>
        Assert.Equal(expected, After(draft, answer, signature: null, quote: "From: x|"));

    [Fact]
    public void AnEditThatFailsAnywhere_IsTakenBack_AlsoWhenItChangedOnlyTheFormat()
    {
        const string Answer = "**one**\n*two*\n- three\n[four](https://example.com)";
        for (int change = 1; change < 20; change++)
        {
            FakeWordDocument document = FakeWordDocument.Draft("one|two|three|four|", "Name|");
            string before = document.Formatted;
            document.FailChange = change;

            (bool inserted, _) = ComposeDocument.WriteDraftText(
                document, Answer, DraftTextLayout.Paragraphs, DraftAnswer.Read(Answer, null, Answer).Options, out DraftWriteReport report);
            if (inserted)
            {
                Assert.True(change > 5);
                return;
            }

            Assert.False(report.PartlyChanged);
            Assert.Equal(before, document.Formatted);
        }

        Assert.Fail("the edit never went through");
    }

    [Fact]
    public void AnAnswerThatIsTheDraft_IsSaidToBe()
    {
        FakeWordDocument document = FakeWordDocument.Draft(Listed, "Name|");
        DraftAnswer read = DraftAnswer.Read(ListedAsRead, null, null);

        Assert.True(ComposeDocument.WriteDraftText(document, ListedAsRead, DraftTextLayout.Paragraphs, read.Options, out DraftWriteReport report).Inserted);
        Assert.Equal("Claude left the text as it was.", read.Done(report));
        Assert.True(ComposeDocument.WriteDraftText(document, ListedAsRead + "!", DraftTextLayout.Paragraphs, read.Options, out report).Inserted);
        Assert.Equal("Done!", read.Done(report));
    }

    [Theory]
    [InlineData("|Dear all,||Bye|||", "Hello all,\n\nBye", "\nHello all,\n\nBye\n\n\nName\n\n")]
    [InlineData("||", "Hello\n- a\n- b", "Hello\no1 a\no1 b\n\nName\n\n")]
    [InlineData("", "Hello\nBye", "Hello\nBye\nName\n\n")]
    [InlineData("{T a}", "Above\n[[table:1]]\nBelow", "Above\na;;Below\nName\n\n")]
    [InlineData("||{T a}|", "**Above**\n[[table:1]]\nBelow", "\n<b>Above</b>\na;;Below\nName\n\n")]
    [InlineData("||{T a}Old|", "[[table:1]]\nNew", "\n\na;;New\nName\n\n")]
    [InlineData("Old", "New", "New\nName\n\n")]
    [InlineData("\u00A0|Dear all,|Bye|\u00A0|", "Hello all,\nBye", "\u00A0\nHello all,\nBye\n\u00A0\nName\n\n")]
    [InlineData("Dear all,|Bye|\u00A0|", "Hello all,\nBye\n\u00A0", "Hello all,\nBye\n\u00A0\nName\n\n")]
    [InlineData("|\u00A0|", "Hello\nBye", "Hello\nBye\n\u00A0\nName\n\n")]
    [InlineData("\u00A0|\u00A0|", "Hello", "Hello\n\u00A0\nName\n\n")]
    [InlineData("Up| ||{P}|\u00A0||", "Down\n[[picture:1]]", "Down\n/\n\u00A0\n\nName\n\n")]
    [InlineData("|\u00A0|{T a}Old|\u00A0|", "**Above**\n[[table:1]]\nNew", "\n<b>Above</b>\na;;New\n\u00A0\nName\n\n")]
    public void TheEmptyLinesAroundTheText_StayAsTheyWere(string draft, string answer, string expected) => Assert.Equal(expected, After(draft, answer));

    /// <summary>Outlook writes an empty line as one with a hard space in it, as the one above a signature: the AI is not shown it.</summary>
    [Theory]
    [InlineData("\u00A0|Dear all,|\u00A0|Bye|\u00A0|", "Dear all,\n\u00A0\nBye")]
    [InlineData("\u00A0|{T a}Bye|\u00A0|", "[[table:1 holding: a]]\nBye")]
    [InlineData("\u00A0|{o1}two|{T a}\u00A0|", "- two\n[[table:1 holding: a]]")]
    public void ALineWithAHardSpace_IsAnEmptyOne(string draft, string read)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, "Name|");
        Assert.Equal(read, ComposeDocument.ReadDraftText(document));
        string before = document.Everything;
        document.CountFrom();

        Assert.Equal((true, null), Write(document, read));

        Assert.Equal((before, 0), (document.Everything, document.Changes));
    }

    [Fact]
    public void WithoutASignature_TheTextEndsWhereItDid()
    {
        Assert.Equal("New\n", After("Old", "New", signature: null));
        Assert.Equal("New\n\n\n", After("Old||", "New", signature: null));
        Assert.Equal("New\n\nFrom: x\n\n", After("||", "New", signature: null, quote: "From: x|"));
    }

    /// <summary>
    /// The document's last paragraph mark cannot go, and it holds that paragraph's look: the line that ends there now gets its
    /// own look on it.
    /// </summary>
    [Theory]
    [InlineData("Dear all,|{c}CONFIDENTIAL", "Dear all,", "Dear all,\n")]
    [InlineData("{c}Title|one", "Title", "c Title\n")]
    [InlineData("{c}Title|one|two", "Title", "c Title\n")]
    [InlineData("Dear all,|{o1}milk", "Dear all,", "Dear all,\n")]
    [InlineData("{o1}milk|Bye", "- milk", "o1 milk\n")]
    public void WithoutASignature_ALineThatIsTheLastNow_KeepsItsLook(string draft, string answer, string expected) =>
        Assert.Equal(expected, After(draft, answer, signature: null));

    [Fact]
    public void WithoutASignature_EverythingSelected_LosesItsLastLine()
    {
        FakeWordDocument document = FakeWordDocument.Draft("one|two");
        document.Select(0, document.Content.End);
        using DraftSelection selection = DraftSelection.Take(document, out _)!;

        Assert.Equal((true, null), selection.Replace(document, "one", DraftWriteOptions.KeepEverything, out _));
        Assert.Equal("one\n", document.Formatted);
        Assert.Equal(1, document.UndoSteps);
    }

    /// <summary>Not even the signature's marker goes and comes back: there would be an "Undo AI edit" that undoes nothing.</summary>
    [Theory]
    [InlineData(Listed, "Name|", null)]
    [InlineData(Listed, null, null)]
    [InlineData("Text|", null, "From: x|")]
    [InlineData("|Text||", "Name|", "From: x|")]
    [InlineData("Up||{T a}|", "Name|", null)]
    [InlineData("|{T a}{T b}|", null, null)]
    public void AnAnswerThatIsTheDraft_WritesNothing(string draft, string? signature, string? quote)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, signature, quote);
        string before = document.Everything;

        Assert.True(Write(document, ComposeDocument.ReadDraftText(document)).Inserted);

        Assert.Equal((0, 0), (document.Changes, document.UndoSteps));
        Assert.Equal(before, document.Everything);
    }

    /// <summary>
    /// Besides the word the write needs four changes: the signature's marker goes and comes back, and so does the mark of the
    /// undo step.
    /// </summary>
    [Fact]
    public void OfALineTheAnswerChanged_OnlyTheNewWordsAreWritten()
    {
        FakeWordDocument document = FakeWordDocument.Draft(Listed, "Name|");

        Assert.True(Write(document, ListedAsRead.Replace("*two* more", "*two* less", StringComparison.Ordinal)).Inserted);

        Assert.Equal(5, document.Changes);
        Assert.Contains("o2 <i>two</i> less\n", document.Formatted, StringComparison.Ordinal);
    }

    /// <summary>
    /// Whatever the draft was, what the AI answered is what it would read next; but a single item in a draft without lists is
    /// text, and is shown with the backslash that says so.
    /// </summary>
    [Fact]
    public void AnyAnswerInAnyDraft_ReadsBackAsItself()
    {
        string[] drafts =
        {
            Listed, "", "|", "Plain|", "Two|lines|", "||Text||{B Bold}||", "{B Dear} all,|{I Bye}|", "{o1}one|{o1}two|", "{o2}deep|{o1}out|",
            "{n1}a|{n2}b|{n2}c|{n1}d|", "{o1}a|text|{n1}b|", "{L https://example.com/x page}|", "x{L mailto:a@example.com mail us}, {B now}|",
            "one two three four five|six seven|", "five four three two one|", "Then our page.|first|second|",
        };
        foreach (string draft in drafts)
        {
            // An answer's own list starts at the outside, however far in it is written.
            foreach (string wanted in drafts.Where(d => !d.StartsWith("{o2}", StringComparison.Ordinal) || d == draft))
            {
                string answer = ComposeDocument.ReadDraftText(FakeWordDocument.Draft(wanted, "Name|"));
                FakeWordDocument document = FakeWordDocument.Draft(draft, "Name|");

                (bool inserted, string? error) = Write(document, answer);

                string how = "\"" + answer + "\" in \"" + draft + "\"";
                Assert.True(inserted, how + ": " + error);
                string read = ComposeDocument.ReadDraftText(document);
                Assert.True(answer == read.Replace("\\-", "-", StringComparison.Ordinal).Replace("\\.", ".", StringComparison.Ordinal), how + " became \"" + read + "\"");
                Assert.EndsWith("Name\n\n", document.Formatted, StringComparison.Ordinal);
            }
        }
    }

    [Fact]
    public void AnAnswerToASelection_KeepsTheRestOfItsLine_AndTheListItIsIn()
    {
        // "Dear all,|" 0-9, "one two|" 10-17.
        FakeWordDocument document = FakeWordDocument.Draft("{B Dear all,}|{o1}one two|{o1}three|", "Name|");
        document.Select(14, 17);
        using (DraftSelection selection = DraftSelection.Take(document, out _)!)
        {
            Assert.Equal("two", selection.Text);
            Assert.True(selection.Replace(document, "**2**\nand", DraftWriteOptions.KeepEverything, out _).Written);
        }

        Assert.Equal("<b>Dear all,</b>\no1 one <b>2</b>\no1 and\no1 three\nName\n\n", document.Formatted);

        document.Select(10, 26);
        using (DraftSelection selection = DraftSelection.Take(document, out _)!)
        {
            Assert.Equal("- one **2**\n- and\n- three", selection.Text);
            Assert.True(selection.Replace(document, "All of it", DraftWriteOptions.KeepEverything, out _).Written);
        }

        Assert.Equal("<b>Dear all,</b>\nAll of it\nName\n\n", document.Formatted);
    }

    /// <summary>What stands beside the selection on its line keeps its place in a list, or stays out of one.</summary>
    [Theory]
    [InlineData("We need milk and eggs|", 8, 21, "milk and eggs", "- milk\n- eggs", "We need \no1 milk\no1 eggs\nName\n\n")]
    [InlineData("{o1}one two|", 0, 3, "one", "first", "o1 first two\nName\n\n")]
    [InlineData("{o1}one two|", 4, 7, "two", "second", "o1 one second\nName\n\n")]
    [InlineData("{o1}one two|", 0, 7, "- one two", "one, two", "one, two\nName\n\n")]
    [InlineData("We need milk and eggs today|", 8, 21, "milk and eggs", "- milk\n- eggs", "We need \no1 milk\no1 eggs\n today\nName\n\n")]
    [InlineData("We need milk today|", 8, 12, "milk", "**milk**", "We need <b>milk</b> today\nName\n\n")]
    public void ASelectedPartOfALine_LeavesTheRestAsItIs(string draft, int start, int end, string read, string answer, string expected)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, "Name|");
        document.Select(start, end);
        using DraftSelection selection = DraftSelection.Take(document, out _)!;

        Assert.Equal(read, selection.Text);
        Assert.True(selection.Replace(document, answer, DraftWriteOptions.KeepEverything, out _).Written);
        Assert.Equal(expected, document.Formatted);
    }

    [Fact]
    public void WhereTextAndPositionsDoNotRunTogether_WhatTheAnswerRepeats_StaysAsTyped()
    {
        FakeWordDocument document = FakeWordDocument.Draft("*Mind* the date{H}|+ a|+ b|", "Name|");

        Assert.True(Write(document, "*Mind* the date\n+ a\n+ c").Inserted);
        Assert.Equal("*Mind* the date\n+ a\n+ c\nName\n\n", document.Formatted);
    }

    [Fact]
    public void WhereTextAndPositionsDoNotRunTogether_TheDraftIsReadAndWrittenAsText()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Dear all,{H}|{B Bye}|", "Name|");

        Assert.Equal("Dear all,\rBye", ComposeDocument.ReadDraftText(document));
        Assert.True(Write(document, "Dear **all**, see [us](https://example.com)\n- a\n- b").Inserted);
        Assert.Equal("Dear all, see us (https://example.com)\n- a\n- b\nName\n\n", document.Formatted);
    }
}
