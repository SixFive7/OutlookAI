// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a write into a draft does when it is refused, when it fails halfway, and when it goes through
/// (<see cref="ComposeDocument"/>, on a <see cref="FakeWordDocument"/>): a refusal touches nothing, a failure at any point
/// leaves the draft as it was, and one undo takes a whole write back.
/// </summary>
public sealed class DraftWriteTests
{
    private const string Drafted = "Dear all,|{P}|The figures:|{T Item;Cost/Rent;100}|Bye|";
    private const string Signature = "Name|Firm|";
    private const string Quote = "From: somebody|Text|";
    private const string OwnTable = "<table><tr><td>Item</td><td>Cost</td></tr><tr><td>Rent</td><td>100</td></tr></table>";

    private static (bool Inserted, string? Error, DraftWriteReport Report) Write(
        FakeWordDocument document, string text, bool html = false, DraftWriteOptions? options = null,
        DraftTextLayout layout = DraftTextLayout.Paragraphs)
    {
        DraftWriteReport report;
        (bool inserted, string? error) = html
            ? ComposeDocument.WriteDraftHtml(document, text, options ?? DraftWriteOptions.KeepEverything, out report)
            : ComposeDocument.WriteDraftText(document, text, layout, options ?? DraftWriteOptions.KeepEverything, out report);
        return (inserted, error, report);
    }

    private static DraftWriteOptions Remove(params string[] names) => new(names, Array.Empty<string>());

    private static DraftWriteOptions Own(string html) => new(Array.Empty<string>(), TableContent.InHtml(html));

    // ------------------------------------------------------------------ a write that goes through

    [Theory]
    [InlineData(null, null)]
    [InlineData(Signature, null)]
    [InlineData(Signature, Quote)]
    [InlineData(null, "||From: somebody|Text|")]
    public void AWrite_KeepsWhatIsInTheDraft_AndIsOneUndoStep(string? signature, string? quote)
    {
        foreach (bool html in new[] { false, true })
        {
            // Reply() leaves the empty paragraphs above the quoted mail, outside its bookmark.
            bool blankAbove = quote?.StartsWith('|') == true;
            FakeWordDocument document = FakeWordDocument.Draft(
                Drafted + (blankAbove ? "||" : string.Empty), signature, blankAbove ? quote!.Trim('|') + "|" : quote);
            string before = document.Everything;

            (bool inserted, string? error, DraftWriteReport report) = Write(
                document, html ? "<p>New</p>" : "New\n[[picture:1]]\nLast", html);

            Assert.Null(error);
            Assert.True(inserted);
            Assert.False(report.PartlyChanged);
            Assert.Equal(new[] { "[[picture:1]]", "[[table:2 holding: Item | Cost / Rent | 100]]" }, report.Kept);
            Assert.Contains("New", document.Content.Text, StringComparison.Ordinal);
            Assert.DoesNotContain("Dear all", document.Content.Text, StringComparison.Ordinal);
            Assert.Contains((signature ?? string.Empty).Replace('|', '\r') + (quote ?? string.Empty).Trim('|').Replace('|', '\r'), document.Content.Text, StringComparison.Ordinal);
            Assert.Equal(1, document.UndoSteps);
            Assert.True(document.Undo(1));
            Assert.Equal(before, document.Everything);
        }
    }

    [Fact]
    public void ADraftOfNothingButText_IsWrittenWhole()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Old|", Signature);

        Assert.True(Write(document, "One\nTwo").Inserted);

        Assert.Equal("One\rTwo\rName\rFirm\r\r _MailAutoSig(8, 18)", document.Everything);
    }

    // ------------------------------------------------------------------ a write that fails halfway

    /// <summary>
    /// Fails at the first change, then at the second, and so on until a write goes through: whatever Word refuses, the
    /// draft is as it was, its signature marker included, and what the person can undo is still their own.
    /// </summary>
    [Theory]
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(true, false)]
    public void AWriteThatFailsAnywhere_LeavesTheDraftAsItWas(bool html, bool undoRecord)
    {
        int failed = 0;
        for (int change = 1; change < 200; change++)
        {
            FakeWordDocument document = FakeWordDocument.Draft(Drafted, Signature, Quote);
            document.Range(0, 4).Text = "Dearest";
            Assert.Equal(1, document.UndoSteps);
            string before = document.Everything;
            document.CountFrom();
            document.FailChange = change;
            if (!undoRecord)
            {
                _ = document.FailReads.Add("UndoRecord");
            }

            (bool inserted, string? error, DraftWriteReport report) = Write(
                document, html ? "<p>New</p>" + OwnTable : "New\n[[picture:1]]\nLast", html, Remove("table:2"));
            if (document.Changes < change)
            {
                Assert.True(inserted);
                Assert.InRange(failed, 5, 199);
                return;
            }

            if (inserted)
            {
                // The new text's style is best effort: the text is in the draft without it.
                Assert.Contains("New", document.Content.Text, StringComparison.Ordinal);
                continue;
            }

            failed++;
            Assert.Equal("COMException 0x800A1066", error);
            Assert.False(report.PartlyChanged);
            Assert.Empty(report.Kept);
            Assert.Equal(before, document.Everything);
            Assert.Equal(1, document.UndoSteps);
            Assert.True(document.Undo(1));
            Assert.StartsWith("Dear all", document.Everything, StringComparison.Ordinal);
        }

        Assert.Fail("No write went through.");
    }

    [Fact]
    public void AWriteThatCannotBeTakenBack_SaysTheDraftMayBePartlyChanged()
    {
        FakeWordDocument document = FakeWordDocument.Draft(Drafted, Signature);
        document.CountFrom();
        document.FailChange = 3;
        _ = document.FailReads.Add("Undo");

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New");

        Assert.False(inserted);
        Assert.NotNull(error);
        Assert.True(report.PartlyChanged);

        // The signature has its marker back, wherever it now stands.
        Assert.Equal(Signature.Replace('|', '\r'), ReadSignature(document));
    }

    [Fact]
    public void AnUndoThatFailsOnTheWay_IsRedone_SoThatThePersonsOwnStepsAreNotGone()
    {
        FakeWordDocument document = FakeWordDocument.Draft(Drafted, Signature);
        document.CountFrom();
        document.FailChange = 5;
        document.FailUndo = 3;
        _ = document.FailReads.Add("UndoRecord");

        (bool inserted, _, DraftWriteReport report) = Write(document, "New\n[[picture:1]]\nLast");

        Assert.False(inserted);
        Assert.True(report.PartlyChanged);

        // The step's own mark, the three changes that were made, the signature's marker put back, and the step's mark taken off.
        Assert.Equal(6, document.UndoSteps);
        Assert.DoesNotContain(OneUndoStep.Mark, document.Everything, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ a write that is refused

    [Fact]
    public void WhenOutlookDoesNotSayWhatTheDraftHolds_ADraftOfPlainTextIsWritten_AndAnyOtherIsNot()
    {
        foreach (string member in new[] { "InlineShapes", "OMaths", "Tables" })
        {
            FakeWordDocument plain = FakeWordDocument.Draft("Old|", Signature);
            _ = plain.FailReads.Add(member);
            Assert.True(Write(plain, "New").Inserted);
            Assert.Equal("New", ComposeDocument.ReadDraftText(plain));

            FakeWordDocument document = FakeWordDocument.Draft(Drafted, Signature);
            _ = document.FailReads.Add(member);
            string before = document.Everything;

            (bool inserted, string? error, _) = Write(document, "New");

            Assert.False(inserted);
            Assert.Equal(
                "Outlook did not say what pictures and tables the draft holds (COMException 0x800A1066), so nothing was written. "
                + "Try again in a moment",
                error);
            Assert.Equal(before, document.Everything);
            Assert.Equal(0, document.UndoSteps);
            Assert.StartsWith(
                "Outlook did not say what pictures and tables the draft holds",
                Assert.Throws<InvalidOperationException>(() => ComposeDocument.ReadDraftText(document)).Message, StringComparison.Ordinal);

            _ = plain.FailReads.Add("WordOpenXML");
            Assert.False(Write(plain, "Newer").Inserted);
        }
    }

    [Fact]
    public void ADraftThatCannotBeRewritten_IsLeftAlone_AndTheMessageSaysWhy()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|");
        document.Float(2);
        document.CountFrom();
        string before = document.Everything;

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New");

        Assert.False(inserted);
        Assert.StartsWith("the draft holds a drawing that floats beside the text", error, StringComparison.Ordinal);
        Assert.False(report.PartlyChanged);
        Assert.Equal(before, document.Everything);
        Assert.Equal(0, document.Changes);
    }

    /// <summary>
    /// In an unseen document Word does not say what a floating drawing is, so a picture that floats is a drawing there. The name
    /// an update gives it is the name the next one takes it out by.
    /// </summary>
    [Fact]
    public void AFloatingDrawing_StaysInADraftThatIsOpenedUnseen()
    {
        FakeWordDocument document = FakeWordDocument.Draft("One|{F}Two|{F 320x200}Three|");
        document.IsUnseen = true;

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New one\n[[drawing:1]]New two\n[[drawing:2]]New three");

        Assert.True(inserted, error);
        Assert.Equal(new[] { "[[drawing:1 80x40]]", "[[drawing:2 320x200]]" }, report.Kept);
        Assert.Equal("New one\n[[drawing:1 80x40]]New two\n[[drawing:2 320x200]]New three", ComposeDocument.ReadDraftText(document));

        string picture = report.Kept[1];
        (inserted, error, report) = Write(document, "Newer one\n[[drawing:1]]Newer two", options: Remove(picture));

        Assert.True(inserted, error);
        Assert.Equal(picture, Assert.Single(report.Removed));
        Assert.Equal("Newer one\n[[drawing:1 80x40]]Newer two", ComposeDocument.ReadDraftText(document));
    }

    /// <summary>In an unseen document Word can refuse to say what floats there and say it at a later look. It is there as it was.</summary>
    [Theory]
    [InlineData("{F 320x200}One|Two|")]
    [InlineData("{F 320x200}One|{P}|Two|")]
    [InlineData("{P}|One|{F 320x200}Two|")]
    public void AFloatingPicture_ThatWordNamesOnlyAfterTheWrite_StaysInTheDraft(string held)
    {
        FakeWordDocument document = FakeWordDocument.Draft(held);
        document.IsUnseen = true;
        document.SaysWhatFloatsAfter = 1;

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New");

        Assert.True(inserted, error);
        Assert.Equal(held.Count(c => c == '{'), report.Kept.Count);
        Assert.Contains(report.Kept, name => name.EndsWith(" 320x200]]", StringComparison.Ordinal) && name.StartsWith("[[picture:", StringComparison.Ordinal));
    }

    /// <summary>
    /// The names of an answer are what the draft held before it was saved. Word gives the drawings of one paragraph another order
    /// as it saves them, and says in a window what each is, so the next call finds the drawing by its size.
    /// </summary>
    [Theory]
    [InlineData("One|{F 320x200}{F}Two|", true, "[[drawing:1 80x40]]", "[[drawing:2 80x40]]")] // saved in another order
    [InlineData("One|{F}Two|{F 320x200}Three|", false, "[[drawing:2 320x200]]", "[[picture:2 320x200]]")] // open in a window since
    [InlineData("One|{F 320x200}{F}Two|", false, "[[drawing:2 320x200]]", "[[picture:1 320x200]]")] // both
    [InlineData("One|{F 320x200}{F}Two|", true, "[[picture:1 320x200]]", "[[drawing:1 320x200]]")] // the window closed since
    [InlineData("One|{F 320x200}{F}Two|", true, "[[drawing:3 80x40]]", null)] // no third one: the draft is another since
    [InlineData("One|{F 320x200}{F}Two|", true, "[[drawing:1 90x40]]", null)] // none of that size
    [InlineData("One|{F 320x200}{F}{F}Two|", true, "[[drawing:1 80x40]]", null)] // two of that size, and the number is neither's
    [InlineData("One|{P 320x200}Two|{F}Three|", true, "[[picture:1 80x40]]", null)] // the number is that of a picture in the text
    public void TheNameOfAFloatingDrawing_StillNamesItInTheSavedDraft(string saved, bool unseen, string name, string? found)
    {
        FakeWordDocument document = FakeWordDocument.Draft(saved);
        document.IsUnseen = unseen;

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New", options: Remove(name));

        Assert.Equal(found != null, inserted);
        Assert.Equal(found == null ? Array.Empty<string>() : new[] { found }, report.Removed);
        if (found == null)
        {
            Assert.StartsWith("the draft holds no " + name + " to take out. It holds [[", error, StringComparison.Ordinal);
        }
    }

    /// <summary>So does the name in a text, which says what goes above the drawing and what below it.</summary>
    [Fact]
    public void ANameInTheText_FindsAFloatingDrawingByItsSize()
    {
        FakeWordDocument document = FakeWordDocument.Draft("One|{F 320x200}Two|");

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New one\n[[drawing:1 320x200]]New two");

        Assert.True(inserted, error);
        Assert.Empty(report.UnknownTokens);
        Assert.Equal("New one\n[[picture:1 320x200]]New two", ComposeDocument.ReadDraftText(document));
    }

    [Fact]
    public void ATableThatRunsOnIntoTheMailBelow_IsNotWrittenInto_NorTakenOut()
    {
        // The signature's marker starts in the table's second cell.
        FakeWordDocument document = FakeWordDocument.Draft("{T Hello;Name}|Firm|");
        document.Bookmarks.ShowHidden = true;
        _ = document.Bookmarks.Add("_MailAutoSig", document.Range(6, 13));
        document.CountFrom();
        string before = document.Everything;

        Assert.Equal((false, ComposeDocument.ReachesBelowRefusal), (Write(document, "New").Inserted, Write(document, "New").Error));
        Assert.Equal(ComposeDocument.ReachesBelowRefusal, Write(document, "New", options: Remove("table:1")).Error);
        Assert.Equal(ComposeDocument.ReachesBelowRefusal, ComposeDocument.WhyRefused(document, DraftWriteOptions.KeepEverything));
        Assert.Equal("[[table:1 holding: Hello | Name]]", ComposeDocument.ReadDraftText(document));
        Assert.Equal(before, document.Everything);
        Assert.Equal(0, document.Changes);
    }

    [Fact]
    public void WhyRefused_SaysWhatTheWriteItselfWouldSay_AndTouchesNothing()
    {
        FakeWordDocument document = FakeWordDocument.Draft(Drafted, Signature);
        string? why = ComposeDocument.WhyRefused(document, Remove("chart:7"));

        Assert.StartsWith("the draft holds no chart:7 to take out.", why, StringComparison.Ordinal);
        Assert.Equal(0, document.Changes);
        Assert.Equal(why, Write(document, "New", options: Remove("chart:7")).Error);
        Assert.Null(ComposeDocument.WhyRefused(document, Remove("table:2")));
    }

    // ------------------------------------------------------------------ where the text goes

    /// <summary>
    /// A person's text or table right at the quoted mail, with no line between the two, is the draft's, and the new text takes its
    /// place. The separator line, which the stand-in has as centred, stays the quoted mail's.
    /// </summary>
    [Theory]
    [InlineData("One|Agreed", "One\nNew", "One\nNew\nc From: x\nText\n\n", "One\vNew\n\nc From: x\nText\n\n")]
    [InlineData("Agreed", "New", "New\nc From: x\nText\n\n", "New\n\nc From: x\nText\n\n")]
    [InlineData("Look {P} here", "New [[picture:1]] there", "New / there\nc From: x\nText\n\n", null)]
    [InlineData("One|{T a;b}", "New\n[[table:1]]", "New\na;b;;\nc From: x\nText\n\n", "New\na;b;;\nc From: x\nText\n\n")]
    [InlineData("One|{T a;b}", "New\n[[table:1]]\nBelow", "New\na;b;;Below\n\nc From: x\nText\n\n", "New\na;b;;Below\n\nc From: x\nText\n\n")]
    public void ADraftThatRunsIntoTheQuotedMail_IsWrittenInItsOwnPlace(string draft, string answer, string pane, string? server)
    {
        foreach (DraftTextLayout layout in server == null ? new[] { DraftTextLayout.Paragraphs } : new[] { DraftTextLayout.Paragraphs, DraftTextLayout.LineBreaks })
        {
            FakeWordDocument document = FakeWordDocument.Draft(draft, null, "{c}From: x|Text|");
            string before = document.Everything;
            string thread = ComposeDocument.ReadThreadText(document);

            Assert.Equal((true, null), ComposeDocument.WriteDraftText(document, answer, layout, DraftWriteOptions.KeepEverything, out _));

            Assert.Equal(layout == DraftTextLayout.Paragraphs ? pane : server, document.Formatted);
            Assert.Equal(answer, ComposeDocument.ReadDraftText(document).Replace('\v', '\n').Replace("[[table:1 holding: a | b]]", "[[table:1]]", StringComparison.Ordinal));
            Assert.Equal(thread, ComposeDocument.ReadThreadText(document));
            Assert.True(document.Undo(1));
            Assert.Equal(before, document.Everything);
        }
    }

    [Theory]
    [InlineData("One|Agreed", "One\nAgreed\nKind regards\n\nc From: x\nText\n\n")]
    [InlineData("One|{T a;b}", "One\na;b;;Kind regards\n\nc From: x\nText\n\n")]
    [InlineData("", "Kind regards\n\nc From: x\nText\n\n")]
    public void ASignaturePutInWhereTheDraftRunsIntoTheQuotedMail_StandsBetweenTheTwo(string draft, string expected)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, null, "{c}From: x|Text|");
        string text = ComposeDocument.ReadDraftText(document);
        string file = Path.Combine(Path.GetTempPath(), "OutlookAI-" + Guid.NewGuid().ToString("N") + ".htm");
        File.WriteAllText(file, "<html><body><p>Kind regards</p></body></html>");
        try
        {
            Assert.Equal((true, null), ComposeDocument.ApplySignature(document, file));
        }
        finally
        {
            File.Delete(file);
        }

        Assert.Equal(expected, document.Formatted);
        Assert.Equal(
            (text, "Kind regards", "From: x\rText"),
            (ComposeDocument.ReadDraftText(document), ComposeDocument.ReadSignatureText(document), ComposeDocument.ReadThreadText(document)));
    }

    [Theory]
    [InlineData(false, "Above\ra\r\ab\r\a\r\aBelow\rName\rFirm\r\r")]
    [InlineData(true, "New\r\u00A0\r\ra\r\ab\r\a\r\a\rName\rFirm\r\r")]
    public void TextForThePlaceAboveATableAtTheTop_GetsAParagraphThere(bool html, string expected)
    {
        FakeWordDocument document = FakeWordDocument.Draft("{T a;b}Bye|", Signature);
        string before = document.Everything;

        (bool inserted, string? error, DraftWriteReport report) = Write(
            document, html ? "<p>New</p>" : "Above\n[[table:1]]\nBelow", html);

        Assert.True(inserted, error);
        Assert.Equal(expected, document.Content.Text);
        Assert.Empty(report.OutOfOrder);
        Assert.Equal(new[] { "[[table:1 holding: a | b]]" }, report.Kept);
        Assert.Equal(1, document.UndoSteps);
        Assert.True(document.Undo(1));
        Assert.Equal(before, document.Everything);
    }

    /// <summary>Word keeps two tables that touch in a mail's HTML apart with a hidden paragraph. Text put in there stays hidden unless the write shows it.</summary>
    [Fact]
    public void TextBetweenTwoTablesThatTouched_IsThereToSee()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Up|{T a}{h}{T b}Bye|", Signature);

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "Up\n[[table:1]]\nBetween\n[[table:2]]\nBye");

        Assert.True(inserted, error);
        Assert.Equal("Up\na;;Between\nb;;Bye\nName\nFirm\n\n", document.Formatted);
        Assert.Equal(2, report.Kept.Count);
    }

    [Fact]
    public void WhenWordMakesNoRoomAboveTheTable_TheTextGoesBelowIt_AndTheReportSaysSo()
    {
        FakeWordDocument document = FakeWordDocument.Draft("{T a;b}Bye|", Signature);
        _ = document.FailReads.Add("Split");

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "Above\n[[table:1]]\nBelow");

        Assert.True(inserted, error);
        Assert.Equal("a\r\ab\r\a\r\aAbove\rBelow\rName\rFirm\r\r", document.Content.Text);
        Assert.Equal(new[] { 1 }, report.OutOfOrder);
    }

    [Fact]
    public void AMarkerOfSomethingNoLongerInTheDraft_IsNotWrittenAsText_AndInANewDraftItIsTextLikeAnyOther()
    {
        const string Answer = "One\n[[picture:1 320x200]]\nTwo [[table:3]]";
        FakeWordDocument document = FakeWordDocument.Draft("Old|", Signature);

        (_, _, DraftWriteReport report) = Write(document, Answer, options: Remove());

        Assert.Equal("One\rTwo \rName\rFirm\r\r", document.Content.Text);
        Assert.Equal(new[] { "[[picture:1 320x200]]", "[[table:3]]" }, report.UnknownTokens);

        document = FakeWordDocument.Draft("Old|", Signature);
        Assert.True(ComposeDocument.WriteDraftText(document, Answer, DraftTextLayout.LineBreaks, DraftWriteOptions.KeepEverything, out report).Inserted);
        Assert.Empty(report.UnknownTokens);
        Assert.StartsWith("One\v[[picture:1 320x200]]\vTwo [[table:3]]\r", document.Content.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void AnEquation_StaysAsOneThing()
    {
        FakeWordDocument document = FakeWordDocument.Draft("So {E x=1} it is|", Signature);
        Assert.Equal("So [[equation:1 holding: x=1]] it is", ComposeDocument.ReadDraftText(document));

        (_, _, DraftWriteReport report) = Write(document, "Hence");

        Assert.Equal("Hence\rx=1\rName\rFirm\r\r", document.Content.Text);
        Assert.Equal(new[] { "[[equation:1 holding: x=1]]" }, report.Kept);
        Assert.True(Write(document, "Hence [[equation:1]].").Inserted);
        Assert.Equal("Hence x=1.\rName\rFirm\r\r", document.Content.Text);
    }

    // ------------------------------------------------------------------ what goes, and only when it is named

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ATableTheServerWroteItself_GoesWithItsBody_AndAPersonsTableStays(bool html)
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|{T Mine;Too}|{T Item;Cost/Rent;100}|", Signature);

        (bool inserted, _, DraftWriteReport report) = Write(document, html ? "<p>New</p>" + OwnTable : "New", html, Own(OwnTable));

        Assert.True(inserted);
        Assert.Equal(new[] { (html ? "[[table:2" : "[[table:1") + " holding: Mine | Too]]" }, report.Kept);
        Assert.Equal(new[] { "[[table:2 holding: Item | Cost / Rent | 100]]" }, report.Removed);
        Assert.Equal(html ? 1 : 0, SourceText.Count(document.Content.Text, "Rent"));
        Assert.Equal(1, SourceText.Count(document.Content.Text, "Mine"));
    }

    [Fact]
    public void ATableSomebodyChanged_IsNoLongerTheServers()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|{T Item;Cost/Rent;200}|", Signature);

        (bool inserted, _, DraftWriteReport report) = Write(document, OwnTable, html: true, Own(OwnTable));

        Assert.True(inserted);
        Assert.Equal(new[] { "[[table:2 holding: Item | Cost / Rent | 200]]" }, report.Kept);
        Assert.Empty(report.Removed);
    }

    [Fact]
    public void ATableSomebodyPutAPictureIn_IsNoLongerTheServers_AndItsMarkerSaysWhatIsInIt()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|{T Item;Cost/Rent;^100}|", Signature);

        (_, _, DraftWriteReport report) = Write(document, "New", options: Own(OwnTable));

        Assert.Equal(new[] { "[[table:1 with 1 picture holding: Item | Cost / Rent | /100]]" }, report.Kept);
        report = Write(document, "New", options: Remove(report.Kept[0])).Report;
        Assert.Equal("Done. Claude took 1 table out of your draft, with 1 picture in it; Ctrl+Z brings it back.", DraftAnswer.Read(null, null, null).Done(report));
    }

    [Theory]
    [InlineData("picture:1", "the draft holds more than one picture, so the number in picture:1 may be another one's than you mean.")]
    [InlineData("[[picture:2]]", "the draft holds more than one picture, so the number in [[picture:2]] may be another one's than you mean.")]
    [InlineData("[[picture:1 64x48]]", "the draft holds no [[picture:1 64x48]] to take out.")]
    [InlineData("[[picture:2 64x48]]", null)]
    [InlineData("chart:3", null)]
    public void ANumberAlone_IsEnoughOnlyWhereTheDraftHoldsOneOfItsKind(string name, string? why)
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|{P 320x200}|{P 64x48}|{C}|", Signature);

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New", options: Remove(name));

        Assert.Equal(why == null, inserted);
        if (why == null)
        {
            Assert.StartsWith("[[" + name.Trim('[', ']'), Assert.Single(report.Removed), StringComparison.Ordinal);
            return;
        }

        Assert.StartsWith(why, error, StringComparison.Ordinal);
        Assert.EndsWith("It holds [[picture:1 320x200]], [[picture:2 64x48]], [[chart:3]]", error, StringComparison.Ordinal);
        Assert.Equal(0, document.Changes);
    }

    /// <summary>
    /// Where Outlook does not give the size of a picture, its whole name in the text is its number, and that is no more certain
    /// than a number alone. The message names what a person can do.
    /// </summary>
    [Theory]
    [InlineData("[[picture:2]]")]
    [InlineData("picture:2")]
    public void APictureWithoutASize_IsNotTakenOutByItsNumber(string name)
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|{P}|{P}|", Signature);

        (bool inserted, string? error, _) = Write(document, "New", options: Remove(name));

        Assert.False(inserted);
        Assert.StartsWith("the draft holds more than one picture, so the number in " + name + " may be another one's than you mean. Outlook does not say", error, StringComparison.Ordinal);
        Assert.EndsWith("It holds [[picture:1]], [[picture:2]]", error, StringComparison.Ordinal);
        Assert.Equal(0, document.Changes);
    }

    /// <summary>
    /// A mail can be about how a picture is taken out of a mail: the words for it that stood in the draft are text, and the
    /// answer that repeats them takes nothing out.
    /// </summary>
    [Theory]
    [InlineData("Example: [[remove picture:1]]|{P 90x90}|", "Example: [[remove picture:1]]\n[[picture:1 90x90]]", "Example: [[remove picture:1]]\n/\nName\nFirm\n\n", 0)]
    [InlineData("Example|{P 90x90}|", "Example\n[[remove picture:1]]", "Example\n\nName\nFirm\n\n", 1)]
    public void ARemovalThatStoodInTheDraft_IsText(string draft, string answer, string expected, int gone)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, Signature);
        DraftAnswer read = DraftAnswer.Read(answer, ComposeDocument.ReadDraftText(document), null);

        (bool inserted, string? error, DraftWriteReport report) = Write(document, read.Text, options: read.Options);

        Assert.True(inserted, error);
        Assert.Equal(gone, report.Removed.Count);
        Assert.Equal(expected, document.Formatted);
    }

    [Theory]
    [InlineData("table:2")]
    [InlineData("[[table:2]]")]
    [InlineData("[[table:2 holding: Item | Cost / Rent | 100]]")]
    public void AnObjectThatIsNamed_Goes_AndTheOthersKeepTheNumbersTheTextHasForThem(string name)
    {
        FakeWordDocument document = FakeWordDocument.Draft(Drafted + "{C}|", Signature);

        (bool inserted, _, DraftWriteReport report) = Write(
            document, "One\n[[picture:1]]\nTwo\n[[chart:3]]\nThree", options: Remove(name));

        Assert.True(inserted);
        Assert.Equal("One\r/\rTwo\r/\rThree\rName\rFirm\r\r", document.Content.Text);
        Assert.Equal(new[] { "[[picture:1]]", "[[chart:2]]" }, report.Kept);
        Assert.Equal(new[] { "[[table:2 holding: Item | Cost / Rent | 100]]" }, report.Removed);
        Assert.Empty(report.UnknownTokens);
    }

    [Theory]
    [InlineData("picture:2")]
    [InlineData("table:9")]
    [InlineData("the table")]
    [InlineData("")]
    [InlineData("[[table:2 holding: Item | Cost / Rent | 90]]")]
    public void ANameThatFitsNothingInTheDraft_ChangesNothing_AndSaysWhatIsThere(string name)
    {
        FakeWordDocument document = FakeWordDocument.Draft(Drafted, Signature);
        string before = document.Everything;

        (bool inserted, string? error, _) = Write(document, "New", options: Remove("picture:1", name));

        Assert.False(inserted);
        Assert.EndsWith("It holds [[picture:1]], [[table:2 holding: Item | Cost / Rent | 100]]", error, StringComparison.Ordinal);
        Assert.Equal(before, document.Everything);
        Assert.Equal(0, document.Changes);
    }

    [Fact]
    public void ATableIsKnownByWhatItHolds_WhateverItsMarkupAndSpaces()
    {
        string[] inHtml = TableContent.InHtml(
            "<p>x</p><table border=\"1\"><tr><th>Caf&#233; &amp; bar</th><td><ul><li>one</li></ul>"
            + "<table><tr><td>two</td></tr></table></td></tr></table><p>y</p><TABLE><tr><td>&nbsp;</td></tr></TABLE><table><tr><td>z</td></tr></table>")
            .ToArray();

        Assert.Equal(new[] { TableContent.Of("Café & bar\r\aone\rtwo\r\a\r\a\r\a\r\a"), TableContent.Of(" z\r\a") }, inHtml);
        Assert.Null(TableContent.Of("\r\a \r\a"));
        Assert.NotEqual(TableContent.Of("Rent"), TableContent.Of("rent"));

        // The same letters in other cells are another table, in HTML and in Word.
        Assert.Equal(
            new[] { TableContent.Of("1\r\a23\r\a\r\a"), TableContent.Of("12\r\a3\r\a\r\a") },
            TableContent.InHtml("<table><tr><td>1</td><td>23</td></tr></table><table><tr><th>12</th><td>3</TD ></tr></table>").ToArray());
        Assert.NotEqual(TableContent.Of("1\r\a23\r\a"), TableContent.Of("12\r\a3\r\a"));
    }

    /// <summary>The user moved one figure to the cell beside it: no letter of the table changed, and what it says did.</summary>
    [Fact]
    public void ATableInWhichSomebodyMovedAFigure_IsNoLongerTheServers()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|{T Item;Cost/Rent 1;00}|", Signature);

        DraftWriteReport report = Write(document, "New", options: Own(OwnTable.Replace("Rent</td><td>100", "Rent</td><td>1 00", StringComparison.Ordinal))).Report;

        Assert.Equal(new[] { "[[table:1 holding: Item | Cost / Rent 1 | 00]]" }, report.Kept);
        Assert.Empty(report.Removed);
    }

    /// <summary>
    /// A table that the call names and that holds what the server's own table holds is that table. Another with the same words in it,
    /// which nobody named, is the user's copy of it.
    /// </summary>
    [Fact]
    public void ATableThatIsNamed_IsTheServersOwn_AndACopyOfItStays()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|{T Item;Cost/Rent;100}|More|{T Item;Cost/Rent;100}|", Signature);

        (bool inserted, string? error, DraftWriteReport report) = Write(
            document, "New", options: new DraftWriteOptions(new[] { "[[table:2 holding: Item | Cost / Rent | 100]]" }, TableContent.InHtml(OwnTable)));

        Assert.Null(error);
        Assert.True(inserted);
        Assert.Equal(new[] { "[[table:2 holding: Item | Cost / Rent | 100]]" }, report.Removed);
        Assert.Equal(new[] { "[[table:1 holding: Item | Cost / Rent | 100]]" }, report.Kept);
        Assert.Equal(1, SourceText.Count(document.Content.Text, "Rent"));
    }

    // ------------------------------------------------------------------ the pane's signature

    [Fact]
    public void ASignatureThatCannotBePutIn_LeavesTheOneTheDraftHad_AndOneThatGoesInIsOneUndoStep()
    {
        string file = Path.Combine(Path.GetTempPath(), "oai-signature-" + Guid.NewGuid().ToString("N") + ".htm");
        File.WriteAllText(file, "<html><body><p>Other name</p></body></html>");
        try
        {
            for (int change = 1; change < 20; change++)
            {
                FakeWordDocument document = FakeWordDocument.Draft(Drafted, Signature, Quote);
                string before = document.Everything;
                document.FailChange = change;

                (bool applied, _) = ComposeDocument.ApplySignatureAsOneStep(document, file, out bool partlyChanged);

                Assert.False(partlyChanged);
                if (applied)
                {
                    Assert.True(change > 3);
                    Assert.Equal("Other name\r", ReadSignature(document));
                    Assert.Equal(1, document.UndoSteps);
                    Assert.True(document.Undo(1));
                }

                Assert.Equal(before, document.Everything);
                if (applied)
                {
                    return;
                }
            }

            Assert.Fail("No signature went in.");
        }
        finally
        {
            File.Delete(file);
        }
    }

    private static string ReadSignature(FakeWordDocument document) => ComposeDocument.ReadSignatureText(document) + "\r";
}
