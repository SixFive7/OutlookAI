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
            ? ComposeDocument.WriteDraftHtml(document, text, replaceToEndWhenNoBoundary: true, options ?? DraftWriteOptions.KeepEverything, out report)
            : ComposeDocument.WriteDraftText(document, text, layout, replaceToEndWhenNoBoundary: true, options ?? DraftWriteOptions.KeepEverything, out report);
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
    public void ADraftOfNothingButText_IsWrittenAsBefore()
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
        Assert.Contains("_MailAutoSig", document.Everything, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ a write that is refused

    [Fact]
    public void WhenOutlookDoesNotSayWhatTheDraftHolds_ADraftOfPlainTextIsWritten_AndAnyOtherIsNot()
    {
        foreach (string member in new[] { "InlineShapes", "Tables" })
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

    [Theory]
    [InlineData("Text{F}|", null, "the draft holds a drawing that floats beside the text")]
    [InlineData("Text|{T a;b}", "From: somebody|", "the table at the end of the draft touches the quoted mail below it")]
    public void ADraftThatCannotBeRewritten_IsLeftAlone_AndTheMessageSaysWhy(string draft, string? quote, string why)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, quote: quote);
        string before = document.Everything;

        (bool inserted, string? error, DraftWriteReport report) = Write(document, "New");

        Assert.False(inserted);
        Assert.StartsWith(why, error, StringComparison.Ordinal);
        Assert.False(report.PartlyChanged);
        Assert.Equal(before, document.Everything);
        Assert.Equal(0, document.Changes);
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
        Assert.Equal(html ? 1 : 0, Count(document.Content.Text, "Rent"));
        Assert.Equal(1, Count(document.Content.Text, "Mine"));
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

    private static int Count(string text, string sought) => text.Split(sought).Length - 1;
}
