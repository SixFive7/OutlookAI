// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// "Edit selection only" (<see cref="DraftSelection"/>, on a <see cref="FakeWordDocument"/>): the answer takes the place of
/// what is selected, nothing beside it changes, and what cannot be replaced by itself is refused with what to do instead.
/// </summary>
public sealed class DraftSelectionTests
{
    // "Dear all,|" 0-9, "Hello there|" 10-21, the picture and its mark 22-23, the table 24-34, "Bye|" 35-38, the signature.
    // A table ends its own line: a mark behind it here would be an empty paragraph, and "Bye" one position further on.
    private const string Drafted = "Dear all,|Hello there|{P}|{T ab;c/d;e}Bye|";

    private static FakeWordDocument Draft() => FakeWordDocument.Draft(Drafted, "Name|Firm|", "From: x|");

    private static string Shown(FakeWordDocument document) => document.Content.Text.Replace('\r', '|').Replace("|\a", ";", StringComparison.Ordinal);

    [Theory]
    [InlineData(16, 21, "there", " you ", "Dear all,|Hello you|/|ab;c;;d;e;;Bye|Name|Firm|From: x||")]
    [InlineData(15, 22, "there", "you", "Dear all,|Hello you|/|ab;c;;d;e;;Bye|Name|Firm|From: x||")]
    [InlineData(0, 22, "Dear all,\nHello there", "Hi\n", "Hi|/|ab;c;;d;e;;Bye|Name|Firm|From: x||")]
    [InlineData(10, 23, "Hello there\n[[picture:1]]", "A\nB\n[[picture:1]] C", "Dear all,|A|B|/ C|ab;c;;d;e;;Bye|Name|Firm|From: x||")]
    [InlineData(10, 23, "Hello there\n[[picture:1]]", "No marker", "Dear all,|No marker|/|ab;c;;d;e;;Bye|Name|Firm|From: x||")]
    [InlineData(24, 26, "ab", "X\nY", "Dear all,|Hello there|/|X|Y;c;;d;e;;Bye|Name|Firm|From: x||")]
    [InlineData(22, 38, "[[picture:1]]\n[[table:2 holding: ab | c / d | e]]\nBye", "[[picture:1]]\n[[table:2]]\nSee you",
        "Dear all,|Hello there|/|ab;c;;d;e;;See you|Name|Firm|From: x||")]
    public void TheAnswer_TakesThePlaceOfTheSelection_AndNothingElseChanges(int start, int end, string selected, string answer, string expected)
    {
        FakeWordDocument document = Draft();
        string before = document.Everything;
        document.Select(start, end);

        using DraftSelection selection = DraftSelection.Take(document, out string? refusal)!;

        Assert.Null(refusal);
        Assert.Equal(selected, selection.Text);
        (bool written, string? error) = selection.Replace(document, answer, DraftWriteOptions.KeepEverything, out DraftWriteReport report);
        Assert.True(written, error);
        Assert.Equal(expected, Shown(document));
        Assert.Equal(answer.Contains("[[table", StringComparison.Ordinal) ? 2 : selected.Contains("[[picture", StringComparison.Ordinal) ? 1 : 0, report.Kept.Count);
        Assert.Equal(1, document.UndoSteps);
        Assert.True(document.Undo(1));
        Assert.Equal(before, document.Everything);
    }

    [Fact]
    public void EverythingSelected_IsTheDraftsPart_AndATableAtItsEndKeepsTheTextBelowApart()
    {
        FakeWordDocument document = Draft();
        document.Select(0, document.Content.End);
        using (DraftSelection selection = DraftSelection.Take(document, out _)!)
        {
            Assert.EndsWith("\nBye", selection.Text, StringComparison.Ordinal);
            Assert.True(selection.Replace(document, "Up\n[[picture:1]]\n[[table:2]]\nDown", DraftWriteOptions.KeepEverything, out _).Written);
            Assert.Equal("Up|/|ab;c;;d;e;;Down|Name|Firm|From: x||", Shown(document));
        }

        // From the greeting to the end of the table: "Bye" stays a paragraph of its own below what comes in.
        document = Draft();
        document.Select(0, 35);
        using (DraftSelection selection = DraftSelection.Take(document, out _)!)
        {
            Assert.True(selection.Replace(document, "Up\n[[picture:1]]\n[[table:2]]\nDown", DraftWriteOptions.KeepEverything, out _).Written);
            Assert.Equal("Up|/|ab;c;;d;e;;Down|Bye|Name|Firm|From: x||", Shown(document));
        }
    }

    [Theory]
    [InlineData(12, 12, 1, 1, DraftSelection.NothingSelected)]
    [InlineData(21, 22, 2, 1, DraftSelection.NothingSelected)]
    [InlineData(22, 23, 7, 1, DraftSelection.NoText)]
    [InlineData(24, 35, 2, 1, DraftSelection.NoText)]
    [InlineData(39, 43, 2, 1, DraftSelection.OutsideTheDraft)]
    [InlineData(0, 4, 2, 5, DraftSelection.OutsideTheDraft)]
    [InlineData(24, 28, 2, 1, DraftSelection.AcrossCells)]
    [InlineData(24, 28, 4, 1, DraftSelection.AcrossCells)]
    [InlineData(10, 28, 2, 1, DraftSelection.AcrossCells)]
    [InlineData(28, 38, 2, 1, DraftSelection.AcrossCells)]
    [InlineData(10, 20, 6, 1, DraftSelection.InPieces)]
    public void WhatCannotBeReplacedByItself_IsRefused(int start, int end, int type, int story, string why)
    {
        FakeWordDocument document = Draft();
        document.Select(start, end, type, story);

        Assert.Null(DraftSelection.Take(document, out string? refusal));
        Assert.Equal(why, refusal);
        Assert.Equal(0, document.Changes);
    }

    [Fact]
    public void TheSelectionOfAnotherWindow_IsNotTakenForThisDrafts()
    {
        FakeWordDocument document = Draft();
        document.Select(16, 21);
        document.SelectedIn = Draft();

        Assert.Null(DraftSelection.Take(document, out string? refusal));
        Assert.Equal(DraftSelection.AnotherWindow, refusal);
    }

    [Fact]
    public void ASelectionMovesAlongWithWhatIsTypedAboveIt_AndOneThatWasChangedIsLeftAlone()
    {
        FakeWordDocument document = Draft();
        document.Select(16, 21);
        using DraftSelection selection = DraftSelection.Take(document, out _)!;
        document.Range(0, 0).InsertBefore("Oh. ");

        Assert.True(selection.Replace(document, "you", DraftWriteOptions.KeepEverything, out _).Written);
        Assert.StartsWith("Oh. Dear all,|Hello you|/|", Shown(document), StringComparison.Ordinal);

        document = Draft();
        document.Select(16, 21);
        using DraftSelection other = DraftSelection.Take(document, out _)!;
        document.Range(17, 18).Text = "H";
        string before = document.Everything;
        (bool written, string? error) = other.Replace(document, "you", DraftWriteOptions.KeepEverything, out _);
        Assert.False(written);
        Assert.Equal("the selected text changed while the AI was at work", error);
        Assert.Equal(before, document.Everything);
    }

    /// <summary>
    /// "Then repeat until the answer the ai gives is based on a version not touched since the last call" (question 264): what
    /// was typed in the selection meanwhile, and a picture put in above it, are read with it, and the answer takes its place.
    /// </summary>
    [Fact]
    public void ReadAgain_ItIsWhatThePersonMadeOfIt_AndTheAnswerTakesItsPlace()
    {
        FakeWordDocument document = Draft();
        document.Select(10, 23);
        using DraftSelection selection = DraftSelection.Take(document, out _)!;
        document.Range(16, 21).Text = "Anna";
        document.Put(0, "{P 9x9}|");

        selection.ReadAgain(document);

        Assert.Equal("Hello Anna\n[[picture:2]]", selection.Text);
        DraftAnswer read = DraftAnswer.Read("Hi Anna\n[[remove picture:2]]", selection.Text, request: null);
        Assert.True(selection.Replace(document, read.Text, read.Options, out DraftWriteReport report).Written);
        Assert.Equal(new[] { "[[picture:2]]" }, report.Removed);
        Assert.StartsWith("/|Dear all,|Hi Anna|", Shown(document), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(16, 21, 10, 22, "", DraftSelection.Gone)]
    [InlineData(16, 21, 16, 21, " ", DraftSelection.Gone)]
    [InlineData(10, 23, 10, 22, "", DraftSelection.NoText)]
    public void ReadAgain_WhenNothingOfItIsLeft_ItSaysSo_AndTouchesNothing(int start, int end, int from, int to, string typed, string why)
    {
        FakeWordDocument document = Draft();
        document.Select(start, end);
        using DraftSelection selection = DraftSelection.Take(document, out _)!;
        document.Range(from, to).Text = typed;
        string before = document.Everything;

        InvalidOperationException said = Assert.Throws<InvalidOperationException>(() => selection.ReadAgain(document));

        Assert.Equal(why + " Claude's answer was not put in, and the draft is as you have it.", said.Message);
        Assert.Equal(before, document.Everything);
    }

    [Fact]
    public void ADrawingThatCameToFloatOverTheSelectionMeanwhile_HoldsTheEditBack()
    {
        FakeWordDocument document = Draft();
        document.Select(0, 21);
        using DraftSelection selection = DraftSelection.Take(document, out _)!;
        document.Float(9);
        string before = document.Everything;

        Assert.Equal((false, ComposeDocument.FloatingDrawingRefusal), selection.Replace(document, "you", DraftWriteOptions.KeepEverything, out _));
        Assert.Equal(before, document.Everything);
    }

    [Fact]
    public void AMarkerFromOutsideTheSelection_IsNotWrittenAsText_AndTextAboveATableGoesAboveIt()
    {
        FakeWordDocument document = Draft();
        document.Select(16, 21);
        using (DraftSelection selection = DraftSelection.Take(document, out _)!)
        {
            Assert.True(selection.Replace(document, "you\n[[picture:1]]", DraftAnswer.Read("you", selection.Text, request: null).Options, out DraftWriteReport report).Written);
            Assert.Equal("Dear all,|Hello you|/|ab;c;;d;e;;Bye|Name|Firm|From: x||", Shown(document));
            Assert.Equal(new[] { "[[picture:1]]" }, report.UnknownTokens);
        }

        document = Draft();
        document.Select(24, 38);
        using (DraftSelection selection = DraftSelection.Take(document, out _)!)
        {
            Assert.True(selection.Replace(document, "The figures:\n[[table:2]]\nSee you", DraftWriteOptions.KeepEverything, out _).Written);
            Assert.Equal("Dear all,|Hello there|/|The figures:|ab;c;;d;e;;See you|Name|Firm|From: x||", Shown(document));
        }
    }

    [Fact]
    public void AnEditOfTheSelectionThatFailsAnywhere_IsTakenBack()
    {
        for (int change = 1; change < 50; change++)
        {
            FakeWordDocument document = Draft();
            string before = document.Everything;
            document.Select(0, 38);
            using DraftSelection selection = DraftSelection.Take(document, out _)!;
            document.FailChange = change;

            (bool written, _) = selection.Replace(
                document, "Up\n[[picture:1]]\nDown", DraftAnswer.Read("[[remove table:2]]", selection.Text, request: null).Options, out DraftWriteReport report);
            if (written)
            {
                Assert.True(change > 2);
                Assert.Equal("Up|/|Down|Name|Firm|From: x||", Shown(document));
                return;
            }

            Assert.False(report.PartlyChanged);
            Assert.Equal(before, document.Everything);
        }

        Assert.Fail("No edit went through.");
    }
}
