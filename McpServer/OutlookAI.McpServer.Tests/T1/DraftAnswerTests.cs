// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What the pane tells the AI about the markers in a draft, and what it reads in an answer (<see cref="DraftAnswer"/>).</summary>
public sealed class DraftAnswerTests
{
    [Fact]
    public void ARequest_ExplainsTheFormat_AndTheMarkersOnlyWhenTheDraftHasOne()
    {
        Assert.Contains("**bold**, *italic*, [text](https://address)", DraftAnswer.Rules(null), StringComparison.Ordinal);
        Assert.DoesNotContain("[[", DraftAnswer.Rules("Dear all, see [1] and [[2]]"), StringComparison.Ordinal);

        string rules = DraftAnswer.Rules("Dear all,\r[[picture:1]]\rBye");

        // Every kind a draft can hold is explained, and a removal written as the rules teach it is read as one.
        foreach (string word in new[] { "picture", "object", "chart", "drawing", "table", "equation" })
        {
            Assert.Contains("[[" + word + ":", rules, StringComparison.Ordinal);
        }

        Assert.Equal(new[] { "picture:1" }, DraftAnswer.Read(rules, sent: null, request: null).Remove);
    }

    [Fact]
    public void ARequestForTheSelection_AsksForTheMarkersInItAlone()
    {
        const string Draft = "Dear all,\r[[picture:1 320x200]]\r[[chart:2]]\rBye";

        Assert.Contains("Repeat each marker once, in the draft's own order", DraftAnswer.Rules(Draft), StringComparison.Ordinal);
        Assert.Contains("Repeat each marker that stands in that part once", DraftAnswer.Rules(Draft, "[[chart:2]]\rBye"), StringComparison.Ordinal);
        Assert.Contains("no marker stands in it", DraftAnswer.Rules(Draft, "Bye"), StringComparison.Ordinal);
    }

    private static string Done(DraftWriteReport report) => DraftAnswer.Read(null, null, null).Done(report);

    [Fact]
    public void WhatThePaneSays_KeepsWhatWasTakenOut_WhenASignatureFollows_AndTellsOfTextInAnotherPlace()
    {
        DraftWriteReport report = new(
            Array.Empty<string>(), new[] { "[[picture:1 320x200]]", "[[table:2 with 2 pictures and 1 chart holding: a | b]]" }, 4, Array.Empty<int>(),
            Array.Empty<string>(), false);
        string took = Done(report);

        Assert.Equal(
            "Done. The AI took 1 picture and 1 table out of your draft, with 2 pictures and 1 chart in it; Ctrl+Z brings them back.", took);
        Assert.Equal(
            took + " After that it chose the signature \"Work\", which takes one Ctrl+Z of its own.", DraftAnswer.WithSignature(took, "Work"));
        Assert.Equal(
            "Done. The old draft is gone, with 1 picture and 1 table in it; Ctrl+Z brings it back.",
            DraftAnswer.ReadNew(null, null, null).Done(report));
        Assert.Equal("The AI chose the signature \"Work\".", DraftAnswer.WithSignature(Done(DraftWriteReport.Nothing), "Work"));
        Assert.Equal(
            "Done. The AI wanted a picture, table or other object in another place, and those are not moved: check the text around them.",
            Done(new DraftWriteReport(Array.Empty<string>(), Array.Empty<string>(), 0, new[] { 1 }, Array.Empty<string>(), false)));
    }

    [Theory]
    [InlineData("One\n[[remove picture:1]]\nTwo", "One\nTwo", "picture:1")]
    [InlineData("One\r\n[[Remove Table:2 holding: a | b]]\r\nTwo", "One\r\nTwo", "table:2")]
    [InlineData("One [[remove chart:3]]two\n[[remove chart:3]]", "One two\n", "chart:3")]
    [InlineData("One\n[[picture:1]]\nTwo", "One\n[[picture:1]]\nTwo", null)]
    [InlineData("[[remove the picture]]", "[[remove the picture]]", null)]
    [InlineData(null, "", null)]
    public void AnAnswer_IsItsText_AndWhatItTakesOut(string? answer, string text, string? removed)
    {
        DraftAnswer read = DraftAnswer.Read(answer, sent: null, request: null);

        Assert.Equal(text, read.Text);
        Assert.Equal(removed == null ? Array.Empty<string>() : new[] { removed }, read.Remove);
    }

    [Theory]
    [InlineData("See [the form](https://example.com/f).", "See [the form](https://example.com/f) (https://example.com/f).")]
    [InlineData("See [the offer](https://example.com/offer) and [us](mailto:us@example.com)", "See [the offer](https://example.com/offer) and [us](mailto:us@example.com)")]
    [InlineData("See https://example.com/f", "See https://example.com/f")]
    [InlineData("See [our site](https://www.example.com/) or [Anna](mailto:Anna@example.com)", "See [our site](https://www.example.com/) or [Anna](mailto:Anna@example.com)")]
    [InlineData("See [it](https://example.com/off)", "See [it](https://example.com/off) (https://example.com/off)")]
    [InlineData("See [it](https://example.com)", "See [it](https://example.com) (https://example.com)")]
    [InlineData("See [it](https://example.com/a_(b)).", "See [it](https://example.com/a_(b)) (https://example.com/a_(b)).")]
    public void ALinkNobodyAskedFor_ShowsWhereItGoes(string answer, string text)
    {
        Assert.Equal(text, DraftAnswer.Read(
            answer, sent: "Look at [it](https://example.com/offer)", request: "Link our address, mailto:us@example.com, our site to www.example.com, and my name to anna@example.com.").Text);
    }

    [Fact]
    public void WhatTheAnswerTakesOut_Goes_ANameItMiscountedDoesNotWithholdItsText_AndThePaneSaysWhatWent()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Hello|{P}|{T a;b}|Bye|", "Name|");
        string before = document.Everything;
        DraftAnswer read = DraftAnswer.Read(
            "New\n[[picture:1]]\n[[remove table:2]]\n[[remove chart:7]]\nEnd", ComposeDocument.ReadDraftText(document), request: null);

        (bool inserted, string? error) = ComposeDocument.WriteDraftText(
            document, read.Text, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true, read.Options, out DraftWriteReport report);

        Assert.True(inserted, error);
        Assert.Equal("New\r/\rEnd\rName\r\r", document.Content.Text);
        Assert.Equal("Done. The AI took 1 table out of your draft; Ctrl+Z brings it back.", read.Done(report));
        Assert.Equal("Done!", read.Done(DraftWriteReport.Nothing));
        Assert.True(document.Undo(1));
        Assert.Equal(before, document.Everything);
    }

    /// <summary>"Take the picture out" can bring the line that does so and no text: that empties no mail.</summary>
    [Theory]
    [InlineData("[[remove picture:1]]", null)]
    [InlineData("\n[[remove picture:1]]\n \n", null)]
    [InlineData("[[title: Lunch]]\n[[remove picture:1]]", "Lunch")]
    public void AnAnswerThatOnlyTakesSomethingOut_LeavesTheText(string answer, string? title)
    {
        FakeWordDocument document = FakeWordDocument.Draft("Hello|{P}|Bye|", "Name|");
        string before = document.Everything;
        DraftAnswer read = DraftAnswer.Read(answer, ComposeDocument.ReadDraftText(document), request: null);

        (bool written, string? error) = read.PutIn(document, selection: null, out DraftWriteReport report);

        Assert.True(written, error);
        Assert.Equal(title, read.Title);
        Assert.Matches("^Hello\r+Bye\rName\r\r$", document.Content.Text);
        Assert.Equal("Done. The AI took 1 picture out of your draft; Ctrl+Z brings it back.", read.Done(report));
        Assert.True(document.Undo(1));
        Assert.Equal(before, document.Everything);
    }

    [Theory]
    [InlineData("[[remove picture:2]]", "^Dear all,\rHello / there\r+Bye\rName\r\r$")]
    [InlineData("[[remove picture:1]]", "^Dear all,\rHello {1,2}there\r/\rBye\rName\r\r$")]
    public void AnAnswerThatOnlyTakesSomethingOutOfTheSelection_LeavesItsText(string answer, string left)
    {
        FakeWordDocument document = FakeWordDocument.Draft("Dear all,|Hello {P} there|{P}|Bye|", "Name|");
        string before = document.Everything;
        document.Select(10, 25);
        using DraftSelection selection = DraftSelection.Take(document, out _)!;
        Assert.Equal("Hello [[picture:1]] there\n[[picture:2]]", selection.Text);

        (bool written, string? error) = DraftAnswer.Read(answer, selection.Text, request: null).PutIn(document, selection, out DraftWriteReport report);

        Assert.True(written, error);
        Assert.Matches(left, document.Content.Text);
        Assert.Single(report.Removed);
        Assert.True(document.Undo(1));
        Assert.Equal(before, document.Everything);
    }

    /// <summary>A new draft takes the place of the old one, so without text it would leave an empty mail.</summary>
    [Fact]
    public void ANewDraftWithoutText_LeavesTheOldOne()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Hello|{P}|Bye|", "Name|");
        string before = document.Everything;

        (bool written, string? error) = DraftAnswer.ReadNew("[[remove picture:1]]", ComposeDocument.ReadDraftText(document), request: null)
            .PutIn(document, selection: null, out DraftWriteReport report);

        Assert.False(written);
        Assert.Equal("Could not update the draft: Claude wrote no text. It is as it was.", report.Explain(error!));
        Assert.Equal(before, document.Everything);
    }

    [Fact]
    public void NothingIsTakenOut_WhenTheDraftGotAnotherTableWhileTheAIWasAtWork()
    {
        // What the AI read as table 1 is table 2 by now, and the number is all it named.
        string sent = ComposeDocument.ReadDraftText(FakeWordDocument.Draft("Hello|{T a;b}|Bye|", "Name|"));
        FakeWordDocument document = FakeWordDocument.Draft("Hello|{T own;own}|{T a;b}|Bye|", "Name|");

        (bool inserted, string? error) = ComposeDocument.WriteDraftText(
            document, "New", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true,
            DraftAnswer.Read("[[remove table:1]]\nNew", sent, request: null).Options, out DraftWriteReport report);

        Assert.True(inserted, error);
        Assert.Empty(report.Removed);
        Assert.Equal(2, report.Kept.Count);
    }

    [Fact]
    public void AFailedWrite_SaysWhy_AndHowTheDraftStandsNow()
    {
        Assert.Equal(
            "Could not update the draft: the selected text changed. It is as it was.", DraftWriteReport.Nothing.Explain("the selected text changed."));
        Assert.Equal(
            "Could not update the draft: Outlook refused a step (COMException 0x800A1066). It may be partly changed: check it before you send it.",
            DraftWriteReport.Failed(partlyChanged: true).Explain("COMException 0x800A1066"));
    }
}
