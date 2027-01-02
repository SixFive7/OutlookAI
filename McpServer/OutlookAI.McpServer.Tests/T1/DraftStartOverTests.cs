// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// "Draft new email", on a <see cref="FakeWordDocument"/>: the answer takes the place of all that was in the draft when the
/// button was pressed, objects and look included, and of nothing a person put in after that.
/// </summary>
public sealed class DraftStartOverTests
{
    private static DraftVersion Read(FakeWordDocument document) => new(
        ComposeDocument.ReadDraftText(document), ComposeDocument.ReadSignatureText(document), ComposeDocument.ReadThreadText(document));

    private static DraftWriteReport Write(FakeWordDocument document, DraftAnswer read)
    {
        Assert.Null(ComposeDocument.WhyNoAnswerGoesIn(document, startsOver: true));
        (bool inserted, string? error) = ComposeDocument.WriteDraftText(
            document, read.Text, DraftTextLayout.Paragraphs, read.Options, out DraftWriteReport report);
        Assert.True(inserted, error);
        return report;
    }

    [Theory]
    [InlineData("{c}{B Dear} all,|{o1}milk|{P}|{T a;b}Bye||", "Name|", null, "**New**\n- one\n- two", "<b>New</b>\no1 one\no1 two\n\nName\n\n", 2)]
    [InlineData("{o1}milk|", "Name|", "From: x|", "New\nBye", "New\nBye\nName\nFrom: x\n\n", 0)]
    [InlineData("||", "Name|", null, "New", "New\n\nName\n\n", 0)]
    [InlineData("{o1}milk|\u00A0|", "Name|", null, "New", "New\n\u00A0\nName\n\n", 0)]
    [InlineData("|\u00A0|", "Name|", "From: x|", "New", "New\n\u00A0\nName\nFrom: x\n\n", 0)]
    [InlineData("", "Name|", null, "New", "New\nName\n\n", 0)]
    [InlineData("Same|", "Name|", null, "Same", "Same\nName\n\n", 0)]
    [InlineData("{o1}milk|", null, null, "New", "New\n", 0)]
    [InlineData("{B One}|{c}two", null, null, "New\nBye", "New\nBye\n", 0)]
    [InlineData("", null, null, "New", "New\n", 0)]
    [InlineData("Old||", null, "From: x|", "New", "New\n\nFrom: x\n\n", 0)]
    [InlineData("{o1}milk|", null, "From: x|", "New", "New\n\nFrom: x\n\n", 0)]
    [InlineData("Old|{T a;b}", null, "From: x|", "New", "New\n\nFrom: x\n\n", 1)]
    [InlineData("{T a;b}", null, "From: x|", "New", "New\n\nFrom: x\n\n", 1)]
    [InlineData("Old|and {B more}", null, "{c}From: x|", "New", "New\n\nc From: x\n\n", 0)]
    public void TheAnswer_TakesThePlaceOfTheWholeDraft_AndNothingOfTheOldOnesLook(
        string draft, string? signature, string? quote, string answer, string expected, int gone)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, signature, quote);
        string before = document.Everything;
        string thread = ComposeDocument.ReadThreadText(document);

        DraftAnswer read = DraftAnswer.ReadNew(answer, sent: string.Empty, request: null);
        DraftWriteReport report = Write(document, read);

        Assert.Equal(expected, document.Formatted);
        Assert.Equal(answer, ComposeDocument.ReadDraftText(document));
        Assert.Equal((signature ?? string.Empty).TrimEnd('|'), ComposeDocument.ReadSignatureText(document));
        Assert.Equal(thread, ComposeDocument.ReadThreadText(document));
        Assert.Equal(gone, report.Removed.Count);
        Assert.Equal(gone > 0, read.Done(report).StartsWith("Done. The old draft is gone, with ", StringComparison.Ordinal));
        Assert.Equal(gone == 0, read.Done(report) == "Done!");
        Assert.Equal(1, document.UndoSteps);
        Assert.True(document.Undo(1));
        Assert.Equal(before, document.Everything);
    }

    /// <summary>As the pane does it: the call that follows is told of the picture, and the answer to that one is written around it.</summary>
    [Fact]
    public void WhatWasPutInAfterThePress_Stays_UnlessTheAnswerTakesItOut()
    {
        foreach (bool takesItOut in new[] { false, true })
        {
            FakeWordDocument document = FakeWordDocument.Draft("Old {P 320x200} text|{T a;b}|Bye|", "Name|");
            DraftRound first = DraftRound.First(Read(document), startsOver: true);
            Assert.Equal(string.Empty, first.Draft.Text);
            document.Put(0, "Look:|{P 90x90}|");

            DraftRound next = first.After("answer 1", Read(document))!;
            Assert.Equal("Look:\n[[picture:1 90x90]]", next.Draft.Text);
            Assert.Null(next.After("answer 2", Read(document)));
            DraftAnswer read = DraftAnswer.ReadNew(takesItOut ? "New\n[[remove picture:1]]\nBye" : "New\n[[picture:1]]\nBye", next.Draft.Text, null);
            DraftWriteReport report = Write(document, read);

            Assert.Equal(takesItOut ? "New\nBye\nName\n\n" : "New\n/\nBye\nName\n\n", document.Formatted);
            Assert.Equal(takesItOut ? 3 : 2, report.Removed.Count);
            Assert.Equal(takesItOut ? Array.Empty<string>() : new[] { "[[picture:1 90x90]]" }, report.Kept);
        }
    }

    /// <summary>
    /// A picture as large as the old one, put in above it: what is read of the two does not say which is the new one, so the
    /// old one stays with it. Of two that are new the answer can still take one out by its number.
    /// </summary>
    [Theory]
    [InlineData("{P 90x90}|", "{P 90x90}|", "[[picture:2 90x90]]", "New\n[[picture:2]]", 0)]
    [InlineData("{P 90x90}|", "{P 90x90}|", "[[picture:2 90x90]]", "New\n[[remove picture:2]]", 2)]
    [InlineData("Old|", "{P 90x90}|{P 90x90}|", "[[picture:1 90x90]]\n[[picture:2 90x90]]", "New\n[[picture:1]]\n[[remove picture:2]]", 1)]
    public void APicturePutInThatLooksLikeAnotherOne_StaysUnlessItIsTakenOut(string draft, string put, string told, string answer, int gone)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, "Name|");
        DraftRound first = DraftRound.First(Read(document), startsOver: true);
        document.Put(0, put);
        DraftRound next = first.After("answer 1", Read(document))!;
        Assert.Equal(told, next.Draft.Text);

        DraftWriteReport report = Write(document, DraftAnswer.ReadNew(answer, next.Draft.Text, null));

        Assert.Equal(gone, report.Removed.Count);
        Assert.Equal(2 - gone, document.Formatted.Count(c => c == '/'));
    }

    [Fact]
    public void AWriteThatFailsAnywhere_LeavesTheOldDraftAsItWas()
    {
        for (int change = 1; change < 40; change++)
        {
            FakeWordDocument document = FakeWordDocument.Draft("{c}Old|{P}|{T a;b}|Bye||", "Name|", "From: x|");
            string before = document.Everything;
            document.FailChange = change;

            DraftAnswer read = DraftAnswer.ReadNew("New\n- one", sent: string.Empty, request: null);
            (bool inserted, _) = ComposeDocument.WriteDraftText(
                document, read.Text, DraftTextLayout.Paragraphs, read.Options, out DraftWriteReport report);
            if (document.Changes < change)
            {
                Assert.True(inserted);
                Assert.True(change > 5);
                return;
            }

            Assert.False(report.PartlyChanged);
            if (inserted)
            {
                // The change that failed was one the draft can do without.
                Assert.Contains("New", document.Everything, StringComparison.Ordinal);
                Assert.DoesNotContain("Old", document.Everything, StringComparison.Ordinal);
            }
            else
            {
                Assert.Equal(before, document.Everything);
            }
        }

        Assert.Fail("No write went through.");
    }

    /// <summary>What an answer would be refused for is said before the AI works, so that nobody waits for nothing.</summary>
    [Theory]
    [InlineData("Text{F}|", null)]
    [InlineData("Text|{T a;b}", "From: x|")]
    [InlineData("Text|{P}|", null)]
    public void WhetherAnAnswerCanGoIn_IsKnownBeforeTheAIIsAsked(string draft, string? quote)
    {
        FakeWordDocument document = FakeWordDocument.Draft(draft, quote: quote);

        Assert.Null(ComposeDocument.WhyNoAnswerGoesIn(document, startsOver: false));
        Assert.Null(ComposeDocument.WhyNoAnswerGoesIn(document, startsOver: true));
        Assert.Equal(0, document.Changes);

        document.Float(2);
        Assert.Equal(ComposeDocument.FloatingDrawingRefusal, ComposeDocument.WhyNoAnswerGoesIn(document, startsOver: false));
    }

    /// <summary>
    /// Where nothing stands above the quoted mail the text goes in at its very start, and Word takes what is put there into
    /// the mark: it is the draft all the same, for the next edit too.
    /// </summary>
    [Fact]
    public void TextPutInAtTheVeryStartOfTheQuotedMail_IsNotPartOfIt()
    {
        FakeWordDocument document = FakeWordDocument.Draft(string.Empty, null, "From: x|Text|");

        Assert.True(ComposeDocument.WriteDraftText(document, "New", DraftTextLayout.Paragraphs).Inserted);

        Assert.Equal("New\n\nFrom: x\nText\n\n", document.Formatted);
        Assert.Equal(("New", "From: x\rText"), (ComposeDocument.ReadDraftText(document), ComposeDocument.ReadThreadText(document)));
    }
}
