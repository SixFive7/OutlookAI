// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// One Ctrl+Z for one answer of the AI pane (<see cref="OneUndoStep"/>), on a <see cref="FakeWordDocument"/>, which counts
/// undo steps and knows Word's undo record. That Word's own record brings a draft back in one step was measured in Outlook's
/// compose window on 2026-12-26.
/// </summary>
public sealed class OneUndoStepTests
{
    private const string Signature = "Kind regards,|Jane|";

    private static (bool Inserted, string? Error) WriteAnswer(FakeWordDocument draft) =>
        ComposeDocument.WriteDraftText(draft, "New\nwords", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true);

    [Theory]
    [InlineData(Signature)]
    [InlineData(null)]
    public void AnAnswerInTheDraft_IsOneUndoStep_AndItsUndoBringsTheDraftBack(string? signature)
    {
        FakeWordDocument draft = FakeWordDocument.Draft("Old words|", signature);
        string before = draft.Everything;

        Assert.Equal((true, null), WriteAnswer(draft));

        Assert.StartsWith("New\rwords\r", draft.Content.Text, StringComparison.Ordinal);
        Assert.Equal(1, draft.UndoSteps);
        Assert.True(draft.Undo(1));
        Assert.Equal(before, draft.Everything);
    }

    [Fact]
    public void WhereWordGivesNoRecord_AnAnswerIsMoreStepsThanOne_AndStandsAllTheSame()
    {
        FakeWordDocument recorded = FakeWordDocument.Draft("Old words|", Signature);
        Assert.True(WriteAnswer(recorded).Inserted);

        FakeWordDocument noRecord = FakeWordDocument.Draft("Old words|", Signature);
        _ = noRecord.FailReads.Add("UndoRecord");
        Assert.Equal((true, null), WriteAnswer(noRecord));
        Assert.True(noRecord.UndoSteps > 1);
        Assert.Equal(recorded.Everything, noRecord.Everything);
    }

    [Fact]
    public void ASignaturePutIn_IsOneUndoStep()
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        string dutch = folder.Write("NL.htm", "<html><body><p>Met vriendelijke groet,</p><p>Jane</p></body></html>", Encoding.ASCII);
        FakeWordDocument draft = FakeWordDocument.Draft("Old words|", Signature);
        string before = draft.Everything;

        Assert.Equal((true, null), ComposeDocument.ApplySignatureAsOneStep(draft, dutch, out _));

        Assert.Equal("Met vriendelijke groet,\rJane", ComposeDocument.ReadSignatureText(draft));
        Assert.Equal(1, draft.UndoSteps);
        Assert.True(draft.Undo(1));
        Assert.Equal(before, draft.Everything);
    }

    /// <summary>
    /// The pictures Word links to a signature's folder are embedded, so that they leave with the mail. Until 2026-12-29 every
    /// linked picture of the document was, the quoted mail's too, which are another person's and may be on the web.
    /// </summary>
    [Fact]
    public void ThePicturesEmbedded_AreTheOnesOfTheSignature_AndNeverTheQuotedMails()
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        string dutch = folder.Write("NL.htm", "<html><body><p>Jane</p></body></html>", Encoding.ASCII);
        FakeWordDocument draft = FakeWordDocument.Draft("See {P 40x40}.|", Signature, "From: A.|{P 20x20}|");
        draft.Linked.UnionWith(new[] { 1, 2 });

        Assert.Equal((true, null), ComposeDocument.ApplySignatureAsOneStep(draft, dutch, out _));
        Assert.Equal(new[] { 1, 2 }, draft.Linked);

        // The mail server writes the draft's text anew, which Word drops a linked picture from: what stands there is embedded.
        Assert.Equal(1, ComposeDocument.EmbedLinkedPictures(draft));
        Assert.Equal(new[] { 2 }, draft.Linked);
        Assert.Equal(0, ComposeDocument.EmbedLinkedPictures(draft));

        FakeWordDocument alone = FakeWordDocument.Draft("See {P 40x40}.|", "Jane|{P 30x30}");
        alone.Linked.UnionWith(new[] { 1, 2 });
        Assert.Equal(2, ComposeDocument.EmbedLinkedPictures(alone));
    }

    /// <summary>A change that threw is taken back, and what the person types afterwards is a step of their own.</summary>
    [Fact]
    public void TheRecordEndsWithTheChange_AlsoWhenItThrows()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("Old words|", Signature);

        Action change = () =>
        {
            draft.Range(0, 3).Text = "Odd";
            throw new NotSupportedException("a fault of our own");
        };
        Assert.Throws<NotSupportedException>(() => OneUndoStep.Run(draft, "AI edit", change));
        Assert.Equal(0, draft.UndoSteps);
        draft.Range(0, 0).Text = "Typed. ";
        draft.Range(0, 0).Text = "And this. ";

        Assert.Equal(2, draft.UndoSteps);
        Assert.True(draft.Undo(1));
        Assert.StartsWith("Typed. Old words\r", draft.Content.Text, StringComparison.Ordinal);
    }

    /// <summary>
    /// <c>update_draft</c> in an open window: a signature and a body are one step, and when the second fails both go back. A
    /// change of its own afterwards is a step of its own again.
    /// </summary>
    [Fact]
    public void AChangeMadeOfOthers_IsOneStep_AndGoesBackWhole()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("Old words|", Signature);
        string before = draft.Everything;

        Assert.Null(OneUndoStep.Run(draft, "OutlookAI", () => Both(null)).Error);
        Assert.StartsWith("New\rwords\r", draft.Content.Text, StringComparison.Ordinal);
        Assert.Empty(ComposeDocument.ReadSignatureText(draft));
        Assert.Equal(1, draft.UndoSteps);
        Assert.True(draft.Undo(1));
        Assert.Equal(before, draft.Everything);

        OneUndoStep.Outcome failed = OneUndoStep.Run(draft, "OutlookAI", () => Both("no more"));
        Assert.Equal(("no more", false), (failed.Error, failed.PartlyChanged));
        Assert.Equal(before, draft.Everything);
        Assert.Equal(0, draft.UndoSteps);

        Assert.True(WriteAnswer(draft).Inserted);
        Assert.Equal(1, draft.UndoSteps);

        string? Both(string? failure)
        {
            Assert.True(ComposeDocument.RemoveSignature(draft).Removed);
            Assert.True(WriteAnswer(draft).Inserted);
            return failure;
        }
    }

    /// <summary>
    /// <c>update_draft</c> in a window the person types on in: his keys come between any two of its calls. A refused change is
    /// taken back, and never the one before it, which is saved: until 2026-12-31 the steps were undone until the text was that of
    /// right before the call, which none of them was once a key came after it, because Word undoes that together with the keys
    /// before it.
    /// </summary>
    [Theory]
    [InlineData("begin")]
    [InlineData("end")]
    [InlineData("undo")]
    [InlineData("begin undo")]
    [InlineData("begin end undo")]
    public void AChangeThatFailsWhileThePersonTypes_IsTakenBack_AndNeverTheOneBeforeIt(string when)
    {
        FakeWordDocument draft = FakeWordDocument.Draft("Oldest words|", Signature);
        Assert.True(WriteAnswer(draft).Inserted);
        string kept = draft.Content.Text;
        draft.Type(0, "q");
        int undone = 0;
        draft.Meanwhile = moment =>
        {
            if (when.Contains(moment, StringComparison.Ordinal) && (moment != "undo" || ++undone == 1))
            {
                draft.Type(0, "q");
            }
        };

        OneUndoStep.Outcome failed = OneUndoStep.Run(draft, "OutlookAI", () =>
        {
            Assert.True(ComposeDocument.WriteDraftText(draft, "Asked", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true).Inserted);
            return "the user typed";
        });

        Assert.Equal(("the user typed", false), (failed.Error, failed.PartlyChanged));
        Assert.Equal(kept, draft.Content.Text.TrimStart('q'));
        Assert.StartsWith(when.Contains("begin", StringComparison.Ordinal) ? "qq" : "q", draft.Content.Text, StringComparison.Ordinal);
        Assert.Equal(Signature.TrimEnd('|').Replace('|', '\r'), ComposeDocument.ReadSignatureText(draft));
    }

    /// <summary>
    /// A key after every single undo, as from somebody who types faster than a program can undo: then no step below them is
    /// ever reached. The change stands and is said to, without its mark, and the change before it has not come in its place.
    /// </summary>
    [Fact]
    public void AFailedChangeThatIsTypedOnFasterThanItIsUndone_Stands_AndNothingOlderComesInItsPlace()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("Oldest words|", Signature);
        Assert.True(WriteAnswer(draft).Inserted);
        string asked = string.Empty;
        draft.Meanwhile = moment =>
        {
            if (moment != "begin")
            {
                draft.Type(0, "q");
            }
        };

        OneUndoStep.Outcome failed = OneUndoStep.Run(draft, "OutlookAI", () =>
        {
            Assert.True(ComposeDocument.WriteDraftText(draft, "Asked", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true).Inserted);
            asked = draft.Content.Text;
            return "the user typed";
        });

        Assert.Equal(("the user typed", true), (failed.Error, failed.PartlyChanged));
        Assert.Equal(asked, draft.Content.Text.Replace("q", string.Empty, StringComparison.Ordinal));
        Assert.DoesNotContain(OneUndoStep.Mark, draft.Everything, StringComparison.Ordinal);
    }

    /// <summary>Without its own mark in the record nobody knows which step is the change's, so none is undone and it says so.</summary>
    [Fact]
    public void AFailedChangeWhoseRecordHasEnded_Stands_AndNoStepIsUndone()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("Oldest words|", Signature);
        Assert.True(WriteAnswer(draft).Inserted);
        string asked = string.Empty;

        OneUndoStep.Outcome failed = OneUndoStep.Run(draft, "OutlookAI", () =>
        {
            Assert.True(ComposeDocument.WriteDraftText(draft, "Asked", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true).Inserted);
            asked = draft.Everything;
            draft.Application.UndoRecord.EndCustomRecord();
            return "no more";
        });

        Assert.Equal(("no more", true), (failed.Error, failed.PartlyChanged));
        Assert.Equal(asked, draft.Everything);
    }

    /// <summary>The add-in is built only on the maintainer's workstation, never on the build VM, so this reads its source.</summary>
    [Fact]
    public void WhatThePaneWrites_GoesThroughTheWritesThatAreOneStep()
    {
        string source = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));

        foreach (string write in new[] { "ComposeDocument.WriteDraftText(", "selection.Replace(", "ComposeDocument.ApplySignatureAsOneStep(" })
        {
            Assert.Equal(2, source.Split(write).Length);
        }

        foreach (string other in new[] { "ComposeDocument.ApplySignature(", "ComposeDocument.WriteDraftHtml(", "ComposeDocument.RemoveSignature(" })
        {
            Assert.DoesNotContain(other, source, StringComparison.Ordinal);
        }
    }
}
