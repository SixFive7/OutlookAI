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

        Assert.Equal((true, null), OneUndoStep.Run(draft, "AI edit", () => WriteAnswer(draft)));

        Assert.StartsWith("New\rwords\r", draft.Content.Text, StringComparison.Ordinal);
        Assert.Equal(1, draft.UndoSteps);
        Assert.True(draft.Undo(1));
        Assert.Equal(before, draft.Everything);
    }

    [Fact]
    public void WithoutIt_AnAnswerIsMoreStepsThanOne_AsItIsWhereWordGivesNoRecord()
    {
        FakeWordDocument alone = FakeWordDocument.Draft("Old words|", Signature);
        Assert.True(WriteAnswer(alone).Inserted);
        Assert.True(alone.UndoSteps > 1);

        FakeWordDocument noRecord = FakeWordDocument.Draft("Old words|", Signature);
        _ = noRecord.FailReads.Add("UndoRecord");
        Assert.Equal((true, null), OneUndoStep.Run(noRecord, "AI edit", () => WriteAnswer(noRecord)));
        Assert.Equal(alone.UndoSteps, noRecord.UndoSteps);
        Assert.Equal(alone.Everything, noRecord.Everything);
    }

    [Fact]
    public void ASignaturePutIn_IsOneUndoStep()
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        string dutch = folder.Write("NL.htm", "<html><body><p>Met vriendelijke groet,</p><p>Jane</p></body></html>", Encoding.ASCII);
        FakeWordDocument draft = FakeWordDocument.Draft("Old words|", Signature);
        string before = draft.Everything;

        Assert.Equal((true, null), OneUndoStep.Run(draft, "AI signature", () => ComposeDocument.ApplySignature(draft, dutch)));

        Assert.Equal("Met vriendelijke groet,\rJane", ComposeDocument.ReadSignatureText(draft));
        Assert.Equal(1, draft.UndoSteps);
        Assert.True(draft.Undo(1));
        Assert.Equal(before, draft.Everything);
    }

    /// <summary>What the person types afterwards is a step of their own, also after a change that threw.</summary>
    [Fact]
    public void TheRecordEndsWithTheChange_AlsoWhenItThrows()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("Old words|", Signature);

        Assert.Throws<IOException>(() => OneUndoStep.Run<bool>(draft, "AI edit", () =>
        {
            draft.Range(0, 3).Text = "Odd";
            throw new IOException("the disk is full");
        }));
        draft.Range(0, 0).Text = "Typed. ";

        Assert.Equal(2, draft.UndoSteps);
        Assert.True(draft.Undo(1));
        Assert.StartsWith("Odd words\r", draft.Content.Text, StringComparison.Ordinal);
    }

    /// <summary>The add-in is built only on the maintainer's workstation, never on the build VM, so this reads its source.</summary>
    [Fact]
    public void ThePanesTwoWrites_AreOneStepEach()
    {
        string source = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs"));

        Assert.Matches(@"OneUndoStep\.Run\(doc, ""AI edit"", \(\) => ComposeDocument\.WriteDraftText\(", source);
        Assert.Matches(@"OneUndoStep\.Run\(capturedDoc, ""AI signature"", \(\) =>\s*\{\s*var put = ComposeDocument\.ApplySignature\(", source);
        Assert.Equal(2, source.Split("ComposeDocument.WriteDraftText(").Length + source.Split("ComposeDocument.ApplySignature(").Length - 2);
    }
}
