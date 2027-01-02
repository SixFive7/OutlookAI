// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Draft text written above a signature takes the document's Normal style, as text typed in Outlook's own compose window has
/// it, with no space before or after. Otherwise it keeps the format of the signature's first paragraph, "Normal (Web)" as a
/// rule, with 5 pt before and after. The live tests read the style off real drafts
/// (<c>QuotedDraftLayout.AssertTextInTheNormalStyle</c>), because only Word knows it. These read the source, so that the step
/// stays there, runs once the signature's marker is back, leaves the signature and the characters alone and fails no draft.
/// </summary>
public sealed class DraftTextNormalStyleTests
{
    private const string Where = "ComposeDocument.cs";

    [Fact]
    public void TextWrittenAboveASignature_TakesTheNormalStyle_OnceTheSignaturesMarkerIsBack()
    {
        // One member writes into the draft, and the other runs it as one undo step and only then reports success.
        string body = MemberCode("private static DraftWriteReport WriteLookedInto(");
        string caller = MemberCode("private static (bool Inserted, string? Error) WriteDraftRegion(");
        int restored = body.IndexOf("restoredMark = bm.Add(boundary.Marker, restoreRange);", StringComparison.Ordinal);
        int styled = body.IndexOf("GiveTheWrittenTextTheNormalStyle(document, writtenEnd, objectsNow);", StringComparison.Ordinal);
        int written = caller.IndexOf("written = WriteLookedInto(", StringComparison.Ordinal);
        int done = caller.LastIndexOf("(true, null)", StringComparison.Ordinal);
        Assert.True(restored > 0, "WriteLookedInto no longer puts the signature's marker back where this test expects it");
        Assert.True(styled > restored, "the text must take the Normal style after the signature's marker is back over the signature");
        Assert.True(written > 0 && done > written, "the Normal style must be given before the write reports success");

        // Text only - an HTML body keeps the styles Word's converter gave its headings, lists and tables - and only
        // above a signature: with no signature the text already is in the paragraph typed text would be in.
        int guard = body.LastIndexOf("if (text != null && layout == DraftTextLayout.LineBreaks && boundary.Marker == SignatureBookmark)", styled, StringComparison.Ordinal);
        Assert.True(guard > restored, "the Normal style must be given to a text body written above a signature, and only to that");
    }

    [Fact]
    public void TheNormalStyle_ReachesOnlyTheWrittenParagraphs_AndSetsNoFontOfItsOwn()
    {
        string body = MemberCode("private static void GiveTheWrittenTextTheNormalStyle(");

        // The signature starts where the text ends, and a range ending there still reaches its first paragraph.
        Assert.Contains("if ((int)((dynamic)range!).End > writtenEnd)", body, StringComparison.Ordinal);
        Assert.Contains("continue;", body, StringComparison.Ordinal);

        // Word's built-in Normal, by its constant: its name differs with the user's language.
        Assert.Contains(".Style = WdStyleNormal;", body, StringComparison.Ordinal);
        Assert.Equal(-1, ComposeDocument.WdStyleNormal);

        // The direct paragraph formatting the text took along goes. No font is set here: above a signature in a font of its own
        // the text has the Normal style's font all the same (LiveDraftOptionsTests).
        Assert.Contains("((dynamic)paragraph).Reset();", body, StringComparison.Ordinal);
        Assert.DoesNotContain("Font", body, StringComparison.Ordinal);
    }

    [Fact]
    public void TheNormalStyle_NeverFailsTheWriteItFollows()
    {
        string body = MemberCode("private static void GiveTheWrittenTextTheNormalStyle(");

        // The text is in the draft already, and the write does not fail over its spacing.
        Assert.Contains("catch (Exception ex) when (ComObjects.IsCallFailure(ex))", body, StringComparison.Ordinal);
        Assert.DoesNotContain("throw", body, StringComparison.Ordinal);
        Assert.Contains("ComObjects.Release(paragraphs);", body, StringComparison.Ordinal);
        Assert.Contains("ComObjects.Release(paragraph);", body, StringComparison.Ordinal);
    }

    private static string MemberCode(string declaration)
    {
        string path = Path.GetFullPath(Path.Combine(RepoPaths.TestProjectDir(), "..", "OutlookAI.Core", "AddIn", Where));
        return SourceText.CodeOnly(SourceText.MemberBody(SourceText.Lines(File.ReadAllText(path)), declaration, "        ", Where));
    }
}
