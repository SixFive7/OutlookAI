// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Q222 (a), decided on the maintainer's behalf on 2026-11-30: draft text written above a signature takes the
/// document's Normal style, as text typed into Outlook's own compose window does (Q211 (b), measured 2026-11-18: Normal,
/// no space before or after). Before, it took the signature's first paragraph's format - "Normal (Web)", 5 pt before
/// and after - and so did the blank line under it. Word is needed to see a style, so the live tests read it off real
/// drafts (<c>QuotedDraftLayout.AssertTextInTheNormalStyle</c>); these read the source, so the step cannot go missing,
/// run before the signature's marker is back, reach the signature, change the text's characters, or fail a draft.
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

        // The direct paragraph formatting the text took along goes. No font is set here: the live test of a signature in
        // a font of its own reads the text in the Normal style's font all the same (LiveDraftOptionsTests).
        Assert.Contains("((dynamic)paragraph).Reset();", body, StringComparison.Ordinal);
        Assert.DoesNotContain("Font", body, StringComparison.Ordinal);
    }

    [Fact]
    public void TheNormalStyle_NeverFailsTheWriteItFollows()
    {
        string body = MemberCode("private static void GiveTheWrittenTextTheNormalStyle(");

        // A COM failure here leaves the text as written: the draft must not drop to the HTML fallback over spacing.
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
