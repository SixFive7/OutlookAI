// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The live tests read a draft's layout through its inspector without activating that, and activate ("promote") one only where
/// they say why. Loops that opened each new draft again and activated its inspector crashed Outlook after 46 to 290 drafts, in
/// mso40uiwin32client.dll (Office LTSC 2024). These read the sources, so that no promotion comes back into the readers, nor
/// stands anywhere else in the live tests without its reason beside it.
/// </summary>
public sealed class DraftReadPromotionTests
{
    /// <summary>The marker every kept promotion carries, in its member's documentation or in a comment before the call.</summary>
    private const string KeptMarker = "PROMOTED ON PURPOSE";

    /// <summary>
    /// Every member of the live tests that may promote an inspector, by class: the readers of Outlook's own signature
    /// engine, which were measured through promoted windows; the one test of the promoted read and the hunt's
    /// reproduction of the crash; the hunt's shown windows; and the windowless cells that measure the promotion itself.
    /// A new one needs its reason beside it, under the marker, and its place here.
    /// </summary>
    private static readonly (string Class, string Member)[] KeptPromotions =
    {
        ("LiveOutlookTestMailer", "ReadSignatureEngine"),
        ("LiveOutlookTestMailer", "ReadOutlookOwnSignature"),
        ("LiveOutlookTestMailer", "ReadDraftLookPromoted"),
        ("LiveComposeDrafts", "ReadLookOfPromoted"),
        ("LiveHuntDerivedDraftTests", "ShowAndClose"),
        ("LiveQ149WindowlessComposeTests", "PromoteOnce"),
    };

    [Theory]
    [InlineData("LiveComposeDrafts", "internal static (List<WordParagraphLook>? Look, string? Failure) ReadLookOf(")]
    [InlineData("LiveComposeDrafts", "private static (List<WordParagraphLook>? Look, string? Failure) ReadLookThrough(")]
    [InlineData("LiveOutlookTestMailer", "public static IReadOnlyList<WordParagraphLook> ReadDraftLook(")]
    [InlineData("LiveOutlookTestMailer", "public static (IReadOnlyList<WordParagraphLook> Look, WordStyleFacts Normal) ReadDraftLayout(")]
    [InlineData("LiveOutlookTestMailer", "private static object DraftEditorReadDirectly(")]
    [InlineData("LiveOutlookTestMailer", "private static IReadOnlyList<WordParagraphLook> ReadDraftLookThrough(")]
    public void TheLayoutReaders_NeverPromoteNorActivate(string type, string declaration)
    {
        string body = SourceText.CodeOnly(SourceText.MemberBody(SourceText.Lines(SourceText.LiveSource(type)), declaration, "    ", type));

        Assert.DoesNotContain("PromoteForWordEditor(", body, StringComparison.Ordinal);
        Assert.DoesNotContain(".Activate(", body, StringComparison.Ordinal);
        Assert.DoesNotContain("ObtainWordEditor(", body, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("LiveComposeDrafts", "internal static (List<WordParagraphLook>? Look, string? Failure) ReadLookOf(")]
    [InlineData("LiveOutlookTestMailer", "private static object DraftEditorReadDirectly(")]
    public void TheLayoutReaders_ReadTheEditorDirectly_AsTheProductsDirectRouteDoes(string type, string declaration)
    {
        string body = SourceText.CodeOnly(SourceText.MemberBody(SourceText.Lines(SourceText.LiveSource(type)), declaration, "    ", type));

        Assert.Contains("ReadEditor(", body, StringComparison.Ordinal);
        Assert.Contains("ComposeSurface.DirectReadBudgetMilliseconds", body, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("public static IReadOnlyList<WordParagraphLook> ReadDraftLook(")]
    [InlineData("public static (IReadOnlyList<WordParagraphLook> Look, WordStyleFacts Normal) ReadDraftLayout(")]
    public void TheMailersLayoutReaders_HaveTheirEditorReadDirectly(string declaration)
    {
        string body = SourceText.CodeOnly(SourceText.MemberBody(SourceText.Lines(SourceText.LiveSource("LiveOutlookTestMailer")), declaration, "    ", "LiveOutlookTestMailer"));

        Assert.Contains("DraftEditorReadDirectly", body, StringComparison.Ordinal);
    }

    [Fact]
    public void EveryPromotionInTheLiveTests_IsAKeptOne_WithItsReasonBesideIt()
    {
        string dir = Path.Combine(RepoPaths.TestProjectDir(), "T2");
        List<string> found = new();
        foreach (string type in Directory.GetFiles(dir, "*.cs").Select(SourceText.TypeIn).Distinct())
        {
            IReadOnlyList<(string Name, string Text)> members = SourceText.Members(SourceText.LiveSource(type));
            for (int i = 0; i < members.Count; i++)
            {
                string member = members[i].Name;
                string[] lines = SourceText.Lines(members[i].Text);
                int call = Array.FindIndex(lines, l => !IsComment(l) && l.Contains("PromoteForWordEditor(", StringComparison.Ordinal));
                if (call < 0)
                {
                    continue;
                }

                found.Add(type + " " + member);
                Assert.True(
                    KeptPromotions.Contains((type, member)),
                    type + ", in " + member + ", promotes an inspector: read the editor directly, or say why it must"
                        + " promote under '" + KeptMarker + "' and add the member to " + nameof(KeptPromotions) + " (runbook 4.15)");

                // A member's documentation stands at the end of the one before it.
                IEnumerable<string> documentation = SourceText.Lines(members[i - 1].Text).Reverse().TakeWhile(IsComment);
                Assert.True(
                    documentation.Concat(lines[..call]).Any(l => l.Contains(KeptMarker, StringComparison.Ordinal)),
                    type + ", in " + member + ": a kept promotion says why under '" + KeptMarker + "', in its member's documentation or before the call");
            }
        }

        // Every kept one is still there: a list that names a member which no longer promotes has stopped saying anything.
        foreach ((string type, string member) in KeptPromotions)
        {
            Assert.Contains(type + " " + member, found);
        }
    }

    private static bool IsComment(string line) => line.TrimStart().StartsWith("//", StringComparison.Ordinal);
}
