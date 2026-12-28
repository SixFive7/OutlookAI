using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// 224 (a), decided 2026-11-30: the add-in starts a Claude Code process for a request, and for nothing else. Until
/// then every request started one more, ahead of the next, and a change of model in the settings did too (Q182 (a)
/// had already taken the one at Outlook's start). Given no prompt, Claude Code sent the bare "-" to the model a few
/// seconds later and exited - a model request for nothing, after 221 of the add-in's 227 actions measured on
/// 2026-12-15. The add-in is built only on the maintainer's workstation, so this reads its source, as
/// <see cref="TaskPaneSignatureChoiceTests"/> does; T2 <c>LivePaneTests</c> drives the pane, and checks that no
/// Claude Code process is left running once its requests are answered.
/// </summary>
public sealed class ClaudeServiceProcessTests
{
    private const string ServicePath = "Services/ClaudeServices.cs";

    private static string[] ServiceLines() =>
        SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Services", "ClaudeServices.cs")));

    [Fact]
    public void AClaudeCodeProcess_IsStartedByARequestAlone()
    {
        string[] lines = ServiceLines();
        string code = SourceText.CodeOnly(string.Join("\n", lines));

        // One call, and it is the request's own; Core's ClaudeProcess is the only class the build lets start it.
        Assert.Equal(1, Occurrences(code, "new ClaudeProcess("));
        Assert.DoesNotContain("Process.Start(", code, StringComparison.Ordinal);
        string request = SourceText.CodeOnly(SourceText.MemberBody(lines, "private static string ExecutePrompt(", "        ", ServicePath));
        Assert.Equal(1, Occurrences(request, "new ClaudeProcess("));
        Assert.Contains("ClaudeWorkFolder.Prepare()", request, StringComparison.Ordinal);
    }

    /// <summary>
    /// "Draft new email" starts over: the maintainer's words of 2026-12-26 are that what is in the draft "would poison
    /// the context". So neither the draft nor the earlier turns go into its request, and a draft that holds something is
    /// asked about before anything is cleared.
    /// </summary>
    [Fact]
    public void ANewDraftSendsNeitherTheDraftNorTheEarlierTurns_AndAsksBeforeItClearsThem()
    {
        const string panePath = "TaskPane/AITaskPane.cs";
        string[] pane = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        string click = SourceText.CodeOnly(SourceText.MemberBody(pane, "private async void btnDraft_Click(", "        ", panePath));
        int asks = click.IndexOf("if (!MayReplaceDraft())", StringComparison.Ordinal);
        int clears = click.IndexOf("_editHistory.Clear();", StringComparison.Ordinal);
        int marks = click.IndexOf("_freshDraft = true;", StringComparison.Ordinal);
        Assert.True(asks >= 0 && asks < clears && clears < marks && marks < click.IndexOf("await ProcessAction(", StringComparison.Ordinal), click);

        string action = SourceText.CodeOnly(SourceText.MemberBody(pane, "private async Task ProcessAction(", "        ", panePath));
        Assert.Contains("string sentDraft = freshDraft ? \"\" : draftText;", action, StringComparison.Ordinal);
        Assert.Matches(@"ClaudeService\.ProcessEmailAsync\(\s*actionLabel, _editHistory,\s*sentDraft, signatureText, threadText, selectedText, stop, progress\)", action);
    }

    /// <summary>
    /// A request belongs to the draft it was asked for. Its window closing disposes the pane, a reply in the reading pane
    /// that closes only hides it, and the next such reply gets the same pane again: each ends the request. The live pane
    /// test closes a window; the two in the reading pane are held here alone.
    /// </summary>
    [Fact]
    public void ARequestEndsWithItsDraft_HoweverTheDraftGoes()
    {
        string[] pane = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        string[] addIn = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));

        foreach ((string[] lines, string member, string file) in new[]
        {
            (pane, "partial void DisposeCustomResources(", "TaskPane/AITaskPane.cs"),
            (pane, "public void ResetForNewEmail(", "TaskPane/AITaskPane.cs"),
            (addIn, "private void Explorer_InlineResponseClose(", "ThisAddIn.cs"),
        })
        {
            Assert.Contains("StopRequest();", SourceText.CodeOnly(SourceText.MemberBody(lines, member, "        ", file)), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void NoProcessIsStartedAhead_ByARequest_ByTheSettings_OrAsOutlookStarts()
    {
        string service = SourceText.CodeOnly(string.Join("\n", ServiceLines()));
        string addIn = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));

        Assert.DoesNotContain("WarmUp", service, StringComparison.Ordinal);
        Assert.DoesNotContain("_warmProcess", service, StringComparison.Ordinal);
        Assert.DoesNotContain("ClaudeService.WarmUp", addIn, StringComparison.Ordinal);
    }

    private static int Occurrences(string text, string what)
    {
        int count = 0;
        for (int at = text.IndexOf(what, StringComparison.Ordinal); at >= 0; at = text.IndexOf(what, at + what.Length, StringComparison.Ordinal))
        {
            count++;
        }

        return count;
    }
}
