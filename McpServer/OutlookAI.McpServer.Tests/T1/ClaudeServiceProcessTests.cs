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

        // One declaration and one call, and the call is the request's own.
        Assert.Equal(2, Occurrences(code, "SpawnProcess("));
        string request = SourceText.CodeOnly(SourceText.MemberBody(lines, "private static string ExecutePrompt(", "        ", ServicePath));
        Assert.Equal(1, Occurrences(request, "SpawnProcess("));
    }

    [Fact]
    public void NoProcessIsStartedAhead_ByARequest_ByTheSettings_OrAsOutlookStarts()
    {
        string service = SourceText.CodeOnly(string.Join("\n", ServiceLines()));
        string addIn = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));

        Assert.DoesNotContain("WarmUp", service, StringComparison.Ordinal);
        Assert.DoesNotContain("_warmProcess", service, StringComparison.Ordinal);
        Assert.DoesNotContain("ClaudeService.WarmUp", addIn, StringComparison.Ordinal);

        // The model setting only rebuilds the arguments the next request starts with.
        string refresh = SourceText.CodeOnly(SourceText.MemberBody(ServiceLines(), "private static void RefreshCliArgs(", "        ", ServicePath));
        Assert.DoesNotContain("SpawnProcess(", refresh, StringComparison.Ordinal);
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
