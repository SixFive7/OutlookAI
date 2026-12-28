using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The AI apps tab of OutlookAI Settings, where a box is stored and applied in every app at the click. The add-in is
/// built only on the maintainer's workstation, so this reads its source, as <see cref="ClaudeServiceProcessTests"/> does.
/// </summary>
public sealed class AiAppsTabTests
{
    private const string TabPath = "TaskPane/SettingsDialog.AiApps.cs";

    private static string Member(string declarationStart) => SourceText.CodeOnly(SourceText.MemberBody(
        SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "SettingsDialog.AiApps.cs"))), declarationStart, "        ", TabPath));

    /// <summary>
    /// Windows gives the focus of a control that is switched off to the next one. After Check again that is the box that
    /// lets every app run every tool, sending included, so the space bar pressed twice changed it (the release review,
    /// 2026-12-28).
    /// </summary>
    [Fact]
    public void CheckAgainIsNeverSwitchedOff_SoTheFocusStaysOnIt()
    {
        foreach (string file in Directory.GetFiles(Path.Combine(RepoPaths.RepoRoot(), "TaskPane"), "SettingsDialog*.cs"))
            Assert.DoesNotContain("btnCheckApps.Enabled", File.ReadAllText(file), StringComparison.Ordinal);

        // Pressed while a check runs, it asks for one more after it.
        Assert.Matches(@"if \(_clientsBusy\)\s*\{\s*_clientsAgain = true;\s*return;", Member("private void ReconcileClientsNow("));
    }
}
