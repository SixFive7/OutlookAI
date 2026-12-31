// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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

    /// <summary>
    /// A choice that could not be stored would otherwise stand in its box while the pass applied the old one: a cleared
    /// approval box, over apps that go on running every tool without asking.
    /// </summary>
    [Fact]
    public void AChoiceThatCouldNotBeStoredGoesBack_IsSaid_AndStartsNoPass()
    {
        Assert.Matches(@"if \(McpClientSettingsStore\.WriteWanted\(client, wanted\)\)\s*ReconcileClientsNow\(\);\s*else\s*ShowNotStored\(\);", Member("private void ChangeClientSetting("));
        Assert.Matches(@"(?s)if \(!McpClientSettingsStore\.WriteToolsWithoutAsking\(chkToolsWithoutAsking\.Checked\)\)\s*\{\s*ShowNotStored\(\);\s*return;\s*\}.*_toolsWithoutAskingChosen = true;.*ReconcileClientsNow\(\);",
            Member("private void OnToolsWithoutAskingChanged("));

        string notStored = Member("private void ShowNotStored(");
        Assert.DoesNotContain("ReconcileClientsNow", notStored, StringComparison.Ordinal);
        Assert.Matches(@"(?s)_updating = true;.*LoadClientSettings\(\);.*_updating = updating;.*ShowApps\(\);.*SetAppsState\(""[^""]*nothing was changed\."", true\);", notStored);
    }

    /// <summary>
    /// What is kept was read before the pass. A window that is opened while the pass of the one before it still runs
    /// finds nothing kept, and waits for that pass's answer in place of showing the older one for ten minutes.
    /// </summary>
    [Fact]
    public void APassForgetsTheReadingFromBeforeIt_AndTheWindowTakesNoneBesideTheClaim()
    {
        Assert.Matches(@"(?s)RegistryMcpClientStatusStore\.Invalidate\(\);.*Task\.Run\(", Member("private void ReconcileClientsNow("));

        string refresh = Member("private void RefreshApps(");
        Assert.Contains("McpClientStatusCache.ForInstall(installDir).Read()", refresh, StringComparison.Ordinal);
        Assert.DoesNotContain("ReadStatus", refresh, StringComparison.Ordinal);
        Assert.DoesNotContain(".Write(", refresh, StringComparison.Ordinal);
    }

    /// <summary>
    /// What stands under a switch reaches a screen reader through the switch, a problem is said in words beside its
    /// colour, and an &amp; in a path is shown: a label takes it for a shortcut key until it is told not to.
    /// </summary>
    [Fact]
    public void ALineIsReadWithItsSwitch_SaysThatItIsAProblem_AndShowsEverySign()
    {
        Assert.Matches(@"row\.Line\.Text = InWords\(lines\[i\]\.Text, lines\[i\]\.Problem\);\s*row\.Switch\.AccessibleDescription = row\.Line\.Text;", Member("private void ShowApps("));

        string[] window = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "SettingsDialog.cs")));
        foreach (string factory in new[] { "private Label NewLabel(string text, LabelRole role", "private static CheckBox NewCheck(" })
            Assert.Contains("UseMnemonic = false", SourceText.CodeOnly(SourceText.MemberBody(window, factory, "        ", "TaskPane/SettingsDialog.cs")), StringComparison.Ordinal);
    }
}
