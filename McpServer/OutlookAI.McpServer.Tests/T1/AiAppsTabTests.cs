// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The AI apps tab of OutlookAI Settings, where a box is stored and applied in every app at the click. Only Visual Studio can
/// build the add-in, so this reads its source.
/// </summary>
public sealed class AiAppsTabTests
{
    private const string Dialog = "TaskPane/SettingsDialog";

    private static string Member(string declarationStart) => SourceText.CodeOnly(SourceText.MemberBody(
        SourceText.Lines(SourceText.OfType(Dialog)), declarationStart, "        ", Dialog));

    /// <summary>
    /// Windows gives the focus of a control that is switched off to the next one. After Check again that is the box that lets
    /// every app run every tool, sending included, so pressing the space bar twice would change it.
    /// </summary>
    [Fact]
    public void CheckAgainIsNeverSwitchedOff_SoTheFocusStaysOnIt()
    {
        Assert.DoesNotContain("btnCheckApps.Enabled", SourceText.OfType(Dialog), StringComparison.Ordinal);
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
        Assert.Matches(@"(?s)RegistryMcpClientStatusStore\.Invalidate\(\);.*RunForTheApps\(", Member("private void ReconcileClientsNow("));

        string refresh = Member("private void RefreshApps(");
        Assert.Contains("McpClientStatusCache.ForInstall(installDir).Read()", refresh, StringComparison.Ordinal);
        Assert.DoesNotContain("ReadStatus", refresh, StringComparison.Ordinal);
        Assert.DoesNotContain(".Write(", refresh, StringComparison.Ordinal);
    }

    /// <summary>
    /// The window can be closed before a run has its answer. So a change is taken up by the run or starts one
    /// (<see cref="OneRunAtATimeTests"/>), and nothing that applies it waits for the window.
    /// </summary>
    [Fact]
    public void AChangeIsAppliedWhateverBecomesOfTheWindow()
    {
        Assert.Matches(@"if \(_clientRuns\.Ask\(\)\)\s*RunForTheApps\(\(\) => null\);", Member("private void ReconcileClientsNow("));
        Assert.Matches(@"if \(_clientRuns\.Start\(\)\)\s*RunForTheApps\(", Member("private void RefreshApps("));

        string run = Member("private void RunForTheApps(");
        Assert.Matches(@"(?s)while \(_clientRuns\.GoOn\(\)\)\s*reading = McpRegistrationService\.ReconcileClients\(McpClientPass\.Settings\)\?\.Reading;.*UiThread\.Post\(", run);
        Assert.DoesNotContain("ReconcileClientsNow", run, StringComparison.Ordinal);
    }

    /// <summary>
    /// The keyboard stays on the switch or the button that was used, so a screen reader reads no other line by itself: what went
    /// wrong is announced, or comes in a window of its own.
    /// </summary>
    [Fact]
    public void WhatWentWrongIsAnnounced()
    {
        Assert.Matches(@"(?s)LiveSetting = AutomationLiveSetting\.Off;\s*lblAppsState\.Text = text;.*if \(problem && .*LiveSetting = AutomationLiveSetting\.Polite;\s*lblAppsState\.AccessibilityObject\.RaiseLiveRegionChanged\(\);",
            Member("private void SetAppsState("));
        Assert.Matches(@"(?s)catch \(Exception ex\)\s*\{.*MessageBox\.Show\(this, ""Not copied: ", Member("private void OnCopyCommand("));
    }

    /// <summary>
    /// What stands under a switch reaches a screen reader through the switch, a problem is said in words beside its colour,
    /// and an &amp; in a path is shown: a label takes it for a shortcut key unless it is told not to.
    /// </summary>
    [Fact]
    public void ALineIsReadWithItsSwitch_SaysThatItIsAProblem_AndShowsEverySign()
    {
        Assert.Matches(@"row\.Line\.Text = InWords\(lines\[i\]\.Text, lines\[i\]\.Problem\);\s*row\.Switch\.AccessibleDescription = row\.Line\.Text;", Member("private void ShowApps("));

        foreach (string factory in new[] { "private Label NewLabel(string text, LabelRole role", "private static CheckBox NewCheck(" })
            Assert.Contains("UseMnemonic = false", Member(factory), StringComparison.Ordinal);
    }
}
