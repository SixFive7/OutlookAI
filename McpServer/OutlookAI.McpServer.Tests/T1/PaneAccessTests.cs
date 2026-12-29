using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a screen reader, the keyboard and the mouse get of the task pane. That it works in Outlook is the live pane test's
/// to show; this holds what in the source it rests on.
/// </summary>
public sealed class PaneAccessTests
{
    private const string PaneFile = "TaskPane/AITaskPane.cs";

    private static readonly string[] Pane = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), PaneFile)));

    [Fact]
    public void EveryMessageOfThePane_IsSpoken_AndTheClockOfARunningRequestIsNot()
    {
        string code = SourceText.CodeOnly(string.Join("\n", Pane));
        Assert.Single(Regex.Matches(code, "spoken: false"));
        Assert.Contains("spoken: false", SourceText.CodeOnly(SourceText.MemberBody(Pane, "private void ShowProgress(", "        ", PaneFile)), StringComparison.Ordinal);

        // Windows Forms itself has a label's new text said while its live setting is on, so it is off while the text changes.
        string show = SourceText.CodeOnly(SourceText.MemberBody(Pane, "private void ShowStatus(", "        ", PaneFile));
        Assert.Matches(
            @"LiveSetting = AutomationLiveSetting\.Off;\s*lblStatus\.Text = message;[\s\S]*if \(spoken && lblStatus\.IsHandleCreated\)\s*\{\s*lblStatus\.LiveSetting = AutomationLiveSetting\.Polite;\s*lblStatus\.AccessibilityObject\.RaiseLiveRegionChanged\(\);",
            show);
        Assert.Single(Regex.Matches(code, @"lblStatus\.Text = "));
    }

    /// <summary>
    /// The add-in runs in an application domain that does not name its .NET, where Windows Forms leaves the text out of what
    /// it tells a screen reader (measured 2026-12-29). The switches have to be off before Windows Forms first looks.
    /// </summary>
    [Fact]
    public void TheAddIn_TurnsOnWhatAScreenReaderNeeds_BeforeAnythingElse()
    {
        string[] addIn = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));
        string first = SourceText.MemberBody(addIn, "static ThisAddIn(", "        ", "ThisAddIn.cs");

        Assert.Contains("new[] { \"\", \".2\", \".3\" }", first, StringComparison.Ordinal);
        Assert.Contains("AppContext.SetSwitch(\"Switch.UseLegacyAccessibilityFeatures\" + improvements, false);", first, StringComparison.Ordinal);
    }

    /// <summary>
    /// A click on the pane while another program is in front: Office answers 2, "bring the window to the front and drop the
    /// click", and the pane makes that 1, which keeps the click.
    /// </summary>
    [Fact]
    public void AClickFromAnotherProgram_IsLetThrough_AfterOfficeHasAnswered()
    {
        string code = SourceText.CodeOnly(string.Join("\n", Pane));
        Assert.Contains("WM_MOUSEACTIVATE = 0x0021;", code, StringComparison.Ordinal);
        Assert.Contains("MA_ACTIVATE = (IntPtr)1;", code, StringComparison.Ordinal);
        Assert.Contains("MA_ACTIVATEANDEAT = (IntPtr)2;", code, StringComparison.Ordinal);
        Assert.Matches(
            @"base\.WndProc\(ref m\);\s*if \(m\.Msg == WM_MOUSEACTIVATE && m\.Result == MA_ACTIVATEANDEAT\)\s*m\.Result = MA_ACTIVATE;",
            SourceText.CodeOnly(SourceText.MemberBody(Pane, "protected override void WndProc(", "        ", PaneFile)));
    }

    /// <summary>
    /// The Tab key goes through the pane from top to bottom, the two links at its foot last. A link is always one of its stops:
    /// Windows Forms makes it one when its text is set, whatever was set before.
    /// </summary>
    [Fact]
    public void TheTabKey_ReachesTheLinksAtTheFoot_AfterEverythingElse()
    {
        string designer = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.Designer.cs"));
        string[] order = Regex.Matches(designer, @"this\.(grpQuickActions|grpInstruction|btnStop|lnk\w+)\.TabIndex = (\d+);")
            .OrderBy(m => int.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture)).Select(m => m.Groups[1].Value).ToArray();

        Assert.Equal(new[] { "grpQuickActions", "grpInstruction", "btnStop", "lnkUpdateError", "lnkCheckUpdates" }, order);
        Assert.DoesNotContain("lnkCheckUpdates.TabStop", designer, StringComparison.Ordinal);
        Assert.DoesNotContain("lnkUpdateError.TabStop", designer, StringComparison.Ordinal);
    }
}
