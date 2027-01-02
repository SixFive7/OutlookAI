// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a screen reader, the keyboard and the mouse get of the task pane, and when it says nothing. That it works in Outlook
/// is the live pane test's to show; this holds what in the source it rests on.
/// </summary>
public sealed class PaneAccessTests
{
    private const string PaneType = "TaskPane/AITaskPane";

    private static readonly string[] Pane = SourceText.Lines(SourceText.OfType(PaneType));

    [Fact]
    public void EveryMessageOfThePane_IsSpoken_AndTheClockOfARunningRequestIsNot()
    {
        string code = SourceText.CodeOnly(string.Join("\n", Pane));
        Assert.Single(Regex.Matches(code, "spoken: false"));
        Assert.Contains("spoken: false", SourceText.CodeOnly(SourceText.MemberBody(Pane, "private void ShowProgress(", "        ", PaneType)), StringComparison.Ordinal);

        // Windows Forms itself has a label's new text said while its live setting is on, so it is off while the text changes.
        string show = SourceText.CodeOnly(SourceText.MemberBody(Pane, "private void ShowStatus(", "        ", PaneType));
        Assert.Matches(
            @"LiveSetting = AutomationLiveSetting\.Off;\s*lblStatus\.Text = message;[\s\S]*if \(spoken && lblStatus\.IsHandleCreated\)\s*\{[\s\S]*lblStatus\.LiveSetting = AutomationLiveSetting\.Polite;\s*lblStatus\.AccessibilityObject\.RaiseLiveRegionChanged\(\);",
            show);
        Assert.Single(Regex.Matches(code, @"lblStatus\.Text = "));
    }

    /// <summary>
    /// The add-in runs in an application domain that does not name its .NET, where Windows Forms leaves the text out of what
    /// it tells a screen reader. The switches have to be off before Windows Forms first looks.
    /// </summary>
    [Fact]
    public void TheAddIn_TurnsOnWhatAScreenReaderNeeds_BeforeAnythingElse()
    {
        string[] addIn = SourceText.Lines(SourceText.OfType("ThisAddIn"));
        string first = SourceText.MemberBody(addIn, "static ThisAddIn(", "        ", "ThisAddIn");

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
            SourceText.CodeOnly(SourceText.MemberBody(Pane, "protected override void WndProc(", "        ", PaneType)));
    }

    /// <summary>
    /// Somebody who went on typing in the mail while Claude worked, or after Stop, keeps the keyboard there: the pane gives it
    /// back to the control that was pressed only when it is still in the pane.
    /// </summary>
    [Fact]
    public void TheKeyboardStaysInTheMail_WhenThePersonWentThereWhileARequestRan()
    {
        string run = SourceText.CodeOnly(SourceText.MemberBody(Pane, "private async Task<T> RunRequestAsync<T>(", "        ", PaneType));
        Assert.Matches(@"if \(!ContainsFocus\)\s*_pressed = null;\s*btnStop\.Visible = false;", run);
    }

    /// <summary>
    /// Windows Forms scrolls to what gets the keyboard. At a press of the mouse that would take a button from under the
    /// pointer, and the click with it, or select the text between two places; the Tab key still needs it.
    /// </summary>
    [Fact]
    public void NothingScrolls_WhileAButtonOfTheMouseIsDown()
    {
        string stays = @"override Point ScrollToControl\(Control activeControl\)\s*\{\s*"
            + @"return MouseButtons == MouseButtons\.None \? base\.ScrollToControl\(activeControl\) : DisplayRectangle\.Location;";
        Assert.Matches(stays, string.Join("\n", Pane));

        // Every page of OutlookAI Settings that scrolls is made in one place.
        string settings = SourceText.OfType("TaskPane/SettingsDialog");
        Assert.Matches(@"class Scroller : Panel\s*\{[\s\S]{0,300}" + stays, settings);
        Assert.Single(Regex.Matches(settings, "AutoScroll = true"));
        Assert.Matches(@"new Scroller\s*\{[^}]*AutoScroll = true", settings);
    }

    /// <summary>
    /// The instruction box would keep the wheel with nothing to scroll, and what is below the pane's edge stays there. How the
    /// wheel is passed on is one piece of code for the pane and OutlookAI Settings, which <see cref="SettingsWindowOpensTests"/>
    /// runs. The quick buttons, made anew when somebody changes them, pass it on by themselves.
    /// </summary>
    [Fact]
    public void ThePane_PassesTheWheelOn_FromWhatHasNoUseForIt()
    {
        string made = SourceText.CodeOnly(SourceText.MemberBody(Pane, "public AITaskPane(", "        ", PaneType));
        Assert.Matches(@"InitializeComponent\(\);[\s\S]*PageWheel\.PassOnFrom\(this\);", made);
        Assert.DoesNotContain("MouseWheel", string.Join("\n", Pane), StringComparison.Ordinal);
    }

    /// <summary>What the pane says is under its buttons, out of sight in a low window until the pane scrolls to it.</summary>
    [Fact]
    public void WhatThePaneSays_ComesIntoView_AndStaysThereWhenTheKeyboardGoesBack()
    {
        Assert.Matches(
            @"if \(spoken && lblStatus\.IsHandleCreated\)\s*\{\s*ScrollControlIntoView\(lblStatus\);",
            SourceText.CodeOnly(SourceText.MemberBody(Pane, "private void ShowStatus(", "        ", PaneType)));
        Assert.Matches(
            @"_pressed\?\.Focus\(\);\s*ScrollControlIntoView\(lblStatus\);",
            SourceText.CodeOnly(SourceText.MemberBody(Pane, "private async Task<bool> RunDocumentActionAsync(", "        ", PaneType)));
    }

    /// <summary>
    /// The second click of a double click on the button that begins a request must not end it, nor answer a question the first
    /// one asked. What tells is when the clicks came: the second is handled once the first is done with, which can take longer.
    /// </summary>
    [Fact]
    public void ADoubleClick_IsToldByWhenItsClicksCame_AndItsSecondStopsNothing()
    {
        string code = SourceText.CodeOnly(string.Join("\n", Pane));
        Assert.Contains("_draftClock.Elapsed - TimeSpan.FromMilliseconds(unchecked(Environment.TickCount - NativeWindows.GetMessageTime()));", code, StringComparison.Ordinal);
        Assert.Single(Regex.Matches(code, @"_draftClock\.Elapsed"));
        Assert.Equal(3, Regex.Matches(code, @"Replacement\.Press\(PressedAt, ").Count);
        Assert.Contains("_beganAt = PressedAt;", SourceText.MemberBody(Pane, "private async Task<bool> RunDocumentActionAsync(", "        ", PaneType), StringComparison.Ordinal);
        Assert.Matches(
            @"^\s*if \(PressedAt - _beganAt <= TimeSpan\.FromMilliseconds\(SystemInformation\.DoubleClickTime\)\)\s*return;",
            SourceText.CodeOnly(SourceText.MemberBody(Pane, "private void btnStop_Click(", "        ", PaneType)));
    }

    /// <summary>
    /// The pane says nothing of a request that was cancelled and not by the person, because its mail is gone from the pane
    /// then. So nothing may be called cancelled but what the request's own Stop ended, and nothing else may pull that.
    /// </summary>
    [Fact]
    public void ARequestEndsWithoutAWord_OnlyWhenItsMailIsGoneFromThePane()
    {
        // The updater's own time limits end no request.
        string[] cancels = Directory.GetFiles(Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.Core.AddIn"), "*.cs")
            .Where(file => Path.GetFileName(file) != "UpdateCheck.cs").Select(File.ReadAllText)
            .Append(SourceText.OfType("Services/ClaudeServices")).Append(SourceText.OfType(PaneType))
            .SelectMany(SourceText.Lines).ToArray();
        int[] thrown = Enumerable.Range(1, cancels.Length - 1).Where(i => cancels[i].Contains("throw new OperationCanceledException", StringComparison.Ordinal)).ToArray();
        Assert.NotEmpty(thrown);
        Assert.All(thrown, i => Assert.Contains("stop.IsCancellationRequested", cancels[i - 1], StringComparison.Ordinal));

        string code = SourceText.CodeOnly(string.Join("\n", Pane));
        string[] mayStop =
        {
            "public void ResetForNewEmail(", "private async Task<T> RunRequestAsync<T>(", "internal bool EndRequestWithItsReply(",
            "private void btnStop_Click(", "partial void DisposeCustomResources(",
        };
        Assert.All(mayStop, member => Assert.Contains("StopRequest();", SourceText.MemberBody(Pane, member, "        ", PaneType), StringComparison.Ordinal));
        Assert.Equal(mayStop.Length, Regex.Matches(code, @"\bStopRequest\(\);").Count);
        Assert.Single(Regex.Matches(code, @"\.Cancel\(\)"));
    }

    /// <summary>
    /// The Tab key goes through the pane from top to bottom, the two links at its foot last. A link is always one of its stops:
    /// Windows Forms makes it one when its text is set, whatever was set before.
    /// </summary>
    [Fact]
    public void TheTabKey_ReachesTheLinksAtTheFoot_AfterEverythingElse()
    {
        string pane = string.Join("\n", Pane);
        string[] order = Regex.Matches(pane, @"this\.(grpQuickActions|grpInstruction|btnStop|lnk\w+)\.TabIndex = (\d+);")
            .OrderBy(m => int.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture)).Select(m => m.Groups[1].Value).ToArray();

        Assert.Equal(new[] { "grpQuickActions", "grpInstruction", "btnStop", "lnkUpdateError", "lnkCheckUpdates" }, order);
        Assert.DoesNotContain("lnkCheckUpdates.TabStop", pane, StringComparison.Ordinal);
        Assert.DoesNotContain("lnkUpdateError.TabStop", pane, StringComparison.Ordinal);
    }
}
