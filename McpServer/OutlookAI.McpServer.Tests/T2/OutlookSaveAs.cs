using System.Globalization;

using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Outlook's own Save As for an attachment, used as a person uses it: the file's menu in an open mail, Save As in it, and the
/// file's place put into the dialog. Outlook's object model has no call for it.
/// </summary>
internal static class OutlookSaveAs
{
    /// <summary>
    /// Selects the file and presses Save As: in the ribbon, or in the file's own menu, opened with the menu key or else with the
    /// right mouse button. The press returns when the dialog closes or before.
    /// </summary>
    private const string Press = """
        $ErrorActionPreference = 'Stop'
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms
        $element = [System.Windows.Automation.AutomationElement]
        $scope = [System.Windows.Automation.TreeScope]
        $any = [System.Windows.Automation.Condition]::TrueCondition
        $invoke = [System.Windows.Automation.InvokePattern]::Pattern
        $window = $element::FromHandle([IntPtr]{WINDOW})
        $outlook = New-Object System.Windows.Automation.PropertyCondition($element::ProcessIdProperty, $window.Current.ProcessId)
        $patternOf = { param($e, $pattern) $p = $null; if ($e.TryGetCurrentPattern($pattern, [ref]$p)) { $p } }
        $tell = { param($e) $e.Current.ControlType.ProgrammaticName + " '" + $e.Current.Name + "' id='" + $e.Current.AutomationId + "' (" + ((@($e.GetSupportedPatterns()) | ForEach-Object { $_.ProgrammaticName -replace 'PatternIdentifiers.Pattern', '' }) -join ' ') + ')' }
        Add-Type -Namespace Oai -Name Mouse -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y); [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra); [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);'
        $select = [System.Windows.Automation.SelectionItemPattern]::Pattern
        $named = { param($top, $types) (@($top.FindAll($scope::Descendants, $any)) | Where-Object { $_.Current.Name -and $_.Current.ControlType.ProgrammaticName -match $types } | ForEach-Object { ($_.Current.ControlType.ProgrammaticName -replace 'ControlType.', '') + ':' + $_.Current.Name } | Select-Object -Unique -First 150) -join ', ' }
        $places = @($window.FindAll($scope::Descendants, $any) | Where-Object { $_.Current.Name -like '*{FILE}*' })
        foreach ($p in $places) { 'FILE ' + (& $tell $p) + ' at ' + $p.Current.BoundingRectangle }
        $file = $places | Where-Object { & $patternOf $_ $select } | Select-Object -First 1
        if ($null -eq $file) { 'NO-FILE among: ' + (& $named $window 'Button|Item|List|Menu|Group'); exit }
        # Every window of Outlook but its main one, whose list of mails takes long to read.
        $near = { @($element::RootElement.FindAll($scope::Children, $outlook) | Where-Object { $_.Current.ClassName -ne 'rctrl_renwnd32' }) + @($window) }
        $ignoreCase = [System.Windows.Automation.PropertyConditionFlags]::IgnoreCase
        $isSaveAs = New-Object System.Windows.Automation.OrCondition(@('Save As', 'Save As...', 'Save Attachment As...') | ForEach-Object { New-Object System.Windows.Automation.PropertyCondition($element::NameProperty, $_, $ignoreCase) })
        $find = {
            param($seconds)
            $until = (Get-Date).AddSeconds($seconds)
            do {
                Start-Sleep -Milliseconds 300
                foreach ($top in & $near) {
                    $entry = $top.FindAll($scope::Descendants, $isSaveAs) | Where-Object { & $patternOf $_ $invoke } | Select-Object -First 1
                    if ($null -ne $entry) { return $entry }
                }
            } while ((Get-Date) -lt $until)
        }
        $ways = [ordered]@{
            'ribbon' = {
                (& $patternOf $file $select).Select()
                Start-Sleep -Seconds 1
                $isTab = New-Object System.Windows.Automation.PropertyCondition($element::ControlTypeProperty, [System.Windows.Automation.ControlType]::TabItem)
                $tab = @($window.FindAll($scope::Descendants, $isTab)) | Where-Object { $_.Current.Name -like '*Attachment*' -and (& $patternOf $_ $select) } | Select-Object -First 1
                if ($null -ne $tab) { (& $patternOf $tab $select).Select() }
            }
            'menu key' = { $file.SetFocus(); Start-Sleep -Milliseconds 300; [System.Windows.Forms.SendKeys]::SendWait('+{F10}') }
            'right click' = {
                [void][Oai.Mouse]::SetForegroundWindow([IntPtr]{WINDOW})
                $r = $file.Current.BoundingRectangle
                [void][Oai.Mouse]::SetCursorPos([int]($r.Left + $r.Width / 3), [int]($r.Top + $r.Height / 2))
                Start-Sleep -Milliseconds 300
                [Oai.Mouse]::mouse_event(8, 0, 0, 0, [UIntPtr]::Zero); [Oai.Mouse]::mouse_event(16, 0, 0, 0, [UIntPtr]::Zero)
            }
        }
        $entry = $null
        foreach ($way in $ways.Keys) {
            try { & $ways[$way] } catch { $way + ' FAILED: ' + $_.Exception.Message; continue }
            $entry = & $find 8
            $way + ': ' + $(if ($null -eq $entry) { 'no Save As among ' + ((& $near | ForEach-Object { & $named $_ 'Button|MenuItem|TabItem' }) -join ' | ') } else { & $tell $entry })
            if ($null -ne $entry) { break }
        }
        if ($null -eq $entry) { exit }
        (& $patternOf $entry $invoke).Invoke()
        'PRESSED'
        """;

    /// <summary>
    /// Saves the attachment shown with <paramref name="fileName"/> in the mail window <paramref name="window"/> to
    /// <paramref name="path"/>. True when the file is there; what happened on the way goes to <paramref name="say"/>.
    /// </summary>
    internal static bool Save(IntPtr window, string fileName, string path, Action<string> say)
    {
        _ = NativeWindows.GetWindowThreadProcessId(window, out uint outlook);
        Task<string> filled = Task.Run(() => Fill(outlook, path, "&Save"));
        (string Output, string Errors)? pressed = HiddenWindowsPowerShell.Run(
            Press.Replace("{WINDOW}", window.ToInt64().ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
                .Replace("{FILE}", fileName, StringComparison.Ordinal),
            TimeSpan.FromSeconds(120));
        say("  menu: " + (pressed is null ? "no answer in 120 s" : Lines(pressed.Value)));
        say("  dialog: " + filled.Result);
        return File.Exists(path);
    }

    /// <summary>
    /// Waits for a dialog of <paramref name="process"/>, gives it the file's place and presses <paramref name="button"/>. One that
    /// is still open 20 seconds later is cancelled: while it is open, Outlook deletes no mail.
    /// </summary>
    internal static string Fill(uint process, string path, string button)
    {
        IntPtr dialog = IntPtr.Zero;
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(110);
        while (dialog == IntPtr.Zero && wait.HasTimeLeft)
        {
            Thread.Sleep(300);
            _ = NativeWindows.EnumWindows((top, lParam) =>
            {
                _ = NativeWindows.GetWindowThreadProcessId(top, out uint owner);
                if (owner == process && NativeWindows.IsWindowVisible(top) && NativeWindows.ClassNameOf(top) == "#32770")
                {
                    dialog = top;
                }

                return dialog == IntPtr.Zero;
            }, IntPtr.Zero);
        }

        if (dialog == IntPtr.Zero)
        {
            return "none came in 110 s";
        }

        Thread.Sleep(1000);
        IntPtr name = LivePaneTests.PaneControls.Find(dialog, "Edit", null);
        LivePaneTests.PaneControls.SetText(name, path);
        string said = LivePaneTests.PaneControls.Describe(dialog) + ", name box " + LivePaneTests.PaneControls.Describe(name);
        LivePaneTests.PaneControls.Click(LivePaneTests.PaneControls.Find(dialog, "Button", button));
        wait = LiveWaitBudget.OfSeconds(20);
        while (NativeWindows.IsWindow(dialog) && wait.HasTimeLeft)
        {
            Thread.Sleep(200);
        }

        if (NativeWindows.IsWindow(dialog))
        {
            LivePaneTests.PaneControls.Click(LivePaneTests.PaneControls.Find(dialog, "Button", "Cancel"));
            return said + ", still open after 20 s and cancelled";
        }

        return said + ", closed by " + button;
    }

    private static string Lines((string Output, string Errors) said)
    {
        string errors = said.Errors.Contains("<S S=\"Error\">", StringComparison.Ordinal) || !said.Errors.StartsWith("#< CLIXML", StringComparison.Ordinal)
            ? said.Errors.Trim()
            : string.Empty;
        return string.Join(" / ", (said.Output.Trim() + (errors.Length == 0 ? string.Empty : "\nERRORS " + errors)).Split('\n').Select(line => line.Trim()));
    }
}
