using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Outlook's own Save As for an attachment, used as a person uses it: the file's menu in an open mail, Save As in it, and the
/// file's place typed into the dialog, through UI Automation (<see cref="HiddenWindowsPowerShell"/>). Outlook's object model
/// has no call for it.
/// </summary>
internal static class OutlookSaveAs
{
    private const string Saved = "SAVED";

    private const string Start = """
        $ErrorActionPreference = 'Stop'
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms
        $element = [System.Windows.Automation.AutomationElement]
        $scope = [System.Windows.Automation.TreeScope]
        $any = [System.Windows.Automation.Condition]::TrueCondition
        $expand = [System.Windows.Automation.ExpandCollapsePattern]::Pattern
        $invoke = [System.Windows.Automation.InvokePattern]::Pattern
        $value = [System.Windows.Automation.ValuePattern]::Pattern
        $window = $element::FromHandle([IntPtr]{WINDOW})
        $outlook = New-Object System.Windows.Automation.PropertyCondition($element::ProcessIdProperty, $window.Current.ProcessId)
        $patternOf = { param($e, $pattern) $p = $null; if ($e.TryGetCurrentPattern($pattern, [ref]$p)) { $p } }
        $tell = { param($e) $e.Current.ControlType.ProgrammaticName + " '" + $e.Current.Name + "' id='" + $e.Current.AutomationId + "' (" + ((@($e.GetSupportedPatterns()) | ForEach-Object { $_.ProgrammaticName -replace 'PatternIdentifiers.Pattern', '' }) -join ' ') + ')' }

        """;

    /// <summary>
    /// Selects the file and presses Save As: in the ribbon, or in the file's own menu, opened with the menu key or else with the
    /// right mouse button. The press returns when the dialog closes or before.
    /// </summary>
    private const string Press = Start + """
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

    /// <summary>Waits for the dialog, types the file's place into it and presses Save; a dialog it cannot fill is cancelled.</summary>
    private const string Fill = Start + """
        $isDialog = New-Object System.Windows.Automation.PropertyCondition($element::ClassNameProperty, '#32770')
        $dialog = $null
        $until = (Get-Date).AddSeconds(100)
        while ($null -eq $dialog -and (Get-Date) -lt $until) {
            Start-Sleep -Milliseconds 300
            foreach ($top in @($element::RootElement.FindAll($scope::Children, $outlook))) {
                if ($top.Current.ClassName -eq '#32770') { $dialog = $top; break }
                $dialog = $top.FindFirst($scope::Children, $isDialog)
                if ($null -ne $dialog) { break }
            }
        }
        if ($null -eq $dialog) { 'NO-DIALOG'; exit }
        'DIALOG ' + $dialog.Current.Name
        Start-Sleep -Seconds 1
        $byId = { param($id) @($dialog.FindAll($scope::Descendants, (New-Object System.Windows.Automation.PropertyCondition($element::AutomationIdProperty, $id)))) }
        $name = @((& $byId '1001') + (& $byId 'FileNameControlHost') + (& $byId '1148') | Where-Object { & $patternOf $_ $value })
        # A file in the dialog's list has its number for an id, so the ids of the two buttons alone are not enough.
        $button = { param($id) & $byId $id | Where-Object { $_.Current.ControlType -eq [System.Windows.Automation.ControlType]::Button -and (& $patternOf $_ $invoke) } | Select-Object -First 1 }
        $save = & $button '1'
        if ($name.Count -eq 0 -or $null -eq $save) {
            foreach ($e in @($dialog.FindAll($scope::Descendants, $any) | Where-Object { & $patternOf $_ $value } | Select-Object -First 30)) { 'FIELD ' + (& $tell $e) }
            $cancel = & $button '2'
            if ($null -ne $cancel) { (& $patternOf $cancel $invoke).Invoke(); 'CANCELLED' }
            exit
        }
        (& $patternOf $name[0] $value).SetValue('{PATH}')
        Start-Sleep -Milliseconds 300
        (& $patternOf $save $invoke).Invoke()
        '{SAVED}'
        """;

    /// <summary>
    /// Saves the attachment shown with <paramref name="fileName"/> in the mail window <paramref name="window"/> to
    /// <paramref name="path"/>. True when the file is there; what the two scripts said goes to <paramref name="say"/>.
    /// </summary>
    internal static bool Save(IntPtr window, string fileName, string path, Action<string> say)
    {
        string For(string script) => script
            .Replace("{WINDOW}", window.ToInt64().ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
            .Replace("{FILE}", fileName, StringComparison.Ordinal)
            .Replace("{PATH}", path, StringComparison.Ordinal)
            .Replace("{SAVED}", Saved, StringComparison.Ordinal);

        Task<(string Output, string Errors)?> filled = Task.Run(() => HiddenWindowsPowerShell.Run(For(Fill), TimeSpan.FromSeconds(130)));
        (string Output, string Errors)? pressed = HiddenWindowsPowerShell.Run(For(Press), TimeSpan.FromSeconds(120));
        say("  menu: " + (pressed is null ? "no answer in 120 s" : Lines(pressed.Value)));
        say("  dialog: " + (filled.Result is null ? "no answer in 130 s" : Lines(filled.Result.Value)));
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(10);
        while (!File.Exists(path) && wait.HasTimeLeft)
        {
            Thread.Sleep(200);
        }

        return File.Exists(path);
    }

    private static string Lines((string Output, string Errors) said)
    {
        string errors = said.Errors.Contains("<S S=\"Error\">", StringComparison.Ordinal) || !said.Errors.StartsWith("#< CLIXML", StringComparison.Ordinal)
            ? said.Errors.Trim()
            : string.Empty;
        return string.Join(" / ", (said.Output.Trim() + (errors.Length == 0 ? string.Empty : "\nERRORS " + errors)).Split('\n').Select(line => line.Trim()));
    }
}
