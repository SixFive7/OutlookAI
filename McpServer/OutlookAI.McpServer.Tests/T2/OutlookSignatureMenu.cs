using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The Signature button of one compose window's ribbon, used as a person uses it: its menu opened and one signature chosen
/// from it, through UI Automation (<see cref="HiddenWindowsPowerShell"/>). Outlook's object model has no call for it - the
/// button is a menu Outlook fills when it opens. Only a TEST signature is ever chosen, and only names of ribbon buttons and
/// menu entries are read, never a window's title.
/// </summary>
internal static class OutlookSignatureMenu
{
    /// <summary>What the script writes when the entry was chosen.</summary>
    private const string Picked = "PICKED";

    private static readonly Regex TestSignatureName = new(
        "^" + Regex.Escape(SignatureCatalog.TestSignaturePrefix) + "[A-Za-z0-9-]{1,60}\\z", RegexOptions.CultureInvariant);

    private const string Picker = """
        $ErrorActionPreference = 'Stop'
        $ProgressPreference = 'SilentlyContinue'
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        $element = [System.Windows.Automation.AutomationElement]
        $scope = [System.Windows.Automation.TreeScope]
        $expand = [System.Windows.Automation.ExpandCollapsePattern]::Pattern
        $invoke = [System.Windows.Automation.InvokePattern]::Pattern
        $window = $element::FromHandle([IntPtr]{WINDOW})
        $outlook = $window.Current.ProcessId
        $byName = { param($name) New-Object System.Windows.Automation.PropertyCondition($element::NameProperty, $name) }
        $patternOf = { param($e, $pattern) $p = $null; if ($e.TryGetCurrentPattern($pattern, [ref]$p)) { $p } }
        $places = { @($window) + @($element::RootElement.FindAll($scope::Children, (New-Object System.Windows.Automation.PropertyCondition($element::ProcessIdProperty, $outlook)))) }
        $find = {
            foreach ($place in (& $places)) {
                foreach ($e in $place.FindAll($scope::Descendants, (& $byName 'Signature'))) { if (& $patternOf $e $expand) { return $e } }
            }
        }
        $button = & $find
        $behind = @()
        if ($null -eq $button) {
            # A narrow window's one-line ribbon keeps what does not fit behind its 'More Commands' buttons.
            foreach ($more in $window.FindAll($scope::Descendants, (& $byName 'More Commands'))) {
                $open = & $patternOf $more $expand
                if ($null -eq $open) { continue }
                $open.Expand()
                $deadline = (Get-Date).AddSeconds(5)
                while ($null -eq $button -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 300; $button = & $find }
                if ($null -ne $button) { break }
                $popups = New-Object System.Windows.Automation.PropertyCondition($element::ClassNameProperty, 'Net UI Tool Window')
                foreach ($popup in $element::RootElement.FindAll($scope::Children, $popups)) {
                    if ($popup.Current.ProcessId -eq $outlook) {
                        $behind += @($popup.FindAll($scope::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) | ForEach-Object { $_.Current.Name }
                    }
                }
                $open.Collapse()
            }
        }
        if ($null -eq $button) {
            $menus = New-Object System.Windows.Automation.PropertyCondition($element::IsExpandCollapsePatternAvailableProperty, $true)
            'NO-SIGNATURE-BUTTON among: ' + ((@($window.FindAll($scope::Descendants, $menus)) | ForEach-Object { $_.Current.Name } | Where-Object { $_ } | Select-Object -Unique -First 60) -join ', ') +
                '; behind More Commands: ' + ((@($behind) | Where-Object { $_ } | Select-Object -Unique -First 60) -join ', ')
            exit
        }
        (& $patternOf $button $expand).Expand()
        $deadline = (Get-Date).AddSeconds(15)
        $entry = $null
        while ($null -eq $entry -and (Get-Date) -lt $deadline) {
            Start-Sleep -Milliseconds 300
            foreach ($place in (& $places)) { $entry = $place.FindFirst($scope::Descendants, (& $byName '{NAME}')); if ($null -ne $entry) { break } }
        }
        if ($null -eq $entry) { 'NO-ENTRY: the menu opened and named no {NAME}'; (& $patternOf $button $expand).Collapse(); exit }
        $press = & $patternOf $entry $invoke
        if ($null -eq $press) { 'ENTRY-NOT-INVOKABLE: ' + $entry.Current.ControlType.ProgrammaticName; exit }
        $press.Invoke()
        '{PICKED}'
        """;

    /// <summary>
    /// Opens the Signature menu of the compose window <paramref name="window"/> and chooses <paramref name="signatureName"/>.
    /// Null when it was chosen; otherwise what stood in the way, for the line.
    /// </summary>
    internal static string? Choose(IntPtr window, string signatureName)
    {
        string script = ScriptFor(window, signatureName);
        if (HiddenWindowsPowerShell.Run(script, TimeSpan.FromSeconds(75)) is not (string output, string errors))
        {
            return "the compose window's ribbon did not answer within 75 s";
        }

        string said = output.Trim();
        return said == Picked ? null : (said.Length == 0 ? "nothing came back" : said) + (errors.Trim().Length == 0 ? string.Empty : " (" + errors.Trim() + ")");
    }

    /// <summary>The script for one window and one test signature; refuses any other name. Pure.</summary>
    internal static string ScriptFor(IntPtr window, string signatureName)
    {
        if (window == IntPtr.Zero)
        {
            throw new ArgumentException("The compose window has no handle to find its ribbon by.", nameof(window));
        }

        if (signatureName == null || !TestSignatureName.IsMatch(signatureName))
        {
            throw new ArgumentException("Only a test signature ('" + SignatureCatalog.TestSignaturePrefix + "...') is chosen by hand here.", nameof(signatureName));
        }

        return Picker
            .Replace("{WINDOW}", window.ToInt64().ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
            .Replace("{NAME}", signatureName, StringComparison.Ordinal)
            .Replace("{PICKED}", Picked, StringComparison.Ordinal);
    }
}
