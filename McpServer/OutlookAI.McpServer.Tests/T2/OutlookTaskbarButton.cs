using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Outlook's button on the taskbar, found the way an assistive tool finds it - through UI Automation, in a hidden Windows
/// PowerShell, because the managed client is part of WPF and this test project references none - and clicked with the mouse,
/// as a person clicks it. Only class names, automation ids and places are read; a button's name carries a window's title.
/// </summary>
internal static class OutlookTaskbarButton
{
    private const string Finder = """
        $ErrorActionPreference = 'Stop'
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        $element = [System.Windows.Automation.AutomationElement]
        $scope = [System.Windows.Automation.TreeScope]
        $byClass = New-Object System.Windows.Automation.PropertyCondition($element::ClassNameProperty, 'Shell_TrayWnd')
        $bar = $element::RootElement.FindFirst($scope::Children, $byClass)
        $isButton = New-Object System.Windows.Automation.PropertyCondition($element::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
        foreach ($button in $bar.FindAll($scope::Descendants, $isButton)) {
            $c = $button.Current
            $r = $c.BoundingRectangle
            if (-not $r.IsEmpty) { '{0}|{1}|{2:0}|{3:0}|{4:0}|{5:0}' -f $c.AutomationId, $c.ClassName, $r.X, $r.Y, $r.Width, $r.Height }
        }
        """;

    /// <summary>
    /// Clicks Outlook's button once, in the middle. Null when it was clicked; otherwise what stood in the way, for the line.
    /// </summary>
    internal static string? Click()
    {
        ProcessStartInfo start = new("powershell.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        foreach (string argument in new[] { "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", Convert.ToBase64String(Encoding.Unicode.GetBytes(Finder)) })
        {
            start.ArgumentList.Add(argument);
        }

        using Process finder = Process.Start(start) ?? throw new InvalidOperationException("powershell.exe did not start");
        Task<string> found = finder.StandardOutput.ReadToEndAsync();
        Task<string> refused = finder.StandardError.ReadToEndAsync();
        if (!finder.WaitForExit(60_000))
        {
            // The test's own helper, never Outlook.
            finder.Kill();
            return "the taskbar did not answer within 60 s";
        }

        string[] buttons = found.Result.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        string? outlook = buttons.FirstOrDefault(b => b.Contains("OUTLOOK", StringComparison.OrdinalIgnoreCase));
        if (outlook == null)
        {
            return "no Outlook button among the taskbar's " + buttons.Length.ToString(CultureInfo.InvariantCulture) + ": " + string.Join("; ", buttons)
                + (refused.Result.Length == 0 ? string.Empty : " (" + refused.Result.Trim() + ")");
        }

        int[] place = outlook.Split('|')[^4..].Select(n => int.Parse(n, CultureInfo.InvariantCulture)).ToArray();
        return TestInput.Click(place[0] + (place[2] / 2), place[1] + (place[3] / 2)) ? null : "Windows did not take the click";
    }
}
