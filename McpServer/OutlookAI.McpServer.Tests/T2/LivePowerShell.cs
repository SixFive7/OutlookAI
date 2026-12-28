using System.Diagnostics;
using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Windows PowerShell as a live test's helper, for what .NET 11 has no library for on the guests: Windows' UI Automation. No
/// window, and everything it writes read back.
/// </summary>
internal static class LivePowerShell
{
    /// <summary>Runs it with these arguments. Null once it ended, whatever its exit code; otherwise why there is no answer.</summary>
    internal static string? Run(TimeSpan budget, out string output, out string errors, params string[] arguments)
    {
        ProcessStartInfo start = new("powershell.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        foreach (string argument in new[] { "-NoProfile", "-ExecutionPolicy", "Bypass" }.Concat(arguments))
        {
            start.ArgumentList.Add(argument);
        }

        using Process shell = Process.Start(start) ?? throw new InvalidOperationException("powershell.exe did not start");
        Task<string> written = shell.StandardOutput.ReadToEndAsync();
        Task<string> refused = shell.StandardError.ReadToEndAsync();
        if (!shell.WaitForExit(budget))
        {
            // The test's own helper, never Outlook.
            shell.Kill();
            (output, errors) = (string.Empty, string.Empty);
            return "nothing within " + budget.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s";
        }

        (output, errors) = (written.Result, refused.Result);
        return null;
    }
}
