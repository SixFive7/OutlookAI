// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One short script in a hidden Windows PowerShell of the test's own: how the live tests reach UI Automation, whose managed
/// client is part of WPF, which this test project does not reference. A script that runs past its time is ended - the
/// test's own helper, never Outlook.
/// </summary>
internal static class HiddenWindowsPowerShell
{
    /// <summary>What the script wrote, and what it wrote to its error stream; null when it did not end within <paramref name="budget"/>.</summary>
    internal static (string Output, string Errors)? Run(string script, TimeSpan budget)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(script);
        ProcessStartInfo start = new("powershell.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };

        // Without it a first start on a machine writes "Preparing modules for first use." to the error stream.
        string quietly = "$ProgressPreference = 'SilentlyContinue'\n" + script;
        foreach (string argument in new[] { "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", Convert.ToBase64String(Encoding.Unicode.GetBytes(quietly)) })
        {
            start.ArgumentList.Add(argument);
        }

        using Process helper = Process.Start(start) ?? throw new InvalidOperationException("powershell.exe did not start");
        Task<string> output = helper.StandardOutput.ReadToEndAsync();
        Task<string> errors = helper.StandardError.ReadToEndAsync();
        if (!helper.WaitForExit((int)budget.TotalMilliseconds))
        {
            helper.Kill();
            return null;
        }

        return (output.Result, errors.Result);
    }
}
