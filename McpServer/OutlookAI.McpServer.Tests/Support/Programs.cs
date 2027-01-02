// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Programs that a test starts: without a window, and with what they say for the test to read. One that says nothing, or does
/// not end, is ended and fails the test, so that it never holds up the run.
/// </summary>
internal static class Programs
{
    /// <summary>Starts a program. Whoever starts one disposes it.</summary>
    public static Process Start(string program, params string[] arguments)
    {
        ProcessStartInfo start = new(program, arguments)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };

        // PowerShell 7's, where the tests were started from it. Windows PowerShell would load its modules.
        start.Environment.Remove("PSModulePath");
        return Process.Start(start) ?? throw new InvalidOperationException("could not start " + program);
    }

    /// <summary>Starts Windows PowerShell, which runs on the .NET Framework, as the add-in does.</summary>
    public static Process WindowsPowerShell(params string[] arguments) =>
        Start(
            Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"),
            ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", .. arguments]);

    /// <summary>The next line that a program says; null when it has nothing more to say.</summary>
    public static string? NextLine(Process program, TimeSpan atMost)
    {
        Task<string?> line = program.StandardOutput.ReadLineAsync();
        bool said = line.Wait(atMost);
        if (!said)
        {
            End(program);
        }

        Assert.True(said, program.StartInfo.FileName + " said nothing within " + atMost.TotalSeconds + " s");
        return line.Result;
    }

    /// <summary>
    /// Waits until a program has ended, and gives all it still said. Both of its streams are read while it runs: a program that
    /// fills one that nobody reads waits for ever.
    /// </summary>
    public static (int ExitCode, string Output, string Errors) ToTheEnd(Process program, TimeSpan atMost)
    {
        Task<string> output = program.StandardOutput.ReadToEndAsync();
        Task<string> errors = program.StartInfo.RedirectStandardError ? program.StandardError.ReadToEndAsync() : Task.FromResult(string.Empty);
        bool ended = program.WaitForExit(atMost);
        if (!ended)
        {
            End(program);
        }

        // Another program that this one started can hold them open for longer.
        bool read = Task.WaitAll([output, errors], TimeSpan.FromSeconds(10));
        string said = read ? output.Result + errors.Result : "(what it said could not be read to its end)";
        Assert.True(ended && read, program.StartInfo.FileName + " did not end within " + atMost.TotalSeconds + " s: " + said);
        return (program.ExitCode, output.Result, errors.Result);
    }

    /// <summary>Ends a program that still runs, and what it started.</summary>
    public static void End(Process program)
    {
        if (!program.HasExited)
        {
            program.Kill(entireProcessTree: true);
            program.WaitForExit(TimeSpan.FromSeconds(10));
        }
    }
}
