// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Reflection;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Starts <c>OutlookAI.AuditLogStress</c>, for what a test cannot do in its own process: many processes at once, .NET
/// Framework, or a process in which nothing has run yet. The test project does not reference its assembly; the build writes
/// where its two builds are into this one (<c>AssemblyMetadata("AuditLogStressBinDir")</c> in the csproj).
/// </summary>
internal static class StressProgram
{
    /// <summary>The .NET build: the runtime of the mail server.</summary>
    public const string Net11 = "net11.0-windows";

    /// <summary>The .NET Framework build: the runtime of the add-in.</summary>
    public const string Net48 = "net48";

    /// <summary>Starts one build without a window, its output for the caller to read. The caller waits for it and disposes it.</summary>
    public static Process Start(string runtime, params string[] arguments)
    {
        string bin = typeof(StressProgram).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>()
            .Single(a => a.Key == "AuditLogStressBinDir").Value!;
        string exe = Path.Combine(bin, runtime, "OutlookAI.AuditLogStress.exe");
        Assert.True(File.Exists(exe), "the stress program is not built at '" + exe + "'");
        ProcessStartInfo info = new(exe, string.Join(" ", arguments))
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = false,
        };
        return Process.Start(info) ?? throw new InvalidOperationException("could not start " + exe);
    }

    /// <summary>
    /// Runs one build to its end and gives its exit code and all it said. One that does not end in time is ended, and the test
    /// fails.
    /// </summary>
    public static async Task<(int ExitCode, string Said)> Run(string runtime, TimeSpan atMost, params string[] arguments)
    {
        using Process program = Start(runtime, arguments);
        Task<string> reading = program.StandardOutput.ReadToEndAsync();
        bool ended = program.WaitForExit(atMost);
        if (!ended)
        {
            program.Kill();
        }

        string said = await reading;
        Assert.True(ended, "it did not end within " + atMost.TotalSeconds + " s: " + said);
        return (program.ExitCode, said);
    }

    /// <summary>An argument with spaces in it, as one argument.</summary>
    public static string Quote(string value) => "\"" + value + "\"";
}
