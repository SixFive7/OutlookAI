using System.Diagnostics;
using System.Reflection;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Starts <c>OutlookAI.AuditLogStress</c>, the program this suite runs what it checks in when the test
/// host itself will not do: many processes at once, or a process nothing has run in yet. The test
/// project does not reference its assembly; where its two builds are is baked in at build time
/// (<c>AssemblyMetadata("AuditLogStressBinDir")</c> in the csproj).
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

    /// <summary>An argument with spaces in it, as one argument.</summary>
    public static string Quote(string value) => "\"" + value + "\"";
}
