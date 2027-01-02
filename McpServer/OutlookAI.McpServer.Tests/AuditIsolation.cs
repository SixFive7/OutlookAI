// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using OutlookAI.Core.Audit;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Sends every audit line of this test process to a throwaway directory of its own, before any test runs. The tests without
/// Outlook run the product's real write paths, and each of those ends in <see cref="AuditLog.Append"/>, so without this the
/// real log of whoever runs the tests (<c>%LOCALAPPDATA%\OutlookAI\audit.log</c>) fills with mails that never existed.
/// <para>
/// A module initializer is the one hook that runs before any code of this assembly, data sources and the collection orderer
/// included; xunit 2 has no assembly fixture. The directory is under <c>%TEMP%</c>, belongs to this process alone and goes
/// when the process exits. A process that is killed leaves a few kilobytes there.
/// </para>
/// <para>
/// It does not reach a process that a test starts. The T3 tests run the real server, and nothing may redirect the log of a
/// shipped program, so <c>McpStdioClient</c> refuses every call that would write a line.
/// </para>
/// <para>
/// <c>T1/AuditLogIsolationTests</c> checks it without opening the real file, and reads the compiled code of every test for
/// one that names the real log.
/// </para>
/// </summary>
internal static class AuditIsolation
{
    /// <summary>The folder under <c>%TEMP%</c> that holds one throwaway audit directory per test process.</summary>
    internal const string ParentFolderName = "OutlookAI-TestAudit";

    private static string? _throwawayDirectory;

    /// <summary>The throwaway directory of this process.</summary>
    internal static string ThrowawayDirectory => _throwawayDirectory
        ?? throw new InvalidOperationException(
            "The test assembly's module initializer never redirected the audit log, so audit lines from this run "
            + "would reach the real log. Nothing in this assembly may run before it - find out what did.");

    /// <summary>
    /// Holds the throwaway log open with no sharing at all, so that nothing can read it or write to it. Where the log was not
    /// redirected it would be the real one, so that is checked first.
    /// </summary>
    internal static FileStream HoldTheLog()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - refusing to touch the audit log");
        Assert.Equal(ThrowawayDirectory, AuditLog.EffectiveDirectory, ignoreCase: true);
        return new FileStream(AuditLog.EffectiveLogPath, FileMode.Open, FileAccess.Read, FileShare.None);
    }

    [ModuleInitializer]
    [SuppressMessage(
        "Usage",
        "CA2255:The 'ModuleInitializer' attribute should not be used in libraries",
        Justification = "A test assembly is the one library where running first is the point: no test may run before the redirect.")]
    internal static void RedirectThisProcessesAuditLog()
    {
        string directory = Path.Combine(
            Path.GetTempPath(),
            ParentFolderName,
            Environment.ProcessId.ToString(CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N"));

        // Throws for the real directory and for one that is not throwaway. The assembly then does not load and no test runs,
        // which is right: a run that cannot be kept apart must not start.
        AuditLog.RedirectThisProcess(directory);
        _throwawayDirectory = directory;

        AppDomain.CurrentDomain.ProcessExit += (_, _) => TryDelete(directory);
    }

    private static void TryDelete(string directory)
    {
        try
        {
            if (Directory.Exists(directory))
            {
                Directory.Delete(directory, recursive: true);
            }
        }
        catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
        {
            // What stays is a few kilobytes that nothing reads, no reason to fail a finished run.
        }
    }
}
