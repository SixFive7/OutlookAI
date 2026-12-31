// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Audit;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The lines of an audit log a live test reads to see that an operation was audited (Q154): how many
/// there were before it, and those added since. The caller names the log - this process's own,
/// <c>AuditLog.EffectiveLogPath</c>, where the service runs in-process, and the real one only where the
/// server CHILD wrote the lines - so a class that reads the real log goes on naming it itself, as
/// <c>T1/AuditLogIsolationTests</c>' list of the classes allowed to requires.
/// </summary>
internal static class AuditLines
{
    /// <summary>How many lines the log at <paramref name="path"/> holds; none when it is not there yet.</summary>
    public static int Count(string path)
    {
        return File.Exists(path) ? File.ReadAllLines(path).Length : 0;
    }

    /// <summary>The lines added to the log at <paramref name="path"/> since it held <paramref name="skip"/>.</summary>
    public static IReadOnlyList<string> After(string path, int skip)
    {
        Assert.True(File.Exists(path), "the audit log must exist after the operations under test");
        return File.ReadAllLines(path).Skip(skip).ToList();
    }

    /// <summary>The lines of this process's own log that hold <paramref name="part"/>, an id no other test uses, oldest first.</summary>
    public static IReadOnlyList<string> Of(string part)
    {
        if (!File.Exists(AuditLog.EffectiveLogPath))
        {
            return Array.Empty<string>();
        }

        // Shared for writing: other test classes append to the same log while this one reads it.
        using FileStream stream = new FileStream(
            AuditLog.EffectiveLogPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using StreamReader reader = new StreamReader(stream);
        List<string> lines = new List<string>();
        for (string? line = reader.ReadLine(); line != null; line = reader.ReadLine())
        {
            if (line.Contains(part, StringComparison.OrdinalIgnoreCase))
            {
                lines.Add(line);
            }
        }

        return lines;
    }

    /// <summary>
    /// Holds this process's own log open with no sharing at all, so that nothing can read it or add a line until it is given
    /// free. No other test class runs beside the one that asks for it.
    /// </summary>
    public static FileStream Lock()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - refusing to touch the audit log");
        AuditLog.Append("t1_lock_probe");
        return AuditIsolation.HoldTheLog();
    }

    /// <summary>Where the first line of <paramref name="operation"/> with <paramref name="field"/> stands; -1 when there is none.</summary>
    public static int IndexOf(IReadOnlyList<string> lines, string operation, string field)
    {
        for (int i = 0; i < lines.Count; i++)
        {
            if (lines[i].Contains(operation, StringComparison.Ordinal) && lines[i].Contains(field, StringComparison.Ordinal))
            {
                return i;
            }
        }

        return -1;
    }
}
