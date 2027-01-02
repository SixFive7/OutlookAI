// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Audit;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The lines of an audit log that a test reads to see that an operation was audited: how many there were before it, and those
/// added since. The caller names the log: this process's own (<c>AuditLog.EffectiveLogPath</c>) where the service runs in the
/// test, and the real one only where the server's own process wrote the lines. So a class that reads the real log names it
/// itself, and <c>T1/AuditLogIsolationTests</c> can hold the list of the classes that may.
/// </summary>
internal static class AuditLines
{
    /// <summary>How many lines the log at <paramref name="path"/> holds; none when it is not there yet.</summary>
    public static int Count(string path)
    {
        return Read(path).Count;
    }

    /// <summary>The lines added to the log at <paramref name="path"/> since it held <paramref name="skip"/>.</summary>
    public static IReadOnlyList<string> After(string path, int skip)
    {
        Assert.True(File.Exists(path), "the audit log must exist after the operations under test");
        return Read(path).Skip(skip).ToList();
    }

    /// <summary>The lines of this process's own log that hold <paramref name="part"/>, an id no other test uses, oldest first.</summary>
    public static IReadOnlyList<string> Of(string part)
    {
        return Read(AuditLog.EffectiveLogPath).Where(line => line.Contains(part, StringComparison.OrdinalIgnoreCase)).ToList();
    }

    /// <summary>
    /// The lines of a log, oldest first; none when it is not there yet. Shared for writing, because other tests and the server of
    /// a live test add lines while this reads.
    /// </summary>
    private static List<string> Read(string path)
    {
        List<string> lines = new List<string>();
        if (File.Exists(path))
        {
            using FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using StreamReader reader = new StreamReader(stream);
            for (string? line = reader.ReadLine(); line != null; line = reader.ReadLine())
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
