// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Audit;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The audit log of every change OutlookAI makes: the shape of a line, what is escaped and refused, and real appends to a
/// temporary directory. A draft, move or send whose line cannot be written is reported as failed, so this is part of every
/// change.
/// </summary>
public sealed class AuditLogTests
{
    private static readonly DateTime Ts = new(2026, 7, 23, 10, 11, 12, 345, DateTimeKind.Utc);

    [Fact]
    public void FormatLine_GoldenShape()
    {
        string line = AuditLog.FormatLine(Ts, "new_draft", new (string, string?)[]
        {
            ("entryId", "00AB"),
            ("store", "shared-mailbox@exchange-org.invalid"),
            ("displayed", "false"),
        });

        Assert.Equal(
            "ts=2026-07-23T10:11:12.345Z op=new_draft entryId=\"00AB\" store=\"shared-mailbox@exchange-org.invalid\" displayed=\"false\"",
            line);
    }

    [Fact]
    public void FormatLine_EscapesQuotesBackslashesAndControlChars()
    {
        string line = AuditLog.FormatLine(Ts, "op1", new (string, string?)[]
        {
            ("path", "C:\\dir\\file \"x\".txt"),
            ("note", "line1\r\nline2\tend"),
        });

        Assert.Contains("path=\"C:\\\\dir\\\\file \\\"x\\\".txt\"", line, StringComparison.Ordinal);
        Assert.Contains("note=\"line1\\r\\nline2\\tend\"", line, StringComparison.Ordinal);
        Assert.DoesNotContain('\n', line);
        Assert.DoesNotContain('\r', line);
    }

    [Fact]
    public void FormatLine_OmitsNullValues()
    {
        string line = AuditLog.FormatLine(Ts, "op", new (string, string?)[]
        {
            ("kept", "v"),
            ("dropped", null),
        });

        Assert.Contains("kept=\"v\"", line, StringComparison.Ordinal);
        Assert.DoesNotContain("dropped", line, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("bad op")]
    [InlineData("bad\"op")]
    public void FormatLine_RejectsInvalidOperationTokens(string operation)
    {
        Assert.Throws<ArgumentException>(() => AuditLog.FormatLine(Ts, operation, Array.Empty<(string, string?)>()));
    }

    [Fact]
    public void FormatLine_RejectsInvalidFieldKeys()
    {
        Assert.Throws<ArgumentException>(() =>
            AuditLog.FormatLine(Ts, "op", new (string, string?)[] { ("bad key", "v") }));
        Assert.Throws<ArgumentException>(() =>
            AuditLog.FormatLine(Ts, "op", new (string, string?)[] { ("", "v") }));
    }

    [Fact]
    public void AppendTo_CreatesDirectoryAndAppendsLines()
    {
        string dir = Path.Combine(Path.GetTempPath(), "OutlookAI-AuditLogTests-" + Guid.NewGuid().ToString("N"));
        try
        {
            AuditLog.AppendTo(dir, "first_op", new (string, string?)[] { ("k", "v1") });
            AuditLog.AppendTo(dir, "second_op", new (string, string?)[] { ("k", "v2") });

            string[] lines = File.ReadAllLines(Path.Combine(dir, "audit.log"));
            Assert.Equal(2, lines.Length);
            Assert.Contains("op=first_op", lines[0], StringComparison.Ordinal);
            Assert.Contains("k=\"v1\"", lines[0], StringComparison.Ordinal);
            Assert.Contains("op=second_op", lines[1], StringComparison.Ordinal);
        }
        finally
        {
            if (Directory.Exists(dir))
            {
                Directory.Delete(dir, recursive: true);
            }
        }
    }

    [Fact]
    public void AppendTo_FailureThrows_InsteadOfSwallowing()
    {
        // A file where the directory should be. The caller has to hear that the line was not written.
        string parent = Path.Combine(Path.GetTempPath(), "OutlookAI-AuditLogTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(parent);
        string fileAsDir = Path.Combine(parent, "not-a-directory");
        File.WriteAllText(fileAsDir, "x");
        try
        {
            Assert.Throws<InvalidOperationException>(() =>
                AuditLog.AppendTo(fileAsDir, "op", Array.Empty<(string, string?)>()));
        }
        finally
        {
            Directory.Delete(parent, recursive: true);
        }
    }

    [Fact]
    public void ConcurrentWriters_LoseNoLine_AndGarbleNone()
    {
        // Several servers, one for each chat, append to the same log. Their handles can only append, so no line lands on
        // another, and the writer lock puts them in order. Threads stand in for processes here; AuditLogStressTests runs real
        // ones.
        string dir = Path.Combine(Path.GetTempPath(), "OutlookAI-AuditLogTests-" + Guid.NewGuid().ToString("N"));
        const int Writers = 2;
        const int PerWriter = 2000;
        try
        {
            using Barrier start = new(Writers);
            Exception?[] failures = new Exception?[Writers];
            Thread[] threads = Enumerable.Range(0, Writers).Select(w => new Thread(() =>
            {
                try
                {
                    start.SignalAndWait();
                    for (int i = 0; i < PerWriter; i++)
                    {
                        AuditLog.AppendTo(dir, "writer" + w.ToString(System.Globalization.CultureInfo.InvariantCulture), new (string, string?)[]
                        {
                            ("n", i.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                        });
                    }
                }
                catch (Exception ex)
                {
                    failures[w] = ex;
                }
            })).ToArray();

            foreach (Thread thread in threads)
            {
                thread.Start();
            }

            foreach (Thread thread in threads)
            {
                thread.Join();
            }

            Assert.All(failures, Assert.Null);

            string[] lines = File.ReadAllLines(Path.Combine(dir, AuditLog.LogFileName));
            Assert.Equal(Writers * PerWriter, lines.Length);
            for (int w = 0; w < Writers; w++)
            {
                List<AuditLogEntry> mine = lines
                    .Select(AuditLogReader.ParseLine)
                    .Where(e => e != null && e.Operation == "writer" + w.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    .Select(e => e!)
                    .ToList();

                // Every line of every writer, whole and in that writer's own order.
                Assert.Equal(
                    Enumerable.Range(0, PerWriter).Select(i => i.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                    mine.Select(e => e.Fields.Single().Value));
            }
        }
        finally
        {
            if (Directory.Exists(dir))
            {
                Directory.Delete(dir, recursive: true);
            }
        }
    }

    [Fact]
    public void TheWriterLock_IsPinned_ItsHashInUppercase()
    {
        // Every server that writes one log has to name the same mutex, and Windows compares its name by case. The hash was
        // worked out outside OutlookAI: the SHA-256 of the UTF-8 of "C:\OUTLOOKAI-PIN\AUDIT.LOG", in uppercase hex.
        Assert.Equal(
            @"Global\OutlookAI.AuditLog.14A58B512BC7A86ABF48EECC1DC5EE1D9A573B47FFEEA9E382EC9E5031EE92CF",
            AuditLog.WriterMutexName(@"C:\OutlookAI-pin\audit.log"));
    }

    [Fact]
    public void TheWriterLock_IsOnePerLogFile_WhateverTheSpelling()
    {
        string temp = Path.GetTempPath();
        string log = Path.Combine(temp, "OutlookAI-AuditLogTests-lock", AuditLog.LogFileName);

        // Case, separators and a detour over ".." are the same file.
        Assert.Equal(AuditLog.WriterMutexName(log), AuditLog.WriterMutexName(log.ToUpperInvariant()));
        Assert.Equal(
            AuditLog.WriterMutexName(log),
            AuditLog.WriterMutexName(Path.Combine(temp, "OutlookAI-AuditLogTests-lock", "..", "OutlookAI-AuditLogTests-lock", AuditLog.LogFileName)));

        // Another log has another lock, so the throwaway log of a test run never waits for the real one.
        Assert.NotEqual(
            AuditLog.WriterMutexName(log),
            AuditLog.WriterMutexName(Path.Combine(temp, "OutlookAI-AuditLogTests-other", AuditLog.LogFileName)));

        // A Global name, so that writers in different Windows sessions order against each other. Windows allows one backslash
        // in it, after the namespace.
        string name = AuditLog.WriterMutexName(log);
        Assert.StartsWith(@"Global\OutlookAI.AuditLog.", name, StringComparison.Ordinal);
        Assert.Equal(1, name.Count(c => c == '\\'));
    }

    [Fact]
    public void TheProbe_TriesAgain_WhileAnotherProgramHoldsTheLog_AsAnAppendDoes()
    {
        string dir = Path.Combine(Path.GetTempPath(), "OutlookAI-AuditLogTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            FileStream held = new(Path.Combine(dir, AuditLog.LogFileName), FileMode.Create, FileAccess.Write, FileShare.None);
            try
            {
                int pauses = 0;
                Assert.False(AuditLog.TryProbeWritable(dir, () => pauses++, out string? error));
                Assert.Equal(nameof(IOException), error);
                Assert.Equal(2, pauses);

                Assert.True(AuditLog.TryProbeWritable(dir, held.Dispose, out error));
                Assert.Null(error);
            }
            finally
            {
                held.Dispose();
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void DefaultPaths_LiveUnderTheSharedStateRoot()
    {
        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        Assert.Equal(Path.Combine(localAppData, "OutlookAI"), AuditLog.DefaultDirectory);
        Assert.Equal(Path.Combine(localAppData, "OutlookAI", "audit.log"), AuditLog.DefaultLogPath);
    }
}
