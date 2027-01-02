// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Text;
using OutlookAI.AuditLogStress;
using OutlookAI.Core.Audit;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The audit log under many writing processes at once: the OutlookAI servers of all chats append to one file. Each run starts
/// copies of <c>OutlookAI.AuditLogStress</c>, on .NET 11 and on .NET Framework 4.8, against one throwaway log. Lines are up
/// to 64 KB, and <see cref="StressLines"/> works out again what every line must hold, byte for byte.
/// <para>
/// With the lock, every line is whole, each writer's lines are complete and in its own order, a line written without the lock
/// says so, and the others are in time order, also with the lock held past its wait. With the lock off, every line is still
/// whole and none is lost: Windows does not document that two appends cannot mix their bytes, so it is tried here. With a
/// writer killed in the middle of an append, exactly one fragment is found, the next line starts on a line of its own, and
/// nothing else is lost. What each run measured goes to the output.
/// </para>
/// </summary>
public sealed class AuditLogStressTests : IDisposable
{
    private const int Seed = 117;

    /// <summary>
    /// Lines per writer in the two runs of eight processes, 40 of the 1,000 about 64 KB long. Twice as many take 34 s on the
    /// build VM with the lock, where one append costs about 10 ms and the lock makes the writers take turns, and 16 s without
    /// it.
    /// </summary>
    private const int LinesPerWriter = 125;
    private static readonly TimeSpan StartTimeout = TimeSpan.FromSeconds(60);
    private static readonly TimeSpan RunTimeout = TimeSpan.FromSeconds(240);

    private readonly ITestOutputHelper _output;
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "OutlookAI-AuditLogStress-" + Guid.NewGuid().ToString("N"));
    private readonly List<Process> _processes = new();

    public AuditLogStressTests(ITestOutputHelper output)
    {
        _output = output;
        Directory.CreateDirectory(_dir);
    }

    private string LogPath => Path.Combine(_dir, AuditLog.LogFileName);

    public void Dispose()
    {
        foreach (Process process in _processes)
        {
            try
            {
                if (!process.HasExited)
                {
                    process.Kill();
                    process.WaitForExit(10_000);
                }
            }
            catch (Exception ex) when (ex is InvalidOperationException || ex is System.ComponentModel.Win32Exception)
            {
            }

            process.Dispose();
        }

        try
        {
            Directory.Delete(_dir, recursive: true);
        }
        catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
        {
        }
    }

    /// <summary>
    /// The lock is taken when it can be had: a writer that cannot get it within
    /// <see cref="AuditLog.WriterLockWaitMilliseconds"/> appends anyway, and its line says <c>lock="timeout"</c>. A starved
    /// PC does that: with three build runs and four Outlook guests on one host, 12 of 1,000 lines were written that way. So
    /// this does not ask that no line is. It asks that each such line says so, as many per writer as the writer's own
    /// <see cref="AuditLog.WriterLockTimeouts"/> counted; that the other lines are in time order, because a line's time is
    /// taken under the lock; and that most lines are such, which a lock that never worked could not show.
    /// </summary>
    [Fact]
    public void EightWriterProcesses_OnBothRuntimes_WithTheLock_KeepEveryLineWhole_AndTheLockedLinesInTimeOrder()
    {
        Writer[] writers = StartWriters("lockon", lockOn: true, net11: 6, net48: 2, lines: LinesPerWriter);
        Stopwatch elapsed = Go(writers);
        WaitAll(writers);
        elapsed.Stop();

        Report("lock on", writers, elapsed);
        List<AuditLogEntry> lines = VerifyEveryLine(writers, out AuditLogScan scan);
        int lockedInversions = CountTimeInversions(lines, lockedOnly: true);
        int fileInversions = CountTimeInversions(lines, lockedOnly: false);
        _output.WriteLine("  lines written without the lock (marked timeout): " + scan.LinesWithoutWriterLock.ToString(CultureInfo.InvariantCulture)
            + "; time inversions among the locked lines: " + lockedInversions.ToString(CultureInfo.InvariantCulture)
            + ", in the file as a whole: " + fileInversions.ToString(CultureInfo.InvariantCulture));

        AssertTheLocksPromise(lines, writers);

        // A lock that nobody could take would mark every line.
        Assert.True(
            scan.LinesWithoutWriterLock * 2 < lines.Count,
            scan.LinesWithoutWriterLock.ToString(CultureInfo.InvariantCulture) + " of " + lines.Count.ToString(CultureInfo.InvariantCulture)
                + " lines were written without the lock - most must have been written under it");

        // A loss would show: the same log with lines taken out and lines damaged reports exactly those, by writer and number.
        LossOnThisLogIsVisible(writers);
    }

    /// <summary>
    /// What the run above meets only on a starved PC, made to happen: this process holds the writer lock until each of three
    /// writers has appended a line. Each first append ran out its wait, says <c>lock="timeout"</c> and is counted by its
    /// writer, and once the lock is free the rest is written under it, in time order.
    /// </summary>
    [Fact]
    public void WritersHeldOffPastTheLocksWait_AppendAnyway_MarkTheLine_AndCountIt()
    {
        Writer[] writers = StartWriters("held", lockOn: true, net11: 2, net48: 1, lines: 10);
        Stopwatch elapsed;
        using (AuditLog.AuditWriterLock held = AuditLog.AuditWriterLock.Acquire(LogPath))
        {
            Assert.True(held.Owned, "this process could not take the writer lock to hold it");
            elapsed = Go(writers);

            // While this process holds the lock, only an append that ran out its wait can write, however slow the PC.
            Stopwatch waited = Stopwatch.StartNew();
            while (writers.Any(w => CountLinesOf(w.Name) == 0))
            {
                Assert.True(waited.Elapsed < RunTimeout, "not every writer appended while the lock was held");
                Thread.Sleep(250);
            }
        }

        WaitAll(writers);
        elapsed.Stop();

        Report("lock held past the wait", writers, elapsed);
        List<AuditLogEntry> lines = VerifyEveryLine(writers, out AuditLogScan scan);
        _output.WriteLine("  lines written without the lock (marked timeout): " + scan.LinesWithoutWriterLock.ToString(CultureInfo.InvariantCulture));

        foreach (Writer writer in writers)
        {
            Assert.True(writer.LockTimeouts() >= 1, writer.Name + " never ran out the wait, although the lock was held past it: " + writer.Transcript());
        }

        AssertTheLocksPromise(lines, writers);
    }

    [Fact]
    public void EightWriterProcesses_WithTheLockDisabled_StillOverwriteNothing_AndInterleaveNothing()
    {
        // Nothing orders these appends. That a line arrives whole, and none is lost, rests on FILE_APPEND_DATA alone: a byte
        // of one line inside another would fail its checksum. The order is the lock's work, so it is only reported here.
        Writer[] writers = StartWriters("lockoff", lockOn: false, net11: 6, net48: 2, lines: LinesPerWriter);
        Stopwatch elapsed = Go(writers);
        WaitAll(writers);
        elapsed.Stop();

        Report("lock DISABLED", writers, elapsed);
        List<AuditLogEntry> lines = VerifyEveryLine(writers, out AuditLogScan scan);
        _output.WriteLine("  time inversions in file order (nothing orders these appends): "
            + CountTimeInversions(lines, lockedOnly: false).ToString(CultureInfo.InvariantCulture));

        Assert.Equal(lines.Count, scan.LinesWithoutWriterLock);
        Assert.All(lines, line => Assert.Equal(AuditLog.LockDisabled, line.WriterLock));
    }

    [Fact]
    public void AWriterKilledMidAppend_LeavesOneDetectedFragment_TheLockIsPassedOn_AndNothingElseIsLost()
    {
        // 1. A writer that takes the lock, writes half a line and is killed there.
        string readyName = EventName("torn");
        Process tear;
        using (EventWaitHandle torn = new(false, EventResetMode.ManualReset, readyName))
        {
            tear = Launch(StressProgram.Net11, "tear", StressProgram.Quote(_dir), readyName);
            Assert.True(torn.WaitOne(StartTimeout), "the tearing writer never reported its half line");
        }

        // 2. Four ordinary writers, and one that appends until it is killed. All of them wait for the lock of the first.
        Writer[] finite = StartWriters("killrun", lockOn: true, net11: 3, net48: 1, lines: 75);
        Writer endless = StartWriter("endless", StressProgram.Net11, lockOn: true, lines: -1, finite[0].StartEvent);
        Writer[] all = finite.Concat(new[] { endless }).ToArray();
        WaitReady(all);
        Stopwatch elapsed = Go(all);
        Thread.Sleep(300);
        tear.Kill();
        Assert.True(tear.WaitForExit(30_000), "the tearing writer did not die");

        // 3. The ordinary writers finish, and the endless one is killed wherever it is in its append.
        WaitAll(finite);
        DateTime deadline = DateTime.UtcNow + RunTimeout;
        while (CountLinesOf("endless") < 40 && DateTime.UtcNow < deadline)
        {
            Thread.Sleep(100);
        }

        endless.Process.Kill();
        Assert.True(endless.Process.WaitForExit(30_000), "the endless writer did not die");

        // 4. One more writer. Whatever the two dead ones left, its line has to start clean.
        Writer after = StartWriter("after", StressProgram.Net48, lockOn: true, lines: 1, EventName("after"));
        WaitReady(new[] { after });
        Go(new[] { after });
        WaitAll(new[] { after });
        elapsed.Stop();

        Report("writer killed mid-append", all.Concat(new[] { after }).ToArray(), elapsed);
        List<AuditLogEntry> lines = VerifyEveryLine(finite.Concat(new[] { endless, after }).ToArray(), out AuditLogScan scan);
        Assert.Equal(0, CountTimeInversions(lines, lockedOnly: true));

        // The fragment does not parse, so it counts as malformed and not as a failed checksum, and the line after it starts
        // on a line of its own.
        Assert.Equal(1, scan.MalformedLines);
        Assert.Equal(0, scan.ChecksumFailures);
        byte[] head = ReadHead(64 * 1024);
        int firstBreak = Array.IndexOf(head, (byte)'\n');
        Assert.True(firstBreak > 0, "no line break after the fragment");
        Assert.DoesNotContain(" crc=\"", Encoding.UTF8.GetString(head, 0, firstBreak), StringComparison.Ordinal);
        Assert.Equal("ts=", Encoding.ASCII.GetString(head, firstBreak + 1, 3));

        // The first whole line took over the lock that the killed writer held, and says so.
        Assert.Equal(AuditLog.LockAbandoned, lines[0].WriterLock);
        Assert.InRange(scan.LinesAfterAbandonedLock, 1, 2);
        _output.WriteLine("abandoned-lock lines: " + scan.LinesAfterAbandonedLock.ToString(CultureInfo.InvariantCulture)
            + " (2 means the endless writer was killed holding the lock too)");

        // The endless writer's lines stop where it was killed, and none is missing before that.
        long endlessLines = lines.Count(l => Field(l, "writer") == "endless");
        Assert.True(endlessLines >= 40, "the endless writer wrote only " + endlessLines.ToString(CultureInfo.InvariantCulture));
        Assert.Equal(0, scan.MissingLines);
    }

    [Fact]
    public void WriteThroughCost_IsMeasured_OnBothRuntimes()
    {
        // What FILE_FLAG_WRITE_THROUGH costs: the time of opening, appending and closing with and without it, and of the
        // product's whole append, on each runtime.
        foreach (string runtime in new[] { StressProgram.Net11, StressProgram.Net48 })
        {
            string dir = Path.Combine(_dir, "bench-" + runtime);
            Process bench = Launch(runtime, "bench", StressProgram.Quote(dir), "150", "400");
            List<string> output = new();
            bench.OutputDataReceived += (_, e) =>
            {
                if (e.Data != null)
                {
                    lock (output)
                    {
                        output.Add(e.Data);
                    }
                }
            };
            bench.BeginOutputReadLine();
            Assert.True(bench.WaitForExit((int)RunTimeout.TotalMilliseconds), "the benchmark did not finish");
            bench.WaitForExit();
            Assert.Equal(0, bench.ExitCode);
            lock (output)
            {
                Assert.Equal(3, output.Count(l => l.StartsWith("bench ", StringComparison.Ordinal)));
                foreach (string line in output)
                {
                    _output.WriteLine(runtime + ": " + line);
                }
            }
        }
    }

    // ================================================================== running writers

    private Writer[] StartWriters(string prefix, bool lockOn, int net11, int net48, long lines)
    {
        string startEvent = EventName(prefix);
        List<Writer> writers = new();
        for (int i = 0; i < net11 + net48; i++)
        {
            string runtime = i < net11 ? StressProgram.Net11 : StressProgram.Net48;
            string name = prefix + i.ToString("00", CultureInfo.InvariantCulture) + (runtime == StressProgram.Net48 ? "fx" : "core");
            writers.Add(StartWriter(name, runtime, lockOn, lines, startEvent));
        }

        WaitReady(writers);
        return writers.ToArray();
    }

    private Writer StartWriter(string name, string runtime, bool lockOn, long lines, string startEvent)
    {
        // The event has to be there before a writer opens it.
        EventWaitHandle start = new(false, EventResetMode.ManualReset, startEvent, out bool _);
        Process process = Launch(runtime, "write", StressProgram.Quote(_dir), name, lines.ToString(CultureInfo.InvariantCulture),
            Seed.ToString(CultureInfo.InvariantCulture), lockOn ? "on" : "off", startEvent);
        Writer writer = new(name, runtime, lines, process, start, startEvent);
        process.OutputDataReceived += (_, e) => writer.Receive(e.Data);
        process.BeginOutputReadLine();
        return writer;
    }

    private static void WaitReady(IEnumerable<Writer> writers)
    {
        foreach (Writer writer in writers)
        {
            Assert.True(writer.Ready.Wait(StartTimeout), writer.Name + " never became ready: " + writer.Transcript());
        }
    }

    private static Stopwatch Go(IEnumerable<Writer> writers)
    {
        foreach (Writer writer in writers)
        {
            writer.Start.Set();
        }

        return Stopwatch.StartNew();
    }

    private static void WaitAll(IEnumerable<Writer> writers)
    {
        foreach (Writer writer in writers)
        {
            Assert.True(writer.Process.WaitForExit((int)RunTimeout.TotalMilliseconds), writer.Name + " did not finish");
            writer.Process.WaitForExit();
            Assert.True(writer.Process.ExitCode == 0, writer.Name + " failed: " + writer.Transcript());
        }
    }

    private Process Launch(string runtime, params string[] arguments)
    {
        Process process = StressProgram.Start(runtime, arguments);
        _processes.Add(process);
        return process;
    }

    private static string EventName(string what) => @"Local\OutlookAI.AuditLogStress." + what + "." + Guid.NewGuid().ToString("N");

    // ================================================================== reading back

    /// <summary>
    /// Pages through the whole log as audit_log does, checks that the pages add up to the file, and checks every line against
    /// what its writer must have written. Returns the lines in the order of the file.
    /// </summary>
    private List<AuditLogEntry> VerifyEveryLine(Writer[] writers, out AuditLogScan scan)
    {
        AuditLogFilter all = new(null, null, null, null);
        List<AuditLogEntry> newestFirst = new();
        AuditLogPosition? next = null;
        AuditLogScan? first = null;
        do
        {
            AuditLogScan page = AuditLogReader.Read(LogPath, all, 100, next);
            Assert.NotEqual(AuditLogResumeStatus.PositionNotFound, page.Resume);
            first ??= page;
            newestFirst.AddRange(page.Entries);
            next = page.NextPosition;
        }
        while (next != null);

        scan = first!;
        Assert.Equal(scan.Matched, newestFirst.Count);
        Assert.Equal(0, scan.UnverifiedLines);
        Assert.Equal(0, scan.DuplicateLines);
        Assert.False(scan.IncompleteLastLine);

        List<AuditLogEntry> lines = Enumerable.Reverse(newestFirst).ToList();
        Dictionary<string, Writer> byName = writers.ToDictionary(w => w.Name);
        Dictionary<string, long> lastN = new();
        foreach (AuditLogEntry line in lines)
        {
            Assert.Equal(StressLines.Operation, line.Operation);
            Assert.True(line.Checksummed);
            string name = Field(line, "writer");
            Writer writer = byName[name];
            long n = long.Parse(Field(line, "n"), CultureInfo.InvariantCulture);

            // Byte for byte what this writer wrote as its line n, and the n-th of its lines in this file.
            Assert.Equal(StressLines.Payload(Seed, name, n), Field(line, "data"));
            Assert.Equal(n, line.Seq);
            Assert.Equal(writer.Pid, line.Pid);
            Assert.True(lastN.TryGetValue(name, out long previous) ? n == previous + 1 : n == 1,
                name + " line " + n.ToString(CultureInfo.InvariantCulture) + " is out of its writer's order");
            lastN[name] = n;
        }

        foreach (Writer writer in writers.Where(w => w.Lines > 0))
        {
            Assert.Equal(writer.Lines, lastN.TryGetValue(writer.Name, out long n) ? n : 0);
        }

        Assert.Equal(lines.Count, scan.VerifiedLines);
        Assert.Equal(0, scan.MissingLines);
        Assert.Equal(lastN.Count, scan.Writers);
        return lines;
    }

    /// <summary>
    /// Copies the finished log without seven of its lines and with three damaged by one character, and checks that the reader
    /// names exactly those ten as missing and the three as checksum failures. None is a writer's last line: nothing follows
    /// that one, so its number cannot show that it is missing.
    /// </summary>
    private void LossOnThisLogIsVisible(Writer[] writers)
    {
        string[] raw = File.ReadAllLines(LogPath);
        Dictionary<string, long> lastOf = writers.ToDictionary(w => w.Pid.ToString(CultureInfo.InvariantCulture), w => w.Lines);
        List<string> kept = new();
        HashSet<(int, long)> expectedMissing = new();
        int dropped = 0;
        int damaged = 0;
        for (int i = 0; i < raw.Length; i++)
        {
            AuditLogEntry entry = AuditLogReader.ParseLine(raw[i])!;
            bool candidate = entry.Seq < lastOf[entry.Pid!.Value.ToString(CultureInfo.InvariantCulture)] && i % 61 == 13;
            if (candidate && dropped < 7)
            {
                dropped++;
                expectedMissing.Add((entry.Pid.Value, entry.Seq!.Value));
                continue;
            }

            if (candidate && damaged < 3)
            {
                damaged++;
                expectedMissing.Add((entry.Pid.Value, entry.Seq!.Value));
                // A letter that is no part of an escape, changed into another: the line still parses, and only its checksum
                // can tell.
                int at = raw[i].IndexOf(" data=\"", StringComparison.Ordinal) + 7;
                while ("abcdefghijklmopqsuvwxyz".IndexOf(raw[i][at]) < 0 || raw[i][at - 1] == '\\')
                {
                    at++;
                }

                char swapped = raw[i][at] == 'a' ? 'b' : 'a';
                kept.Add(raw[i].Substring(0, at) + swapped + raw[i].Substring(at + 1));
                continue;
            }

            kept.Add(raw[i]);
        }

        Assert.Equal(7, dropped);
        Assert.Equal(3, damaged);
        string copy = Path.Combine(_dir, "lossy", AuditLog.LogFileName);
        Directory.CreateDirectory(Path.GetDirectoryName(copy)!);
        File.WriteAllText(copy, string.Join("\n", kept) + "\n", new UTF8Encoding(false));

        AuditLogScan scan = AuditLogReader.Read(copy, new AuditLogFilter(null, null, null, null), 1);
        Assert.Equal(3, scan.ChecksumFailures);
        Assert.Equal(3, scan.MalformedLines);
        Assert.Equal(10, scan.MissingLines);
        HashSet<(int, long)> reported = new();
        foreach (AuditLogGap gap in scan.Gaps)
        {
            for (long seq = gap.FirstMissing; seq <= gap.LastMissing; seq++)
            {
                reported.Add((gap.Pid, seq));
            }
        }

        Assert.Equal(expectedMissing.OrderBy(x => x), reported.OrderBy(x => x));
        _output.WriteLine("  loss check: 7 lines removed and 3 damaged in a copy - reported missing="
            + scan.MissingLines.ToString(CultureInfo.InvariantCulture) + ", checksum failures="
            + scan.ChecksumFailures.ToString(CultureInfo.InvariantCulture) + ", every one named by writer and seq");
    }

    private long CountLinesOf(string writer)
    {
        if (!File.Exists(LogPath))
        {
            return 0;
        }

        AuditLogScan scan = AuditLogReader.Read(LogPath, new AuditLogFilter(null, null, null, null), 100_000);
        return scan.Entries.Count(e => Field(e, "writer") == writer);
    }

    /// <summary>
    /// With the lock on, a line was written under it or says that its writer ran out the wait, as often per writer as that
    /// writer counted (<see cref="AuditLog.WriterLockTimeouts"/>), and the lines written under it are in time order.
    /// </summary>
    private static void AssertTheLocksPromise(List<AuditLogEntry> lines, Writer[] writers)
    {
        Assert.All(lines, line => Assert.True(
            line.WriterLock == null || line.WriterLock == AuditLog.LockTimeout,
            Field(line, "writer") + " line " + Field(line, "n") + " says lock=\"" + line.WriterLock + "\""));

        foreach (Writer writer in writers)
        {
            long marked = lines.Count(l => Field(l, "writer") == writer.Name && l.WriterLock == AuditLog.LockTimeout);
            Assert.True(
                marked == writer.LockTimeouts(),
                writer.Name + ": " + marked.ToString(CultureInfo.InvariantCulture) + " line(s) marked timeout, and the writer counted "
                    + writer.LockTimeouts().ToString(CultureInfo.InvariantCulture) + " append(s) that ran out the wait - " + writer.Transcript());
        }

        Assert.Equal(0, CountTimeInversions(lines, lockedOnly: true));
    }

    private static int CountTimeInversions(List<AuditLogEntry> lines, bool lockedOnly)
    {
        int inversions = 0;
        DateTime previous = DateTime.MinValue;
        foreach (AuditLogEntry line in lines)
        {
            if (lockedOnly && line.WriterLock != null && line.WriterLock != AuditLog.LockAbandoned)
            {
                continue;
            }

            if (line.TimestampUtc < previous)
            {
                inversions++;
            }
            else
            {
                previous = line.TimestampUtc;
            }
        }

        return inversions;
    }

    private byte[] ReadHead(int max)
    {
        using FileStream stream = new(LogPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        byte[] buffer = new byte[(int)Math.Min(max, stream.Length)];
        int read = 0;
        while (read < buffer.Length)
        {
            int n = stream.Read(buffer, read, buffer.Length - read);
            if (n == 0)
            {
                break;
            }

            read += n;
        }

        return buffer;
    }

    /// <summary>What the run measured, written before any check, so that a run that fails keeps its numbers.</summary>
    private void Report(string run, Writer[] writers, Stopwatch elapsed)
    {
        AuditLogScan scan = AuditLogReader.Read(LogPath, new AuditLogFilter(null, null, null, null), 1);
        long bytes = new FileInfo(LogPath).Length;
        _output.WriteLine(run + ": " + writers.Length.ToString(CultureInfo.InvariantCulture) + " writer processes ("
            + writers.Count(w => w.Runtime == StressProgram.Net11).ToString(CultureInfo.InvariantCulture) + " .NET 11, "
            + writers.Count(w => w.Runtime == StressProgram.Net48).ToString(CultureInfo.InvariantCulture) + " .NET Framework 4.8), "
            + scan.LinesScanned.ToString(CultureInfo.InvariantCulture) + " lines, "
            + bytes.ToString(CultureInfo.InvariantCulture) + " bytes, "
            + elapsed.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture) + " ms");
        _output.WriteLine("  verified=" + scan.VerifiedLines.ToString(CultureInfo.InvariantCulture)
            + " malformed=" + scan.MalformedLines.ToString(CultureInfo.InvariantCulture)
            + " checksumFailures=" + scan.ChecksumFailures.ToString(CultureInfo.InvariantCulture)
            + " missing=" + scan.MissingLines.ToString(CultureInfo.InvariantCulture)
            + " duplicates=" + scan.DuplicateLines.ToString(CultureInfo.InvariantCulture)
            + " withoutLock=" + scan.LinesWithoutWriterLock.ToString(CultureInfo.InvariantCulture)
            + " afterAbandonedLock=" + scan.LinesAfterAbandonedLock.ToString(CultureInfo.InvariantCulture)
            + " writers=" + scan.Writers.ToString(CultureInfo.InvariantCulture));
        foreach (Writer writer in writers)
        {
            _output.WriteLine("  " + writer.Runtime + " " + writer.Transcript());
        }
    }

    private static string Field(AuditLogEntry entry, string key) => entry.Fields.Single(f => f.Key == key).Value;

    private sealed class Writer
    {
        private readonly List<string> _lines = new();

        internal Writer(string name, string runtime, long lines, Process process, EventWaitHandle start, string startEvent)
        {
            Name = name;
            Runtime = runtime;
            Lines = lines;
            Process = process;
            Start = start;
            StartEvent = startEvent;
        }

        internal string Name { get; }

        internal string Runtime { get; }

        internal long Lines { get; }

        internal Process Process { get; }

        internal EventWaitHandle Start { get; }

        internal string StartEvent { get; }

        internal int Pid => Process.Id;

        internal ManualResetEventSlim Ready { get; } = new(false);

        internal void Receive(string? line)
        {
            if (line == null)
            {
                return;
            }

            lock (_lines)
            {
                _lines.Add(line);
            }

            if (line.StartsWith("ready ", StringComparison.Ordinal))
            {
                Ready.Set();
            }
        }

        internal string Transcript()
        {
            lock (_lines)
            {
                return string.Join(" | ", _lines);
            }
        }

        /// <summary>
        /// The appends that ran out the lock's wait, as this writer counted them (<see cref="AuditLog.WriterLockTimeouts"/>):
        /// the <c>lockTimeouts=</c> of its <c>done</c> line.
        /// </summary>
        internal long LockTimeouts()
        {
            const string Key = " lockTimeouts=";
            string done;
            lock (_lines)
            {
                done = _lines.Single(l => l.StartsWith("done ", StringComparison.Ordinal));
            }

            int start = done.IndexOf(Key, StringComparison.Ordinal);
            Assert.True(start >= 0, Name + "'s done line names no lockTimeouts: " + done);
            start += Key.Length;
            int end = done.IndexOf(' ', start);
            return long.Parse(end < 0 ? done.Substring(start) : done.Substring(start, end - start), CultureInfo.InvariantCulture);
        }
    }
}
