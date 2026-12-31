// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Buffers.Binary;
using System.IO.Pipes;
using System.Text;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The reader of another process's handles (<see cref="ProcessHandleCensus"/>, Q256 (a)), proven on the test process
/// itself - no Outlook needed: what a handful of objects opened here adds to the count of their type, what a file handle is
/// called, and that a pipe somebody is reading from, whose name Windows does not give until the read ends, costs the
/// reader its time limit and no more. The parsing and the arithmetic are pinned on buffers made here.
/// </summary>
public sealed class ProcessHandleCensusTests
{
    private static readonly TimeSpan PerHandle = TimeSpan.FromSeconds(2);

    [Fact]
    public void AReading_CountsTheObjectsOfOneTypeThatWereOpenedSinceTheLast()
    {
        ProcessHandleReading before = ProcessHandleCensus.Read(Environment.ProcessId);
        List<Mutex> opened = new();
        try
        {
            for (int i = 0; i < 40; i++)
            {
                opened.Add(new Mutex(initiallyOwned: false));
            }

            ProcessHandleReading after = ProcessHandleCensus.Read(Environment.ProcessId);

            // A mutex and nothing else, so no other thread of the test host is likely to open one meanwhile; a few are allowed for.
            Assert.InRange(after.Of("Mutant") - before.Of("Mutant"), 40, 45);
            Assert.Contains(ProcessHandleCensus.Growth(before, after), g => g.Type == "Mutant");
            Assert.True(ProcessHandleCensus.New(before, after).Count(h => h.Type == "Mutant") >= 40, "every new handle is one the first reading did not have");
            Assert.True(after.Of("File") > 0 && after.Of("Event") > 0 && after.Of("Thread") > 0, "the types every process holds are named");
            Assert.Equal(after.Total, after.ByType.Values.Sum());
            Assert.True(after.Threads > 0 && after.PrivateMegabytes > 0, "threads and private bytes are read too");
        }
        finally
        {
            opened.ForEach(m => m.Dispose());
        }
    }

    [Fact]
    public void AFileHandle_IsNamedByItsFile_WithTheUsersFolderLeftOut()
    {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + "-handle-census-name.tmp");
        using FileStream file = new(path, FileMode.Create, FileAccess.ReadWrite, FileShare.Read, 4096, FileOptions.DeleteOnClose);
        ProcessHandle handle = Mine(file.SafeFileHandle.DangerousGetHandle());

        (string name, int count) = Assert.Single(ProcessHandleCensus.NamesOf(Environment.ProcessId, new[] { handle }, PerHandle));

        Assert.Equal(1, count);
        Assert.Equal("File", handle.Type);
        Assert.EndsWith("handle-census-name.tmp", name, StringComparison.Ordinal);
        Assert.DoesNotContain(@"\Users\" + Environment.UserName, name, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task APipeSomebodyReadsFrom_CostsItsTimeLimitAndNoMore()
    {
        string pipe = "OutlookAI-handle-census-" + Guid.NewGuid().ToString("N");
        using NamedPipeServerStream server = new(pipe, PipeDirection.InOut, 1, PipeTransmissionMode.Byte, PipeOptions.None);
        using NamedPipeClientStream client = new(".", pipe, PipeDirection.InOut, PipeOptions.None);
        Task connected = Task.Run(server.WaitForConnection);
        client.Connect(5_000);
        await connected.WaitAsync(TimeSpan.FromSeconds(5));

        // A synchronous read holds the file object: Windows answers nothing about that handle until the read ends.
        Task<int> reading = Task.Factory.StartNew(() => server.ReadByte(), CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
        await Task.Delay(300);
        ProcessHandle busy = Mine(server.SafePipeHandle.DangerousGetHandle());
        using Mutex mutex = new(initiallyOwned: false);
        ProcessHandle free = Mine(mutex.SafeWaitHandle.DangerousGetHandle());

        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        IReadOnlyList<(string Name, int Count)> names = ProcessHandleCensus.NamesOf(Environment.ProcessId, new[] { busy, free }, TimeSpan.FromMilliseconds(500));
        long ms = clock.ElapsedMilliseconds;
        client.WriteByte(1);

        Assert.Contains((ProcessHandleCensus.NoAnswer, 1), names);
        Assert.Contains((ProcessHandleCensus.NoName, 1), names);
        Assert.True(ms < 5_000, "one handle that does not answer costs its own limit, not the reading: " + ms + " ms");
        Assert.Equal(1, await reading.WaitAsync(TimeSpan.FromSeconds(5)));
    }

    [Fact]
    public void ASnapshotBuffer_IsReadEntryByEntry_AndATypeWithoutANameByItsNumber()
    {
        byte[] buffer = new byte[ProcessHandleCensus.SnapshotHeaderBytes + (2 * ProcessHandleCensus.SnapshotEntryBytes) + 100];
        BinaryPrimitives.WriteInt64LittleEndian(buffer, 2);
        Entry(buffer, 0, 0x1A4, 0x1F0003, 16);
        Entry(buffer, 1, 0x1A8, 0x120089, 99);

        IReadOnlyList<ProcessHandle> handles = ProcessHandleCensus.ParseSnapshot(buffer, new Dictionary<int, string> { [16] = "Event" });

        Assert.Equal(new[] { new ProcessHandle(0x1A4, "Event", 0x1F0003), new ProcessHandle(0x1A8, "type 99", 0x120089) }, handles);
    }

    [Fact]
    public void ASnapshotThatSaysItHoldsMoreThanItsBytes_IsRefused()
    {
        byte[] buffer = new byte[ProcessHandleCensus.SnapshotHeaderBytes + ProcessHandleCensus.SnapshotEntryBytes];
        BinaryPrimitives.WriteInt64LittleEndian(buffer, 2);

        Assert.Throws<InvalidDataException>(() => ProcessHandleCensus.ParseSnapshot(buffer, new Dictionary<int, string>()));
    }

    [Fact]
    public void ATypesBuffer_IsReadNameByName_EachEntryAsLongAsItsNamesRoom()
    {
        byte[] buffer = new byte[1024];
        BinaryPrimitives.WriteInt32LittleEndian(buffer, 2);
        int next = TypeEntry(buffer, 8, 7, "Event");
        _ = TypeEntry(buffer, next, 42, "WaitCompletionPacket");

        IReadOnlyDictionary<int, string> types = ProcessHandleCensus.ParseTypes(buffer);

        Assert.Equal("Event", types[7]);
        Assert.Equal("WaitCompletionPacket", types[42]);
        Assert.Equal(2, types.Count);
    }

    [Fact]
    public void Growth_NamesWhatChanged_TheLargestFirst()
    {
        ProcessHandleReading before = Reading(("Event", 3), ("File", 2), ("Key", 1), ("Thread", 2));
        ProcessHandleReading after = Reading(("Event", 5), ("File", 2), ("Semaphore", 3), ("Thread", 1));

        IReadOnlyList<(string Type, int Growth)> growth = ProcessHandleCensus.Growth(before, after);

        Assert.Equal("Semaphore +3, Event +2, Key -1, Thread -1", ProcessHandleCensus.Describe(growth));
        Assert.Equal("none", ProcessHandleCensus.Describe(ProcessHandleCensus.Growth(before, before)));
    }

    [Fact]
    public void AHandleValueReusedForAnotherType_IsANewHandle()
    {
        ProcessHandleReading before = new(new[] { new ProcessHandle(4, "Event", 0), new ProcessHandle(8, "Event", 0) }, 0, 0, 1, 1);
        ProcessHandleReading after = new(new[] { new ProcessHandle(4, "File", 0), new ProcessHandle(8, "Event", 0) }, 0, 0, 1, 1);

        Assert.Equal(new ProcessHandle(4, "File", 0), Assert.Single(ProcessHandleCensus.New(before, after)));
    }

    [Theory]
    [InlineData(@"\Device\HarddiskVolume3\Users\somebody\AppData\Local\Temp\~WRS{0A1B2C3D-1111-2222-3333-444455556666}.tmp", @"\Device\HarddiskVolume#\Users\<user>\AppData\Local\Temp\~WRS{<guid>}.tmp")]
    [InlineData(@"\REGISTRY\USER\S-1-5-21-1-2-3-1001\Software", @"\REGISTRY\USER\<sid>\Software")]
    [InlineData(@"\Device\NamedPipe\1a2b3c4d5e", @"\Device\NamedPipe\<hex>")]
    [InlineData("", "")]
    public void Folding_TakesOutWhatDiffersAndWhoseItIs(string name, string folded)
    {
        Assert.Equal(folded, ProcessHandleCensus.Fold(name));
    }

    /// <summary>The reading's own entry for one of this process's handles.</summary>
    private static ProcessHandle Mine(IntPtr handle) => ProcessHandleCensus.Read(Environment.ProcessId).Handles.Single(h => h.Value == handle.ToInt64());

    private static ProcessHandleReading Reading(params (string Type, int Count)[] types)
    {
        List<ProcessHandle> handles = new();
        foreach ((string type, int count) in types)
        {
            for (int i = 0; i < count; i++)
            {
                handles.Add(new ProcessHandle(4 * (handles.Count + 1), type, 0));
            }
        }

        return new ProcessHandleReading(handles, 0, 0, 1, 1);
    }

    private static void Entry(byte[] buffer, int index, long value, uint access, int type)
    {
        Span<byte> entry = buffer.AsSpan(ProcessHandleCensus.SnapshotHeaderBytes + (index * ProcessHandleCensus.SnapshotEntryBytes));
        BinaryPrimitives.WriteInt64LittleEndian(entry, value);
        BinaryPrimitives.WriteUInt32LittleEndian(entry[24..], access);
        BinaryPrimitives.WriteInt32LittleEndian(entry[28..], type);
    }

    /// <summary>One OBJECT_TYPE_INFORMATION, its name's room two bytes more than the name, as Windows writes it; says where the next begins.</summary>
    private static int TypeEntry(byte[] buffer, int at, byte index, string name)
    {
        byte[] text = Encoding.Unicode.GetBytes(name);
        BinaryPrimitives.WriteUInt16LittleEndian(buffer.AsSpan(at), (ushort)text.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(buffer.AsSpan(at + 2), (ushort)(text.Length + 2));
        buffer[at + 90] = index;
        text.CopyTo(buffer, at + ProcessHandleCensus.TypeEntryBytes);
        return at + ((ProcessHandleCensus.TypeEntryBytes + text.Length + 2 + 7) & ~7);
    }
}
