using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One entry of a process's handle table: the handle's value there, its object's type and the access it was opened with.</summary>
public sealed record ProcessHandle(long Value, string Type, uint Access);

/// <summary>
/// One reading of what a process holds: every handle of its handle table by type, and its GDI and USER objects, threads and
/// private bytes. Taken from outside, so reading it changes nothing in the process that is read.
/// </summary>
public sealed class ProcessHandleReading
{
    public ProcessHandleReading(IReadOnlyList<ProcessHandle> handles, int gdiObjects, int userObjects, int threads, double privateMegabytes)
    {
        Handles = handles ?? throw new ArgumentNullException(nameof(handles));
        GdiObjects = gdiObjects;
        UserObjects = userObjects;
        Threads = threads;
        PrivateMegabytes = privateMegabytes;
        ByType = handles.GroupBy(h => h.Type, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.Count(), StringComparer.Ordinal);
    }

    public IReadOnlyList<ProcessHandle> Handles { get; }

    public IReadOnlyDictionary<string, int> ByType { get; }

    public int Total => Handles.Count;

    public int GdiObjects { get; }

    public int UserObjects { get; }

    public int Threads { get; }

    public double PrivateMegabytes { get; }

    public int Of(string type) => ByType.TryGetValue(type, out int count) ? count : 0;
}

/// <summary>
/// What OUTLOOK.EXE's handle table holds, by type and by name, read by the test process itself (Q256 (a), 2026-12-21: no
/// external application, so neither Process Explorer nor handle.exe). <c>Process.HandleCount</c> only says how many there
/// are; which object grows is the question.
/// <para>
/// <b>How.</b> <c>NtQueryInformationProcess</c> with ProcessHandleInformation lists one process's handles with a type
/// NUMBER each, and <c>NtQueryObject</c> with ObjectTypesInformation names the numbers. A name takes the handle itself, so
/// <see cref="NamesOf"/> duplicates it into the test process and asks there - on a thread of its own with a time limit,
/// because asking a pipe or another synchronous file for its name waits for as long as somebody reads from it.
/// </para>
/// <para>
/// The parsing and the arithmetic are pure and pinned by T1 (<c>T1/ProcessHandleCensusTests</c>), which also reads the
/// test process itself: no Outlook is needed to prove the reader right.
/// </para>
/// </summary>
public static class ProcessHandleCensus
{
    /// <summary>The bytes of PROCESS_HANDLE_SNAPSHOT_INFORMATION before its first entry, and of one entry, in a 64-bit process.</summary>
    internal const int SnapshotHeaderBytes = 16;

    internal const int SnapshotEntryBytes = 40;

    /// <summary>The bytes of one OBJECT_TYPE_INFORMATION before its name, in a 64-bit process.</summary>
    internal const int TypeEntryBytes = 104;

    /// <summary>What a handle is called when the process that holds it, or Windows, would not say.</summary>
    internal const string NoName = "(no name)";

    internal const string NoAnswer = "(did not answer)";

    /// <summary>One reading of the process with this id. Throws when it is gone or may not be read.</summary>
    public static ProcessHandleReading Read(int processId)
    {
        using Process process = Process.GetProcessById(processId);
        IntPtr handle = OpenProcess(ProcessQueryInformation, inheritHandle: false, processId);
        if (handle == IntPtr.Zero)
        {
            throw new Win32Exception(Marshal.GetLastPInvokeError(), "OpenProcess for the handle table failed");
        }

        try
        {
            IReadOnlyDictionary<int, string> types = ParseTypes(Query((buffer, length) => (NtQueryObject(IntPtr.Zero, ObjectTypesInformation, buffer, length, out int needed), needed)));
            byte[] snapshot = Query((buffer, length) => (NtQueryInformationProcess(handle, ProcessHandleInformation, buffer, length, out int needed), needed));
            return new ProcessHandleReading(
                ParseSnapshot(snapshot, types),
                GetGuiResources(handle, 0),
                GetGuiResources(handle, 1),
                process.Threads.Count,
                Math.Round(process.PrivateMemorySize64 / 1048576.0, 1));
        }
        finally
        {
            _ = CloseHandle(handle);
        }
    }

    /// <summary>
    /// The process's windows by class, the hidden and the message-only ones and every child included: what of its USER objects
    /// are windows, and whose.
    /// </summary>
    internal static IReadOnlyDictionary<string, int> WindowsByClass(int processId)
    {
        HashSet<IntPtr> windows = new();
        _ = NativeWindows.EnumWindows(With, IntPtr.Zero);
        for (IntPtr next = IntPtr.Zero; (next = FindWindowExW(MessageOnly, next, null, null)) != IntPtr.Zero;)
        {
            _ = With(next, IntPtr.Zero);
        }

        return windows
            .Where(w => NativeWindows.GetWindowThreadProcessId(w, out uint owner) != 0 && owner == processId)
            .GroupBy(NativeWindows.ClassNameOf, StringComparer.Ordinal)
            .ToDictionary(c => c.Key, c => c.Count(), StringComparer.Ordinal);

        bool With(IntPtr window, IntPtr unused)
        {
            _ = windows.Add(window);
            _ = TestWin32.EnumChildWindows(window, (child, _) => windows.Add(child) || true, IntPtr.Zero);
            return true;
        }
    }

    /// <summary>
    /// The process's GDI objects by kind, from the table Windows shares with every program: a pointer to it in this
    /// process's PEB, then 65,536 entries of 24 bytes, the owner's process at 8 and the kind at 14. It names not all of
    /// them - 181 of an Outlook's 242 on Windows 11 - so it is read for what grows, beside the count Windows gives.
    /// </summary>
    internal static IReadOnlyDictionary<string, int> GdiObjectsByKind(int processId)
    {
        IntPtr table = Marshal.ReadIntPtr(RtlGetCurrentPeb(), 0xF8);
        return Enumerable.Range(0, table == IntPtr.Zero ? 0 : 65536)
            .Select(i => table + (i * 24))
            .Where(e => (Marshal.ReadInt32(e, 8) & ~1) == processId)
            .GroupBy(e => (Marshal.ReadInt16(e, 14) & 0x7F) switch
            {
                0x01 => "device context",
                0x04 => "region",
                0x05 => "bitmap",
                0x0A => "font",
                0x10 => "brush",
                int kind => "kind " + kind.ToString(CultureInfo.InvariantCulture),
            }, StringComparer.Ordinal)
            .ToDictionary(k => k.Key, k => k.Count(), StringComparer.Ordinal);
    }

    [DllImport("ntdll.dll")]
    private static extern IntPtr RtlGetCurrentPeb();

    /// <summary>The handles of a ProcessHandleInformation buffer, each with its type's name.</summary>
    internal static IReadOnlyList<ProcessHandle> ParseSnapshot(ReadOnlySpan<byte> buffer, IReadOnlyDictionary<int, string> types)
    {
        ArgumentNullException.ThrowIfNull(types);
        long count = BinaryPrimitives.ReadInt64LittleEndian(buffer);
        if (count < 0 || SnapshotHeaderBytes + (count * SnapshotEntryBytes) > buffer.Length)
        {
            throw new InvalidDataException("The handle table says it holds " + count.ToString(CultureInfo.InvariantCulture)
                + " handles, more than its " + buffer.Length.ToString(CultureInfo.InvariantCulture) + " bytes have room for.");
        }

        List<ProcessHandle> handles = new((int)count);
        for (int i = 0; i < count; i++)
        {
            ReadOnlySpan<byte> entry = buffer.Slice(SnapshotHeaderBytes + (i * SnapshotEntryBytes), SnapshotEntryBytes);
            int type = BinaryPrimitives.ReadInt32LittleEndian(entry[28..]);
            handles.Add(new ProcessHandle(
                BinaryPrimitives.ReadInt64LittleEndian(entry),
                types.TryGetValue(type, out string? name) ? name : "type " + type.ToString(CultureInfo.InvariantCulture),
                BinaryPrimitives.ReadUInt32LittleEndian(entry[24..])));
        }

        return handles;
    }

    /// <summary>The object types' names by number, from an ObjectTypesInformation buffer.</summary>
    internal static IReadOnlyDictionary<int, string> ParseTypes(ReadOnlySpan<byte> buffer)
    {
        int count = BinaryPrimitives.ReadInt32LittleEndian(buffer);
        Dictionary<int, string> types = new(count);
        int at = 8;
        for (int i = 0; i < count; i++)
        {
            ReadOnlySpan<byte> entry = buffer[at..];
            int length = BinaryPrimitives.ReadUInt16LittleEndian(entry);
            int room = BinaryPrimitives.ReadUInt16LittleEndian(entry[2..]);
            types[entry[90]] = Encoding.Unicode.GetString(entry.Slice(TypeEntryBytes, length));
            at += (TypeEntryBytes + room + 7) & ~7;
        }

        return types;
    }

    /// <summary>
    /// How much each type grew from one reading to the next, the types that did not change left out - the largest growth
    /// first, ties by name.
    /// </summary>
    public static IReadOnlyList<(string Type, int Growth)> Growth(ProcessHandleReading before, ProcessHandleReading after)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(after);
        return before.ByType.Keys.Union(after.ByType.Keys, StringComparer.Ordinal)
            .Select(type => (Type: type, Growth: after.Of(type) - before.Of(type)))
            .Where(g => g.Growth != 0)
            .OrderByDescending(g => g.Growth)
            .ThenBy(g => g.Type, StringComparer.Ordinal)
            .ToList();
    }

    /// <summary>The growth as one phrase, "Event +400, File +20, Thread -1", or "none".</summary>
    public static string Describe(IReadOnlyList<(string Type, int Growth)> growth)
    {
        ArgumentNullException.ThrowIfNull(growth);
        return growth.Count == 0
            ? "none"
            : string.Join(", ", growth.Select(g => g.Type + " " + g.Growth.ToString("+0;-0;0", CultureInfo.InvariantCulture)));
    }

    /// <summary>The handles of <paramref name="after"/> that <paramref name="before"/> did not have: another value, or the same value for another type.</summary>
    public static IReadOnlyList<ProcessHandle> New(ProcessHandleReading before, ProcessHandleReading after)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(after);
        HashSet<(long, string)> had = before.Handles.Select(h => (h.Value, h.Type)).ToHashSet();
        return after.Handles.Where(h => !had.Contains((h.Value, h.Type))).ToList();
    }

    /// <summary>
    /// The names of some of another process's handles, folded (<see cref="Fold"/>) and counted, the most frequent first. A
    /// handle closed since, or one Windows will not duplicate, counts under <see cref="NoName"/>; one whose name does not
    /// come within <paramref name="perHandle"/> under <see cref="NoAnswer"/>.
    /// </summary>
    public static IReadOnlyList<(string Name, int Count)> NamesOf(int processId, IEnumerable<ProcessHandle> handles, TimeSpan perHandle)
    {
        ArgumentNullException.ThrowIfNull(handles);
        IntPtr source = OpenProcess(ProcessDupHandle, inheritHandle: false, processId);
        if (source == IntPtr.Zero)
        {
            throw new Win32Exception(Marshal.GetLastPInvokeError(), "OpenProcess to duplicate handles failed");
        }

        Dictionary<string, int> names = new(StringComparer.Ordinal);
        NameWorker worker = new();
        try
        {
            foreach (ProcessHandle handle in handles)
            {
                string name = NoName;
                if (DuplicateHandle(source, new IntPtr(handle.Value), GetCurrentProcess(), out IntPtr mine, 0, inheritHandle: false, DuplicateSameAccess))
                {
                    string? answer = worker.NameOf(mine, perHandle);
                    if (answer == null)
                    {
                        // The worker is stuck in Windows with the duplicate: both are left to the end of the test process.
                        worker = new NameWorker();
                        name = NoAnswer;
                    }
                    else
                    {
                        name = answer.Length == 0 ? NoName : Fold(answer);
                        _ = CloseHandle(mine);
                    }
                }

                names[name] = names.TryGetValue(name, out int n) ? n + 1 : 1;
            }
        }
        finally
        {
            worker.Dispose();
            _ = CloseHandle(source);
        }

        return names.OrderByDescending(n => n.Value).ThenBy(n => n.Key, StringComparer.Ordinal).Select(n => (n.Key, n.Value)).ToList();
    }

    /// <summary>
    /// A name with what differs from one object to the next taken out - GUIDs, long hexadecimal numbers, digits - so that a
    /// hundred files of one kind read as one line, and with the user's folder under Users left out: a name is written to a
    /// run's log.
    /// </summary>
    internal static string Fold(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        string folded = Regex.Replace(name, "[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}", "<guid>", RegexOptions.CultureInvariant);
        folded = Regex.Replace(folded, @"(?i)\\Users\\[^\\]+", @"\Users\<user>", RegexOptions.CultureInvariant);
        folded = Regex.Replace(folded, @"S-1-5-21[-0-9]+", "<sid>", RegexOptions.CultureInvariant);
        folded = Regex.Replace(folded, "[0-9A-Fa-f]{6,}", "<hex>", RegexOptions.CultureInvariant);
        return Regex.Replace(folded, "[0-9]+", "#", RegexOptions.CultureInvariant);
    }

    /// <summary>Asks Windows with a buffer that grows until the answer fits.</summary>
    private static byte[] Query(Func<IntPtr, int, (int Status, int Needed)> ask)
    {
        int length = 1 << 18;
        for (int attempt = 0; attempt < 12; attempt++)
        {
            IntPtr buffer = Marshal.AllocHGlobal(length);
            try
            {
                (int status, int needed) = ask(buffer, length);
                if (status == 0)
                {
                    byte[] answer = new byte[length];
                    Marshal.Copy(buffer, answer, 0, length);
                    return answer;
                }

                if (status != StatusInfoLengthMismatch && status != StatusBufferTooSmall)
                {
                    throw new InvalidOperationException("Windows would not list the handles: NTSTATUS 0x" + status.ToString("X8", CultureInfo.InvariantCulture));
                }

                // The table may grow between two asks, so more than was needed a moment ago.
                length = Math.Max(length * 2, needed + (needed / 4));
            }
            finally
            {
                Marshal.FreeHGlobal(buffer);
            }
        }

        throw new InvalidOperationException("Windows' list of handles outgrew every buffer it was given.");
    }

    /// <summary>One background thread that asks for the name of one handle at a time.</summary>
    private sealed class NameWorker : IDisposable
    {
        private readonly BlockingCollection<(IntPtr Handle, TaskCompletionSource<string> Answer)> _asked = new();

        public NameWorker()
        {
            Thread thread = new(() =>
            {
                foreach ((IntPtr handle, TaskCompletionSource<string> answer) in _asked.GetConsumingEnumerable())
                {
                    answer.TrySetResult(ReadName(handle));
                }
            })
            {
                IsBackground = true,
                Name = "OutlookAI.HandleNames",
            };
            thread.Start();
        }

        /// <summary>The object's name, empty when it has none, null when none came in time.</summary>
        public string? NameOf(IntPtr handle, TimeSpan budget)
        {
            TaskCompletionSource<string> answer = new(TaskCreationOptions.RunContinuationsAsynchronously);
            _asked.Add((handle, answer));
            return answer.Task.Wait(budget) ? answer.Task.Result : null;
        }

        public void Dispose() => _asked.CompleteAdding();

        private static string ReadName(IntPtr handle)
        {
            const int Length = 1 << 16;
            IntPtr buffer = Marshal.AllocHGlobal(Length);
            try
            {
                if (NtQueryObject(handle, ObjectNameInformation, buffer, Length, out _) != 0)
                {
                    return string.Empty;
                }

                int bytes = (ushort)Marshal.ReadInt16(buffer);
                IntPtr text = Marshal.ReadIntPtr(buffer, 8);
                return bytes == 0 || text == IntPtr.Zero ? string.Empty : Marshal.PtrToStringUni(text, bytes / 2);
            }
            finally
            {
                Marshal.FreeHGlobal(buffer);
            }
        }
    }

    private const int ProcessQueryInformation = 0x0400;
    private const int ProcessDupHandle = 0x0040;
    private const int DuplicateSameAccess = 0x0002;
    private const int ProcessHandleInformation = 51;
    private const int ObjectNameInformation = 1;
    private const int ObjectTypesInformation = 3;
    private const int StatusInfoLengthMismatch = unchecked((int)0xC0000004);
    private const int StatusBufferTooSmall = unchecked((int)0xC0000023);

    [DllImport("ntdll.dll")]
    private static extern int NtQueryInformationProcess(IntPtr process, int informationClass, IntPtr buffer, int length, out int needed);

    [DllImport("ntdll.dll")]
    private static extern int NtQueryObject(IntPtr handle, int informationClass, IntPtr buffer, int length, out int needed);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr OpenProcess(int access, [MarshalAs(UnmanagedType.Bool)] bool inheritHandle, int processId);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DuplicateHandle(IntPtr sourceProcess, IntPtr sourceHandle, IntPtr targetProcess, out IntPtr targetHandle, int access, [MarshalAs(UnmanagedType.Bool)] bool inheritHandle, int options);

    [DllImport("kernel32.dll")]
    private static extern IntPtr GetCurrentProcess();

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CloseHandle(IntPtr handle);

    [DllImport("user32.dll")]
    private static extern int GetGuiResources(IntPtr process, int which);

    /// <summary>HWND_MESSAGE, the parent of the windows that only get messages.</summary>
    private static readonly IntPtr MessageOnly = new(-3);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindWindowExW(IntPtr parent, IntPtr after, string? className, string? title);
}
