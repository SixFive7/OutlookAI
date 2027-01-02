// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Data.OleDb;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using Microsoft.Win32.SafeHandles;
using OutlookAI.Build;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The scanner behind the build's risky-call check: every build fails on a file written, copied, moved or deleted, a
/// Windows Search query, or a program started, outside the wrappers <c>Tools/Build/RiskyCalls.targets</c> lists. The
/// check is only as good as what the scanner sees, so this tries it on the methods of <see cref="RiskyCallControls"/>,
/// which nothing ever runs: one for each shape such a call compiles to, and one for each read that does not count.
/// The build does not check the test project, or the controls could not stand here.
/// </summary>
public sealed class RiskyCallScannerTests
{
    /// <summary>This assembly, scanned once: the controls are compiled into it.</summary>
    private static readonly Lazy<RiskyCallScan> ThisAssembly =
        new(() => RiskyCallScanner.Scan(typeof(RiskyCallScannerTests).Assembly.Location));

    /// <summary>Each control, and the kind of risky call the scanner must find in it - null for none.</summary>
    public static TheoryData<string, string?> Controls => new()
    {
        { nameof(RiskyCallControls.WritesAFile), "file" },
        { nameof(RiskyCallControls.DeletesThroughAFileInfo), "file" },
        { nameof(RiskyCallControls.HandsOnAMethodGroup), "file" },
        { nameof(RiskyCallControls.DeletesInALambda), "file" },
        { nameof(RiskyCallControls.WritesInAnAsyncMethod), "file" },
        { nameof(RiskyCallControls.CreatesAFolderInALocalFunction), "file" },
        { nameof(RiskyCallControls.CreatesAFolderWithItsOwnRights), "file" },
        { nameof(RiskyCallControls.OpensToWrite), "file" },
        { nameof(RiskyCallControls.OpensToReadInAModeItWasGiven), "file" },
        { nameof(RiskyCallControls.OpensWithFileOpenToReadAndWrite), "file" },
        { nameof(RiskyCallControls.WritesThroughAStreamWriterOnAPath), "file" },
        { nameof(RiskyCallControls.SavesAnAttachmentLateBound), "file" },
        { nameof(RiskyCallControls.DeletesThroughAPInvoke), "file" },
        { nameof(RiskyCallControls.OpensToWriteThroughAPInvoke), "file" },
        { nameof(RiskyCallControls.CreatesAFileWithNoAccessThroughAPInvoke), "file" },
        { nameof(RiskyCallControls.OpensToDeleteOnCloseThroughAPInvoke), "file" },
        { nameof(RiskyCallControls.OpensWithAnAccessItWasGivenThroughAPInvoke), "file" },
        { nameof(RiskyCallControls.OpensAFolderOnlyToAskThroughAPInvoke), null },
        { nameof(RiskyCallControls.SetsCommandText), "search" },
        { nameof(RiskyCallControls.BuildsACommandFromText), "search" },
        { nameof(RiskyCallControls.AsksForAdodb), "search" },
        { nameof(RiskyCallControls.StartsAProgram), "program" },
        { nameof(RiskyCallControls.StartsAProgramItWasGiven), "program" },
        { nameof(RiskyCallControls.ReadsAFile), null },
        { nameof(RiskyCallControls.OpensOnlyToRead), null },
        { nameof(RiskyCallControls.OpensWithFileOpenOnlyToRead), null },
        { nameof(RiskyCallControls.WritesToAStreamItWasGiven), null },
        { nameof(RiskyCallControls.BuildsACommandWithoutText), null },
        { nameof(RiskyCallControls.NamesAProgIdOnlyInAMessage), null },
        { nameof(RiskyCallControls.AsksWindowsForItsProcessId), null },
    };

    /// <summary>Each call is seen as the kind it is, at the line the source has it on, and no read is taken for one.</summary>
    [Theory]
    [MemberData(nameof(Controls))]
    public void TheScanner_SeesEachShapeOfRiskyCall_AndNoMore(string control, string? kind)
    {
        string method = typeof(RiskyCallControls).FullName! + "." + control;
        List<RiskyCallSite> sites = ThisAssembly.Value.Sites.Where(s => s.Method == method).ToList();

        if (kind == null)
        {
            Assert.True(sites.Count == 0, control + " only reads, and was taken for: " + string.Join("; ", sites.Select(s => s.Call)));
            return;
        }

        Assert.True(sites.Count > 0, control + " " + kind + " call was not seen");
        Assert.All(sites, site =>
        {
            Assert.Equal(kind, RiskyKinds.Name(site.Kind));
            Assert.EndsWith(nameof(RiskyCallScannerTests) + ".cs", site.Document, StringComparison.OrdinalIgnoreCase);
            Assert.True(site.Line > 0, control + ": no line");
        });
    }

    /// <summary>
    /// A call inside a listed class is vetted there, also in a type nested in it, where a lambda's closure and an async
    /// method's state machine live. It is vetted only for the kinds the entry names, and nowhere outside that class.
    /// </summary>
    [Fact]
    public void ACallInsideAVettedClass_IsVettedThere_NestedTypesIncluded_ForItsKindsOnly()
    {
        RiskyCallSite site = Assert.Single(
            ThisAssembly.Value.Sites,
            s => s.Method == typeof(RiskyCallWrapperControl.Inner).FullName!.Replace('+', '.') + "." + nameof(RiskyCallWrapperControl.Inner.Writes));

        Assert.True(Wrapper(typeof(RiskyCallWrapperControl), RiskyKind.File).Covers(site));
        Assert.True(Wrapper(typeof(RiskyCallWrapperControl.Inner), RiskyKind.File).Covers(site));
        Assert.False(Wrapper(typeof(RiskyCallWrapperControl), RiskyKind.Program).Covers(site));
        Assert.False(Wrapper(typeof(RiskyCallControls), RiskyKind.File).Covers(site));
    }

    /// <summary>
    /// The check fails on every risky call no entry vets, on an entry whose class its assembly does not define, and on a
    /// kind the class does not call. An entry for another assembly is for the build of that assembly.
    /// </summary>
    [Fact]
    public void TheCheck_FailsOnEveryUnvettedCall_AndOnEveryEntryThatNoLongerHolds()
    {
        RiskyCallScan scan = ThisAssembly.Value;
        List<RiskyCallProblem> problems = RiskyCallCheck.Problems(scan, new[]
        {
            Wrapper(typeof(RiskyCallWrapperControl), RiskyKind.File, RiskyKind.Program),
            new VettedWrapper(scan.AssemblyName, typeof(RiskyCallWrapperControl).Namespace + ".NoSuchClass", new[] { RiskyKind.File }, "a class that is not there"),
            new VettedWrapper("OutlookAI.SomeOtherAssembly", "OutlookAI.Elsewhere", new[] { RiskyKind.File }, "another assembly's"),
        });

        string control = typeof(RiskyCallControls).FullName! + ".";
        Assert.Contains(problems, p => p.Code == "OAIRISK001" && p.Message.StartsWith(control + nameof(RiskyCallControls.WritesAFile) + " ", StringComparison.Ordinal));
        Assert.Contains(problems, p => p.Code == "OAIRISK001" && p.Message.StartsWith(control + nameof(RiskyCallControls.StartsAProgram) + " ", StringComparison.Ordinal));
        Assert.DoesNotContain(problems, p => p.Code == "OAIRISK001" && p.Message.Contains(nameof(RiskyCallWrapperControl), StringComparison.Ordinal));
        Assert.Contains(problems, p => p.Code == "OAIRISK002" && p.Message.Contains("NoSuchClass", StringComparison.Ordinal));
        Assert.Contains(problems, p => p.Code == "OAIRISK002" && p.Message.Contains(nameof(RiskyCallWrapperControl) + " for 'program'", StringComparison.Ordinal));
        Assert.DoesNotContain(problems, p => p.Message.Contains("OutlookAI.Elsewhere", StringComparison.Ordinal));
    }

    /// <summary>An entry of the list needs its class, its assembly, the kinds it vets and its reason.</summary>
    [Theory]
    [InlineData("file;program", "safe because", null)]
    [InlineData("file", "", "Reason")]
    [InlineData("", "safe because", "Calls")]
    [InlineData("files", "safe because", "not a kind of risky call")]
    public void AnEntry_NeedsItsKindsAndItsReason(string calls, string reason, string? problemSays)
    {
        VettedWrapper? wrapper = RiskyCallCheck.Parse("OutlookAI.Some.Class", "OutlookAI.Core", calls, reason, out string? problem);

        if (problemSays == null)
        {
            Assert.Null(problem);
            Assert.Equal(new[] { RiskyKind.File, RiskyKind.Program }, wrapper!.Kinds);
        }
        else
        {
            Assert.Null(wrapper);
            Assert.Contains(problemSays, problem, StringComparison.Ordinal);
        }
    }

    /// <summary>A P/Invoke entry point is read with or without the W or A its CharSet adds.</summary>
    [Theory]
    [InlineData("CreateFileW", "file")]
    [InlineData("CreateFile", "file")]
    [InlineData("DeleteFileA", "file")]
    [InlineData("MoveFileExW", "file")]
    [InlineData("CreateProcessW", "program")]
    [InlineData("ShellExecuteExW", "program")]
    [InlineData("WinExec", "program")]
    [InlineData("GetFileSizeEx", null)]
    [InlineData("WriteFile", null)]
    public void AnEntryPoint_IsReadWithOrWithoutItsCharSetSuffix(string entryPoint, string? kind)
    {
        RiskyKind? found = RiskyCallList.EntryPoint(entryPoint);
        Assert.Equal(kind, found == null ? null : RiskyKinds.Name(found.Value));
    }

    /// <summary>A misspelt line of the list would leave a risky call unchecked and look as if it did not.</summary>
    [Fact]
    public void EveryMemberTheListNames_Exists()
    {
        string[] assemblies =
        {
            "System.Private.CoreLib", "System.IO.Compression.ZipFile", "System.IO.MemoryMappedFiles", "System.Private.Xml",
            "System.Private.Xml.Linq", "System.IO.FileSystem.AccessControl", "System.Drawing.Common", "System.Net.WebClient", "System.Diagnostics.TextWriterTraceListener",
            "Microsoft.VisualBasic.Core", "System.Data.OleDb", "System.Data.Common", "System.Diagnostics.Process",
        };
        const BindingFlags Everything = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static;

        List<string> missing = new();
        int checkedMembers = 0;
        foreach (RiskyMember member in RiskyCallList.Members)
        {
            Type? type = assemblies.Select(a => Type.GetType(member.Type + ", " + a, throwOnError: false)).FirstOrDefault(t => t != null);
            bool exists = type != null && (member.Member == ".ctor"
                ? type.GetConstructors(Everything).Length > 0
                : type.GetMethods(Everything).Any(m => m.Name == member.Member));
            if (!exists)
            {
                missing.Add(member.Type + "::" + member.Member);
            }

            checkedMembers++;
        }

        Assert.True(missing.Count == 0, "The risky-call list names members that do not exist: " + string.Join(", ", missing));
        Assert.True(checkedMembers > 100, "only " + checkedMembers + " members were checked");
    }

    private static VettedWrapper Wrapper(Type type, params RiskyKind[] kinds)
    {
        return new VettedWrapper(ThisAssembly.Value.AssemblyName, type.FullName!, kinds, "a control");
    }
}

/// <summary>
/// The controls <see cref="RiskyCallScannerTests"/> scans. Nothing calls them, and nothing may: every one would write,
/// delete, query or start something for real. The tests find them in the compiled assembly by name.
/// </summary>
internal static class RiskyCallControls
{
    internal static void WritesAFile(string path) => File.WriteAllText(path, "x");

    internal static void DeletesThroughAFileInfo(FileInfo file) => file.Delete();

    internal static Action<string> HandsOnAMethodGroup() => File.Delete;

    internal static Action DeletesInALambda() => () => Directory.Delete("x", recursive: true);

    internal static async Task WritesInAnAsyncMethod(string path)
    {
        await Task.Yield();
        await File.WriteAllTextAsync(path, "x");
    }

    internal static void CreatesAFolderInALocalFunction(string path)
    {
        Make(path);

        static void Make(string folder) => Directory.CreateDirectory(folder);
    }

    internal static DirectoryInfo CreatesAFolderWithItsOwnRights(DirectorySecurity rights, string path) => rights.CreateDirectory(path);

    internal static FileStream OpensToWrite(string path) => new(path, FileMode.Create, FileAccess.Write);

    internal static FileStream OpensToReadInAModeItWasGiven(string path, FileMode mode) => new(path, mode, FileAccess.Read);

    internal static FileStream OpensWithFileOpenToReadAndWrite(string path) => File.Open(path, FileMode.Open, FileAccess.ReadWrite);

    internal static StreamWriter WritesThroughAStreamWriterOnAPath(string path) => new(path);

    internal static void SavesAnAttachmentLateBound(object attachment, string path) => ((dynamic)attachment).SaveAsFile(path);

    internal static bool DeletesThroughAPInvoke(string path) => DeleteFileW(path);

    [SuppressMessage("Security", "CA2100:Review SQL queries for security vulnerabilities", Justification = "A control nothing runs: RiskyCallScannerTests reads its compiled call, and no query ever reaches a database.")]
    internal static void SetsCommandText(OleDbCommand command, string sql) => command.CommandText = sql;

    [SuppressMessage("Security", "CA2100:Review SQL queries for security vulnerabilities", Justification = "A control nothing runs: RiskyCallScannerTests reads its compiled call, and no query ever reaches a database.")]
    internal static OleDbCommand BuildsACommandFromText(string sql) => new(sql);

    internal static Type? AsksForAdodb() => Type.GetTypeFromProgID("ADODB.Recordset");

    internal static Process? StartsAProgram() => Process.Start("notepad.exe");

    internal static bool StartsAProgramItWasGiven(ProcessStartInfo startInfo) => new Process { StartInfo = startInfo }.Start();

    internal static string ReadsAFile(string path) => File.ReadAllText(path);

    internal static FileStream OpensOnlyToRead(string path) => new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 4096, FileOptions.SequentialScan);

    internal static FileStream OpensWithFileOpenOnlyToRead(string path) => File.Open(path, FileMode.Open, FileAccess.Read);

    internal static StreamWriter WritesToAStreamItWasGiven(Stream stream) => new(stream);

    internal static OleDbCommand BuildsACommandWithoutText() => new();

    internal static Type NamesAProgIdOnlyInAMessage() =>
        Type.GetTypeFromProgID("Outlook.Application") ?? throw new InvalidOperationException("ADODB.Connection ProgID is not registered.");

    internal static uint AsksWindowsForItsProcessId() => GetCurrentProcessId();

    internal static SafeFileHandle OpensToWriteThroughAPInvoke(string path) =>
        CreateFileW(path, 0x40000000, 0, IntPtr.Zero, 1, 0x80, IntPtr.Zero);

    // A handle opened only to ask is exempt. Each of the three below differs from the one after them in one way, so that
    // each condition of the exemption is held by itself: no access, but a file created (CREATE_ALWAYS); no access and
    // OPEN_EXISTING, but deleted on close; and an access not known here.
    internal static SafeFileHandle CreatesAFileWithNoAccessThroughAPInvoke(string path) =>
        CreateFileW(path, 0, 7, IntPtr.Zero, 2, 0x02000000, IntPtr.Zero);

    internal static SafeFileHandle OpensToDeleteOnCloseThroughAPInvoke(string path) =>
        CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x02000000 | 0x04000000, IntPtr.Zero);

    internal static SafeFileHandle OpensWithAnAccessItWasGivenThroughAPInvoke(string path, uint access) =>
        CreateFileW(path, access, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero);

    internal static SafeFileHandle OpensAFolderOnlyToAskThroughAPInvoke(string path) =>
        CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DeleteFileW(string path);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentProcessId();

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(
        string fileName, uint desiredAccess, uint shareMode, IntPtr securityAttributes, uint creationDisposition, uint flagsAndAttributes, IntPtr templateFile);
}

/// <summary>A class a test vets, with its risky call in a nested type. Never called.</summary>
internal static class RiskyCallWrapperControl
{
    internal static class Inner
    {
        internal static void Writes(string path) => File.WriteAllText(path, "x");
    }
}
