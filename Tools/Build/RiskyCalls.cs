// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// Risky calls happen only inside vetted wrappers; anywhere else the build fails. Every build checks it.
//
// A risky call is one of three kinds:
//   file     - a file or folder written, created, copied, moved or deleted, or its attributes or
//              times changed;
//   search   - a Windows Search query: OLE DB command text, or an ADODB object to run one through;
//   program  - a program started.
// Each may happen only inside a class that Tools/Build/RiskyCalls.targets lists for its kind, with the
// reason why what that class is given is safe. The error names the call and where it is.
//
// How it sees them: RiskyCalls.targets runs CheckRiskyCalls on the assembly that the compiler has just
// written. So it reads what the code does and not how the source writes it: an alias, a `using static`,
// a method handed on as a delegate, a lambda, a local function and an async method all compile to the
// same call. A call in a type nested in a listed class, as the compiler makes for a lambda or an async
// method, is inside that class.
// It counts:
//   * every call, constructor and delegate (call, callvirt, newobj, ldftn, ldvirtftn) that names a
//     member of RiskyCallList;
//   * every call of a P/Invoke declaration whose entry point RiskyCallList names (CreateFile, DeleteFile,
//     CreateProcess and the rest);
//   * a late-bound COM call, by C#'s `dynamic` or Type.InvokeMember, of a member RiskyCallList names
//     (SaveAsFile, SaveAs), by that name in the method that makes the call;
//   * a COM class made from a ProgID RiskyCallList names (ADODB.*, WScript.Shell), by that name in the
//     method that calls Type.GetTypeFromProgID.
// It does not count a file opened only to read: a FileStream, File.Open or FileInfo.Open whose mode and
// access are the constants FileMode.Open and FileAccess.Read, or a CreateFile whose constant access
// changes nothing and whose disposition is OPEN_EXISTING. Nor a COM class of any other ProgID, although
// Outlook.Application starts Outlook when it is closed: that is what the COM host is for.
// It cannot see a call through reflection (MethodInfo.Invoke), a function pointer from GetProcAddress,
// a COM class made from its CLSID (Type.GetTypeFromCLSID, a [ComImport] class), a name put together while
// the program runs, or what another assembly does, such as a NuGet package that writes a file. Only a
// reviewer finds those.
//
// This file is compiled twice. MSBuild compiles it into the task CheckRiskyCalls (RoslynCodeTaskFactory,
// with the System.Reflection.Metadata that comes with MSBuild). The test project compiles it with
// OUTLOOKAI_RISKY_CALLS_TESTS, without the task: T1/RiskyCallScannerTests proves that the scanner sees
// every shape of call above, and Support/IlReader reads method bodies with the same IlWalk. So it uses
// only the API of .NET Standard 2.0, and no C# after version 8 that needs a type of a newer runtime.
#nullable enable
using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Reflection.Metadata;
using System.Reflection.Metadata.Ecma335;
using System.Reflection.PortableExecutable;
using System.Text;

namespace OutlookAI.Build
{
    /// <summary>The three kinds of risky call.</summary>
    public enum RiskyKind
    {
        /// <summary>A file or folder written, created, copied, moved or deleted.</summary>
        File,

        /// <summary>A Windows Search query.</summary>
        Search,

        /// <summary>A program started.</summary>
        Program,
    }

    /// <summary>The names the list and the messages give each <see cref="RiskyKind"/>.</summary>
    public static class RiskyKinds
    {
        /// <summary>The kind's name in RiskyCalls.targets: file, search or program.</summary>
        public static string Name(RiskyKind kind)
        {
            switch (kind)
            {
                case RiskyKind.File: return "file";
                case RiskyKind.Search: return "search";
                default: return "program";
            }
        }

        /// <summary>What a call of the kind does, as a message says it.</summary>
        public static string Describe(RiskyKind kind)
        {
            switch (kind)
            {
                case RiskyKind.File: return "writes, creates, copies, moves or deletes a file or folder";
                case RiskyKind.Search: return "runs a Windows Search query";
                default: return "starts a program";
            }
        }

        /// <summary>Reads a kind's name, as <see cref="Name"/> writes it.</summary>
        public static bool TryParse(string text, out RiskyKind kind)
        {
            foreach (RiskyKind each in new[] { RiskyKind.File, RiskyKind.Search, RiskyKind.Program })
            {
                if (string.Equals(Name(each), text.Trim(), StringComparison.Ordinal))
                {
                    kind = each;
                    return true;
                }
            }

            kind = RiskyKind.File;
            return false;
        }
    }

    /// <summary>
    /// What is risky. A member is named by the type that declares it, as in the compiled code: <c>fileInfo.Delete()</c> is a call
    /// of <c>FileSystemInfo.Delete</c>. All its overloads count, unless a mark at its end says otherwise:
    /// <list type="bullet">
    /// <item><c>*</c>: only the overloads whose first parameter is a string, so a path or a command text and not a
    /// stream.</item>
    /// <item><c>~</c>: it opens a file by a mode and an access. With the constants <c>FileMode.Open</c> and
    /// <c>FileAccess.Read</c> it only reads and does not count. With any other, or with one that is not a constant in the
    /// compiled code, it does.</item>
    /// </list>
    /// </summary>
    public static class RiskyCallList
    {
        private static readonly string[] FileMembers =
        {
            "System.IO.File: AppendAllBytes AppendAllBytesAsync AppendAllLines AppendAllLinesAsync AppendAllText AppendAllTextAsync AppendText Copy Create CreateSymbolicLink CreateText Decrypt Delete Encrypt Move Open~ OpenHandle~ OpenWrite Replace SetAttributes SetCreationTime SetCreationTimeUtc SetLastAccessTime SetLastAccessTimeUtc SetLastWriteTime SetLastWriteTimeUtc SetUnixFileMode WriteAllBytes WriteAllBytesAsync WriteAllLines WriteAllLinesAsync WriteAllText WriteAllTextAsync",
            "System.IO.FileInfo: AppendText CopyTo Create CreateText Decrypt Delete Encrypt MoveTo Open~ OpenWrite Replace set_IsReadOnly",
            "System.IO.FileSystemInfo: CreateAsSymbolicLink Delete set_Attributes set_CreationTime set_CreationTimeUtc set_LastAccessTime set_LastAccessTimeUtc set_LastWriteTime set_LastWriteTimeUtc set_UnixFileMode",
            "System.IO.Directory: CreateDirectory CreateSymbolicLink CreateTempSubdirectory Delete Move SetCreationTime SetCreationTimeUtc SetLastAccessTime SetLastAccessTimeUtc SetLastWriteTime SetLastWriteTimeUtc",
            "System.IO.DirectoryInfo: Create CreateSubdirectory Delete MoveTo",
            "System.IO.FileSystemAclExtensions: Create CreateDirectory",
            "System.IO.FileStream: .ctor~",
            "System.IO.StreamWriter: .ctor*",
            "System.IO.Path: GetTempFileName",
            "System.IO.Compression.ZipFile: CreateFromDirectory ExtractToDirectory Open",
            "System.IO.Compression.ZipFileExtensions: ExtractToDirectory ExtractToFile",
            "System.IO.MemoryMappedFiles.MemoryMappedFile: CreateFromFile*",
            "System.Xml.XmlDocument: Save*",
            "System.Xml.XmlWriter: Create*",
            "System.Xml.XmlTextWriter: .ctor*",
            "System.Xml.Linq.XDocument: Save*",
            "System.Xml.Linq.XElement: Save*",
            "System.Xml.Linq.XStreamingElement: Save*",
            "System.Drawing.Image: Save*",
            "System.Net.WebClient: DownloadFile DownloadFileAsync DownloadFileTaskAsync",
            "System.Diagnostics.TextWriterTraceListener: .ctor*",
            "Microsoft.VisualBasic.FileIO.FileSystem: CopyDirectory CopyFile CreateDirectory DeleteDirectory DeleteFile MoveDirectory MoveFile RenameDirectory RenameFile WriteAllBytes WriteAllText",
        };

        private static readonly string[] SearchMembers =
        {
            "System.Data.OleDb.OleDbCommand: .ctor* set_CommandText",
            "System.Data.OleDb.OleDbDataAdapter: .ctor*",
            "System.Data.Common.DbCommand: set_CommandText",
            "System.Data.IDbCommand: set_CommandText",
        };

        private static readonly string[] ProgramMembers =
        {
            "System.Diagnostics.Process: Start",
            "Microsoft.VisualBasic.Interaction: Shell",
        };

        /// <summary>P/Invoke entry points, without the W or A at their end.</summary>
        private static readonly string[] FileEntryPoints =
        {
            "CopyFile", "CopyFile2", "CopyFileEx", "CreateDirectory", "CreateDirectoryEx", "CreateFile", "CreateFile2",
            "CreateHardLink", "CreateSymbolicLink", "DeleteFile", "MoveFile", "MoveFileEx", "MoveFileWithProgress",
            "RemoveDirectory", "ReplaceFile", "SetFileAttributes", "SetFileInformationByHandle", "SHCreateDirectoryEx",
            "SHFileOperation",
        };

        private static readonly string[] ProgramEntryPoints =
        {
            "CreateProcess", "CreateProcessAsUser", "CreateProcessWithLogon", "CreateProcessWithToken",
            "ShellExecute", "ShellExecuteEx", "WinExec",
        };

        /// <summary>
        /// COM members that save a file (Outlook's Attachment.SaveAsFile and MailItem.SaveAs, Word's SaveAs, SaveAs2 and
        /// ExportAsFixedFormat) or start a program (Shell.Application's ShellExecute), called late-bound or on an Office interop
        /// type.
        /// </summary>
        private static readonly Dictionary<string, RiskyKind> ComMembers = new Dictionary<string, RiskyKind>(StringComparer.Ordinal)
        {
            { "SaveAsFile", RiskyKind.File },
            { "SaveAs", RiskyKind.File },
            { "SaveAs2", RiskyKind.File },
            { "ExportAsFixedFormat", RiskyKind.File },
            { "ShellExecute", RiskyKind.Program },
        };

        /// <summary>The namespace of the Office interop types, on which an add-in calls early-bound.</summary>
        private const string OfficeInterop = "Microsoft.Office.Interop.";

        private static readonly Dictionary<string, List<RiskyMember>> ByTypeAndName = Build();

        /// <summary>Every member the list names, for the tests.</summary>
        public static IEnumerable<RiskyMember> Members => ByTypeAndName.Values.SelectMany(each => each);

        /// <summary>The risky members that a call of <paramref name="type"/>.<paramref name="member"/> may be.</summary>
        public static IReadOnlyList<RiskyMember> Lookup(string type, string member)
        {
            List<RiskyMember>? found;
            return ByTypeAndName.TryGetValue(type + "::" + member, out found) ? (IReadOnlyList<RiskyMember>)found : Array.Empty<RiskyMember>();
        }

        /// <summary>The kind of a P/Invoke entry point, or null when it is not risky.</summary>
        public static RiskyKind? EntryPoint(string entryPoint)
        {
            foreach (string name in Candidates(entryPoint))
            {
                if (Array.IndexOf(FileEntryPoints, name) >= 0)
                {
                    return RiskyKind.File;
                }

                if (Array.IndexOf(ProgramEntryPoints, name) >= 0)
                {
                    return RiskyKind.Program;
                }
            }

            return null;

            static IEnumerable<string> Candidates(string name)
            {
                yield return name;
                if (name.Length > 1 && (name[name.Length - 1] == 'W' || name[name.Length - 1] == 'A'))
                {
                    yield return name.Substring(0, name.Length - 1);
                }
            }
        }

        /// <summary>
        /// Whether it is CreateFile, whose arguments say whether the call only reads or asks Windows something
        /// (RiskyCallScanner.OnlyQueries). CreateFile2 takes its flags in a structure, which the scanner cannot read, so that one
        /// always counts.
        /// </summary>
        public static bool OpensByAccess(string entryPoint)
        {
            return entryPoint == "CreateFile" || entryPoint == "CreateFileW" || entryPoint == "CreateFileA";
        }

        /// <summary>The kind of a COM member called late-bound, or null.</summary>
        public static RiskyKind? LateBoundMember(string name)
        {
            RiskyKind kind;
            return ComMembers.TryGetValue(name, out kind) ? kind : (RiskyKind?)null;
        }

        /// <summary>The kind of an early-bound call to an Office interop type's member, or null.</summary>
        public static RiskyKind? InteropMember(string type, string member)
        {
            return type.StartsWith(OfficeInterop, StringComparison.Ordinal) ? LateBoundMember(member) : null;
        }

        /// <summary>
        /// The kind of a COM class made from <paramref name="progId"/>, or null. A text with white space in it is a message about a
        /// ProgID and not one.
        /// </summary>
        public static RiskyKind? ProgId(string progId)
        {
            if (progId.Any(char.IsWhiteSpace))
            {
                return null;
            }

            if (progId.StartsWith("ADODB.", StringComparison.OrdinalIgnoreCase))
            {
                return RiskyKind.Search;
            }

            if (string.Equals(progId, "WScript.Shell", StringComparison.OrdinalIgnoreCase)
                || string.Equals(progId, "Shell.Application", StringComparison.OrdinalIgnoreCase))
            {
                return RiskyKind.Program;
            }

            return null;
        }

        private static Dictionary<string, List<RiskyMember>> Build()
        {
            Dictionary<string, List<RiskyMember>> all = new Dictionary<string, List<RiskyMember>>(StringComparer.Ordinal);
            Add(all, RiskyKind.File, FileMembers);
            Add(all, RiskyKind.Search, SearchMembers);
            Add(all, RiskyKind.Program, ProgramMembers);
            return all;
        }

        private static void Add(Dictionary<string, List<RiskyMember>> all, RiskyKind kind, string[] lines)
        {
            foreach (string line in lines)
            {
                int colon = line.IndexOf(':');
                string type = line.Substring(0, colon).Trim();
                foreach (string word in line.Substring(colon + 1).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    bool stringFirst = word.EndsWith("*", StringComparison.Ordinal);
                    bool opensByMode = word.EndsWith("~", StringComparison.Ordinal);
                    string member = stringFirst || opensByMode ? word.Substring(0, word.Length - 1) : word;
                    List<RiskyMember>? list;
                    if (!all.TryGetValue(type + "::" + member, out list))
                    {
                        list = new List<RiskyMember>();
                        all.Add(type + "::" + member, list);
                    }

                    list.Add(new RiskyMember(kind, type, member, stringFirst, opensByMode));
                }
            }
        }
    }

    /// <summary>One member <see cref="RiskyCallList"/> names.</summary>
    public sealed class RiskyMember
    {
        public RiskyMember(RiskyKind kind, string type, string member, bool stringFirstOnly, bool opensByMode)
        {
            Kind = kind;
            Type = type;
            Member = member;
            StringFirstOnly = stringFirstOnly;
            OpensByMode = opensByMode;
        }

        /// <summary>What a call to it does.</summary>
        public RiskyKind Kind { get; }

        /// <summary>The declaring type's full name.</summary>
        public string Type { get; }

        /// <summary>The member's name in metadata: <c>.ctor</c> for a constructor, <c>set_X</c> for a setter.</summary>
        public string Member { get; }

        /// <summary>Only the overloads whose first parameter is a string, a path or a command text, are risky.</summary>
        public bool StringFirstOnly { get; }

        /// <summary>It opens a file by a FileMode and a FileAccess; with the constants Open and Read it only reads.</summary>
        public bool OpensByMode { get; }
    }

    /// <summary>One risky call the compiled code makes.</summary>
    public sealed class RiskyCallSite
    {
        public RiskyCallSite(RiskyKind kind, string call, string method, IReadOnlyList<string> types, string? document, int line)
        {
            Kind = kind;
            Call = call;
            Method = method;
            Types = types;
            Document = document;
            Line = line;
        }

        /// <summary>What the call does.</summary>
        public RiskyKind Kind { get; }

        /// <summary>The call as a message names it: <c>System.IO.File.WriteAllText</c>.</summary>
        public string Call { get; }

        /// <summary>The method that makes it, as its source names it: <c>OutlookAI.Core.Audit.AuditLog.Append</c>.</summary>
        public string Method { get; }

        /// <summary>The full name of the type it is compiled into, then of every type around that one.</summary>
        public IReadOnlyList<string> Types { get; }

        /// <summary>The source file, or null when the assembly has no portable PDB.</summary>
        public string? Document { get; }

        /// <summary>The source line, or 0.</summary>
        public int Line { get; }
    }

    /// <summary>What one assembly's scan found.</summary>
    public sealed class RiskyCallScan
    {
        public RiskyCallScan(string assemblyName, IReadOnlyList<RiskyCallSite> sites, ICollection<string> types, int methods)
        {
            AssemblyName = assemblyName;
            Sites = sites;
            Types = types;
            Methods = methods;
        }

        /// <summary>The assembly's simple name.</summary>
        public string AssemblyName { get; }

        /// <summary>Every risky call, in metadata order.</summary>
        public IReadOnlyList<RiskyCallSite> Sites { get; }

        /// <summary>The full name of every type the assembly defines.</summary>
        public ICollection<string> Types { get; }

        /// <summary>How many method bodies were read.</summary>
        public int Methods { get; }
    }

    /// <summary>Reads an assembly's method bodies for the calls <see cref="RiskyCallList"/> names.</summary>
    public static class RiskyCallScanner
    {
        /// <summary>Scans an assembly. Nothing of it is loaded, and the file is not kept open.</summary>
        public static RiskyCallScan Scan(string assemblyPath)
        {
            using (PEReader pe = new PEReader(new MemoryStream(System.IO.File.ReadAllBytes(assemblyPath), false)))
            using (DebugLines? lines = DebugLines.Open(pe, assemblyPath))
            {
                MetadataReader reader = pe.GetMetadataReader();
                List<RiskyCallSite> sites = new List<RiskyCallSite>();
                HashSet<string> types = new HashSet<string>(StringComparer.Ordinal);
                int methods = 0;
                foreach (TypeDefinitionHandle typeHandle in reader.TypeDefinitions)
                {
                    string typeName = Names.Of(reader, typeHandle);
                    types.Add(typeName);
                    List<string> around = Around(reader, typeHandle);
                    foreach (MethodDefinitionHandle methodHandle in reader.GetTypeDefinition(typeHandle).GetMethods())
                    {
                        MethodDefinition method = reader.GetMethodDefinition(methodHandle);
                        if (method.RelativeVirtualAddress == 0)
                        {
                            continue;
                        }

                        methods++;
                        byte[] il = pe.GetMethodBody(method.RelativeVirtualAddress).GetILBytes() ?? new byte[0];
                        string shown = Shown(reader, methodHandle, around);
                        foreach (Found found in Read(reader, il))
                        {
                            string? document = null;
                            int line = 0;
                            if (lines != null)
                            {
                                lines.TryFind(methodHandle, found.Offset, out document, out line);
                            }

                            sites.Add(new RiskyCallSite(found.Kind, found.Call, shown, around, document, line));
                        }
                    }
                }

                string name = reader.IsAssembly ? reader.GetString(reader.GetAssemblyDefinition().Name) : Path.GetFileNameWithoutExtension(assemblyPath);
                return new RiskyCallScan(name, sites, types, methods);
            }
        }

        /// <summary>Every risky call in one method body.</summary>
        private static List<Found> Read(MetadataReader reader, byte[] il)
        {
            List<Found> found = new List<Found>();
            List<IlStep> steps = IlWalk.Steps(il).ToList();
            List<KeyValuePair<int, string>> strings = new List<KeyValuePair<int, string>>();
            bool lateBound = false;
            bool progIds = false;
            for (int at = 0; at < steps.Count; at++)
            {
                IlStep step = steps[at];
                if (step.Op.OperandType == OperandType.InlineMethod)
                {
                    Callee? callee = Callee.Of(reader, MetadataTokens.EntityHandle(IlWalk.Token(il, step)));
                    if (callee == null)
                    {
                        continue;
                    }

                    lateBound |= callee.IsLateBinding;
                    progIds |= callee.IsProgIdLookup;
                    RiskyKind? kind = callee.Kind(reader, il, steps, at);
                    if (kind != null)
                    {
                        found.Add(new Found(kind.Value, callee.Shown, step.Offset));
                    }
                }
                else if (step.Op.Value == OpCodes.Ldstr.Value)
                {
                    UserStringHandle handle = MetadataTokens.UserStringHandle(IlWalk.Token(il, step) & 0x00FFFFFF);
                    strings.Add(new KeyValuePair<int, string>(step.Offset, reader.GetUserString(handle)));
                }
            }

            foreach (KeyValuePair<int, string> text in strings)
            {
                RiskyKind? late = lateBound ? RiskyCallList.LateBoundMember(text.Value) : null;
                if (late != null)
                {
                    found.Add(new Found(late.Value, "the COM member " + text.Value + ", called late-bound", text.Key));
                }

                RiskyKind? progId = progIds ? RiskyCallList.ProgId(text.Value) : null;
                if (progId != null)
                {
                    found.Add(new Found(progId.Value, "the COM class " + text.Value + ", created from its ProgID", text.Key));
                }
            }

            return found;
        }

        /// <summary>
        /// Whether the call at <paramref name="at"/>, of a member that opens a file by a FileMode and a FileAccess, is sure to
        /// only read: its mode is the constant FileMode.Open and its access the constant FileAccess.Read. That is sure only where
        /// one instruction that takes nothing off the stack pushes each argument from the mode on, because then the instructions
        /// just before the call are those arguments in their order. Anything else counts: a computed argument, a branch, an
        /// options object.
        /// </summary>
        private static bool OnlyReads(byte[] il, List<IlStep> steps, int at, ImmutableArray<string> parameters)
        {
            int mode = parameters.IndexOf("System.IO.FileMode");
            if (mode < 0 || mode + 1 >= parameters.Length || parameters[mode + 1] != "System.IO.FileAccess")
            {
                return false;
            }

            int pushed = parameters.Length - mode;
            if (at < pushed)
            {
                return false;
            }

            for (int k = at - pushed; k < at; k++)
            {
                if (!PushesOneValue(steps[k].Op))
                {
                    return false;
                }
            }

            const int Open = 3;
            const int Read = 1;
            return Constant(il, steps[at - pushed]) == Open && Constant(il, steps[at - pushed + 1]) == Read;
        }

        /// <summary>
        /// Whether the call of CreateFile at <paramref name="at"/> is sure to only read or ask Windows something: its access holds
        /// no right to change anything, its disposition is OPEN_EXISTING, so nothing is made or emptied, and its flags have no
        /// FILE_FLAG_DELETE_ON_CLOSE. As in <see cref="OnlyReads"/>, one instruction that takes nothing off the stack has to push
        /// each argument after the path, and these three have to be constants.
        /// </summary>
        private static bool OnlyQueries(byte[] il, List<IlStep> steps, int at, ImmutableArray<string> parameters)
        {
            const int Arguments = 7;
            if (parameters.Length != Arguments || at < Arguments - 1)
            {
                return false;
            }

            for (int k = at - (Arguments - 1); k < at; k++)
            {
                if (!PushesOneValue(steps[k].Op))
                {
                    return false;
                }
            }

            int? access = Constant(il, steps[at - 6]);
            int? disposition = Constant(il, steps[at - 3]);
            int? flags = Constant(il, steps[at - 2]);
            if (access == null || disposition == null || flags == null)
            {
                return false;
            }

            // GENERIC_READ, GENERIC_EXECUTE, SYNCHRONIZE, READ_CONTROL, FILE_READ_ATTRIBUTES, FILE_EXECUTE,
            // FILE_READ_EA and FILE_READ_DATA. None of them writes, appends, deletes or changes anything.
            const uint ReadOnly = 0x80000000 | 0x20000000 | 0x00100000 | 0x00020000 | 0x80 | 0x20 | 0x08 | 0x01;
            const int OpenExisting = 3;
            const int DeleteOnClose = 0x04000000;
            return (unchecked((uint)access.Value) & ~ReadOnly) == 0 && disposition.Value == OpenExisting && (flags.Value & DeleteOnClose) == 0;
        }

        /// <summary>Whether it takes nothing off the stack, pushes one value and goes on to the next instruction.</summary>
        private static bool PushesOneValue(OpCode op)
        {
            if (op.StackBehaviourPop != StackBehaviour.Pop0 || op.FlowControl != FlowControl.Next)
            {
                return false;
            }

            switch (op.StackBehaviourPush)
            {
                case StackBehaviour.Push1:
                case StackBehaviour.Pushi:
                case StackBehaviour.Pushi8:
                case StackBehaviour.Pushr4:
                case StackBehaviour.Pushr8:
                case StackBehaviour.Pushref:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>The int32 that an ldc.i4 instruction pushes, or null for any other instruction.</summary>
        private static int? Constant(byte[] il, IlStep step)
        {
            short value = step.Op.Value;
            if (value >= OpCodes.Ldc_I4_M1.Value && value <= OpCodes.Ldc_I4_8.Value)
            {
                return value - OpCodes.Ldc_I4_0.Value;
            }

            if (value == OpCodes.Ldc_I4_S.Value)
            {
                return (sbyte)il[step.Operand];
            }

            if (value == OpCodes.Ldc_I4.Value)
            {
                return BitConverter.ToInt32(il, step.Operand);
            }

            return null;
        }

        /// <summary>The type's full name, then that of every type around it, from the inside out.</summary>
        private static List<string> Around(MetadataReader reader, TypeDefinitionHandle type)
        {
            List<string> names = new List<string>();
            for (TypeDefinitionHandle each = type; !each.IsNil; each = reader.GetTypeDefinition(each).GetDeclaringType())
            {
                names.Add(Names.Of(reader, each));
            }

            return names;
        }

        /// <summary>
        /// The method as its source names it. The compiler puts a lambda, a local function and an async method into a method or a
        /// type named &lt;Source&gt;... inside the class where the source has it; this gives that class and that method.
        /// </summary>
        private static string Shown(MetadataReader reader, MethodDefinitionHandle methodHandle, List<string> around)
        {
            string method = reader.GetString(reader.GetMethodDefinition(methodHandle).Name);
            string? source = Inner(method);
            string owner = around[0];
            foreach (string type in around)
            {
                string simple = type.Substring(type.LastIndexOf('+') + 1);
                if (simple.StartsWith("<", StringComparison.Ordinal))
                {
                    source = source ?? Inner(simple);
                    continue;
                }

                owner = type;
                break;
            }

            return owner.Replace('+', '.') + "." + (source ?? method);

            static string? Inner(string name)
            {
                int close = name.IndexOf('>');
                return name.StartsWith("<", StringComparison.Ordinal) && close > 1 ? name.Substring(1, close - 1) : null;
            }
        }

        private sealed class Found
        {
            internal Found(RiskyKind kind, string call, int offset)
            {
                Kind = kind;
                Call = call;
                Offset = offset;
            }

            internal RiskyKind Kind { get; }

            internal string Call { get; }

            internal int Offset { get; }
        }

        /// <summary>What a call, a constructor or a delegate names.</summary>
        private sealed class Callee
        {
            private readonly EntityHandle _signatureOwner;

            private Callee(string type, string member, EntityHandle signatureOwner, string? entryPoint)
            {
                Type = type;
                Member = member;
                _signatureOwner = signatureOwner;
                EntryPoint = entryPoint;
            }

            internal string Type { get; }

            internal string Member { get; }

            /// <summary>The entry point, when it is a P/Invoke declaration.</summary>
            internal string? EntryPoint { get; }

            internal string Shown => EntryPoint != null
                ? "the Windows function " + EntryPoint + ", through " + Type.Replace('+', '.') + "." + Member
                : Type.Replace('+', '.') + (Member == ".ctor" ? "'s constructor" : "." + Member);

            /// <summary>Whether it is a late-bound call, whose member a string names: C#'s dynamic, or Type.InvokeMember.</summary>
            internal bool IsLateBinding =>
                (Type == "Microsoft.CSharp.RuntimeBinder.Binder" && (Member == "InvokeMember" || Member == "GetMember" || Member == "SetMember"))
                || (Type == "System.Type" && Member == "InvokeMember");

            /// <summary>Whether it is Type.GetTypeFromProgID, which finds the COM class that a string names.</summary>
            internal bool IsProgIdLookup => Type == "System.Type" && Member == "GetTypeFromProgID";

            internal static Callee? Of(MetadataReader reader, EntityHandle handle)
            {
                switch (handle.Kind)
                {
                    case HandleKind.MethodDefinition:
                        {
                            MethodDefinition method = reader.GetMethodDefinition((MethodDefinitionHandle)handle);
                            string? entryPoint = null;
                            if ((method.Attributes & MethodAttributes.PinvokeImpl) != 0)
                            {
                                MethodImport import = method.GetImport();
                                entryPoint = reader.GetString(import.Name);
                            }

                            return new Callee(Names.Of(reader, method.GetDeclaringType()), reader.GetString(method.Name), handle, entryPoint);
                        }

                    case HandleKind.MemberReference:
                        {
                            MemberReference reference = reader.GetMemberReference((MemberReferenceHandle)handle);
                            if (reference.GetKind() != MemberReferenceKind.Method)
                            {
                                return null;
                            }

                            string? type = Names.OfParent(reader, reference.Parent);
                            return type == null ? null : new Callee(type, reader.GetString(reference.Name), handle, null);
                        }

                    case HandleKind.MethodSpecification:
                        return Of(reader, reader.GetMethodSpecification((MethodSpecificationHandle)handle).Method);

                    default:
                        return null;
                }
            }

            internal RiskyKind? Kind(MetadataReader reader, byte[] il, List<IlStep> steps, int at)
            {
                if (EntryPoint != null)
                {
                    RiskyKind? entryKind = RiskyCallList.EntryPoint(EntryPoint);
                    return entryKind == RiskyKind.File && RiskyCallList.OpensByAccess(EntryPoint) && OnlyQueries(il, steps, at, Parameters(reader))
                        ? null
                        : entryKind;
                }

                foreach (RiskyMember member in RiskyCallList.Lookup(Type, Member))
                {
                    ImmutableArray<string> parameters = Parameters(reader);
                    if (member.StringFirstOnly && (parameters.Length == 0 || parameters[0] != "System.String"))
                    {
                        continue;
                    }

                    if (member.OpensByMode && OnlyReads(il, steps, at, parameters))
                    {
                        continue;
                    }

                    return member.Kind;
                }

                return RiskyCallList.InteropMember(Type, Member);
            }

            private ImmutableArray<string> Parameters(MetadataReader reader)
            {
                MethodSignature<string> signature = _signatureOwner.Kind == HandleKind.MethodDefinition
                    ? reader.GetMethodDefinition((MethodDefinitionHandle)_signatureOwner).DecodeSignature(Names.Provider, null)
                    : reader.GetMemberReference((MemberReferenceHandle)_signatureOwner).DecodeMethodSignature(Names.Provider, null);
                return signature.ParameterTypes;
            }
        }
    }

    /// <summary>The names of types as reflection writes them: Namespace.Outer+Nested, a generic type with its arity.</summary>
    internal static class Names
    {
        internal static readonly TypeNameProvider Provider = new TypeNameProvider();

        internal static string Of(MetadataReader reader, TypeDefinitionHandle handle)
        {
            TypeDefinition type = reader.GetTypeDefinition(handle);
            string name = reader.GetString(type.Name);
            TypeDefinitionHandle outer = type.GetDeclaringType();
            if (!outer.IsNil)
            {
                return Of(reader, outer) + "+" + name;
            }

            string space = reader.GetString(type.Namespace);
            return space.Length == 0 ? name : space + "." + name;
        }

        internal static string Of(MetadataReader reader, TypeReferenceHandle handle)
        {
            TypeReference type = reader.GetTypeReference(handle);
            string name = reader.GetString(type.Name);
            if (type.ResolutionScope.Kind == HandleKind.TypeReference)
            {
                return Of(reader, (TypeReferenceHandle)type.ResolutionScope) + "+" + name;
            }

            string space = reader.GetString(type.Namespace);
            return space.Length == 0 ? name : space + "." + name;
        }

        /// <summary>The type that a member belongs to, or null for a function outside every type.</summary>
        internal static string? OfParent(MetadataReader reader, EntityHandle parent)
        {
            switch (parent.Kind)
            {
                case HandleKind.TypeReference:
                    return Of(reader, (TypeReferenceHandle)parent);
                case HandleKind.TypeDefinition:
                    return Of(reader, (TypeDefinitionHandle)parent);
                case HandleKind.TypeSpecification:
                    return reader.GetTypeSpecification((TypeSpecificationHandle)parent).DecodeSignature(Provider, null);
                case HandleKind.MethodDefinition:
                    return Of(reader, reader.GetMethodDefinition((MethodDefinitionHandle)parent).GetDeclaringType());
                default:
                    return null;
            }
        }

        /// <summary>Reads a signature as names of types; a generic type is named without its arguments.</summary>
        internal sealed class TypeNameProvider : ISignatureTypeProvider<string, object?>
        {
            public string GetPrimitiveType(PrimitiveTypeCode typeCode) => "System." + typeCode;

            public string GetTypeFromDefinition(MetadataReader reader, TypeDefinitionHandle handle, byte rawTypeKind) => Of(reader, handle);

            public string GetTypeFromReference(MetadataReader reader, TypeReferenceHandle handle, byte rawTypeKind) => Of(reader, handle);

            public string GetTypeFromSpecification(MetadataReader reader, object? genericContext, TypeSpecificationHandle handle, byte rawTypeKind) =>
                reader.GetTypeSpecification(handle).DecodeSignature(this, genericContext);

            public string GetSZArrayType(string elementType) => elementType + "[]";

            public string GetArrayType(string elementType, ArrayShape shape) => elementType + "[" + new string(',', shape.Rank - 1) + "]";

            public string GetByReferenceType(string elementType) => elementType + "&";

            public string GetPointerType(string elementType) => elementType + "*";

            public string GetPinnedType(string elementType) => elementType;

            public string GetModifiedType(string modifier, string unmodifiedType, bool isRequired) => unmodifiedType;

            public string GetGenericInstantiation(string genericType, ImmutableArray<string> typeArguments) => genericType;

            public string GetGenericMethodParameter(object? genericContext, int index) => "!!" + index;

            public string GetGenericTypeParameter(object? genericContext, int index) => "!" + index;

            public string GetFunctionPointerType(MethodSignature<string> signature) => "method*";
        }
    }

    /// <summary>Source lines from an assembly's portable PDB, in it or beside it. An older Windows PDB gives none.</summary>
    internal sealed class DebugLines : IDisposable
    {
        private readonly MetadataReaderProvider _provider;
        private readonly MetadataReader _pdb;

        private DebugLines(MetadataReaderProvider provider)
        {
            _provider = provider;
            _pdb = provider.GetMetadataReader();
        }

        internal static DebugLines? Open(PEReader pe, string assemblyPath)
        {
            foreach (DebugDirectoryEntry entry in pe.ReadDebugDirectory())
            {
                if (entry.Type == DebugDirectoryEntryType.EmbeddedPortablePdb)
                {
                    return new DebugLines(pe.ReadEmbeddedPortablePdbDebugDirectoryData(entry));
                }
            }

            string pdb = Path.ChangeExtension(assemblyPath, ".pdb");
            if (!System.IO.File.Exists(pdb))
            {
                return null;
            }

            byte[] image = System.IO.File.ReadAllBytes(pdb);
            bool portable = image.Length > 4 && image[0] == (byte)'B' && image[1] == (byte)'S' && image[2] == (byte)'J' && image[3] == (byte)'B';
            return portable ? new DebugLines(MetadataReaderProvider.FromPortablePdbStream(new MemoryStream(image, false))) : null;
        }

        /// <summary>The source line of an instruction: the last sequence point at or before it that is not hidden.</summary>
        internal bool TryFind(MethodDefinitionHandle method, int offset, out string? document, out int line)
        {
            document = null;
            line = 0;
            foreach (SequencePoint point in _pdb.GetMethodDebugInformation(method).GetSequencePoints())
            {
                if (point.Offset > offset)
                {
                    break;
                }

                if (!point.IsHidden)
                {
                    document = _pdb.GetString(_pdb.GetDocument(point.Document).Name);
                    line = point.StartLine;
                }
            }

            return document != null;
        }

        public void Dispose() => _provider.Dispose();
    }

    /// <summary>One instruction of a method body: its opcode, where it starts, and where its operand starts.</summary>
    public readonly struct IlStep
    {
        public IlStep(OpCode op, int offset, int operand)
        {
            Op = op;
            Offset = offset;
            Operand = operand;
        }

        /// <summary>The opcode.</summary>
        public OpCode Op { get; }

        /// <summary>Where the instruction starts.</summary>
        public int Offset { get; }

        /// <summary>Where its operand starts.</summary>
        public int Operand { get; }
    }

    /// <summary>
    /// Goes through the bytes of a method body from instruction to instruction. Bytes of an operand are never read as an
    /// instruction, which a plain search for bytes does: a check built on one can be green by accident. The build's check and the
    /// T1 tests' IlReader both use it.
    /// </summary>
    public static class IlWalk
    {
        /// <summary>Every opcode, by its value.</summary>
        private static readonly Dictionary<ushort, OpCode> ByValue = typeof(OpCodes)
            .GetFields(BindingFlags.Public | BindingFlags.Static)
            .Select(field => (OpCode)field.GetValue(null)!)
            .ToDictionary(op => unchecked((ushort)op.Value));

        /// <summary>The instructions of <paramref name="il"/>, in order.</summary>
        public static IEnumerable<IlStep> Steps(byte[] il)
        {
            int position = 0;
            while (position < il.Length)
            {
                int start = position;
                ushort value = il[position++];
                if (value == 0xFE)
                {
                    value = (ushort)(0xFE00 | il[position++]);
                }

                OpCode op = ByValue[value];
                int operand = position;
                position += OperandSize(op.OperandType, il, operand);
                yield return new IlStep(op, start, operand);
            }
        }

        /// <summary>The metadata token of an instruction whose operand is one.</summary>
        public static int Token(byte[] il, IlStep step) => BitConverter.ToInt32(il, step.Operand);

        private static int OperandSize(OperandType type, byte[] il, int operand)
        {
            switch (type)
            {
                case OperandType.InlineNone:
                    return 0;
                case OperandType.ShortInlineBrTarget:
                case OperandType.ShortInlineI:
                case OperandType.ShortInlineVar:
                    return 1;
                case OperandType.InlineVar:
                    return 2;
                case OperandType.InlineI8:
                case OperandType.InlineR:
                    return 8;
                case OperandType.InlineSwitch:
                    return 4 + (4 * BitConverter.ToInt32(il, operand));
                default:
                    return 4;
            }
        }
    }

    /// <summary>A class that RiskyCalls.targets lists for some kinds of risky call, and why.</summary>
    public sealed class VettedWrapper
    {
        public VettedWrapper(string assembly, string type, IReadOnlyCollection<RiskyKind> kinds, string reason)
        {
            Assembly = assembly;
            Type = type;
            Kinds = kinds;
            Reason = reason;
        }

        /// <summary>The simple name of its assembly.</summary>
        public string Assembly { get; }

        /// <summary>Its full name, a nested class as Outer+Nested.</summary>
        public string Type { get; }

        /// <summary>The kinds of risky call that it may make.</summary>
        public IReadOnlyCollection<RiskyKind> Kinds { get; }

        /// <summary>Why what it is given is safe.</summary>
        public string Reason { get; }

        /// <summary>Whether the call is of a kind that this entry lists, and inside its class.</summary>
        public bool Covers(RiskyCallSite site) => Kinds.Contains(site.Kind) && site.Types.Contains(Type, StringComparer.Ordinal);
    }

    /// <summary>One thing the build fails on.</summary>
    public sealed class RiskyCallProblem
    {
        public RiskyCallProblem(string code, string message, string? document, int line)
        {
            Code = code;
            Message = message;
            Document = document;
            Line = line;
        }

        /// <summary>OAIRISK001 for a call outside every wrapper, OAIRISK002 for an entry of the list that does not hold.</summary>
        public string Code { get; }

        /// <summary>What is wrong and what to do about it.</summary>
        public string Message { get; }

        /// <summary>The file to point at, when known.</summary>
        public string? Document { get; }

        /// <summary>The line, or 0.</summary>
        public int Line { get; }
    }

    /// <summary>Compares a scan with the list of vetted wrappers.</summary>
    public static class RiskyCallCheck
    {
        /// <summary>The file with the list, as the messages name it.</summary>
        public const string ListName = "Tools/Build/RiskyCalls.targets";

        /// <summary>
        /// Every risky call of the assembly outside its wrappers, and every entry for this assembly that does not hold: its class is
        /// not there, or makes no call of a kind it is listed for. Such an entry would allow whatever is written there next.
        /// </summary>
        public static List<RiskyCallProblem> Problems(RiskyCallScan scan, IEnumerable<VettedWrapper> wrappers)
        {
            List<VettedWrapper> mine = wrappers.Where(w => string.Equals(w.Assembly, scan.AssemblyName, StringComparison.Ordinal)).ToList();
            List<RiskyCallProblem> problems = new List<RiskyCallProblem>();
            foreach (RiskyCallSite site in scan.Sites)
            {
                if (!mine.Any(w => w.Covers(site)))
                {
                    problems.Add(new RiskyCallProblem(
                        "OAIRISK001",
                        site.Method + " " + RiskyKinds.Describe(site.Kind) + " (" + site.Call + ") outside every vetted wrapper. "
                        + "A call of this kind may only be made inside a class " + ListName + " lists for '" + RiskyKinds.Name(site.Kind) + "', "
                        + "which checks what it is given: go through one of those, or add this class to the list with the reason its input is safe "
                        + "(AGENTS.md, Build and Release).",
                        site.Document,
                        site.Line));
                }
            }

            foreach (VettedWrapper wrapper in mine)
            {
                if (!scan.Types.Contains(wrapper.Type))
                {
                    problems.Add(new RiskyCallProblem(
                        "OAIRISK002",
                        ListName + " vets " + wrapper.Type + " in " + wrapper.Assembly + ", and " + wrapper.Assembly + " has no such class. "
                        + "Correct the entry, or remove it if the class has gone.",
                        null,
                        0));
                    continue;
                }

                foreach (RiskyKind kind in wrapper.Kinds)
                {
                    if (!scan.Sites.Any(site => site.Kind == kind && site.Types.Contains(wrapper.Type, StringComparer.Ordinal)))
                    {
                        problems.Add(new RiskyCallProblem(
                            "OAIRISK002",
                            ListName + " vets " + wrapper.Type + " for '" + RiskyKinds.Name(kind) + "', and it makes no such call any more. "
                            + "Take '" + RiskyKinds.Name(kind) + "' off its entry, or the entry off the list, so it cannot vet the next call written there unread.",
                            null,
                            0));
                    }
                }
            }

            return problems;
        }

        /// <summary>Reads one entry of the list. Null, with the problem, when it is not a whole entry.</summary>
        public static VettedWrapper? Parse(string type, string assembly, string calls, string reason, out string? problem)
        {
            problem = null;
            List<RiskyKind> kinds = new List<RiskyKind>();
            foreach (string word in calls.Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries))
            {
                RiskyKind kind;
                if (!RiskyKinds.TryParse(word, out kind))
                {
                    problem = "'" + word + "' is not a kind of risky call: file, search or program";
                    return null;
                }

                kinds.Add(kind);
            }

            if (type.Trim().Length == 0 || assembly.Trim().Length == 0)
            {
                problem = "an entry needs the class and its Assembly";
            }
            else if (kinds.Count == 0)
            {
                problem = "an entry needs the kinds of risky call it vets, in Calls";
            }
            else if (reason.Trim().Length == 0)
            {
                problem = "an entry needs its Reason: why what the class is given is safe";
            }

            return problem == null ? new VettedWrapper(assembly.Trim(), type.Trim(), kinds, reason.Trim()) : null;
        }
    }

#if !OUTLOOKAI_RISKY_CALLS_TESTS
    /// <summary>
    /// The MSBuild task that RiskyCalls.targets runs after the compiler. It logs an error for every problem that
    /// <see cref="RiskyCallCheck"/> finds.
    /// </summary>
    public sealed class CheckRiskyCalls : Microsoft.Build.Utilities.Task
    {
        /// <summary>The assembly that the compiler has just written.</summary>
        [Microsoft.Build.Framework.Required]
        public string AssemblyPath { get; set; } = string.Empty;

        /// <summary>The list: an item for each class, with its Assembly, Calls and Reason.</summary>
        public Microsoft.Build.Framework.ITaskItem[] Wrappers { get; set; } = new Microsoft.Build.Framework.ITaskItem[0];

        /// <summary>The full path of the file with the list, which an error about the list points to.</summary>
        [Microsoft.Build.Framework.Required]
        public string ListFile { get; set; } = string.Empty;

        /// <inheritdoc />
        public override bool Execute()
        {
            List<VettedWrapper> wrappers = new List<VettedWrapper>();
            foreach (Microsoft.Build.Framework.ITaskItem item in Wrappers)
            {
                string? problem;
                VettedWrapper? wrapper = RiskyCallCheck.Parse(
                    item.ItemSpec, item.GetMetadata("Assembly"), item.GetMetadata("Calls"), item.GetMetadata("Reason"), out problem);
                if (wrapper == null)
                {
                    Log.LogError(null, "OAIRISK002", null, ListFile, 0, 0, 0, 0, "The entry for " + item.ItemSpec + " is incomplete: " + problem + ".");
                    continue;
                }

                wrappers.Add(wrapper);
            }

            RiskyCallScan scan = RiskyCallScanner.Scan(AssemblyPath);
            List<RiskyCallProblem> problems = RiskyCallCheck.Problems(scan, wrappers);
            foreach (RiskyCallProblem problem in problems)
            {
                Log.LogError(null, problem.Code, null, problem.Document ?? ListFile, problem.Line, 0, 0, 0, problem.Message);
            }

            Log.LogMessage(
                Microsoft.Build.Framework.MessageImportance.Normal,
                "Risky calls: " + scan.AssemblyName + ", " + scan.Methods + " method bodies read, " + scan.Sites.Count + " risky call(s), "
                + problems.Count + " problem(s), " + wrappers.Count(w => w.Assembly == scan.AssemblyName) + " vetted wrapper(s).");
            return !Log.HasLoggedErrors;
        }
    }
#endif
}
