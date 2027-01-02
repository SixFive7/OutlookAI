// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Reflection;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// This test process writes its audit lines to a throwaway directory of its own and cannot write them to the real log of
/// whoever runs the tests. That log tells what OutlookAI did to their mail, and lines of a test have no place in it.
/// <para>
/// The real file is not watched: a server that runs beside the tests may append to it at any moment, so a change there says
/// nothing about the tests. What is checked is where this process appends, that an append lands there, that any other place
/// is refused before anything is created, and that no test names the real log but the few that say why.
/// </para>
/// <para>
/// A broken isolation does not harm the real log either: every test that writes looks at the redirect first, and the tests of
/// the refusal aim at a directory under the build output.
/// </para>
/// </summary>
public sealed class AuditLogIsolationTests
{
    /// <summary>
    /// The test classes that may name the real audit log in compiled code, each with its reason. Any other one fails
    /// <see cref="OnlyTheAllowlist_NamesTheRealAuditLog_InCompiledTestCode"/>.
    /// </summary>
    private static readonly (string TypeName, string Reason)[] MayNameTheRealLog =
    {
        ("OutlookAI.McpServer.Tests.T1.AuditLogTests",
            "pins the product's default path against %LOCALAPPDATA% - reads the value, opens nothing"),
        ("OutlookAI.McpServer.Tests.T1.AuditLogIsolationTests",
            "this guard - compares the effective directory against the real one, opens nothing under it"),
        ("OutlookAI.McpServer.Tests.T3.Phase4LiveMcpToolShapeTests", LiveChildReader),
        ("OutlookAI.McpServer.Tests.T3.Phase5LiveMcpToolShapeTests", LiveChildReader),
        ("OutlookAI.McpServer.Tests.T3.LiveManageSignatureMcpToolTests", LiveChildReader),
        ("OutlookAI.McpServer.Tests.T2.LiveContactToolsTests",
            "Category=Live: on a test machine it removes the copies the SERVER CHILD process made beside the log before it "
            + "changed this class's own contacts, each folder by the name of its run"),
    };

    private const string LiveChildReader =
        "Category=Live stdio class: reads the lines the SERVER CHILD process wrote on a test machine - a "
        + "process this redirect cannot reach, because nothing may redirect a shipped process";

    private const string StdioNamespace = "OutlookAI.McpServer.Tests.T3";

    private readonly ITestOutputHelper _output;

    public AuditLogIsolationTests(ITestOutputHelper output)
    {
        _output = output;
    }

    [Fact]
    public void ThisProcess_AuditsToItsOwnThrowawayDirectory_NotTheRealOne()
    {
        Assert.True(
            AuditLog.IsRedirected,
            "this test process was never redirected, so every write path the suite drives appends to the real "
            + "audit log - the module initializer in AuditIsolation did not run");

        string effective = AuditLog.EffectiveDirectory;
        Assert.True(
            SamePath(AuditIsolation.ThrowawayDirectory, effective),
            "the process appends to '" + effective + "', not to the directory its module initializer chose");
        Assert.False(
            IsSameOrUnder(effective, AuditLog.DefaultDirectory),
            "the redirect points at the real audit directory or inside it: '" + effective + "'");
        Assert.True(
            IsSameOrUnder(effective, Path.GetTempPath()),
            "the redirect is not under the temp directory, so it is not throwaway: '" + effective + "'");

        // Of this process alone, so that the test runs of two worktrees never share a log.
        Assert.StartsWith(
            Environment.ProcessId.ToString(CultureInfo.InvariantCulture) + "-",
            Path.GetFileName(effective),
            StringComparison.Ordinal);

        Assert.Equal(Path.Combine(effective, AuditLog.LogFileName), AuditLog.EffectiveLogPath);
        Assert.False(
            SamePath(AuditLog.EffectiveLogPath, AuditLog.DefaultLogPath),
            "the effective log IS the real log");
    }

    [Fact]
    public void ASentinelAppendedThroughTheProductPath_LandsInTheThrowawayLog()
    {
        // Before anything is written, so that without the redirect nothing reaches the real log.
        Assert.True(AuditLog.IsRedirected, "not redirected - refusing to append anything");
        Assert.False(
            IsSameOrUnder(AuditLog.EffectiveDirectory, AuditLog.DefaultDirectory),
            "redirected at the real directory - refusing to append anything");

        string sentinel = "q86-sentinel-" + Guid.NewGuid().ToString("N");

        // The call every write of the product makes.
        AuditLog.Append("isolation_sentinel", ("sentinel", sentinel));

        string throwawayLog = Path.Combine(AuditIsolation.ThrowawayDirectory, AuditLog.LogFileName);
        string[] lines = ReadShared(throwawayLog);
        Assert.Single(lines, line =>
            line.Contains(" op=isolation_sentinel ", StringComparison.Ordinal)
            && line.Contains("sentinel=\"" + sentinel + "\"", StringComparison.Ordinal));
    }

    [Fact]
    public void WhileRedirected_AnAuditDirectoryOutsideTemp_IsRefusedBeforeAnythingIsCreated()
    {
        // Outside temp, and not the real directory: if the refusal is broken, this test writes here, where it does no harm.
        string outside = Path.Combine(AppContext.BaseDirectory, "audit-isolation-tripwire-" + Guid.NewGuid().ToString("N"));
        Assert.False(IsSameOrUnder(outside, Path.GetTempPath()), "precondition: the target has to be outside temp");
        Assert.False(IsSameOrUnder(outside, AuditLog.DefaultDirectory), "precondition: never aim this at the real directory");

        try
        {
            InvalidOperationException refused = Assert.Throws<InvalidOperationException>(
                () => AuditLog.AppendTo(outside, "isolation_tripwire", Array.Empty<(string, string?)>()));
            Assert.Contains("test process", refused.Message, StringComparison.Ordinal);
            Assert.False(Directory.Exists(outside), "the append was refused only AFTER it had created the directory");

            Assert.False(AuditLog.TryProbeWritable(outside, out string? error), "the health probe accepted a directory outside temp");
            Assert.Equal(AuditLog.RedirectRefusalError, error);
            Assert.False(Directory.Exists(outside), "the probe was refused only AFTER it had created the directory");
        }
        finally
        {
            if (Directory.Exists(outside))
            {
                Directory.Delete(outside, recursive: true);
            }
        }
    }

    [Theory]
    [InlineData("as written")]
    [InlineData("trailing separator")]
    [InlineData("upper case")]
    [InlineData("forward slashes")]
    [InlineData("device prefix")]
    [InlineData("dot-dot detour")]
    [InlineData("a folder inside it")]
    public void WhileRedirected_TheRealDirectory_IsRefusedInEverySpelling(string spelling)
    {
        // These two only compare paths, so nothing is made or opened in the real directory.
        string real = AuditLog.DefaultDirectory;
        string candidate = spelling switch
        {
            "as written" => real,
            "trailing separator" => real + Path.DirectorySeparatorChar,
            "upper case" => real.ToUpperInvariant(),
            "forward slashes" => real.Replace(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar),
            "device prefix" => @"\\?\" + real,
            "dot-dot detour" => Path.Combine(real, "..", Path.GetFileName(real)),
            "a folder inside it" => Path.Combine(real, "sub"),
            _ => throw new ArgumentOutOfRangeException(nameof(spelling)),
        };

        Assert.NotNull(AuditLog.DescribeRefusalWhileRedirected(candidate));
        Assert.NotNull(AuditLog.DescribeRedirectRefusal(candidate));
    }

    [Fact]
    public void WhileRedirected_AnyDirectoryUnderTemp_IsAllowed()
    {
        // The tests' own temporary directories have to stay allowed.
        Assert.Null(AuditLog.DescribeRefusalWhileRedirected(AuditIsolation.ThrowawayDirectory));
        Assert.Null(AuditLog.DescribeRefusalWhileRedirected(Path.Combine(Path.GetTempPath(), "OutlookAI-AuditLogTests-x")));
    }

    [Fact]
    public void ARedirectTarget_MustBeAbsolute_Throwaway_AndNotTheRealDirectory()
    {
        Assert.NotNull(AuditLog.DescribeRedirectRefusal(string.Empty));
        Assert.NotNull(AuditLog.DescribeRedirectRefusal("   "));
        Assert.NotNull(AuditLog.DescribeRedirectRefusal(Path.Combine("relative", "dir")));
        Assert.NotNull(AuditLog.DescribeRedirectRefusal(AppContext.BaseDirectory));
        Assert.NotNull(AuditLog.DescribeRedirectRefusal(AuditLog.DefaultDirectory));

        Assert.Null(AuditLog.DescribeRedirectRefusal(
            Path.Combine(Path.GetTempPath(), AuditIsolation.ParentFolderName, "any-run")));
    }

    [Fact]
    public void TheRedirect_IsSetOnce_AndAnotherTargetIsRefusedWithoutMovingIt()
    {
        string before = AuditLog.EffectiveDirectory;

        // The same directory again is a no-op.
        AuditLog.RedirectThisProcess(AuditIsolation.ThrowawayDirectory);
        Assert.Equal(before, AuditLog.EffectiveDirectory);

        // A second throwaway directory would split this run's lines across two logs.
        string other = Path.Combine(Path.GetTempPath(), AuditIsolation.ParentFolderName, "other-" + Guid.NewGuid().ToString("N"));
        Assert.Throws<InvalidOperationException>(() => AuditLog.RedirectThisProcess(other));
        Assert.Equal(before, AuditLog.EffectiveDirectory);

        // And the real directory is refused before anything else is looked at.
        Assert.Throws<ArgumentException>(() => AuditLog.RedirectThisProcess(AuditLog.DefaultDirectory));
        Assert.Equal(before, AuditLog.EffectiveDirectory);
    }

    [Fact]
    public void TheHealthReport_ProbesAndNamesTheLogThisProcessWritesTo()
    {
        // First, because the report opens the file it is about.
        Assert.True(AuditLog.IsRedirected, "not redirected - refusing to probe anything");

        AuditHealthView audit = MailService.DescribeAuditLog(out string? problem);

        Assert.Equal(AuditLog.EffectiveLogPath, audit.Path);
        Assert.False(SamePath(audit.Path, AuditLog.DefaultLogPath), "outlook_health names the real log in a test process");
        Assert.True(audit.Writable, "the throwaway log should be writable; error: " + audit.Error);
        Assert.Null(audit.Error);
        Assert.Null(problem);
    }

    [Fact]
    public void OnlyTheAllowlist_NamesTheRealAuditLog_InCompiledTestCode()
    {
        // Reads the compiled code of every type in this assembly, nested and generated ones included, because the bodies of
        // async methods and lambdas are there. It looks for every way to name the real log: the two properties of AuditLog,
        // SharedState.Root, which they are built on, and the lookup of %LOCALAPPDATA%. An entry of the list that does not
        // name the log fails as well, so that it cannot hide a later one.
        //
        // The refusal at run time covers what this process writes. This covers reads too, and paths handed to another
        // process.
        MethodBase defaultDirectory = typeof(AuditLog).GetProperty(nameof(AuditLog.DefaultDirectory))!.GetMethod!;
        MethodBase defaultLogPath = typeof(AuditLog).GetProperty(nameof(AuditLog.DefaultLogPath))!.GetMethod!;
        MethodBase sharedRoot = typeof(SharedState).GetProperty(nameof(SharedState.Root))!.GetMethod!;
        MethodBase getFolderPath = typeof(Environment).GetMethod(
            nameof(Environment.GetFolderPath), new[] { typeof(Environment.SpecialFolder) })!;

        Dictionary<string, SortedSet<string>> mentions = new(StringComparer.Ordinal);
        int methodsScanned = 0;
        Assembly tests = typeof(AuditLogIsolationTests).Assembly;
        foreach (Type type in tests.GetTypes())
        {
            foreach (MethodBase method in MethodsOf(type))
            {
                byte[]? il = IlReader.SafeIl(method);
                if (il == null)
                {
                    continue;
                }

                methodsScanned++;
                foreach ((int offset, MethodBase target) in CallTargets(type, method, il))
                {
                    string? what = null;
                    if (SameMethod(target, defaultDirectory))
                    {
                        what = "AuditLog.DefaultDirectory";
                    }
                    else if (SameMethod(target, defaultLogPath))
                    {
                        what = "AuditLog.DefaultLogPath";
                    }
                    else if (SameMethod(target, sharedRoot))
                    {
                        what = "SharedState.Root";
                    }
                    else if (SameMethod(target, getFolderPath) && PushesLocalApplicationData(il, offset))
                    {
                        what = "Environment.GetFolderPath(LocalApplicationData)";
                    }

                    if (what != null)
                    {
                        string owner = OutermostType(type).FullName!;
                        if (!mentions.TryGetValue(owner, out SortedSet<string>? set))
                        {
                            mentions[owner] = set = new SortedSet<string>(StringComparer.Ordinal);
                        }

                        set.Add(what);
                    }
                }
            }
        }

        foreach (KeyValuePair<string, SortedSet<string>> mention in mentions.OrderBy(m => m.Key, StringComparer.Ordinal))
        {
            _output.WriteLine(mention.Key + ": " + string.Join(", ", mention.Value));
        }

        HashSet<string> allowed = new(MayNameTheRealLog.Select(a => a.TypeName), StringComparer.Ordinal);
        List<string> problems = new();
        foreach (string owner in mentions.Keys.Where(o => !allowed.Contains(o)).OrderBy(o => o, StringComparer.Ordinal))
        {
            problems.Add(owner + " names the real audit log (" + string.Join(", ", mentions[owner]) + "). In a test "
                + "process use AuditLog.EffectiveLogPath / EffectiveDirectory, which is where this process's lines "
                + "really go; if it genuinely needs the real path, add it to MayNameTheRealLog with the reason.");
        }

        foreach ((string typeName, string reason) in MayNameTheRealLog)
        {
            if (!mentions.ContainsKey(typeName))
            {
                problems.Add(typeName + " is allowlisted (" + reason + ") but no longer names the real audit log - "
                    + "remove it from MayNameTheRealLog so the list cannot hide a later mention.");
            }

            if (ReferenceEquals(reason, LiveChildReader))
            {
                // The reason has to be true: only a live test that reads what another process wrote has it.
                Type? type = tests.GetType(typeName, throwOnError: false);
                if (type == null || type.Namespace != StdioNamespace || !Traits.IsLiveClass(type))
                {
                    problems.Add(typeName + " is allowlisted as a live stdio reader but is not a Category=Live class in "
                        + StdioNamespace + ".");
                }
            }
        }

        Assert.Empty(problems);

        // A scan that finds no call at all would look like a clean assembly. AuditLogTests names three of the four, so those
        // three have to be found there.
        Assert.True(methodsScanned > 1000, "only " + methodsScanned + " method bodies were scanned");
        Assert.True(
            mentions.TryGetValue("OutlookAI.McpServer.Tests.T1.AuditLogTests", out SortedSet<string>? pin)
                && pin.Count == 3,
            "the IL walk no longer sees AuditLogTests' pin of the default path - it has stopped resolving call targets "
            + "and this ratchet is green by accident");
    }

    // ------------------------------------------------------------------ helpers

    private static IEnumerable<MethodBase> MethodsOf(Type type)
    {
        const BindingFlags all = BindingFlags.Public | BindingFlags.NonPublic
            | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;
        return type.GetMethods(all).Cast<MethodBase>().Concat(type.GetConstructors(all));
    }

    /// <summary>
    /// Every method that a body calls, virtually or not, or loads as a delegate, with the offset of the opcode. It walks the
    /// bytes and decodes nothing: an operand that only looks like a call does not resolve, or resolves to a method nobody
    /// looks for.
    /// </summary>
    private static IEnumerable<(int Offset, MethodBase Target)> CallTargets(Type type, MethodBase method, byte[] il)
    {
        Type[]? typeArguments = type.IsGenericType ? type.GetGenericArguments() : null;
        Type[]? methodArguments = method.IsGenericMethod ? method.GetGenericArguments() : null;

        for (int i = 0; i + 4 < il.Length; i++)
        {
            int operand;
            if (il[i] == 0x28 || il[i] == 0x6F)
            {
                operand = i + 1;
            }
            else if (il[i] == 0xFE && (il[i + 1] == 0x06 || il[i + 1] == 0x07) && i + 5 < il.Length)
            {
                operand = i + 2;
            }
            else
            {
                continue;
            }

            int token = il[operand] | (il[operand + 1] << 8) | (il[operand + 2] << 16) | (il[operand + 3] << 24);
            byte table = il[operand + 3];
            if (table != 0x06 && table != 0x0A && table != 0x2B)
            {
                continue;
            }

            MethodBase? target;
            try
            {
                target = type.Module.ResolveMethod(token, typeArguments, methodArguments);
            }
            catch (Exception ex) when (ex is ArgumentException || ex is BadImageFormatException
                || ex is TypeLoadException || ex is MissingMethodException)
            {
                continue;
            }

            if (target != null)
            {
                yield return (i, target);
            }
        }
    }

    /// <summary>Whether <c>ldc.i4.s 28</c>, which is <c>LocalApplicationData</c>, stands right before the call.</summary>
    private static bool PushesLocalApplicationData(byte[] il, int callOffset)
    {
        return callOffset >= 2
            && il[callOffset - 2] == 0x1F
            && il[callOffset - 1] == (byte)Environment.SpecialFolder.LocalApplicationData;
    }

    private static bool SameMethod(MethodBase candidate, MethodBase target)
    {
        return candidate.MetadataToken == target.MetadataToken && candidate.Module == target.Module;
    }

    private static Type OutermostType(Type type)
    {
        while (type.DeclaringType != null)
        {
            type = type.DeclaringType;
        }

        return type;
    }

    /// <summary>Reads a log with the sharing that an append of the product needs, so that it never blocks one.</summary>
    private static string[] ReadShared(string path)
    {
        using FileStream stream = new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using StreamReader reader = new(stream);
        return reader.ReadToEnd().Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
    }

    // Not AuditLog's own comparison, which would agree with its own mistakes.
    private static string Full(string path)
    {
        return Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar);
    }

    private static bool SamePath(string a, string b)
    {
        return string.Equals(Full(a), Full(b), StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsSameOrUnder(string path, string root)
    {
        string candidate = Full(path);
        string container = Full(root);
        return string.Equals(candidate, container, StringComparison.OrdinalIgnoreCase)
            || candidate.StartsWith(container + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
    }
}
