// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the second run's own count tripwire decided. It reaches the first run in a file, because an exit code cannot carry it:
/// that run can end with an error because the loss came back, because some other test failed, or because Outlook was not there
/// at all. Only the first of those may be reported as the tests removing mail.
/// </summary>
public enum TripwireReRunMarker
{
    /// <summary>
    /// The second run never came to its own verdict: it did not start, was ended, or its first count refused it. The zero
    /// value, because a run that wrote nothing has answered nothing.
    /// </summary>
    Absent = 0,

    /// <summary>It counted before and after, and found nothing wrong.</summary>
    Clean = 1,

    /// <summary>Its own tripwire failed it: the loss came back.</summary>
    TripwireFailed = 2,
}

/// <summary>
/// The command that runs the collections once more in another process, worked out without starting anything, so that T1 can
/// check it without Outlook.
/// </summary>
public sealed class TripwireReRunPlan
{
    internal TripwireReRunPlan(string fileName, IReadOnlyList<string> arguments, string markerPath)
    {
        FileName = fileName;
        Arguments = arguments;
        MarkerPath = markerPath;
    }

    /// <summary>The dotnet program that runs it. Never this process.</summary>
    public string FileName { get; }

    /// <summary>Its arguments, each one by itself.</summary>
    public IReadOnlyList<string> Arguments { get; }

    /// <summary>Where the second run writes its <see cref="TripwireReRunMarker"/>.</summary>
    public string MarkerPath { get; }

    /// <summary>The command on one line, for the run's output.</summary>
    public string Describe()
    {
        return FileName + " " + string.Join(" ", Arguments.Select(Quote));
    }

    private static string Quote(string argument)
    {
        return argument.Contains(' ', StringComparison.Ordinal) ? "\"" + argument + "\"" : argument;
    }
}

/// <summary>
/// The third step of <see cref="TripwireRetryLadder"/>: runs the collections that ran once more, in a process of its own.
/// <para>
/// No machine profile takes this step (<see cref="TripwireRetryPolicy.For(LiveMachineProfile)"/>). It selects every class of
/// every collection that ran, those that write in a mailbox among them and not only what the run's filter chose, and at best it
/// clears a loss to <see cref="TripwireRunOutcome.PassedWithASurvivedDelta"/>, which fails the run all the same.
/// </para>
/// <para>
/// <b>It has to be another process.</b> A second run inside the first one's end would meet fixtures that are being disposed,
/// take its first count in the middle of that, and write in a mailbox after everything that cleans up has run. Another process
/// is an ordinary live run with every guard of its own.
/// </para>
/// <para>
/// <b>Its own tripwire gives the answer</b>, in a file (<see cref="TripwireReRunMarker"/>). The two runs' counts are not compared.
/// </para>
/// <para>
/// <b>It starts no run of its own.</b> It is started with <see cref="MarkerVariable"/> set, and a process that sees that
/// variable takes <see cref="TripwireRetryPolicy.WithoutReRuns"/>.
/// </para>
/// <para>
/// <b>Whatever goes wrong here is <see cref="TripwireReRunOutcome.Inconclusive"/>, which fails the run:</b> no dotnet, no
/// project file, a process that does not start or does not end in time, a file that is not there.
/// </para>
/// </summary>
public static class TripwireReRunDriver
{
    /// <summary>
    /// Set for the second run alone. It says that this process is one, so it starts none of its own, and where it writes what
    /// its tripwire decided. One variable for both, because two could disagree.
    /// </summary>
    public const string MarkerVariable = "OUTLOOKAI_TRIPWIRE_RERUN_MARKER";

    /// <summary>
    /// How long the first run waits for the second. That one can be the whole live tier, which took 26.8 minutes when it was
    /// measured, and it counts every mailbox before and after as well (16.9 s each). So this is a little over twice that: too
    /// short would fail a run that works, and too long costs nothing when it ends early.
    /// <para>
    /// <b>When the time is up it is not ended.</b> A live run that is killed leaves test mail in a real mailbox, with nothing
    /// left to clean it up; one that is left alone cleans up after itself. The first run stops waiting, fails, and prints its
    /// process id and its log.
    /// </para>
    /// </summary>
    public const int ReRunBudgetMinutes = 60;

    /// <summary>The budget as a <see cref="TimeSpan"/>.</summary>
    public static TimeSpan ReRunBudget => TimeSpan.FromMinutes(ReRunBudgetMinutes);

    /// <summary>True when this process is a second run that another one started.</summary>
    public static bool IsReRunChild => MarkerPathForThisProcess() != null;

    /// <summary>Where this process writes its tripwire's verdict, or null when it is not a second run.</summary>
    public static string? MarkerPathForThisProcess()
    {
        string? path = Environment.GetEnvironmentVariable(MarkerVariable);
        return string.IsNullOrWhiteSpace(path) ? null : path;
    }

    /// <summary>
    /// Writes what this process's tripwire decided, for the run that started it; nothing in an ordinary run. It never throws:
    /// when the file cannot be written the other run reads <see cref="TripwireReRunMarker.Absent"/> and fails, which is the
    /// safe side already.
    /// </summary>
    public static void RecordOwnVerdict(bool tripwireFailed)
    {
        string? path = MarkerPathForThisProcess();
        if (path == null)
        {
            return;
        }

        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(
                path,
                (tripwireFailed ? TripwireReRunMarker.TripwireFailed : TripwireReRunMarker.Clean).ToString(),
                new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException)
        {
            Console.WriteLine(
                "[tripwire] could not write the re-run marker to '" + path + "' (" + ex.GetType().Name
                + "). The parent will read this as no answer, which fails.");
        }
    }

    /// <summary>
    /// Reads what the second run wrote. Anything but one of the two words is <see cref="TripwireReRunMarker.Absent"/>: a file
    /// that is half written is no answer, and no answer clears nothing.
    /// </summary>
    public static TripwireReRunMarker ReadMarker(string? text)
    {
        string trimmed = (text ?? string.Empty).Trim();
        if (string.Equals(trimmed, nameof(TripwireReRunMarker.TripwireFailed), StringComparison.Ordinal))
        {
            return TripwireReRunMarker.TripwireFailed;
        }

        return string.Equals(trimmed, nameof(TripwireReRunMarker.Clean), StringComparison.Ordinal)
            ? TripwireReRunMarker.Clean
            : TripwireReRunMarker.Absent;
    }

    /// <summary>The verdict, from the exit code and what the second run wrote.</summary>
    /// <param name="exitCode">Its exit code, or null when it never started or did not end in time.</param>
    /// <param name="marker">What its own tripwire wrote.</param>
    public static TripwireReRunOutcome Classify(int? exitCode, TripwireReRunMarker marker)
    {
        if (exitCode == null)
        {
            // It never started, or it still runs: no answer.
            return TripwireReRunOutcome.Inconclusive;
        }

        if (marker == TripwireReRunMarker.TripwireFailed)
        {
            // Its own count before and after differs: the loss came back. Only this may be reported as the tests removing mail.
            return TripwireReRunOutcome.Reproduced;
        }

        if (marker == TripwireReRunMarker.Absent)
        {
            // It ran and never came to its own verdict: refused at its start, crashed, or a collection threw before the count.
            return TripwireReRunOutcome.Inconclusive;
        }

        // Its count was clean. With exit code zero the whole run agrees. With another one, something else in it failed, so it
        // did not run as it had to, and that clears nothing.
        return exitCode == 0 ? TripwireReRunOutcome.NotReproduced : TripwireReRunOutcome.Inconclusive;
    }

    /// <summary>
    /// The environment variables the second run is started with. They keep it from starting a third: it knows itself by
    /// <see cref="MarkerVariable"/>. A wrong name there would take that guard away and leave the first run without an answer,
    /// so what goes in stands here, where T1 checks it, and the start only applies it.
    /// </summary>
    public static IReadOnlyDictionary<string, string> ChildEnvironment(TripwireReRunPlan plan)
    {
        ArgumentNullException.ThrowIfNull(plan);
        return new Dictionary<string, string>(StringComparer.Ordinal)
        {
            [MarkerVariable] = plan.MarkerPath,
        };
    }

    /// <summary>
    /// The test filter that selects exactly these test classes, or null when there are none. Classes and not collections,
    /// because that filter has no word for a collection; <see cref="ClassesIn"/> reads them off the <c>[Collection]</c>
    /// attributes.
    /// </summary>
    public static string? FilterFor(IReadOnlyList<string> testClassFullNames)
    {
        ArgumentNullException.ThrowIfNull(testClassFullNames);
        List<string> clauses = testClassFullNames
            .Where(name => !string.IsNullOrWhiteSpace(name))
            .Distinct(StringComparer.Ordinal)
            .OrderBy(name => name, StringComparer.Ordinal)
            .Select(name => "FullyQualifiedName~" + name + ".")
            .ToList();
        return clauses.Count == 0 ? null : string.Join("|", clauses);
    }

    /// <summary>
    /// Every test class in <paramref name="assembly"/> that belongs to one of <paramref name="collectionNames"/>, by its
    /// <c>[Collection]</c> attribute.
    /// </summary>
    public static IReadOnlyList<string> ClassesIn(Assembly assembly, IReadOnlyList<string> collectionNames)
    {
        ArgumentNullException.ThrowIfNull(assembly);
        ArgumentNullException.ThrowIfNull(collectionNames);
        HashSet<string> wanted = new(collectionNames.Where(n => n != null), StringComparer.Ordinal);
        return assembly.GetTypes()
            .Where(t => t.IsClass && !t.IsAbstract && t.FullName != null)
            .Where(t => wanted.Contains(CollectionOf(t) ?? string.Empty))
            .Select(t => t.FullName!)
            .OrderBy(name => name, StringComparer.Ordinal)
            .ToList();
    }

    /// <summary>Works out the command, or throws and says what is missing. T1 tests it without starting anything.</summary>
    /// <param name="dotnetHostPath">
    /// The dotnet program, normally from <c>DOTNET_HOST_PATH</c>, which the SDK sets for what it starts. Without one,
    /// <c>dotnet</c> from PATH.
    /// </param>
    /// <param name="projectPath">The test project to run.</param>
    /// <param name="filter">The test filter that selects the classes.</param>
    /// <param name="configuration">The build configuration of this run.</param>
    /// <param name="markerPath">Where the second run writes its verdict.</param>
    public static TripwireReRunPlan PlanFor(
        string? dotnetHostPath, string projectPath, string filter, string configuration, string markerPath)
    {
        if (string.IsNullOrWhiteSpace(projectPath))
        {
            throw new ArgumentException("The bounded re-run needs a test project to run.", nameof(projectPath));
        }

        if (string.IsNullOrWhiteSpace(filter))
        {
            throw new ArgumentException(
                "The bounded re-run needs a filter. Running the whole assembly again would schedule live "
                + "collections this run never executed, which is a different experiment from the one the "
                + "ladder asked for.",
                nameof(filter));
        }

        if (string.IsNullOrWhiteSpace(markerPath))
        {
            throw new ArgumentException(
                "The bounded re-run needs a marker path - without it the child has no way to say what its own "
                + "tripwire decided, and every outcome would read as Inconclusive.",
                nameof(markerPath));
        }

        // --no-build, because this run's own assembly has to run again: a build in the middle of the run's end is one more thing
        // that can fail, and it could test other code than the code under which the loss was seen.
        List<string> arguments = new()
        {
            "test",
            projectPath,
            "--no-build",
            "--filter",
            filter,
        };

        if (!string.IsNullOrWhiteSpace(configuration))
        {
            arguments.Add("-c");
            arguments.Add(configuration);
        }

        return new TripwireReRunPlan(
            string.IsNullOrWhiteSpace(dotnetHostPath) ? "dotnet" : dotnetHostPath!,
            arguments,
            markerPath);
    }

    /// <summary>
    /// Starts the second run, waits for it at most <see cref="ReRunBudget"/>, and says what came of it. The only method here
    /// that touches a process; T1 tests the ones it gets its decisions from.
    /// </summary>
    public static TripwireReRunOutcome Run(IReadOnlyList<string> implicatedCollections, int attempt)
    {
        ArgumentNullException.ThrowIfNull(implicatedCollections);
        string scratch = Path.Combine(
            Path.GetTempPath(),
            "outlookai-tripwire-rerun-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture)
                + "-" + attempt.ToString(CultureInfo.InvariantCulture));
        TripwireReRunPlan plan;
        try
        {
            plan = PlanFor(
                Environment.GetEnvironmentVariable("DOTNET_HOST_PATH"),
                LocateTestProject(),
                FilterFor(ClassesIn(typeof(TripwireReRunDriver).Assembly, implicatedCollections))
                    ?? throw new InvalidOperationException(
                        "no test class belongs to the implicated collection(s): "
                        + string.Join(", ", implicatedCollections)),
                BuildConfiguration(),
                Path.Combine(scratch, "verdict.txt"));
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            Console.WriteLine(
                "[tripwire] the bounded re-run could not be prepared (" + ex.GetType().Name + ": " + ex.Message
                + "). An experiment nobody could carry out exonerates nothing, so this fails the run.");
            return TripwireReRunOutcome.Inconclusive;
        }

        string logPath = Path.Combine(scratch, "rerun.log");
        Console.WriteLine(
            "[tripwire] bounded re-run " + attempt.ToString(CultureInfo.InvariantCulture)
            + ", in a process of its own so it cannot re-enter the fixtures disposing right now: " + plan.Describe());
        Console.WriteLine("[tripwire] re-run log: " + logPath + "; budget " + ReRunBudgetMinutes + " min.");

        int? exitCode = Launch(plan, logPath);
        TripwireReRunMarker marker = TripwireReRunMarker.Absent;
        try
        {
            if (File.Exists(plan.MarkerPath))
            {
                marker = ReadMarker(File.ReadAllText(plan.MarkerPath));
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Console.WriteLine("[tripwire] the re-run marker could not be read (" + ex.GetType().Name + ").");
        }

        Console.WriteLine(
            "[tripwire] re-run child exit=" + (exitCode?.ToString(CultureInfo.InvariantCulture) ?? "none")
            + ", its own tripwire=" + marker + ".");
        return Classify(exitCode, marker);
    }

    /// <summary>Starts it and waits. Returns its exit code, or null when it could not be started or did not end in time.</summary>
    private static int? Launch(TripwireReRunPlan plan, string logPath)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(logPath)!);
        ProcessStartInfo psi = new(plan.FileName)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,

            // No window: somebody may be at work on this machine, and a console that comes up takes the keyboard.
            CreateNoWindow = true,
        };
        foreach (string argument in plan.Arguments)
        {
            psi.ArgumentList.Add(argument);
        }

        foreach (KeyValuePair<string, string> entry in ChildEnvironment(plan))
        {
            psi.Environment[entry.Key] = entry.Value;
        }

        Process? child = null;
        try
        {
            using StreamWriter log = new(logPath, append: false, new UTF8Encoding(false));
            log.AutoFlush = true;
            child = Process.Start(psi);
            if (child == null)
            {
                Console.WriteLine("[tripwire] the re-run child did not start.");
                return null;
            }

            // Read while it runs, and not to the end here: a program that fills a redirected pipe waits for its reader, and
            // with this one waiting for its end neither would go on, and no time limit would help.
            object gate = new();
            child.OutputDataReceived += (_, e) => Append(log, gate, e.Data);
            child.ErrorDataReceived += (_, e) => Append(log, gate, e.Data);
            child.BeginOutputReadLine();
            child.BeginErrorReadLine();

            if (child.WaitForExit((int)ReRunBudget.TotalMilliseconds))
            {
                // After the call with a time limit: this one waits until all output is read, so the log is whole.
                child.WaitForExit();
                return child.ExitCode;
            }

            // Not ended; see ReRunBudgetMinutes. A live run that is killed leaves its test mail in a real mailbox.
            Console.WriteLine(
                "[tripwire] the re-run child (pid " + child.Id.ToString(CultureInfo.InvariantCulture)
                + ") is still running after " + ReRunBudgetMinutes
                + " min. It is not ended, because a live run that is ended halfway leaves its test mail in the "
                + "mailbox with nothing to remove it. Follow it at " + logPath
                + "; this attempt counts as no answer, which fails the run.");
            return null;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            Console.WriteLine(
                "[tripwire] the re-run child could not be run (" + ex.GetType().Name + ": " + ex.Message + ").");
            return null;
        }
        finally
        {
            child?.Dispose();
        }
    }

    private static void Append(StreamWriter log, object gate, string? line)
    {
        if (line == null)
        {
            return;
        }

        lock (gate)
        {
            log.WriteLine(line);
        }
    }

    /// <summary>
    /// The test project, found beside this assembly's source. There must be one: with two, nobody can say which one made this
    /// assembly, and a wrong guess runs other tests.
    /// </summary>
    private static string LocateTestProject()
    {
        string directory = RepoPaths.TestProjectDir();

        string[] projects = Directory.GetFiles(directory, "*.csproj");
        return projects.Length == 1
            ? projects[0]
            : throw new InvalidOperationException(
                "expected exactly one .csproj in '" + directory + "', found "
                + projects.Length.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// The configuration this assembly was built in, so that <c>--no-build</c> runs the same files and not the default ones.
    /// </summary>
    private static string BuildConfiguration()
    {
        return typeof(TripwireReRunDriver).Assembly
            .GetCustomAttribute<AssemblyConfigurationAttribute>()?.Configuration ?? string.Empty;
    }

    private static string? CollectionOf(Type type)
    {
        return type.GetCustomAttributesData()
            .Where(a => string.Equals(a.AttributeType.Name, "CollectionAttribute", StringComparison.Ordinal))
            .Where(a => a.ConstructorArguments.Count == 1)
            .Select(a => a.ConstructorArguments[0].Value as string)
            .FirstOrDefault(value => value != null);
    }
}
