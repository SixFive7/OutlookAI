using System.Globalization;
using System.Text.Json;

using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// RegisterAI answering whatever a test hands it, with every command line recorded. What a RegisterAI that
/// keeps its rules answers is <see cref="SimulatedRegisterAi"/>'s.
/// </summary>
internal sealed class FakeRegisterAi : IRegisterAi
{
    private readonly Func<IReadOnlyList<string>, RegisterAiRun> _answer;

    public FakeRegisterAi(Func<IReadOnlyList<string>, RegisterAiRun> answer)
    {
        _answer = answer;
    }

    public FakeRegisterAi(RegisterAiRun answer)
        : this(_ => answer)
    {
    }

    public string Executable { get; set; } = RegisterAiDocuments.Tool;

    public bool Exists { get; set; } = true;

    public List<IReadOnlyList<string>> Calls { get; } = new();

    public List<TimeSpan> Waits { get; } = new();

    public RegisterAiRun Run(IReadOnlyList<string> arguments, TimeSpan wait)
    {
        Calls.Add(arguments.ToList());
        Waits.Add(wait);
        return _answer(arguments);
    }
}

/// <summary>
/// RegisterAI's documents, built for a test in the form its contract for 1.0.0 gives them
/// (docs/reference/output.md in its repository). No test starts RegisterAI or an app: the build VM has neither,
/// and no test may touch a real app's configuration. Every path is under the placeholder profile,
/// <c>C:\Users\</c> and then the word user in angle brackets, the one the personal-data guard asks for.
/// </summary>
internal static class RegisterAiDocuments
{
    public const string InstallDir = @"C:\Users\<user>\AppData\Local\OutlookAI\Setup";

    public const string Server = InstallDir + @"\McpServer\OutlookAI.McpServer.exe";

    public const string Tool = InstallDir + @"\RegisterAI\RegisterAI.exe";

    public static RegisterAiRun Ran(string document)
    {
        return new RegisterAiRun(JsonDocument.Parse(document).RootElement.GetProperty("exitCode").GetInt32(), document, "", false, null);
    }

    /// <summary>A whole document. The two keys at the end are of no contract: what is not known is read past.</summary>
    public static string Document(string verb, int exitCode, IEnumerable<object> results, string? error = null, string version = "1.0.0")
    {
        return JsonSerializer.Serialize(new Dictionary<string, object?>
        {
            ["tool"] = "registerai",
            ["version"] = version,
            ["schema"] = 1,
            ["verb"] = verb,
            ["dryRun"] = false,
            ["exitCode"] = exitCode,
            ["error"] = error,
            ["server"] = error != null ? null : new { name = "outlookai", command = (string?)null, args = Array.Empty<string>(), env = Array.Empty<string>() },
            ["results"] = results,
            ["aKeyALaterVersionAdds"] = new { of = "any kind" },
        }, new JsonSerializerOptions { WriteIndented = true });
    }

    /// <summary>The document of <paramref name="text"/>, read as the product reads it.</summary>
    public static RegisterAiDocument Read(string text)
    {
        return RegisterAiDocument.TryRead(Ran(text), out RegisterAiDocument? document, out string problem) ? document! : throw new InvalidOperationException(problem);
    }
}

/// <summary>
/// RegisterAI played with state, by the rules of its contract for 1.0.0 (docs/reference/commands.md, output.md
/// and rules.md, and a page per app, as its preview of 2026-12-26 has them): each app's entry, and what a call does
/// to it. A pass runs against it as against the real one, so a test sees what an app's entry ends at and what the
/// next pass makes of that. A command line it does not know is refused with exit code 2 and nothing is run, as the
/// real one does, so an option RegisterAI dropped fails every test it is passed in.
/// </summary>
internal sealed class SimulatedRegisterAi : IRegisterAi
{
    /// <summary>One app, and OutlookAI's entry in it.</summary>
    internal sealed class App
    {
        public App(string id, string name)
        {
            Id = id;
            Name = name;
        }

        public string Id { get; }

        public string Name { get; }

        /// <summary>Whether its program is on this PC.</summary>
        public bool Found { get; set; } = true;

        /// <summary>Whether the entry is read from a file, so that an app that is not there reads absent and not unknown.</summary>
        public bool ReadsAFile { get; init; } = true;

        /// <summary>Whether it has time limits.</summary>
        public bool HasLimits { get; init; }

        /// <summary>Whether it can ask before a tool. One that cannot reads approve, whatever is asked.</summary>
        public bool CanAsk { get; init; } = true;

        /// <summary>Whether there is a command that writes the entry by hand.</summary>
        public bool HasCommand { get; init; } = true;

        /// <summary>The command the entry names, or null while there is none.</summary>
        public string? Command { get; set; }

        /// <summary>The approval the entry has, or null.</summary>
        public string? Line { get; set; }

        public double? StartupTimeout { get; set; }

        public double? ToolTimeout { get; set; }

        /// <summary>Why the configuration cannot be read, or null.</summary>
        public string? Unreadable { get; set; }

        /// <summary>Why a write of the entry fails, or null.</summary>
        public string? WriteFails { get; set; }

        /// <summary>Why an approval or a limit that is written does not take, or null.</summary>
        public string? SettingsFail { get; set; }

        /// <summary>An advice every answer about the app carries, or null.</summary>
        public string? Standing { get; set; }
    }

    private const string RestartAdvice = "Sessions already open do not see this change until they are restarted.";

    private static readonly string[] Everywhere = { "--name", "--owned-root", "--timeout", "--harness", "--harness-exe" };

    private static readonly string[] OfRegister = { "--env", "--tool-approval", "--startup-timeout", "--tool-timeout" };

    private static readonly string[] Flags = { "--replace", "--take-over", "--dry-run" };

    /// <summary>The apps RegisterAI 1.0.0 knows, in its order. A test adds one to play a later version.</summary>
    public List<App> Apps { get; } = new()
    {
        new App(McpClients.ClaudeCode, "Claude Code"),
        new App(McpClients.Codex, "Codex") { HasLimits = true, ReadsAFile = false },
        new App("deepseek-harness", "DeepSeek Harness") { HasLimits = true, CanAsk = false, HasCommand = false },
    };

    public App Claude => Apps[0];

    public App Codex => Apps[1];

    public App DeepSeek => Apps[2];

    /// <summary>Files an entry names that are not there.</summary>
    public HashSet<string> Gone { get; } = new(StringComparer.OrdinalIgnoreCase);

    public string Executable => RegisterAiDocuments.Tool;

    public bool Exists => true;

    public List<IReadOnlyList<string>> Calls { get; } = new();

    /// <summary>The exit code of every call.</summary>
    public List<int> ExitCodes { get; } = new();

    /// <summary>How many entries, approvals and limits were written.</summary>
    public int Written { get; private set; }

    public RegisterAiRun Run(IReadOnlyList<string> arguments, TimeSpan wait)
    {
        Calls.Add(arguments.ToList());
        string document = Answer(arguments);
        RegisterAiRun run = RegisterAiDocuments.Ran(document);
        ExitCodes.Add(run.ExitCode!.Value);
        return run;
    }

    private string Answer(IReadOnlyList<string> arguments)
    {
        string verb = arguments[0];
        if (verb != "status" && verb != "register" && verb != "unregister")
            return Usage(null, "'" + verb + "' is not a command.");

        var options = new List<(string Name, string Value)>();
        string? command = null;
        for (int i = 1; i < arguments.Count; i++)
        {
            if (arguments[i] == "--")
            {
                command = arguments[i + 1];
                break;
            }

            if (Flags.Contains(arguments[i]))
                continue;
            if (!Everywhere.Contains(arguments[i]) && !(verb == "register" && OfRegister.Contains(arguments[i])))
                return Usage(verb, "'" + arguments[i] + "' is not an option of " + verb + ".");
            if (i + 1 == arguments.Count)
                return Usage(verb, arguments[i] + " needs a value.");
            options.Add((arguments[i], arguments[++i]));
        }

        string? One(string name) => options.Where(o => o.Name == name).Select(o => o.Value).SingleOrDefault();

        if (One("--name") != "outlookai" || (verb == "register" && command == null))
            return Usage(verb, "--name or the command is missing.");
        string? approval = One("--tool-approval");
        if (approval != null && approval != "approve" && approval != "unset")
            return Usage(verb, "--tool-approval: '" + approval + "' is not a word every harness has.");

        List<string> named = options.Where(o => o.Name == "--harness" && o.Value != "all").Select(o => o.Value).ToList();
        if (named.FirstOrDefault(id => Apps.All(a => a.Id != id)) is { } unknown)
            return Usage(verb, "--harness: '" + unknown + "' is not a harness.");
        List<App> apps = Apps.Where(a => named.Count == 0 || named.Contains(a.Id)).ToList();
        if (named.Count > 0 && (One("--startup-timeout") ?? One("--tool-timeout")) != null && apps.Any(a => !a.HasLimits))
            return Usage(verb, "A time limit is not for a harness without one.");

        string root = One("--owned-root") ?? "\0";
        var results = new List<object>();
        var codes = new List<int>();
        foreach (App app in apps)
        {
            Dictionary<string, object?> result = new() { ["harness"] = app.Id, ["harnessName"] = app.Name, ["harnessPath"] = app.Found ? @"C:\Users\<user>\apps\" + app.Id + ".exe" : null, ["config"] = @"C:\Users\<user>\." + app.Id };
            codes.Add(verb == "status" ? Status(app, root, command, result) : Change(verb, app, root, command, approval, One, named.Count > 0, result));
            results.Add(result);
        }

        // 5 where every app is missing, or where any is that was named; never for a status or unregister about all.
        bool five = named.Count > 0 ? codes.Contains(5) : verb == "register" && codes.All(c => c == 5);
        int code = new[] { 1, 4, 3 }.FirstOrDefault(codes.Contains);
        return RegisterAiDocuments.Document(verb, code != 0 ? code : five ? 5 : codes.Contains(6) ? 6 : 0, results);
    }

    private int Status(App app, string root, string? command, Dictionary<string, object?> result)
    {
        foreach (KeyValuePair<string, object?> member in Entry(app, root, command))
            result[member.Key] = member.Value;
        string state = (string)result["state"]!;
        result["advice"] = Advice(app.Standing == null ? null : ("entry-disabled", app.Standing));
        result["error"] = state == "unreadable" ? app.Unreadable : state == "unknown" ? NotFound(app) : null;
        return state == "unreadable" ? 4 : 0;
    }

    private int Change(string verb, App app, string root, string? command, string? approval, Func<string, string?> one, bool named, Dictionary<string, object?> result)
    {
        Dictionary<string, object?> before = Entry(app, root, command);
        string state = (string)before["state"]!;
        result["before"] = before;
        result["after"] = before;
        result["ran"] = Array.Empty<object>();
        result["said"] = null;
        result["advice"] = Advice();
        result["manual"] = app.HasCommand ? app.Id + " mcp " + (verb == "register" ? "add" : "remove") + " outlookai" : null;
        result["error"] = null;

        (string action, int code, string? error) = Decide(verb, app, state, command);
        result["action"] = action;
        result["error"] = error;
        if (code != 0)
            return code;

        var advice = new List<(string, string)>();
        if (action != "none")
        {
            if (app.WriteFails != null)
            {
                result["action"] = "failed";
                result["error"] = app.WriteFails;
                return 1;
            }

            Written++;
            advice.Add(("restart-session", RestartAdvice));
        }

        if (action == "removed")
        {
            app.Command = null;
            app.Line = null;
            app.StartupTimeout = null;
            app.ToolTimeout = null;
        }
        else if (action is "added" or "replaced")
        {
            app.Command = command;
        }

        if (app.Standing != null && app.Command != null)
            advice.Add(("entry-disabled", app.Standing));
        if (verb == "register")
            code = Settle(app, approval, one, named, advice, result);
        result["after"] = Entry(app, root, command);
        result["advice"] = Advice(advice.Select(a => ((string, string)?)a).ToArray());
        return code;
    }

    private (string Action, int Code, string? Error) Decide(string verb, App app, string state, string? command)
    {
        switch (state)
        {
            case "foreign":
                return ("refused-foreign", 3, "The entry names '" + app.Command + "', which is not under an owned root and is not the command given. Nothing was changed.");
            case "unreadable":
                return ("refused-unreadable", 4, app.Unreadable + " Nothing was changed.");
            case "unknown":
                return ("harness-not-found", 5, NotFound(app));
            case "absent" when verb == "unregister":
                return ("none", 0, null);
        }

        string action = verb == "unregister" ? "removed" : state == "absent" ? "added" : state == "ours-stale" && app.Command != command ? "replaced" : "none";
        return action != "none" && !app.Found ? ("harness-not-found", 5, NotFound(app)) : (action, 0, null);
    }

    /// <summary>The approval and the limits of an entry that is there, written where they differ from what is asked.</summary>
    private int Settle(App app, string? approval, Func<string, string?> one, bool named, List<(string, string)> advice, Dictionary<string, object?> result)
    {
        if (!app.CanAsk && approval == "unset")
            advice.Add(("settings-not-set", app.Name + " runs the tools of a server without asking, and has no setting for it."));

        string? line = !app.CanAsk ? app.Line : approval switch
        {
            "approve" => "approve",
            "unset" => app.Line == "approve" ? null : app.Line,
            _ => app.Line ?? "approve",
        };
        double? startup = Limit(one("--startup-timeout"), app.StartupTimeout), tool = Limit(one("--tool-timeout"), app.ToolTimeout);
        if (!app.HasLimits)
        {
            if (startup != app.StartupTimeout || tool != app.ToolTimeout)
                advice.Add(("settings-not-set", app.Name + " has no time limits."));
            startup = tool = null;
        }

        if (line == app.Line && startup == app.StartupTimeout && tool == app.ToolTimeout)
            return 0;
        if (app.SettingsFail != null)
        {
            advice.Add(("settings-not-set", app.SettingsFail));
            result["error"] = app.SettingsFail;
            return 6;
        }

        Written++;
        app.Line = line;
        app.StartupTimeout = startup;
        app.ToolTimeout = tool;
        if ((string?)result["action"] == "none")
        {
            result["action"] = "updated";
            advice.Insert(0, ("restart-session", RestartAdvice));
        }

        return 0;
    }

    private static double? Limit(string? asked, double? now)
    {
        return asked == null ? now : asked == "unset" ? null : double.Parse(asked, CultureInfo.InvariantCulture);
    }

    private static string NotFound(App app) => app.Id + ".exe was not found on the PATH, so its entry was not looked at. Install it, or name it with --harness-exe " + app.Id + "=<path>.";

    private static object[] Advice(params (string Code, string Text)?[] items)
    {
        return items.Where(i => i != null).Select(i => (object)new { code = i!.Value.Code, text = i.Value.Text }).ToArray();
    }

    /// <summary>The entry as RegisterAI reports it, judged by the owned root and the command given.</summary>
    private Dictionary<string, object?> Entry(App app, string root, string? command)
    {
        bool own = app.Command != null && (app.Command.StartsWith(root + "\\", StringComparison.OrdinalIgnoreCase) || app.Command == command);
        string state = app.Unreadable != null ? "unreadable"
            : !app.Found && !app.ReadsAFile ? "unknown"
            : app.Command == null ? "absent"
            : !own ? "foreign"
            : Gone.Contains(app.Command) || (command != null && app.Command != command) ? "ours-stale"
            : "ours";
        bool there = state is "ours" or "ours-stale" or "foreign";
        return new Dictionary<string, object?>
        {
            ["state"] = state,
            ["command"] = there ? app.Command : null,
            ["args"] = Array.Empty<string>(),
            ["env"] = Array.Empty<string>(),
            ["resolvesTo"] = there ? app.Command : null,
            ["enabled"] = null,
            ["toolApproval"] = !own || !there ? null : app.CanAsk ? app.Line ?? "none" : "approve",
            ["settings"] = own && there && app.HasLimits ? new { startupTimeout = app.StartupTimeout, toolTimeout = app.ToolTimeout, error = (string?)null } : null,
        };
    }

    private static string Usage(string? verb, string why) => RegisterAiDocuments.Document(verb ?? "", 2, Array.Empty<object>(), why);
}
