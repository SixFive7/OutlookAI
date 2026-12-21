using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;

using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// RegisterAI as the T1 suite plays it (Q246): a fake <see cref="IRegisterAi"/> that records every
/// command line and answers with a document of RegisterAI's schema 1, built here the way RegisterAI
/// writes it - its golden documents' shape, with this product's names and a placeholder profile. No
/// test starts RegisterAI or an app: the build VM has neither, and no test may touch a real app's
/// configuration. Every path is under the placeholder profile, <c>C:\Users\</c> and then the word user
/// in angle brackets, the one the personal-data guard asks for.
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

/// <summary>Which members beside an entry's command a RegisterAI writes on every entry it reports.</summary>
internal enum RegisterAiMembers
{
    /// <summary>RegisterAI 0.3.0, which OutlookAI carried before 0.4.0: neither.</summary>
    None,

    /// <summary>RegisterAI's build fae2a21, which names itself 0.3.1-alpha.0.2: <c>codex</c> alone.</summary>
    CodexOnly,

    /// <summary>RegisterAI 0.4.0, released 2026-12-21, and its candidates from 42367f5 on: <c>toolApproval</c> and <c>codex</c>.</summary>
    Both,
}

/// <summary>Codex's settings on an entry of ours, as RegisterAI's <c>codex</c> object gives them.</summary>
internal sealed record CodexKeysValue(double? StartupTimeout, double? ToolTimeout, string? Error)
{
    /// <summary>
    /// The object, with the entry's approval word beside the timeouts as RegisterAI 0.4.0 keeps it there too:
    /// Codex's own word, or null where the entry has no line or its settings could not be read.
    /// </summary>
    public Dictionary<string, object?> ToJson(string? toolApproval) => new()
    {
        ["toolApproval"] = Error != null || toolApproval == RegisterAiOptions.NoLine ? null : toolApproval,
        ["startupTimeout"] = StartupTimeout,
        ["toolTimeout"] = ToolTimeout,
        ["error"] = Error,
    };
}

/// <summary>RegisterAI's documents, built for a test.</summary>
internal static class RegisterAiDocuments
{
    public const string InstallDir = @"C:\Users\<user>\AppData\Local\OutlookAI\Setup";

    public const string Server = InstallDir + @"\McpServer\OutlookAI.McpServer.exe";

    public const string Tool = InstallDir + @"\RegisterAI\RegisterAI.exe";

    public const string CodexPath = @"C:\Users\<user>\.codex\plugins\.plugin-appserver\codex.exe";

    public const string CodexConfig = @"C:\Users\<user>\.codex\config.toml";

    public const string ClaudePath = @"C:\Users\<user>\.local\bin\claude.exe";

    public const string ClaudeConfig = @"C:\Users\<user>\.claude.json";

    /// <summary>The release that has the options, as its documents name it.</summary>
    public const string WithOptions = "0.4.0";

    public static RegisterAiRun Ran(string document, int? exitCode = null)
    {
        int code = exitCode ?? JsonDocument.Parse(document).RootElement.GetProperty("exitCode").GetInt32();
        return new RegisterAiRun(code, document, "", false, null);
    }

    /// <summary>
    /// An entry. <paramref name="toolApproval"/> is the member RegisterAI 0.4.0 gives every entry - approve,
    /// another word, none, or null - under the name <see cref="RegisterAiOptions.ToolApprovalMember"/>, its one
    /// place; <paramref name="codex"/> is Codex's settings on an entry of ours (<see cref="CodexKeys"/>).
    /// </summary>
    public static Dictionary<string, object?> Entry(string state, string? command = null, string? toolApproval = null, CodexKeysValue? codex = null) => new()
    {
        ["state"] = state,
        ["command"] = command,
        ["args"] = Array.Empty<string>(),
        ["env"] = Array.Empty<string>(),
        ["resolvesTo"] = command,
        [RegisterAiOptions.ToolApprovalMember] = toolApproval,
        ["codex"] = codex?.ToJson(toolApproval),
    };

    /// <summary>Codex's settings on an entry: its two timeouts, each null where the entry has none, or why they could not be read.</summary>
    public static CodexKeysValue CodexKeys(double? startupTimeout = null, double? toolTimeout = null, string? error = null) => new(startupTimeout, toolTimeout, error);

    /// <summary>A register or unregister document for one app.</summary>
    public static string Change(string verb, string action, object before, object after, int exitCode = 0, string? error = null, string? said = null, bool clientFound = true, string[]? advice = null, string client = "codex", string version = "0.3.0", RegisterAiMembers? members = null)
    {
        bool claude = client == "claude-code";
        var result = new
        {
            client,
            scope = "user",
            project = (string?)null,
            clientPath = clientFound ? (claude ? ClaudePath : CodexPath) : null,
            config = claude ? ClaudeConfig : CodexConfig,
            before,
            action,
            after,
            ran = Array.Empty<object>(),
            said,
            advice = (advice ?? Array.Empty<string>()).Select(code => new { code, text = "Text for " + code + ".", command = (string?)null }).ToArray(),
            manual = verb == "register"
                ? (claude ? "claude mcp add outlookai --scope user -- '" + Server + "'" : "codex mcp add outlookai -- '" + Server + "'")
                : (claude ? "claude mcp remove outlookai --scope user" : "codex mcp remove outlookai"),
            error,
        };
        return Document(verb, exitCode, new object[] { result }, version: version, members: members);
    }

    /// <summary>
    /// A status document for both apps. An app RegisterAI did not find has no client path; Claude Code's
    /// entry is still read from its file then, Codex's reads unknown.
    /// </summary>
    public static string Status(object claude, object codex, int exitCode = 0, bool claudeFound = true, bool codexFound = true, string version = "0.3.0", RegisterAiMembers? members = null)
    {
        return Document("status", exitCode, new object[]
        {
            StatusResult("claude-code", claudeFound ? ClaudePath : null, ClaudeConfig, claude),
            StatusResult("codex", codexFound ? CodexPath : null, CodexConfig, codex),
        }, version: version, members: members);
    }

    /// <summary>A status result: the entry's members at the result's own level, between its config and its advice.</summary>
    private static Dictionary<string, object?> StatusResult(string client, string? path, string config, object entry)
    {
        JsonElement e = JsonSerializer.SerializeToElement(entry);
        var result = new Dictionary<string, object?>
        {
            ["client"] = client,
            ["scope"] = "user",
            ["project"] = null,
            ["clientPath"] = e.GetProperty("state").GetString() == "unknown" ? null : path,
            ["config"] = config,
        };
        foreach (JsonProperty member in e.EnumerateObject())
            result[member.Name] = member.Value;
        result["advice"] = Array.Empty<object>();
        result["error"] = null;
        return result;
    }

    /// <summary>
    /// A whole document. RegisterAI 0.3.0 writes neither <c>toolApproval</c> nor <c>codex</c>; its build fae2a21
    /// writes <c>codex</c> alone; 0.4.0 writes both on every status result and on every <c>before</c> and
    /// <c>after</c>, null or not. Unless <paramref name="members"/> says otherwise, a "0.3.0" document has
    /// neither and any other both.
    /// </summary>
    public static string Document(string verb, int exitCode, object[] results, string? error = null, string version = "0.3.0", RegisterAiMembers? members = null)
    {
        string json = Serialize(verb, exitCode, results, error, version);
        RegisterAiMembers written = members ?? (version == "0.3.0" ? RegisterAiMembers.None : RegisterAiMembers.Both);
        if (written == RegisterAiMembers.Both)
            return json;

        JsonNode root = JsonNode.Parse(json)!;
        foreach (JsonNode? result in root["results"]!.AsArray())
        {
            if (result is not JsonObject r)
                continue;
            foreach (JsonObject? entry in new[] { r, r["before"] as JsonObject, r["after"] as JsonObject })
            {
                entry?.Remove(RegisterAiOptions.ToolApprovalMember);
                if (written == RegisterAiMembers.None)
                    entry?.Remove("codex");
            }
        }

        return root.ToJsonString(new JsonSerializerOptions { WriteIndented = true });
    }

    private static string Serialize(string verb, int exitCode, object[] results, string? error, string version)
    {
        return JsonSerializer.Serialize(new
        {
            tool = "registerai",
            version,
            schema = 1,
            verb,
            dryRun = false,
            exitCode,
            error,
            server = new { name = "outlookai", command = verb == "status" ? null : Server, args = Array.Empty<string>(), env = Array.Empty<string>() },
            results,
            path = (object?)null,
        }, new JsonSerializerOptions { WriteIndented = true });
    }
}

/// <summary>
/// RegisterAI played with state: each app's entry, and what a <c>register</c> or <c>unregister</c> does to it.
/// With <see cref="RegisterAiDocuments.WithOptions"/> the rules are RegisterAI 0.4.0's, the release OutlookAI
/// carries, as its candidate 42367f5 - whose sources the release's are - answered on the build VM on 2026-12-21;
/// with "0.3.0" they are the release before it, which has no option, refuses one as a command line it does not
/// understand, and writes neither member. The reconcile runs against it as against the real one, so a test sees what an app's entry
/// ends at, and what the next run makes of that.
/// <para>
/// 0.4.0, for Codex at user scope: <c>--tool-approval approve</c> writes <c>approve</c> over any word;
/// <c>unset</c> takes an <c>approve</c> away, leaves any other word, and writes no default in its run; left out,
/// <c>approve</c> is written where the entry has no line, on a new entry, a kept one and one written again. A
/// word the entry has stays across a rewrite, and so do its timeouts; a timeout passed is written as given, and
/// one left out stays. A kept entry whose settings cannot be read gets no default and no <c>unset</c>, and
/// says so with <c>codex-settings-not-set</c>; an explicit <c>approve</c> or timeout is still written there. A
/// setting that does not read back is that advice too, the entry's own action unchanged and the exit code 0.
/// Claude Code takes the option and changes nothing for it, its member null - unless
/// <see cref="SetsClaudeCode"/> plays the release after 0.4.0, which sets it there too.
/// </para>
/// </summary>
internal sealed class SimulatedRegisterAi : IRegisterAi
{
    /// <summary>One app's entry, as the app's configuration holds it.</summary>
    internal sealed class App
    {
        /// <summary>Whether RegisterAI finds the app's executable.</summary>
        public bool Found { get; set; } = true;

        /// <summary><c>absent</c>, <c>ours</c>, <c>ours-stale</c>, <c>foreign</c> or <c>unreadable</c>.</summary>
        public string State { get; set; } = "absent";

        public string? Command { get; set; }

        /// <summary>The approval line's word, or null where the entry has none.</summary>
        public string? Line { get; set; }

        public double? StartupTimeout { get; set; }

        public double? ToolTimeout { get; set; }

        /// <summary>Why the entry's settings cannot be read, or null.</summary>
        public string? SettingsError { get; set; }

        /// <summary>False where a setting that is written does not read back - a file the app cannot write, say.</summary>
        public bool SettingsTake { get; set; } = true;
    }

    private static readonly HashSet<string> Valued = new(StringComparer.Ordinal)
    {
        "--name", "--client", "--scope", "--project", "--owned-root", "--timeout",
    };

    /// <summary>RegisterAI 0.4.0's option for Codex's approval alone, which OutlookAI does not use.</summary>
    internal const string CodexToolApprovalOption = "--codex-tool-approval";

    private static readonly HashSet<string> ValuedWithOptions = new(StringComparer.Ordinal)
    {
        RegisterAiOptions.ToolApprovalOption, RegisterAiOptions.StartupTimeoutOption, RegisterAiOptions.ToolTimeoutOption, CodexToolApprovalOption,
    };

    public SimulatedRegisterAi(string version = RegisterAiDocuments.WithOptions)
    {
        Version = version;
    }

    /// <summary>The version it names itself by; any but "0.3.0" has the options.</summary>
    public string Version { get; set; }

    /// <summary>Whether it sets the approval in Claude Code too, as the release after 0.4.0 is meant to.</summary>
    public bool SetsClaudeCode { get; set; }

    public Dictionary<string, App> Apps { get; } = new(StringComparer.Ordinal)
    {
        [McpClients.ClaudeCode] = new App(),
        [McpClients.Codex] = new App(),
    };

    public App Codex => Apps[McpClients.Codex];

    public App Claude => Apps[McpClients.ClaudeCode];

    public string Executable => RegisterAiDocuments.Tool;

    public bool Exists => true;

    public List<IReadOnlyList<string>> Calls { get; } = new();

    /// <summary>The command lines that were not <c>status</c>.</summary>
    public List<IReadOnlyList<string>> Writes => Calls.Where(c => c[0] != "status").ToList();

    private bool HasOptions => Version != "0.3.0";

    /// <summary>An entry of ours naming the installed server, with these settings.</summary>
    public App Ours(string client, string? line = null, double? startupTimeout = null, double? toolTimeout = null)
    {
        App app = Apps[client];
        app.State = "ours";
        app.Command = RegisterAiDocuments.Server;
        app.Line = line;
        app.StartupTimeout = startupTimeout;
        app.ToolTimeout = toolTimeout;
        return app;
    }

    public RegisterAiRun Run(IReadOnlyList<string> arguments, TimeSpan wait)
    {
        Calls.Add(arguments.ToList());
        string verb = arguments[0];
        var options = new Dictionary<string, string>(StringComparer.Ordinal);
        string? command = null;
        for (int i = 1; i < arguments.Count; i++)
        {
            if (arguments[i] == "--")
            {
                command = i + 1 < arguments.Count ? arguments[i + 1] : null;
                break;
            }

            if (!(Valued.Contains(arguments[i]) || (HasOptions && verb == "register" && ValuedWithOptions.Contains(arguments[i]))) || i + 1 >= arguments.Count)
                return Usage("unknown option '" + arguments[i] + "'");
            options[arguments[i]] = arguments[++i];
        }

        if (options.TryGetValue(RegisterAiOptions.ToolApprovalOption, out string? word) && word != RegisterAiOptions.Approve && word != RegisterAiOptions.Unset)
            return Usage("--tool-approval takes approve or unset, not '" + word + "'");

        if (verb == "status")
            return RegisterAiDocuments.Ran(RegisterAiDocuments.Status(Snapshot(McpClients.ClaudeCode), Snapshot(McpClients.Codex), claudeFound: Claude.Found, codexFound: Codex.Found, version: Version));

        string client = options["--client"];
        App app = Apps[client];
        if (!app.Found)
            return Answer(verb, client, "client-not-found", Snapshot(client), 5, new List<string>());
        if (app.State == "foreign")
            return Answer(verb, client, "refused-foreign", Snapshot(client), 3, new List<string>());
        if (app.State == "unreadable")
            return Answer(verb, client, "refused-unreadable", Snapshot(client), 4, new List<string>());

        object before = Snapshot(client);
        var advice = new List<string>();
        string action;
        if (verb == "unregister")
        {
            action = app.State == "absent" ? "none" : "removed";
            Apps[client] = new App { Found = app.Found, SettingsTake = app.SettingsTake };
        }
        else
        {
            action = Register(client, app, command, options, advice);
        }

        if (action != "none")
            advice.Insert(0, client == McpClients.Codex ? "codex-new-thread" : "claude-restart-session");
        return Answer(verb, client, action, before, 0, advice);
    }

    private string Register(string client, App app, string? command, Dictionary<string, string> options, List<string> advice)
    {
        string action;
        if (app.State == "absent")
        {
            action = "added";
            app.Line = null;
            app.StartupTimeout = null;
            app.ToolTimeout = null;
            app.SettingsError = null;
        }
        else if (app.State == "ours-stale")
        {
            action = "replaced";
            // 0.3.0's rewrite drops the settings; 0.4.0 writes back what it could read.
            if (!HasOptions || app.SettingsError != null)
            {
                app.Line = null;
                app.StartupTimeout = null;
                app.ToolTimeout = null;
                app.SettingsError = null;
            }
        }
        else
        {
            action = "none";
        }

        app.State = "ours";
        app.Command = command;
        bool sets = HasOptions && (client == McpClients.Codex || SetsClaudeCode);
        if (!sets)
            return action;

        options.TryGetValue(RegisterAiOptions.ToolApprovalOption, out string? approval);
        // Codex's own option is exact and decides for Codex over the general one, as trial 3 of 42367f5 showed:
        // unset takes any word away, and a word is written as given. OutlookAI never passes it.
        string? exact = null;
        bool exactly = client == McpClients.Codex && options.TryGetValue(CodexToolApprovalOption, out exact);
        double? startup = Seconds(options, RegisterAiOptions.StartupTimeoutOption, client);
        double? tool = Seconds(options, RegisterAiOptions.ToolTimeoutOption, client);

        if (app.SettingsError != null)
        {
            // A kept entry whose settings cannot be read: no default and no unset, only what was asked for outright.
            if ((exactly ? exact : approval) != RegisterAiOptions.Approve)
                advice.Add(RegisterAiOptions.SettingsNotSetAdvice);
            return action;
        }

        string? line = exactly ? (exact == RegisterAiOptions.Unset ? null : exact)
            : approval == RegisterAiOptions.Approve ? RegisterAiOptions.Approve
            : approval == RegisterAiOptions.Unset ? (app.Line == RegisterAiOptions.Approve ? null : app.Line)
            : app.Line ?? RegisterAiOptions.Approve;
        double? startupNow = startup ?? app.StartupTimeout;
        double? toolNow = tool ?? app.ToolTimeout;
        if (line == app.Line && startupNow == app.StartupTimeout && toolNow == app.ToolTimeout)
            return action;

        if (!app.SettingsTake)
        {
            advice.Add(RegisterAiOptions.SettingsNotSetAdvice);
            return action;
        }

        app.Line = line;
        app.StartupTimeout = startupNow;
        app.ToolTimeout = toolNow;
        return action == "none" ? RegisterAiOptions.UpdatedAction : action;
    }

    private static double? Seconds(Dictionary<string, string> options, string option, string client)
    {
        if (client != McpClients.Codex || !options.TryGetValue(option, out string? text))
            return null;
        return double.Parse(text, CultureInfo.InvariantCulture);
    }

    /// <summary>The entry as RegisterAI reports it.</summary>
    private object Snapshot(string client)
    {
        App app = Apps[client];
        if (client == McpClients.Codex && !app.Found)
            return RegisterAiDocuments.Entry("unknown");
        switch (app.State)
        {
            case "ours":
            case "ours-stale":
                bool sets = client == McpClients.Codex || SetsClaudeCode;
                string? word = !sets || app.SettingsError != null ? null : app.Line ?? RegisterAiOptions.NoLine;
                CodexKeysValue? codex = client != McpClients.Codex ? null
                    : app.SettingsError != null ? RegisterAiDocuments.CodexKeys(error: app.SettingsError)
                    : RegisterAiDocuments.CodexKeys(app.StartupTimeout, app.ToolTimeout);
                return RegisterAiDocuments.Entry(app.State, app.Command, word, codex);
            case "foreign":
                return RegisterAiDocuments.Entry("foreign", @"C:\Tools\outlookai-wrapper.exe");
            default:
                return RegisterAiDocuments.Entry(app.State);
        }
    }

    private RegisterAiRun Answer(string verb, string client, string action, object before, int exitCode, List<string> advice)
    {
        return RegisterAiDocuments.Ran(RegisterAiDocuments.Change(verb, action, before, Snapshot(client), exitCode: exitCode, clientFound: Apps[client].Found,
            advice: advice.ToArray(), client: client, version: Version));
    }

    private RegisterAiRun Usage(string why)
    {
        return RegisterAiDocuments.Ran(RegisterAiDocuments.Document(Calls[^1][0], 2, Array.Empty<object>(), error: why, version: Version));
    }
}
