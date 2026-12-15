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

    public static RegisterAiRun Ran(string document, int? exitCode = null)
    {
        int code = exitCode ?? JsonDocument.Parse(document).RootElement.GetProperty("exitCode").GetInt32();
        return new RegisterAiRun(code, document, "", false, null);
    }

    /// <summary>An entry; with <paramref name="codex"/>, the planned 0.4.0 <c>codex</c> object on it.</summary>
    public static object Entry(string state, string? command = null, object? codex = null) => new
    {
        state,
        command,
        args = Array.Empty<string>(),
        env = Array.Empty<string>(),
        resolvesTo = command,
        codex,
    };

    /// <summary>The planned 0.4.0 <c>codex</c> object: an entry's approval line and timeouts.</summary>
    public static object CodexKeys(string? toolApproval, int? startupTimeout = null, int? toolTimeout = null, string? error = null) => new
    {
        toolApproval,
        startupTimeout,
        toolTimeout,
        error,
    };

    /// <summary>A register or unregister document for one app, as RegisterAI 0.3.0 writes one.</summary>
    public static string Change(string verb, string action, object before, object after, int exitCode = 0, string? error = null, string? said = null, bool clientFound = true, string[]? advice = null, string client = "codex", string version = "0.3.0")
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
        return Document(verb, exitCode, new object[] { result }, version: version);
    }

    /// <summary>
    /// A status document for both apps. An app RegisterAI did not find has no client path; Claude Code's
    /// entry is still read from its file then, Codex's reads unknown.
    /// </summary>
    public static string Status(object claude, object codex, int exitCode = 0, bool claudeFound = true, bool codexFound = true, string version = "0.3.0", bool? codexMembers = null)
    {
        return Document("status", exitCode, new object[]
        {
            StatusResult("claude-code", claudeFound ? ClaudePath : null, ClaudeConfig, claude),
            StatusResult("codex", codexFound ? CodexPath : null, CodexConfig, codex),
        }, version: version, codexMembers: codexMembers);
    }

    private static object StatusResult(string client, string? path, string config, object entry)
    {
        JsonElement e = JsonSerializer.SerializeToElement(entry);
        JsonElement codex;
        bool hasCodex = e.TryGetProperty("codex", out codex) && codex.ValueKind == JsonValueKind.Object;
        return new
        {
            client,
            scope = "user",
            project = (string?)null,
            clientPath = e.GetProperty("state").GetString() == "unknown" ? null : path,
            config,
            state = e.GetProperty("state").GetString(),
            command = e.GetProperty("command").GetString(),
            args = Array.Empty<string>(),
            env = Array.Empty<string>(),
            resolvesTo = e.GetProperty("resolvesTo").GetString(),
            codex = hasCodex ? (object?)codex : null,
            advice = Array.Empty<object>(),
            error = (string?)null,
        };
    }

    /// <summary>
    /// A whole document. RegisterAI 0.3.0 writes no <c>codex</c> member anywhere; the release planned as 0.4.0
    /// (its commit 4f9b5e7) writes one on every result and on every <c>before</c> and <c>after</c>, null or an
    /// object - so the members are taken out of a "0.3.0" document unless <paramref name="codexMembers"/> says otherwise.
    /// </summary>
    public static string Document(string verb, int exitCode, object[] results, string? error = null, string version = "0.3.0", bool? codexMembers = null)
    {
        string json = Serialize(verb, exitCode, results, error, version);
        if (codexMembers ?? version != "0.3.0")
            return json;

        JsonNode root = JsonNode.Parse(json)!;
        foreach (JsonNode? result in root["results"]!.AsArray())
        {
            if (result is not JsonObject r)
                continue;
            r.Remove("codex");
            (r["before"] as JsonObject)?.Remove("codex");
            (r["after"] as JsonObject)?.Remove("codex");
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
