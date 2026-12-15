using System.Text.Json;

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

    public static object Entry(string state, string? command = null) => new
    {
        state,
        command,
        args = Array.Empty<string>(),
        env = Array.Empty<string>(),
        resolvesTo = command,
    };

    /// <summary>A register or unregister document for Codex alone, as RegisterAI 0.3.0 writes one.</summary>
    public static string Change(string verb, string action, object before, object after, int exitCode = 0, string? error = null, string? said = null, bool clientFound = true, string[]? advice = null)
    {
        var result = new
        {
            client = "codex",
            scope = "user",
            project = (string?)null,
            clientPath = clientFound ? CodexPath : null,
            config = CodexConfig,
            before,
            action,
            after,
            ran = Array.Empty<object>(),
            said,
            advice = (advice ?? Array.Empty<string>()).Select(code => new { code, text = "Text for " + code + ".", command = (string?)null }).ToArray(),
            manual = verb == "register" ? "codex mcp add outlookai -- '" + Server + "'" : "codex mcp remove outlookai",
            error,
        };
        return Document(verb, exitCode, new object[] { result });
    }

    /// <summary>A status document for both apps.</summary>
    public static string Status(object claude, object codex, int exitCode = 0)
    {
        return Document("status", exitCode, new object[] { StatusResult("claude-code", ClaudePath, ClaudeConfig, claude), StatusResult("codex", CodexPath, CodexConfig, codex) });
    }

    private static object StatusResult(string client, string path, string config, object entry)
    {
        JsonElement e = JsonSerializer.SerializeToElement(entry);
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
            advice = Array.Empty<object>(),
            error = (string?)null,
        };
    }

    public static string Document(string verb, int exitCode, object[] results, string? error = null)
    {
        return JsonSerializer.Serialize(new
        {
            tool = "registerai",
            version = "0.3.0",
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
