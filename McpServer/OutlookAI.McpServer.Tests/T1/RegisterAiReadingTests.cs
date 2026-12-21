using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How OutlookAI reads RegisterAI and talks to it (Q246): the JSON reader the add-in and the server
/// share (<see cref="JsonTree"/>), the command line it builds on .NET Framework, where there is no
/// ArgumentList (<see cref="WindowsCommandLine"/>), and the schema-1 document reader
/// (<see cref="RegisterAiDocument"/>) - against RegisterAI's own golden document as its repository
/// publishes it, and against documents built the way RegisterAI writes them.
/// </summary>
public sealed class RegisterAiReadingTests
{
    // ===== JsonTree =====

    [Fact]
    public void JsonTree_ReadsEveryKindOfValue()
    {
        object? root = JsonTree.Parse("{\"s\":\"a\\\"b\\\\c\\/d\\n\\u00e9\",\"n\":-12.5e1,\"d\":2.5,\"i\":3,\"t\":true,\"f\":false,\"z\":null,\"a\":[1,\"x\",{}],\"o\":{\"k\":[]}}");

        Assert.Equal("a\"b\\c/d\n\u00e9", JsonTree.Text(root, "s"));
        Assert.Equal(-125.0, JsonTree.Member(root, "n"));
        Assert.Equal(3, JsonTree.Integer(root, "i"));
        Assert.True((bool)JsonTree.Member(root, "t")!);
        Assert.False((bool)JsonTree.Member(root, "f")!);
        Assert.Null(JsonTree.Member(root, "z"));
        Assert.Equal(3, JsonTree.Items(root, "a").Count);
        Assert.Empty(JsonTree.Items(JsonTree.Member(root, "o"), "k"));
        Assert.Empty(JsonTree.Items(root, "missing"));
        // -12.5e1 is -125, a whole number; 2.5 is not one.
        Assert.Equal(-125, JsonTree.Integer(root, "n"));
        Assert.Null(JsonTree.Integer(root, "d"));
        // A number, whole or not, for a timeout Codex may hold as a fraction of a second; anything else is none.
        Assert.Equal(2.5, JsonTree.Number(root, "d"));
        Assert.Equal(3.0, JsonTree.Number(root, "i"));
        Assert.Equal(-125.0, JsonTree.Number(root, "n"));
        Assert.Null(JsonTree.Number(root, "s"));
        Assert.Null(JsonTree.Number(root, "t"));
        Assert.Null(JsonTree.Number(root, "z"));
        Assert.Null(JsonTree.Number(root, "missing"));
    }

    [Fact]
    public void JsonTree_KeepsAPathWithASpaceAndANonAsciiLetter()
    {
        object? root = JsonTree.Parse("{\"command\":\"C:\\\\Users\\\\<user> b\\\\caf\u00e9\\\\x.exe\"}");

        Assert.Equal(@"C:\Users\<user> b\caf" + "\u00e9" + @"\x.exe", JsonTree.Text(root, "command"));
    }

    [Theory]
    [InlineData("")]
    [InlineData("{")]
    [InlineData("{\"a\":1,}")]
    [InlineData("{\"a\" 1}")]
    [InlineData("[1 2]")]
    [InlineData("{\"a\":tru}")]
    [InlineData("{\"a\":\"\\x\"}")]
    [InlineData("{\"a\":\"\\u12\"}")]
    [InlineData("{\"a\":\"line\nbreak\"}")]
    [InlineData("{\"a\":01}")]
    [InlineData("{\"a\":1.}")]
    [InlineData("{} {}")]
    [InlineData("Usage: registerai ...")]
    public void JsonTree_RefusesWhatIsNotOneWellFormedValue(string text)
    {
        Assert.Throws<FormatException>(() => JsonTree.Parse(text));
    }

    /// <summary>
    /// The second half of the one grammar (Q154): McpConfigEditor walks and validates Claude Code's file with
    /// these, where it carried a scanner of its own until 2026-12-15.
    /// </summary>
    [Fact]
    public void JsonTree_SkipsAValueWithoutBuildingIt_AndReadsAStringWhereItStands()
    {
        const string text = "{\"a\": [1, {\"b\": \"}\"}], \"c\": \"x\\\"y\"}";

        Assert.True(JsonTree.TrySkipValue(text, 0, out int end));
        Assert.Equal(text.Length, end);
        Assert.True(JsonTree.TrySkipValue(text, text.IndexOf('['), out int arrayEnd));
        Assert.Equal(',', text[arrayEnd]);
        int quote = text.IndexOf("\"x", StringComparison.Ordinal);
        Assert.True(JsonTree.TryReadString(text, quote, out string value, out int stringEnd));
        Assert.Equal("x\"y", value);
        Assert.Equal('}', text[stringEnd]);

        Assert.False(JsonTree.TrySkipValue("{\"a\":}", 0, out _));
        Assert.False(JsonTree.TrySkipValue("{\"a\":1}", 99, out _));
        Assert.False(JsonTree.TryReadString("{}", 0, out _, out _));
        Assert.False(JsonTree.TryReadString("\"no end", 0, out _, out _));
    }

    /// <summary>White space between tokens is what char.IsWhiteSpace says: the editor's rule since it was written, so no file it accepted reads as malformed now.</summary>
    [Fact]
    public void JsonTree_TakesWhiteSpaceAsTheEditorAlwaysHas()
    {
        Assert.Equal(1.0, JsonTree.Member(JsonTree.Parse("{ \"a\" :\u000b1 }"), "a"));
        Assert.True(McpConfigEditor.TryValidateJsonObject("{ \"a\": 1}", out _));
    }

    [Fact]
    public void JsonTree_BoundsTheNesting()
    {
        string deep = new string('[', JsonTree.MaxDepth + 1) + new string(']', JsonTree.MaxDepth + 1);
        string fits = new string('[', JsonTree.MaxDepth) + new string(']', JsonTree.MaxDepth);

        Assert.Throws<FormatException>(() => JsonTree.Parse(deep));
        Assert.NotNull(JsonTree.Parse(fits));
    }

    // ===== WindowsCommandLine =====

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CommandLineToArgvW(string commandLine, out int count);

    [DllImport("kernel32.dll")]
    private static extern IntPtr LocalFree(IntPtr memory);

    /// <summary>What Windows splits a command line into, the program's own name left out.</summary>
    private static string[] Split(string arguments)
    {
        IntPtr argv = CommandLineToArgvW("RegisterAI.exe " + arguments, out int count);
        Assert.NotEqual(IntPtr.Zero, argv);
        try
        {
            var result = new string[count - 1];
            for (int i = 1; i < count; i++)
                result[i - 1] = Marshal.PtrToStringUni(Marshal.ReadIntPtr(argv, i * IntPtr.Size))!;
            return result;
        }
        finally
        {
            LocalFree(argv);
        }
    }

    [Fact]
    public void TheCommandLineSplitsBackIntoExactlyTheArguments()
    {
        string[] arguments =
        {
            "register", "--owned-root", @"C:\Users\<user> name\AppData\Local\OutlookAI\Setup",
            @"C:\trailing backslash\", @"C:\two trailing\\", "a\"quote", "back\\\"slash-quote", "", "tab\there",
            @"\\server\share\x.exe", "plain", "--", @"C:\Users\<user>\AppData\Local\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe",
        };

        Assert.Equal(arguments, Split(WindowsCommandLine.Join(arguments)));
    }

    [Fact]
    public void APlainArgumentIsWrittenAsItIs_AndAnEmptyOneAsTwoQuotes()
    {
        Assert.Equal("register", WindowsCommandLine.Quote("register"));
        Assert.Equal(@"C:\a\b.exe", WindowsCommandLine.Quote(@"C:\a\b.exe"));
        Assert.Equal("\"\"", WindowsCommandLine.Quote(""));
        Assert.Equal("\"C:\\a b\\\\\"", WindowsCommandLine.Quote(@"C:\a b\"));
    }

    // ===== RegisterAiDocument =====

    /// <summary>RegisterAI 0.3.0's own golden register document (tests/Golden/register.json in its repository), word for word.</summary>
    private const string Golden = """
        {
          "tool": "registerai",
          "version": "<version>",
          "schema": 1,
          "verb": "register",
          "dryRun": false,
          "exitCode": 0,
          "error": null,
          "server": { "name": "demo", "command": "<scratch>\\apps\\Demo\\demo-mcp.exe", "args": [ "--stdio" ], "env": [ "DEMO_HOME" ] },
          "results": [
            {
              "client": "claude-code", "scope": "user", "project": null,
              "clientPath": "<scratch>\\clients\\claude.exe", "config": "<scratch>\\profile\\.claude\\.claude.json",
              "before": { "state": "absent", "command": null, "args": [], "env": [], "resolvesTo": null },
              "action": "added",
              "after": { "state": "ours", "command": "<scratch>\\apps\\Demo\\demo-mcp.exe", "args": [ "--stdio" ], "env": [ "DEMO_HOME" ], "resolvesTo": "<scratch>\\apps\\Demo\\demo-mcp.exe" },
              "ran": [ { "argv": [ "<scratch>\\clients\\claude.exe", "mcp", "add", "demo", "--scope", "user", "--env", "DEMO_HOME=<redacted>", "--", "<scratch>\\apps\\Demo\\demo-mcp.exe", "--stdio" ], "exitCode": 0, "timedOut": false } ],
              "said": "Added stdio MCP server demo with command: <scratch>\\apps\\Demo\\demo-mcp.exe --stdio to user config\nFile modified: <scratch>\\profile\\.claude\\.claude.json",
              "advice": [ { "code": "claude-restart-session", "text": "Claude Code reads its MCP configuration when a session starts. Sessions already open do not see this change until they are restarted.", "command": null } ],
              "manual": "claude mcp add demo --scope user --env 'DEMO_HOME=<value>' -- '<scratch>\\apps\\Demo\\demo-mcp.exe' --stdio",
              "error": null
            },
            {
              "client": "codex", "scope": "user", "project": null,
              "clientPath": "<scratch>\\clients\\codex.exe", "config": "<scratch>\\profile\\.codex\\config.toml",
              "before": { "state": "absent", "command": null, "args": [], "env": [], "resolvesTo": null },
              "action": "added",
              "after": { "state": "ours", "command": "<scratch>\\apps\\Demo\\demo-mcp.exe", "args": [ "--stdio" ], "env": [ "DEMO_HOME" ], "resolvesTo": "<scratch>\\apps\\Demo\\demo-mcp.exe" },
              "ran": [],
              "said": "Added global MCP server 'demo'.",
              "advice": [ { "code": "codex-new-thread", "text": "Codex does not pick up this change in a thread that is already open. Start a new thread to use it.", "command": null } ],
              "manual": "codex mcp add demo --env 'DEMO_HOME=<value>' -- '<scratch>\\apps\\Demo\\demo-mcp.exe' --stdio",
              "error": null
            }
          ],
          "path": null
        }
        """;

    [Fact]
    public void RegisterAisOwnGoldenDocumentIsRead_EveryFieldOutlookAIUses()
    {
        Assert.True(RegisterAiDocument.TryRead(new RegisterAiRun(0, Golden, "", false, null), out RegisterAiDocument? document, out string problem), problem);

        Assert.Equal("register", document!.Verb);
        Assert.Equal(0, document.ExitCode);
        RegisterAiResult codex = document.For("codex")!;
        Assert.Equal(@"<scratch>\clients\codex.exe", codex.ClientPath);
        Assert.Equal(@"<scratch>\profile\.codex\config.toml", codex.Config);
        Assert.Equal("absent", codex.Before.State);
        Assert.Null(codex.Before.Command);
        Assert.Equal("added", codex.Action);
        Assert.Equal("ours", codex.After.State);
        Assert.Equal(@"<scratch>\apps\Demo\demo-mcp.exe", codex.After.Command);
        Assert.Equal("Added global MCP server 'demo'.", codex.Said);
        Assert.Equal("codex-new-thread", Assert.Single(codex.Advice).Code);
        Assert.StartsWith("codex mcp add demo", codex.Manual, StringComparison.Ordinal);
        Assert.Null(codex.Error);
        Assert.Equal("claude-restart-session", Assert.Single(document.For("claude-code")!.Advice).Code);
    }

    [Fact]
    public void AStatusDocumentCarriesTheEntryAtTheResultsOwnLevel_BeforeAndAfterAlike()
    {
        string status = RegisterAiDocuments.Status(RegisterAiDocuments.Entry("absent"), RegisterAiDocuments.Entry("ours", RegisterAiDocuments.Server));

        Assert.True(RegisterAiDocument.TryRead(RegisterAiDocuments.Ran(status), out RegisterAiDocument? document, out string problem), problem);
        RegisterAiResult codex = document!.For("codex")!;
        Assert.Equal("ours", codex.Before.State);
        Assert.Same(codex.Before, codex.After);
        Assert.Null(codex.Action);
        Assert.Equal(RegisterAiDocuments.Server, codex.Before.Command);
        Assert.Equal("absent", document.For("claude-code")!.Before.State);
    }

    [Fact]
    public void ARunThatGaveNoDocumentIsAnAnswerSayingWhy_NeverAnException()
    {
        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(null, "", "", false, "'X' is not there"), out _, out string notThere));
        Assert.Equal("it could not be started: 'X' is not there", notThere);

        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(null, "{\"tool\":", "", true, null), out _, out string late));
        Assert.Contains("did not answer in time", late, StringComparison.Ordinal);
        Assert.Contains("left to finish on its own", late, StringComparison.Ordinal);

        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(1, "not json", "boom", false, null), out _, out string garbage));
        Assert.Contains("exited 1 and printed no document", garbage, StringComparison.Ordinal);
        Assert.Contains("not json | boom", garbage, StringComparison.Ordinal);
    }

    [Fact]
    public void ADocumentOfAnotherToolOrAnotherSchemaIsRefused()
    {
        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(0, "{\"tool\":\"other\",\"schema\":1,\"exitCode\":0,\"results\":[]}", "", false, null), out _, out string other));
        Assert.Contains("not a RegisterAI document", other, StringComparison.Ordinal);

        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(0, "{\"tool\":\"registerai\",\"schema\":2,\"exitCode\":0,\"results\":[]}", "", false, null), out _, out string schema));
        Assert.Equal("it writes schema 2, and this OutlookAI reads schema 1", schema);
    }

    [Fact]
    public void AUsageErrorIsNoAnswer_BecauseOutlookAIGaveRegisterAIACommandLineItDidNotUnderstand()
    {
        string usage = RegisterAiDocuments.Document("register", 2, Array.Empty<object>(), "--client: 'codx' is not a client.");

        Assert.False(RegisterAiDocument.TryRead(RegisterAiDocuments.Ran(usage), out _, out string problem));
        Assert.Equal("it did not understand the command line OutlookAI gave it: --client: 'codx' is not a client.", problem);
    }
}
