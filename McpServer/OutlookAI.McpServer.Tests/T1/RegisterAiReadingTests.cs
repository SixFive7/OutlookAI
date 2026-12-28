using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How OutlookAI reads RegisterAI and talks to it (Q246): the JSON reader the add-in and the server
/// share (<see cref="JsonTree"/>), the command line it builds on .NET Framework, where there is no
/// ArgumentList (<see cref="WindowsCommandLine"/>), and the schema-1 document reader
/// (<see cref="RegisterAiDocument"/>) - against a document RegisterAI's own tests hold 1.0.1 to, and
/// against documents built the way RegisterAI writes them.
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
    [InlineData("{\"n\":1e999}")]
    [InlineData("-1e999")]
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

    /// <summary>
    /// The register document RegisterAI's tests hold 1.0.1 to (tests/RegisterAI.Tests/Golden/register.json), its Claude
    /// Code result, with a version and paths of a profile where that file has marks for them.
    /// </summary>
    private const string Published = """
        {
          "tool": "registerai",
          "version": "1.0.1",
          "schema": 1,
          "verb": "register",
          "dryRun": false,
          "exitCode": 0,
          "error": null,
          "server": {
            "name": "demo",
            "command": "C:\\Apps\\Demo\\demo-mcp.exe",
            "args": ["--stdio"],
            "env": ["DEMO_HOME"]
          },
          "results": [
            {
              "harness": "claude-code",
              "harnessName": "Claude Code",
              "harnessPath": "C:\\Users\\<user>\\.local\\bin\\claude.exe",
              "config": "C:\\Users\\<user>\\.claude.json",
              "before": {
                "state": "absent",
                "command": null,
                "args": [],
                "env": [],
                "resolvesTo": null,
                "enabled": null,
                "toolApproval": null,
                "settings": null
              },
              "action": "added",
              "after": {
                "state": "ours",
                "command": "C:\\Apps\\Demo\\demo-mcp.exe",
                "args": ["--stdio"],
                "env": ["DEMO_HOME"],
                "resolvesTo": "C:\\Apps\\Demo\\demo-mcp.exe",
                "enabled": null,
                "toolApproval": "approve",
                "settings": null
              },
              "ran": [
                {
                  "argv": [
                    "C:\\Users\\<user>\\.local\\bin\\claude.exe",
                    "mcp", "add", "demo", "--scope", "user",
                    "--env", "DEMO_HOME=<redacted>",
                    "--", "C:\\Apps\\Demo\\demo-mcp.exe", "--stdio"
                  ],
                  "exitCode": 0,
                  "timedOut": false
                }
              ],
              "said": "Added stdio MCP server demo with command: C:\\Apps\\Demo\\demo-mcp.exe --stdio to user config\nFile modified: C:\\Users\\<user>\\.claude.json",
              "advice": [
                {
                  "code": "restart-session",
                  "text": "Start a new Claude Code session to use the change."
                }
              ],
              "manual": "claude mcp add demo --scope user --env 'DEMO_HOME=<value>' '--' 'C:\\Apps\\Demo\\demo-mcp.exe' --stdio",
              "error": null
            }
          ]
        }
        """;

    [Fact]
    public void TheDocumentRegisterAisContractShowsIsRead_EveryFieldOutlookAIUses()
    {
        Assert.True(RegisterAiDocument.TryRead(new RegisterAiRun(0, Published, "", false, null), out RegisterAiDocument? document, out RegisterAiProblem? problem), problem?.Log);

        Assert.Null(problem);
        Assert.Equal(0, document!.ExitCode);
        Assert.Equal("1.0.1", document.Version);
        Assert.Equal(Published, document.Text);
        RegisterAiResult claude = document.For("claude-code")!;
        Assert.Equal("Claude Code", claude.Name);
        Assert.Equal(@"C:\Users\<user>\.local\bin\claude.exe", claude.Path);
        Assert.Equal(@"C:\Users\<user>\.claude.json", claude.Config);
        Assert.Equal("absent", claude.Before.State);
        Assert.Null(claude.Before.Command);
        Assert.Equal("added", claude.Action);
        Assert.Equal(("ours", "approve"), (claude.After.State, claude.After.ToolApproval));
        Assert.Null(claude.After.Settings);
        Assert.True(claude.After.HasMore);
        Assert.False(claude.Before.HasMore);
        Assert.Equal(@"C:\Apps\Demo\demo-mcp.exe", claude.After.Command);
        Assert.StartsWith("Added stdio MCP server demo", claude.Said, StringComparison.Ordinal);
        Assert.Equal("restart-session", Assert.Single(claude.Advice).Code);
        Assert.StartsWith("claude mcp add demo", claude.Manual, StringComparison.Ordinal);
        Assert.Null(claude.Error);
    }

    [Fact]
    public void AStatusDocumentCarriesTheEntryAtTheResultsOwnLevel_BeforeAndAfterAlike()
    {
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = RegisterAiDocuments.Server;
        tool.Codex.StartupTimeout = 60.5;

        RegisterAiDocument document = McpClientRegistrar.ReadStatus(RegisterAiDocuments.InstallDir, tool).Document!;

        RegisterAiResult codex = document.For("codex")!;
        Assert.Equal("ours", codex.Before.State);
        Assert.Same(codex.Before, codex.After);
        Assert.Null(codex.Action);
        Assert.Equal(RegisterAiDocuments.Server, codex.Before.Command);
        // An app takes a fraction of a second too, and a hand-written one is read as it is.
        Assert.Equal((60.5, null), (codex.Before.Settings!.StartupTimeout!.Value, codex.Before.Settings.ToolTimeout));
        Assert.Equal("absent", document.For("claude-code")!.Before.State);
    }

    /// <summary>What a later RegisterAI adds is taken as it stands, and an app without a name is called by its id.</summary>
    [Fact]
    public void AWordNobodyHereKnowsIsRead_AndAnAppWithoutANameHasItsId()
    {
        RegisterAiDocument document = RegisterAiDocuments.Read(RegisterAiDocuments.Document("register", 9, new object[]
        {
            new { harness = "lumen-9", action = "postponed", after = new { state = "half-there", mood = "good" }, advice = new object[] { new { code = "new-code", text = "Wait." }, "not even an object" } },
        }));

        RegisterAiResult result = Assert.Single(document.Results);
        Assert.Equal(("lumen-9", "postponed", "half-there"), (result.Name, result.Action, result.After.State));
        Assert.Equal(new[] { "Wait.", "" }, result.Advice.Select(a => a.Text));
    }

    [Fact]
    public void ARunThatGaveNoDocumentIsAnAnswerSayingWhy_NeverAnException()
    {
        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(null, "", "", false, "'X' is not there"), out _, out RegisterAiProblem? notThere));
        Assert.Equal("it could not be started: 'X' is not there", notThere!.Text);

        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(null, "{\"tool\":", "", true, null), out _, out RegisterAiProblem? late));
        Assert.Contains("did not answer in time", late!.Text, StringComparison.Ordinal);
        Assert.Contains("left to finish on its own", late.Text, StringComparison.Ordinal);

        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(1, "not json", "boom", false, null), out _, out RegisterAiProblem? garbage));
        Assert.Contains("exited 1, and it printed no document", garbage!.Text, StringComparison.Ordinal);
        Assert.Contains("not json | boom", garbage.Text, StringComparison.Ordinal);
        Assert.All(new[] { notThere, late, garbage }, problem => Assert.Equal(problem.Text, problem.Log));
    }

    [Fact]
    public void ADocumentOfAnotherToolOrAnotherSchemaIsRefused()
    {
        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(0, "{\"tool\":\"other\",\"schema\":1,\"exitCode\":0,\"results\":[]}", "", false, null), out _, out RegisterAiProblem? other));
        Assert.Contains("not a RegisterAI document", other!.Text, StringComparison.Ordinal);

        Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(0, "{\"tool\":\"registerai\",\"schema\":2,\"exitCode\":0,\"results\":[]}", "", false, null), out _, out RegisterAiProblem? schema));
        Assert.Equal("it exited 0, and it writes schema 2, and this OutlookAI reads schema 1", schema!.Text);
    }

    [Fact]
    public void ARunThatStoppedOrWasNotUnderstoodIsNoAnswer()
    {
        static RegisterAiProblem Read(string text) => RegisterAiDocument.TryRead(RegisterAiDocuments.Ran(text), out _, out RegisterAiProblem? problem) ? new RegisterAiProblem("") : problem!;
        static string Problem(string text) => Read(text).Text;

        // Its words are options, so they are for the log; a person reads what to do.
        RegisterAiProblem usage = Read(RegisterAiDocuments.Document("register", 2, Array.Empty<object>(), "--client is not an option of register."));
        Assert.Equal("it exited 2, and it did not understand the command line OutlookAI gave it: --client is not an option of register.", usage.Log);
        Assert.StartsWith("it did not understand what this OutlookAI asked, so the two do not belong together. ", usage.Text, StringComparison.Ordinal);
        Assert.Equal("it exited 1, and it stopped: Windows gave no profile folder.",
            Problem(RegisterAiDocuments.Document("register", 1, Array.Empty<object>(), "Windows gave no profile folder.")));
        Assert.Contains("about no app at all", Problem(RegisterAiDocuments.Document("status", 0, Array.Empty<object>())), StringComparison.Ordinal);
        Assert.Contains("it is version 0.4.0, and this OutlookAI needs 1.0.0 or later",
            Problem(RegisterAiDocuments.Document("status", 0, new object[] { new { client = "codex", state = "ours" } }, version: "0.4.0")), StringComparison.Ordinal);
    }

    [Fact]
    public void WhatDescribePrintsGivesTheIdsOfTheAppsThisRegisterAiKnows()
    {
        Assert.True(RegisterAiDocument.TryReadHarnesses(RegisterAiDocuments.Described(new[] { ("claude-code", "Claude Code"), ("lumen-9", "Lumen Nine") }), out IReadOnlyList<string>? known, out _));
        Assert.Equal(new[] { "claude-code", "lumen-9" }, known);

        static string Problem(RegisterAiRun run) => RegisterAiDocument.TryReadHarnesses(run, out _, out RegisterAiProblem? problem) ? "" : problem!.Log;
        RegisterAiRun older = RegisterAiDocuments.Described(Array.Empty<(string, string)>());
        Assert.Contains("does not say which apps it knows: {", Problem(older), StringComparison.Ordinal);
        // An older RegisterAI answers describe with a contract that has no such list: that text is for the log.
        Assert.False(RegisterAiDocument.TryReadHarnesses(older, out _, out RegisterAiProblem? shown));
        Assert.StartsWith("it did not understand what this OutlookAI asked, so the two do not belong together. ", shown!.Text, StringComparison.Ordinal);
        Assert.DoesNotContain("{", shown.Text, StringComparison.Ordinal);
        Assert.Contains("'describe' is not a command.", Problem(RegisterAiDocuments.Ran(RegisterAiDocuments.Document("", 2, Array.Empty<object>(), "'describe' is not a command."))), StringComparison.Ordinal);
        Assert.Contains("did not answer in time", Problem(new RegisterAiRun(null, "", "", true, null)), StringComparison.Ordinal);
        Assert.Contains("writes schema 2", Problem(new RegisterAiRun(0, "{\"tool\":\"registerai\",\"schema\":2,\"harnesses\":[{\"id\":\"codex\"}]}", "", false, null)), StringComparison.Ordinal);
    }
}
