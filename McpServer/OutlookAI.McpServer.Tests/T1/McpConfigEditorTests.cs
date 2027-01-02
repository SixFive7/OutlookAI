// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the mail server is put into a project's <c>.mcp.json</c>, a file that is not the add-in's own. A bad edit
/// destroys settings that the user cannot get back, so every case that decides to write, and every one that decides to
/// refuse, is held here.
/// <para>
/// Every comparison makes the line ends of both sides equal first: those of this source file must not decide whether a
/// test passes.
/// </para>
/// </summary>
public sealed class McpConfigEditorTests
{
    private const string LocalAppData = @"C:\Users\x\AppData\Local";
    private const string Server = LocalAppData + @"\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe";
    private const string Command = "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe";
    private const string Entry = "\"outlookai\": { \"type\": \"stdio\", \"command\": \"" + Command + "\", \"args\": [], \"env\": {} }";

    private static string Lf(string s) => s.Replace("\r\n", "\n");

    private static string Added(string raw, string server = Server)
    {
        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, server, LocalAppData, out string updated, out string command, out string error), error);
        Assert.Equal("", error);
        // What the app reads out of it, whose reader is strict and takes the last of two equal names.
        object? servers = JsonTree.Member(JsonTree.Parse(updated), "mcpServers");
        Assert.Equal(command, JsonTree.Text(JsonTree.Member(servers, "outlookai"), "command"));
        return Lf(updated);
    }

    private static string Refused(string raw)
    {
        Assert.False(McpConfigEditor.TryBuildProjectConfig(raw, Server, LocalAppData, out string updated, out _, out string error));
        Assert.Equal("", updated);
        Assert.NotEqual("", error);
        return error;
    }

    // ===== Which spelling gets registered =====

    [Theory]
    // The entry keeps working when the profile roams or the user's folder gets another name.
    [InlineData(Server, LocalAppData, Command)]
    [InlineData(@"c:\users\X\appdata\local\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe", LocalAppData, Command)]
    // A build's output is not under %LOCALAPPDATA%\OutlookAI\Setup, so the portable form would name another file.
    [InlineData(@"C:\Source\OutlookAI\bin\Release\OutlookAI.McpServer.exe", LocalAppData, @"C:\Source\OutlookAI\bin\Release\OutlookAI.McpServer.exe")]
    [InlineData(Server, "", Server)]
    public void ThePortableFormIsRegisteredWhereItNamesThisFile(string server, string localAppData, string expected)
    {
        string command = McpConfigEditor.PreferredCommand(server, localAppData);

        Assert.Equal(expected, command);
        Assert.Equal(expected == Command, McpConfigEditor.IsPortable(command));
    }

    // ===== A file without our entry =====

    [Theory]
    [InlineData("")]
    [InlineData("   \n\t ")]
    public void ABlankFileBecomesAWholeNewOne(string raw)
    {
        Assert.Equal(
            Lf("""
            {
              "mcpServers": {
                "outlookai": {
                  "type": "stdio",
                  "command": "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe",
                  "args": [],
                  "env": {}
                }
              }
            }

            """),
            Added(raw));
    }

    [Fact]
    public void ABackslashPathIsEscapedIntoTheFile()
    {
        // The path that is used where the portable form does not fit has backslashes. Unescaped it would not read back.
        Assert.Contains(@"C:\\Program Files\\OutlookAI\\srv.exe", Added("", @"C:\Program Files\OutlookAI\srv.exe"), StringComparison.Ordinal);
        Assert.Contains(@"C:\\Program Files\\OutlookAI\\srv.exe", Added("{}", @"C:\Program Files\OutlookAI\srv.exe"), StringComparison.Ordinal);
    }

    [Fact]
    public void TheEntryComesBesideAnotherServer_InThatFilesLayout()
    {
        const string raw = """
        {
          "$schema": "https://example.invalid/mcp.json",
          "mcpServers": {
            "postgres": { "command": "npx", "args": ["-y", "@example/server-postgres"] },
            "github": { "type": "http", "url": "https://api.example.invalid/mcp" }
          }
        }
        """;

        Assert.Equal(Lf(raw).Replace("    \"postgres\"", "    " + Entry + ",\n    \"postgres\"", StringComparison.Ordinal), Added(raw));
    }

    [Theory]
    [InlineData("""{"mcpServers":{}}""", """{"mcpServers":{<entry>}}""")]
    [InlineData("{}", """{"mcpServers": { <entry> }}""")]
    [InlineData("""{ "somethingElse": true }""", """{"mcpServers": { <entry> }, "somethingElse": true }""")]
    [InlineData("{\n  \"somethingElse\": true\n}", "{\n  \"mcpServers\": { <entry> },\n  \"somethingElse\": true\n}")]
    // A block of that name deeper down is another app's matter.
    [InlineData("""{"wrapper":{"mcpServers":{"outlookai":{"command":"NESTED.exe"}}},"mcpServers":{"other":{}}}""", """{"wrapper":{"mcpServers":{"outlookai":{"command":"NESTED.exe"}}},"mcpServers":{<entry>,"other":{}}}""")]
    // Every shape of value before it is passed over whole.
    [InlineData("""{"a":[1,{"b":"}"}],"c":"he said \"{\" and left","d":null,"e":-12.5e3,"mcpServers":{}}""", """{"a":[1,{"b":"}"}],"c":"he said \"{\" and left","d":null,"e":-12.5e3,"mcpServers":{<entry>}}""")]
    // Of two blocks the app reads the last.
    [InlineData("""{"mcpServers":{"first":{}},"mcpServers":{"last":{}}}""", """{"mcpServers":{"first":{}},"mcpServers":{<entry>,"last":{}}}""")]
    public void TheEntryGoesInWhereTheAppLooksForIt_AndEverythingElseStays(string raw, string expected)
    {
        Assert.Equal(expected.Replace("<entry>", Entry, StringComparison.Ordinal), Added(raw));
    }

    // ===== A file that has an entry of that name =====

    /// <summary>
    /// Not one character, not the formatting, not what somebody added by hand: the caller writes nothing when the text is the same, so
    /// source control shows no change.
    /// </summary>
    [Theory]
    [InlineData(Command)]
    [InlineData("${LocalAppData}\\\\OutlookAI\\\\Setup\\\\McpServer\\\\OutlookAI.McpServer.exe")]
    [InlineData("C:/Users/x/AppData/Local/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe")]
    [InlineData("c:\\\\users\\\\x\\\\appdata\\\\local\\\\outlookai\\\\setup\\\\mcpserver\\\\outlookai.mcpserver.exe")]
    public void AnEntryThatStartsThisServerStaysAsItIs(string command)
    {
        string raw = "{ \"mcpServers\": { \"outlookai\": { \"command\": \"" + command + "\", \"args\": [ \"--mine\" ], \"env\": { \"MINE\": \"kept\" } } } }";

        Assert.Equal(raw, Added(raw));
    }

    [Fact]
    public void PressingTheButtonTwiceChangesNothingTheSecondTime()
    {
        string once = Added("");

        Assert.Equal(once, Added(once));
    }

    /// <summary>It is a person's own, or a teammate's. So it stays, and the person hears what it starts.</summary>
    [Theory]
    [InlineData("""{"mcpServers":{"outlookai":{"command":"D:\\mine\\OutlookAI.McpServer.exe"}}}""", @"starts another program: D:\mine\OutlookAI.McpServer.exe. ")]
    [InlineData("""{"mcpServers":{"outlookai":{"command":"${OTHER}/OutlookAI.McpServer.exe"}}}""", "starts another program: ${OTHER}/OutlookAI.McpServer.exe. ")]
    [InlineData("""{"mcpServers":{"outlookai":{"type":"http","url":"https://api.example.invalid/mcp"}}}""", "starts no program on this PC. ")]
    [InlineData("""{"mcpServers":{"outlookai":{"command":123}}}""", "starts no program on this PC. ")]
    [InlineData("""{"mcpServers":{"outlookai":"nonsense"}}""", "starts no program on this PC. ")]
    // Of two entries the app reads the last.
    [InlineData("""{"mcpServers":{"outlookai":{"command":"${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe"},"outlookai":{"command":"D:\\mine.exe"}}}""", @"starts another program: D:\mine.exe. ")]
    public void AnEntryForAnotherProgramIsNeverReplaced_AndItIsSaid(string raw, string says)
    {
        string error = Refused(raw);

        Assert.StartsWith("it has an entry \"outlookai\" already, which ", error, StringComparison.Ordinal);
        Assert.Contains(says, error, StringComparison.Ordinal);
    }

    // ===== A file that is refused =====

    [Theory]
    // What cannot be read is left alone: writing it anew would cost the user whatever is in it.
    [InlineData("this is not json")]
    [InlineData("{ \"mcpServers\": { } ")] // truncated
    [InlineData("{ \"mcpServers\": {}, }")] // trailing comma
    [InlineData("{ mcpServers: {} }")] // unquoted key
    [InlineData("{ 'mcpServers': {} }")] // single quotes
    [InlineData("{ \"mcpServers\": {} } trailing junk")]
    [InlineData("{\"a\":1}{\"b\":2}")]
    [InlineData("{ \"a\": 01 }")] // leading zero
    [InlineData("{ \"a\": \"bad \\x escape\" }")]
    [InlineData("{\"a\":\"line\nbreak\"}")]
    // A \u escape is four hex digits; .NET's own reading of hex numbers also takes a space.
    [InlineData("{\"a\":\"x\\u 41 y\"}")]
    [InlineData("// a comment\n{ \"mcpServers\": {} }")]
    public void AFileThatDoesNotParseIsRefused(string raw)
    {
        Assert.StartsWith("it is no JSON that OutlookAI can read (", Refused(raw), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("[ { \"mcpServers\": {} } ]", "it is no JSON object")]
    [InlineData("\"a string\"", "it is no JSON object")]
    [InlineData("""{"mcpServers": "nonsense"}""", "its mcpServers setting is no object")]
    [InlineData("""{"mcpServers": null}""", "its mcpServers setting is no object")]
    public void AFileWithSomethingElseWhereAnObjectBelongsIsRefused(string raw, string error)
    {
        Assert.Equal(error, Refused(raw));
    }

    [Fact]
    public void DeeplyNestedInputIsRefused_AndDoesNotExhaustTheStack()
    {
        Refused("{\"a\":" + new string('[', 5000) + new string(']', 5000) + "}");
    }
}
