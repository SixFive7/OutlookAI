// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in's MCP configuration surgery (<c>OutlookAI.Core.AddIn/McpConfigEditor.cs</c>, the copy the
/// add-in loads). It writes a project's <c>.mcp.json</c>, a file the add-in does not own, and reads
/// Claude Code's user configuration for <c>outlook_health</c>; until 2026-12-15 it wrote that one too.
/// A bad splice silently destroys settings the user cannot get back, so every branch that decides to
/// write — and every branch that decides to refuse — is pinned here.
///
/// Line endings are normalized on both sides of every comparison: the source file's own
/// endings must not decide whether these tests pass.
/// </summary>
public sealed class McpConfigEditorTests
{
    private const string Command = "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe";

    private static string Lf(string s) => s.Replace("\r\n", "\n");

    private static void AssertJson(string expected, string actual) => Assert.Equal(Lf(expected), Lf(actual));

    /// <summary>An environment with just the variables a test names.</summary>
    private static Func<string, string> Env(params (string Name, string Value)[] values)
    {
        return name =>
        {
            foreach ((string n, string v) in values)
            {
                if (n == name)
                {
                    return v;
                }
            }

            return "";
        };
    }

    // ===== Environment-variable references =====

    [Fact]
    public void ExpandsASimpleReference()
    {
        Assert.Equal(
            @"C:\Users\x\AppData\Local/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe",
            McpConfigEditor.ExpandEnvironmentReferences(Command, Env((@"LOCALAPPDATA", @"C:\Users\x\AppData\Local"))));
    }

    [Fact]
    public void UsesTheDefaultWhenTheVariableIsUnset()
    {
        Assert.Equal(
            "fallback/x",
            McpConfigEditor.ExpandEnvironmentReferences("${NOPE:-fallback}/x", Env()));
    }

    [Fact]
    public void PrefersTheVariableOverItsDefault()
    {
        Assert.Equal(
            "real/x",
            McpConfigEditor.ExpandEnvironmentReferences("${SET:-fallback}/x", Env(("SET", "real"))));
    }

    [Fact]
    public void UnsetWithoutADefaultExpandsToNothing()
    {
        Assert.Equal("a/b", McpConfigEditor.ExpandEnvironmentReferences("a/${NOPE}b", Env()));
    }

    [Theory]
    // A bare $, an unterminated ${ and an empty name are plain text, and no errors.
    [InlineData("plain/path.exe")]
    [InlineData("costs $5")]
    [InlineData("${unterminated")]
    [InlineData("${}")]
    public void NonReferencesAreCopiedThrough(string value)
    {
        Assert.Equal(value, McpConfigEditor.ExpandEnvironmentReferences(value, Env(("unterminated", "X"))));
    }

    [Fact]
    public void ExpandsSeveralReferencesInOneValue()
    {
        Assert.Equal(
            "A-B",
            McpConfigEditor.ExpandEnvironmentReferences("${ONE}-${TWO}", Env(("ONE", "A"), ("TWO", "B"))));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void ExpandingNothingYieldsNothing(string? value)
    {
        Assert.Equal("", McpConfigEditor.ExpandEnvironmentReferences(value, Env()));
    }

    [Fact]
    public void ALookupThatAnswersNullCountsAsUnset()
    {
        Assert.Equal("fallback/x", McpConfigEditor.ExpandEnvironmentReferences("${GONE:-fallback}/x", name => null));
    }

    [Theory]
    [InlineData("${LOCALAPPDATA}/x", true)]
    [InlineData(@"C:\x\y.exe", false)]
    [InlineData("", false)]
    public void RecognizesValuesThatNeedExpanding(string value, bool expected)
    {
        Assert.Equal(expected, McpConfigEditor.ContainsEnvironmentReference(value));
    }

    // ===== Which spelling gets registered =====

    [Fact]
    public void DefaultInstallRegistersThePortableSpelling()
    {
        // The entry keeps working when the profile roams or the user's folder gets another name.
        Assert.Equal(
            McpConfigEditor.PortableInstalledCommand,
            McpConfigEditor.PreferredCommand(
                @"C:\Users\x\AppData\Local\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe",
                Env((@"LOCALAPPDATA", @"C:\Users\x\AppData\Local"))));
    }

    [Fact]
    public void ADeveloperBuildRegistersItsRealPath()
    {
        // A build's output is not under %LOCALAPPDATA%\OutlookAI\Setup, so the portable form would name another file.
        const string build = @"C:\Source\OutlookAI\McpServer\OutlookAI.McpServer\bin\Release\net11.0-windows\OutlookAI.McpServer.exe";

        Assert.Equal(build, McpConfigEditor.PreferredCommand(build, Env((@"LOCALAPPDATA", @"C:\Users\x\AppData\Local"))));
    }

    [Fact]
    public void WithoutLocalAppDataTheResolvedPathIsRegistered()
    {
        const string installed = @"C:\Users\x\AppData\Local\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe";

        Assert.Equal(installed, McpConfigEditor.PreferredCommand(installed, Env()));
    }

    [Fact]
    public void NoResolvedServerYieldsNoCommand()
    {
        Assert.Equal("", McpConfigEditor.PreferredCommand("", Env()));
    }

    // ===== Project scope: creating .mcp.json =====

    [Theory]
    // Only for a file that is not there. One that is there never comes here: see "A config that exists but reads back
    // empty" below.
    [InlineData("")]
    [InlineData("   \n\t ")]
    public void CreatesAWholeNewProjectFileWhenThereIsNoneOnDisk(string raw)
    {
        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: false, Command, out string updated, out string error));
        Assert.Equal("", error);
        AssertJson(
            """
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

            """,
            updated);
    }

    [Theory]
    [InlineData(@"x\u0041y", "xAy")]
    [InlineData(@"x\u00e9y", "x\u00e9y")]
    [InlineData(@"x\u 41 y", null)]
    [InlineData(@"x\u004Gy", null)]
    [InlineData(@"x\u00", null)]
    public void AUnicodeEscape_ReadsOnlyAsFourHexDigits(string escaped, string? read)
    {
        // A \u escape in JSON is four hex digits and nothing else. .NET's own reading of hex numbers also takes a
        // space, and would make "\u 41 " an "A". A text with any other \u is not JSON: the validator refuses it, and
        // the reader finds no command in it.
        string json = "{\"mcpServers\": {\"outlookai\": {\"command\": \"" + escaped + "\"}}}";

        if (read == null)
        {
            Assert.False(McpConfigEditor.TryValidateJsonObject(json, out _));
            Assert.False(McpConfigEditor.TryReadServerCommand(json, out string none));
            Assert.Equal("", none);
            return;
        }

        Assert.True(McpConfigEditor.TryValidateJsonObject(json, out _));
        Assert.True(McpConfigEditor.TryReadServerCommand(json, out string command));
        Assert.Equal(read, command);
    }

    [Fact]
    public void ACreatedFileReadsBackAsWhatWasAskedFor()
    {
        McpConfigEditor.TryBuildProjectConfig("", fileExists: false, Command, out string updated, out _);

        Assert.True(McpConfigEditor.TryValidateJsonObject(updated, out _));
        Assert.True(McpConfigEditor.TryReadServerCommand(updated, out string command));
        Assert.Equal(Command, command);
        Assert.Equal(new[] { "outlookai" }, McpConfigEditor.ListServerNames(updated));
    }

    [Fact]
    public void EscapesABackslashPathIntoTheFile()
    {
        // The path that is used where the portable form does not fit has backslashes. Unescaped it would not read back.
        McpConfigEditor.TryBuildProjectConfig("", fileExists: false, @"C:\Program Files\OutlookAI\srv.exe", out string updated, out _);

        Assert.Contains(@"C:\\Program Files\\OutlookAI\\srv.exe", updated);
        Assert.True(McpConfigEditor.TryReadServerCommand(updated, out string command));
        Assert.Equal(@"C:\Program Files\OutlookAI\srv.exe", command);
    }

    [Fact]
    public void RefusesToWriteWithoutAServer()
    {
        Assert.False(McpConfigEditor.TryBuildProjectConfig("", fileExists: false, "", out string updated, out string error));
        Assert.Equal("", updated);
        Assert.NotEqual("", error);
    }

    // ===== Project scope: merging into an existing .mcp.json =====

    [Fact]
    public void MergesBesideAnotherServerAndKeepsItsLayout()
    {
        const string raw = """
        {
          "mcpServers": {
            "other": { "command": "other.exe" }
          }
        }
        """;

        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: true, Command, out string updated, out string error));
        Assert.Equal("", error);
        AssertJson(
            """
            {
              "mcpServers": {
                "outlookai": { "type": "stdio", "command": "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe", "args": [], "env": {} },
                "other": { "command": "other.exe" }
              }
            }
            """,
            updated);
    }

    [Fact]
    public void KeepsEveryOtherServerAndSettingWhenMerging()
    {
        const string raw = """
        {
          "$schema": "https://example.invalid/mcp.json",
          "mcpServers": {
            "postgres": { "command": "npx", "args": ["-y", "@modelcontextprotocol/server-postgres"] },
            "github": { "type": "http", "url": "https://api.example.invalid/mcp" }
          }
        }
        """;

        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: true, Command, out string updated, out _));

        Assert.Contains(@"""-y"", ""@modelcontextprotocol/server-postgres""", updated);
        Assert.Contains(@"https://api.example.invalid/mcp", updated);
        Assert.Contains(@"""$schema"": ""https://example.invalid/mcp.json""", updated);
        Assert.Equal(
            new[] { "outlookai", "postgres", "github" },
            McpConfigEditor.ListServerNames(updated));
        Assert.Equal(new[] { "$schema", "mcpServers" }, McpConfigEditor.ListTopLevelKeys(updated));
    }

    [Fact]
    public void AddsTheServersBlockWhenTheFileHasNone()
    {
        const string raw = """
        {
          "somethingElse": true
        }
        """;

        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: true, Command, out string updated, out _));
        AssertJson(
            """
            {
              "mcpServers": { "outlookai": { "type": "stdio", "command": "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe", "args": [], "env": {} } },
              "somethingElse": true
            }
            """,
            updated);
    }

    [Fact]
    public void HandlesAnEmptyServersBlock()
    {
        Assert.True(McpConfigEditor.TryBuildProjectConfig("""{"mcpServers":{}}""", fileExists: true, Command, out string updated, out _));

        Assert.Equal(
            """{"mcpServers":{"outlookai": { "type": "stdio", "command": "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe", "args": [], "env": {} }}}""",
            updated);
    }

    [Fact]
    public void HandlesAnEmptyObject()
    {
        Assert.True(McpConfigEditor.TryBuildProjectConfig("{}", fileExists: true, Command, out string updated, out _));

        Assert.True(McpConfigEditor.TryReadServerCommand(updated, out string command));
        Assert.Equal(Command, command);
        Assert.Equal(new[] { "mcpServers" }, McpConfigEditor.ListTopLevelKeys(updated));
    }

    [Fact]
    public void ReplacesAnEntryThatIsAlreadyThere()
    {
        const string raw = """
        {
          "mcpServers": {
            "outlookai": { "type": "stdio", "command": "C:\\stale\\OutlookAI.McpServer.exe", "args": [], "env": {} }
          }
        }
        """;

        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: true, Command, out string updated, out _));

        Assert.DoesNotContain("stale", updated);
        Assert.Equal(new[] { "outlookai" }, McpConfigEditor.ListServerNames(updated));
        Assert.True(McpConfigEditor.TryReadServerCommand(updated, out string command));
        Assert.Equal(Command, command);
    }

    [Fact]
    public void LeavesAnAlreadyCorrectEntryCompletelyAlone()
    {
        // Not one byte, not the formatting, not the extra keys someone added by hand.
        const string raw = """
        {
          "mcpServers": {
            "outlookai": {
              "type": "stdio",
              "command": "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe",
              "args": [],
              "env": { "OUTLOOKAI_SOMETHING": "kept" }
            }
          }
        }
        """;

        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: true, Command, out string updated, out _));
        Assert.Equal(raw, updated);
    }

    [Fact]
    public void RunningTheButtonTwiceChangesNothingTheSecondTime()
    {
        McpConfigEditor.TryBuildProjectConfig("", fileExists: false, Command, out string once, out _);
        McpConfigEditor.TryBuildProjectConfig(once, fileExists: true, Command, out string twice, out _);

        // The caller writes nothing when the text is the same, so the project's source control shows no change.
        Assert.Equal(once, twice);
    }

    [Fact]
    public void DoesNotMistakeANestedServersBlockForTheTopLevelOne()
    {
        const string raw = """
        {
          "wrapper": { "mcpServers": { "outlookai": { "command": "NESTED.exe" } } },
          "mcpServers": { "other": { "command": "other.exe" } }
        }
        """;

        Assert.True(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: true, Command, out string updated, out _));

        Assert.Contains("NESTED.exe", updated);
        Assert.Equal(new[] { "outlookai", "other" }, McpConfigEditor.ListServerNames(updated));
    }

    // ===== Project scope: refusing =====

    [Theory]
    // What cannot be read is left alone: writing it anew would cost the user whatever is in it.
    [InlineData("this is not json")]
    [InlineData("{ \"mcpServers\": { } ")] // truncated
    [InlineData("{ \"mcpServers\": {}, }")] // trailing comma
    [InlineData("{ mcpServers: {} }")] // unquoted key
    [InlineData("{ 'mcpServers': {} }")] // single quotes
    [InlineData("{ \"mcpServers\": {} } trailing junk")]
    [InlineData("{ \"a\": 01 }")] // leading zero
    [InlineData("{ \"a\": \"bad \\x escape\" }")]
    [InlineData("[ { \"mcpServers\": {} } ]")] // not an object
    [InlineData("// a comment\n{ \"mcpServers\": {} }")]
    public void RefusesAFileItCannotRead(string raw)
    {
        Assert.False(McpConfigEditor.TryBuildProjectConfig(raw, fileExists: true, Command, out string updated, out string error));
        Assert.Equal("", updated);
        Assert.NotEqual("", error);
    }

    [Fact]
    public void RefusesWhenTheServersSettingIsNotAnObject()
    {
        Assert.False(McpConfigEditor.TryBuildProjectConfig(
            """{"mcpServers": "nonsense"}""", fileExists: true, Command, out string updated, out string error));
        Assert.Equal("", updated);
        Assert.Contains("mcpServers", error);
    }

    // ===== A config that exists but reads back empty =====
    //
    // Claude Code rewrites this file too: it empties it and then writes it. We open it with FileShare.ReadWrite, so
    // that its open handle does not fail our read, and so a read can fall between the two and give nothing. Taken for
    // "nothing configured yet", that would put a new document with one server in the place of everything the user has
    // there. So a file that is not there may be made, and one that is there and reads empty is refused.

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    [InlineData("   \r\n\t ")]
    [InlineData(null)]
    public void AFileOnDiskThatReadsEmptyIsAFailedRead(string? raw)
    {
        Assert.True(McpConfigEditor.ExistsButReadsEmpty(fileExists: true, raw!));
    }

    [Theory]
    // No file at all: nothing was read because nothing is there. Only then may one be made from nothing.
    [InlineData(false, "")]
    [InlineData(false, "   ")]
    [InlineData(false, null)]
    // A file with any content is edited, also one that cannot be read for another reason, which the parser refuses.
    [InlineData(true, "{}")]
    [InlineData(true, "not json at all")]
    [InlineData(true, " {} ")]
    public void EverythingElseIsNotAFailedRead(bool fileExists, string? raw)
    {
        Assert.False(McpConfigEditor.ExistsButReadsEmpty(fileExists, raw!));
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("   \r\n\t ")]
    public void RefusesToRebuildAProjectFileThatExistsButReadsEmpty(string raw)
    {
        // Nothing is produced for the caller to write, and the reason says so.
        Assert.False(McpConfigEditor.TryBuildProjectConfig(
            raw, fileExists: true, Command, out string updated, out string error));

        Assert.Equal("", updated);
        Assert.NotEqual("", error);
        Assert.Contains("empty", error);
    }

    [Fact]
    public void TheSameTextCreatesAFileWhenThereIsNoneOnDisk()
    {
        // The other half of the rule: for the same text, only whether the file is there decides.
        Assert.False(McpConfigEditor.TryBuildProjectConfig("", fileExists: true, Command, out _, out _));
        Assert.True(McpConfigEditor.TryBuildProjectConfig("", fileExists: false, Command, out string created, out _));

        Assert.True(McpConfigEditor.TryReadServerCommand(created, out string command));
        Assert.Equal(Command, command);
    }

    // ===== The comparison that the checks before a write rest on =====

    [Fact]
    public void SameNamesInADifferentOrderCompareEqual()
    {
        // Our entry is put in at the front of the block, so the names can come back in another order than they went in.
        Assert.True(McpConfigEditor.SameMultiset(
            new List<string> { "outlookai", "postgres", "github" },
            new List<string> { "github", "outlookai", "postgres" }));
    }

    [Fact]
    public void DifferentMultiplicitiesOfTheSameNamesCompareUnequal()
    {
        // A comparison of the lengths with a Contains for each name would pass this: both have three, and every name on
        // the left is on the right. This check stands before a write, and must not let through a file that lost a name.
        Assert.False(McpConfigEditor.SameMultiset(
            new List<string> { "a", "a", "b" },
            new List<string> { "a", "b", "b" }));
    }

    [Fact]
    public void RepeatedNamesAreMatchedOneForOne()
    {
        Assert.True(McpConfigEditor.SameMultiset(
            new List<string> { "a", "a", "b" },
            new List<string> { "b", "a", "a" }));
        Assert.False(McpConfigEditor.SameMultiset(
            new List<string> { "a", "a" },
            new List<string> { "a", "b" }));
    }

    [Fact]
    public void LengthAndMembershipAreBothRequired()
    {
        Assert.True(McpConfigEditor.SameMultiset(new List<string>(), new List<string>()));
        Assert.False(McpConfigEditor.SameMultiset(new List<string> { "a" }, new List<string>()));
        Assert.False(McpConfigEditor.SameMultiset(new List<string>(), new List<string> { "a" }));
        Assert.False(McpConfigEditor.SameMultiset(new List<string> { "a" }, new List<string> { "A" }));
    }

    // ===== The readers that those checks use =====

    [Fact]
    public void ReadsTheRegisteredCommandFromARealisticConfig()
    {
        const string json = """
        {
          "numStartups": 42,
          "projects": { "C:\\p": { "mcpServers": { "outlookai": { "command": "WRONG.exe" } } } },
          "mcpServers": {
            "outlookai": { "type": "stdio", "command": "C:\\Program Files\\OutlookAI\\srv.exe", "args": [], "env": {} }
          }
        }
        """;

        Assert.True(McpConfigEditor.TryReadServerCommand(json, out string command));
        Assert.Equal(@"C:\Program Files\OutlookAI\srv.exe", command);
    }

    [Fact]
    public void ReadsPastEarlierSettingsOfEveryShape()
    {
        // Each has to be skipped whole before the walk reaches mcpServers.
        const string json = """
        {
          "a": [1, 2, {"b": "}"}],
          "c": "he said \"{\" and left",
          "d": null,
          "e": true,
          "f": -12.5e3,
          "mcpServers": { "outlookai": { "command": "OK.exe" } }
        }
        """;

        Assert.True(McpConfigEditor.TryReadServerCommand(json, out string command));
        Assert.Equal("OK.exe", command);
    }

    [Theory]
    [InlineData("")]
    [InlineData("{}")]
    [InlineData("""{"mcpServers":{}}""")]
    [InlineData("""{"mcpServers":{"outlookai":{}}}""")]
    [InlineData("""{"mcpServers":{"outlookai":{"command":123}}}""")]
    [InlineData("""{"mcpServers":{"outlookai":"not-an-object"}}""")]
    // Cut off mid-write: an end, never a loop or an exception.
    [InlineData("""{"mcpServers":{"outlookai":{"command":"unterminated""")]
    [InlineData("""{"mcpServers":{"outlookai":""")]
    public void ReadsNoCommandWhenThereIsNone(string json)
    {
        Assert.False(McpConfigEditor.TryReadServerCommand(json, out string command));
        Assert.Equal("", command);
    }

    [Fact]
    public void FindsOnlyTheTopLevelSpanOfARepeatedKeyName()
    {
        const string json = """{"projects":{"p":{"mcpServers":{"a":1}}},"mcpServers":{"b":2}}""";

        Assert.True(McpConfigEditor.TryFindTopLevelValueSpan(json, "mcpServers", out int start, out int end));
        Assert.Equal("""{"b":2}""", json.Substring(start, end - start));
    }

    // ===== The validator in front of every write =====

    [Fact]
    public void AcceptsARealisticConfig()
    {
        const string json = """
        {
          "numStartups": 42,
          "autoUpdates": true,
          "ratio": -12.5e3,
          "nothing": null,
          "list": [1, 2, {"nested": "}"}],
          "quoted": "he said \"{\" and left \u0041",
          "mcpServers": { "outlookai": { "command": "x.exe", "args": [], "env": {} } }
        }
        """;

        Assert.True(McpConfigEditor.TryValidateJsonObject(json, out string error));
        Assert.Equal("", error);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("[1,2,3]")]
    [InlineData("\"a string\"")]
    [InlineData("{")]
    [InlineData("{\"a\":}")]
    [InlineData("{\"a\":1,}")]
    [InlineData("{\"a\" 1}")]
    [InlineData("{\"a\":1}{\"b\":2}")]
    [InlineData("{\"a\":\"line\nbreak\"}")]
    [InlineData("{\"a\":+1}")]
    [InlineData("{\"a\":1.}")]
    [InlineData("{\"a\":tru}")]
    public void RejectsAnythingThatIsNotOneWholeJsonObject(string json)
    {
        Assert.False(McpConfigEditor.TryValidateJsonObject(json, out string error));
        Assert.NotEqual("", error);
    }

    [Fact]
    public void DeeplyNestedInputTerminatesInsteadOfBlowingTheStack()
    {
        string json = "{\"a\":" + new string('[', 5000) + new string(']', 5000) + "}";

        Assert.False(McpConfigEditor.TryValidateJsonObject(json, out _));
    }
}
