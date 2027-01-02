// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What stands before every tool: a call whose arguments do not fit its schema is refused, and the refusal names the
/// argument. Every tool of the server is gone through by its own schema, so that a new tool is held too.
/// <c>T3/ToolArgumentsStdioTests</c> holds on the wire that the server asks this first.
/// </summary>
public sealed class ToolArgumentsTests : IDisposable
{
    private readonly IHost _host = ServerHost.CreateBuilder().Build();

    public void Dispose() => _host.Dispose();

    private List<Tool> Tools()
    {
        List<Tool> tools = [.. _host.Services.GetServices<McpServerTool>().Select(tool => tool.ProtocolTool)];
        Assert.True(tools.Count >= 30, "found only " + tools.Count + " tools");
        return tools;
    }

    private string? Refusal(string tool, object arguments) => Refusal(tool, arguments, out _);

    private string? Refusal(string tool, object arguments, out Dictionary<string, JsonElement> asked)
    {
        asked = JsonSerializer.SerializeToElement(arguments).EnumerateObject().ToDictionary(a => a.Name, a => a.Value);
        return ToolArguments.Refusal(Tools().Single(t => t.Name == tool), asked);
    }

    private static List<(string Name, JsonElement Schema, bool Required)> ArgumentsOf(Tool tool)
    {
        List<string?> required = tool.InputSchema.TryGetProperty("required", out JsonElement names)
            ? [.. names.EnumerateArray().Select(n => n.GetString())]
            : [];
        return [.. tool.InputSchema.GetProperty("properties").EnumerateObject().Select(p => (p.Name, p.Value, required.Contains(p.Name)))];
    }

    /// <summary>A value the schema takes, and one it does not.</summary>
    private static (object Right, object Wrong) ValuesFor(JsonElement schema)
    {
        JsonElement type = schema.GetProperty("type");
        string name = type.ValueKind == JsonValueKind.Array ? type[0].GetString()! : type.GetString()!;
        return name switch
        {
            "string" => ("x", 7),
            "integer" => (7, "seven"),
            "boolean" => (true, "true"),
            "array" => (Array.Empty<object>(), 7),
            "object" => (Members(schema), "x"),
            _ => throw new InvalidOperationException("no value for type " + name),
        };

        static Dictionary<string, object> Members(JsonElement schema)
        {
            return schema.GetProperty("required").EnumerateArray()
                .ToDictionary(n => n.GetString()!, n => ValuesFor(schema.GetProperty("properties").GetProperty(n.GetString()!)).Right);
        }
    }

    [Fact]
    public void EveryTool_TakesItsOwnArguments_AndRefusesEachOfAnotherTypeByName()
    {
        int arguments = 0;
        foreach (Tool tool in Tools())
        {
            Dictionary<string, object> right = ArgumentsOf(tool).ToDictionary(a => a.Name, a => ValuesFor(a.Schema).Right);
            Assert.Null(Refusal(tool.Name, right));

            foreach ((string name, JsonElement schema, _) in ArgumentsOf(tool))
            {
                arguments++;
                string? refusal = Refusal(tool.Name, new Dictionary<string, object>(right) { [name] = ValuesFor(schema).Wrong });
                Assert.StartsWith(name + " has to be ", refusal, StringComparison.Ordinal);
                Assert.EndsWith(" Nothing was done.", refusal, StringComparison.Ordinal);
            }
        }

        Assert.True(arguments > 100, "gone through only " + arguments + " arguments");
    }

    [Fact]
    public void EveryTool_RefusesANameItDoesNotHave_AndNamesTheOnesItHas()
    {
        foreach (Tool tool in Tools())
        {
            List<(string Name, JsonElement Schema, bool Required)> known = ArgumentsOf(tool);
            Dictionary<string, object> asked = known.Where(a => a.Required).ToDictionary(a => a.Name, a => ValuesFor(a.Schema).Right);
            asked["zzz"] = "x";

            Assert.Equal(
                tool.Name + " has no 'zzz': it takes " + (known.Count == 0 ? "no arguments" : string.Join(", ", known.Select(a => a.Name)))
                    + ". Nothing was done.",
                Refusal(tool.Name, asked));
        }
    }

    [Fact]
    public void EveryTool_NamesARequiredArgumentThatIsMissingOrNull_AndTakesANullForEveryOther()
    {
        foreach (Tool tool in Tools())
        {
            List<(string Name, JsonElement Schema, bool Required)> known = ArgumentsOf(tool);
            string? refusal = Refusal(tool.Name, known.ToDictionary(a => a.Name, _ => (object?)null), out Dictionary<string, JsonElement> left);

            Assert.Empty(left);
            Assert.Equal(refusal, Refusal(tool.Name, new { }));
            foreach ((string name, _, bool required) in known)
            {
                Assert.Equal(required, refusal?.Contains(tool.Name + " needs " + name + ", ", StringComparison.Ordinal) == true);
            }

            Assert.Equal(known.Exists(a => a.Required), refusal != null);
        }
    }

    /// <summary>The names an answer uses, folderId and storeId, and a list named as if it held one.</summary>
    [Theory]
    [InlineData("search", "folderId", "folder_id")]
    [InlineData("search", "storeId", "store_id")]
    [InlineData("read", "maxBodyChars", "max_body_chars")]
    [InlineData("new_draft", "attachment", "attachments")]
    [InlineData("archive_mail", "id", "ids")]
    public void ANameThatIsNearlyRight_IsToldTheRightOne(string tool, string given, string meant)
    {
        Assert.Contains(
            tool + " has no '" + given + "': it is called '" + meant + "'.",
            Refusal(tool, new Dictionary<string, object> { [given] = "x" }),
            StringComparison.Ordinal);
    }

    [Fact]
    public void OneValueWhereAListIsTaken_IsAListOfOne()
    {
        Assert.Null(Refusal("move_mail", new { ids = "h12", folder_id = "P1" }, out Dictionary<string, JsonElement> asked));
        Assert.Equal("h12", Assert.Single(asked["ids"].EnumerateArray()).GetString());

        object picture = new { file = "logo.png", path = @"C:\pictures\logo.png" };
        Assert.Null(Refusal("manage_signature", new { action = "update", name = "Work", pictures = picture }, out asked));
        Assert.Equal("logo.png", Assert.Single(asked["pictures"].EnumerateArray()).GetProperty("file").GetString());

        Assert.Equal(
            "ids has to be a list of texts, not 12. Nothing was done.", Refusal("move_mail", new { ids = 12, folder_id = "P1" }));
    }

    [Fact]
    public void ANumberInAText_IsANumber_AndOneThatIsNotWholeIsNone()
    {
        Assert.Null(Refusal("search", new { query = "x", top = "50" }));
        Assert.Equal("top has to be a whole number, not 2.5. Nothing was done.", Refusal("search", new { query = "x", top = 2.5 }));
        Assert.Equal(
            "top has to be a whole number, not 99999999999. Nothing was done.", Refusal("search", new { query = "x", top = 99999999999 }));
    }

    /// <summary>An edit that lacks its new text would take the old one out of every version of the signature.</summary>
    [Fact]
    public void WhatStandsInAnArgument_IsHeldToo()
    {
        Assert.Equal(
            "replace[1] has no 'with': it takes find, replace. replace[1] needs replace, a text. Nothing was done.",
            Refusal("manage_signature", new
            {
                action = "update",
                name = "Work",
                replace = new object[] { new { find = "a", replace = "b" }, new { find = "old", with = "new" } },
            }));
        Assert.Equal(
            "replace[0] needs replace, a text. Nothing was done.",
            Refusal("manage_signature", new { action = "update", name = "Work", replace = new[] { new { find = "old", replace = (string?)null } } }));
        Assert.Equal(
            "default_for needs scope, a text. Nothing was done.",
            Refusal("manage_signature", new { action = "set_default", name = "Work", default_for = new { profile = "Outlook", account = "ann@example.com" } }));
        Assert.Equal(
            "changes[0] has no 'folderId': it is called 'folder_id'. Nothing was done.",
            Refusal("change_contacts", new { changes = new[] { new { action = "create", folderId = "P1", fields = new { FullName = "Ann" } } } }));
    }

    /// <summary>JSON may have one name twice in an object. The tool takes the last, so that is the one looked at.</summary>
    [Fact]
    public void ANameThatStandsTwiceInAnObject_HasItsLastValue()
    {
        string? Refused(string replace) => ToolArguments.Refusal(Tools().Single(t => t.Name == "manage_signature"), new Dictionary<string, JsonElement>
        {
            ["action"] = JsonSerializer.SerializeToElement("update"),
            ["name"] = JsonSerializer.SerializeToElement("Work"),
            ["replace"] = JsonDocument.Parse("[" + replace + "]").RootElement,
        });

        Assert.Null(Refused("""{"find":"a","find":"b","replace":"c"}"""));
        Assert.Equal("replace[0].find has to be a text, not 7. Nothing was done.", Refused("""{"find":"a","find":7,"replace":"c"}"""));
    }

    /// <summary>
    /// What is told to take the place of an argument of an earlier release is itself taken: the call with that change is not
    /// refused again.
    /// </summary>
    [Fact]
    public void WhatTakesThePlaceOfAnOldArgument_IsAnArgumentOfThatTool()
    {
        foreach ((string tool, IReadOnlyList<string> retired) in RetiredArguments.ByTool)
        {
            List<string> takes = [.. ArgumentsOf(Tools().Single(t => t.Name == tool)).Select(a => a.Name)];
            foreach (string argument in retired)
            {
                string refusal = Refusal(tool, new Dictionary<string, string> { [argument] = "x" })!;
                Assert.All(
                    Regex.Matches(refusal, "(?:as|called) '?([a-z]+_[a-z]+)").Select(m => m.Groups[1].Value),
                    named => Assert.Contains(named, takes));
            }
        }
    }

    /// <summary>A contact's fields are for the service to judge: it knows their names, and a null there is not a text that is empty.</summary>
    [Fact]
    public void TheFieldsOfAContact_GoThroughAsTheyAre()
    {
        Assert.Null(Refusal("change_contacts", new
        {
            changes = new[] { new { action = "change", id = "h1", mark = "m", fields = new { Children = new[] { "Ann" }, Birthday = (string?)null, Nonsense = 7 } } },
        }));
    }

    [Fact]
    public void AnArgumentOfAnEarlierRelease_IsToldWhatTookItsPlace_AndOneThatAsksForNothingIsLeftOut()
    {
        string refusal = Refusal("manage_signature", new
        {
            action = "create", name = "Work", body_text = "x", set_default_for = new { account = "ann@example.com" },
        })!;
        Assert.StartsWith("manage_signature no longer takes 'set_default_for' - it is called 'default_for' now", refusal, StringComparison.Ordinal);

        Assert.Null(Refusal("search", new { query = "x", exhaustive = false }, out Dictionary<string, JsonElement> asked));
        Assert.Equal(["query"], asked.Keys);
    }

    [Fact]
    public async Task ARefusalOfTheService_SaysNothingWasChanged_AndEndsInNoNameOfTheProgramsOwn()
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(
            CancellationToken.None, () => throw new ArgumentException("body_html holds no usable content.", "bodyHtml"));

        JsonElement error = result.StructuredContent!.Value.GetProperty("error");
        Assert.Equal(
            ("InvalidArgument", "unchanged", "body_html holds no usable content."),
            (error.GetProperty("type").GetString(), error.GetProperty("outcome").GetString(), error.GetProperty("message").GetString()));
    }
}
