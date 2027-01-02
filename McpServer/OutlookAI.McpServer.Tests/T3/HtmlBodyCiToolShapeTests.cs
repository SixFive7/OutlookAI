// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// <c>body_html</c> of the five draft tools and <c>include_html</c> of read, as an AI app gets them. The descriptions have to say
/// what an AI cannot guess: where its HTML goes, what is kept, dropped or repaired, and that read's plain text hides the layout.
/// Needs no Outlook: each call is refused before it gets there.
/// </summary>
public sealed class HtmlBodyCiToolShapeTests
{
    private static readonly string[] AllDraftTools =
    [
        "new_draft", "reply_draft", "replyall_draft", "forward_draft", "update_draft",
    ];

    public static TheoryData<string> AllDraftToolNames => new(AllDraftTools);

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task DraftTools_ExposeOptionalBodyHtml_AndBodyIsOptionalToo(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, toolName);
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.True(properties.TryGetProperty("body_html", out JsonElement bodyHtml), $"{toolName} must expose body_html");
        Assert.True(properties.TryGetProperty("body", out JsonElement body), $"{toolName} must still expose body");

        // A schema cannot say "exactly one of the two", so neither may be required: an app would refuse a call with body_html
        // alone. update_draft takes neither too, and then keeps the text.
        AssertOptional(schema, toolName, "body", "body_html");

        string hint = bodyHtml.GetProperty("description").GetString()!;
        Assert.Contains(toolName == "update_draft" ? "at most one of body and body_html" : "exactly one of body or body_html", hint, StringComparison.Ordinal);
        Assert.Contains("REAL HTML", hint, StringComparison.Ordinal);

        string bodyHint = body.GetProperty("description").GetString()!;
        Assert.Contains("body_html", bodyHint, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task BodyHtmlDescription_StatesWhereItGoes_AndWhatIsKeptDroppedOrRepaired(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, toolName);
        string hint = tool.GetProperty("inputSchema").GetProperty("properties")
            .GetProperty("body_html").GetProperty("description").GetString()!;

        // Where it goes: above the signature and the quoted mail, which stay as they are.
        Assert.Contains("above the signature", hint, StringComparison.Ordinal);
        Assert.Contains("quoted original", hint, StringComparison.Ordinal);

        // An AI that escapes its HTML or puts it in <pre> gives the user a mail full of tags.
        Assert.Contains("do NOT escape", hint, StringComparison.Ordinal);
        Assert.Contains("<pre>", hint, StringComparison.Ordinal);

        // What is kept, dropped or repaired.
        Assert.Contains("h1-h6", hint, StringComparison.Ordinal);
        Assert.Contains("table", hint, StringComparison.Ordinal);
        Assert.Contains("inline style", hint, StringComparison.Ordinal);
        Assert.Contains("script", hint, StringComparison.Ordinal);
        Assert.Contains("img", hint, StringComparison.Ordinal);
        Assert.Contains("REPAIRED", hint, StringComparison.Ordinal);

        // How it learns what was changed, and how it checks the result.
        Assert.Contains("htmlAdjustments", hint, StringComparison.Ordinal);
        Assert.Contains("include_html", hint, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task SupplyingBothBodies_IsRejectedAsAStructuredError_NamingBoth(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        // The first drafting call of a server is answered with the user's writing rules; the second does the work.
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync(toolName, ArgumentsFor(toolName, body: "text", bodyHtml: "<p>x</p>"));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("body_html", message, StringComparison.Ordinal);
        Assert.Contains("mutually exclusive", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task SupplyingNeitherBody_IsRejectedAsAStructuredError_NamingBoth(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync(toolName, ArgumentsFor(toolName, body: null, bodyHtml: null));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("body", message, StringComparison.Ordinal);
        Assert.Contains("body_html", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task BodyHtmlThatNormalizesToNothing_IsRejectedAsAStructuredError(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync(
            toolName, ArgumentsFor(toolName, body: null, bodyHtml: "<script>alert(1)</script>"));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("no usable content", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Read_ExposesOptionalIncludeHtml_DescribingTheTruncationContract()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "read");
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.True(properties.TryGetProperty("include_html", out JsonElement includeHtml), "read must expose include_html");
        Assert.Equal("boolean", includeHtml.GetProperty("type").GetString());
        AssertOptional(schema, "read", "include_html");

        string hint = includeHtml.GetProperty("description").GetString()!;
        Assert.Contains("bodyHtml", hint, StringComparison.Ordinal);
        Assert.Contains("bodyHtmlTotalChars", hint, StringComparison.Ordinal);
        Assert.Contains("bodyHtmlTruncated", hint, StringComparison.Ordinal);
        Assert.Contains("max_html_chars", hint, StringComparison.Ordinal);
        Assert.Contains("body_html", hint, StringComparison.Ordinal);

        // A limit of its own: Outlook puts about 40 KB of stylesheet in front, which would fill the limit of the text.
        Assert.True(properties.TryGetProperty("max_html_chars", out JsonElement maxHtml), "read must expose max_html_chars");
        AssertOptional(schema, "read", "max_html_chars");
        string budgetHint = maxHtml.GetProperty("description").GetString()!;
        Assert.Contains("include_html", budgetHint, StringComparison.Ordinal);
        Assert.Contains("stylesheet", budgetHint, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ReadDescription_TellsAgentsThatPlainTextHidesLayout_AndThatDraftsWorkByEntryId()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "read");
        string description = tool.GetProperty("description").GetString()!;

        Assert.Contains("include_html", description, StringComparison.Ordinal);
        Assert.Contains("HIDES layout", description, StringComparison.Ordinal);
        // A draft that was just made needs no search: its entryId is enough. Drafts are in the search index, so the
        // description may not say otherwise.
        Assert.Contains("a draft you just created: pass the entryId", description, StringComparison.Ordinal);
        Assert.DoesNotContain("not in the search index", description, StringComparison.Ordinal);
    }

    private static object ArgumentsFor(string toolName, string? body, string? bodyHtml)
    {
        Dictionary<string, object?> arguments = new(StringComparer.Ordinal) { ["display"] = false };
        if (body != null)
        {
            arguments["body"] = body;
        }

        if (bodyHtml != null)
        {
            arguments["body_html"] = bodyHtml;
        }

        if (toolName == "new_draft")
        {
            arguments["account"] = "nobody@example.invalid";
            arguments["to"] = "a@b.example";
            arguments["subject"] = "s";
        }
        else
        {
            arguments["id"] = "h424242";
            if (toolName == "forward_draft")
            {
                arguments["to"] = "a@b.example";
            }
        }

        return arguments;
    }

}
