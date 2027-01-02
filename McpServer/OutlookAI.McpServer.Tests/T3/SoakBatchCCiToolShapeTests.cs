// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// update_draft and discard_draft as an AI app gets them, and the attachments of every tool that makes or changes a draft: their
/// arguments, what the descriptions have to say, and the refusals that come before Outlook is asked. No Outlook is needed.
/// <para>
/// discard_draft is the one tool that deletes a mail, so its description has to say what it can reach and what it never can.
/// </para>
/// </summary>
public sealed class SoakBatchCCiToolShapeTests
{
    private static readonly string[] AllDraftTools =
    [
        "new_draft", "reply_draft", "replyall_draft", "forward_draft", "update_draft",
    ];

    public static TheoryData<string> AllDraftToolNames => new(AllDraftTools);

    // ------------------------------------------------------------------ attachments

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task DraftTools_ExposeOptionalAttachmentsArray_OfStrings(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement schema = (await GetToolAsync(client, toolName)).GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.True(properties.TryGetProperty("attachments", out JsonElement attachments), $"{toolName} must expose attachments");
        Assert.Equal("array", TypeOf(attachments));
        Assert.Equal("string", TypeOf(attachments.GetProperty("items")));
        AssertOptional(schema, toolName, "attachments");

        string hint = attachments.GetProperty("description").GetString()!;
        Assert.Contains("ABSOLUTE", hint, StringComparison.Ordinal);
        Assert.Contains("no folder restriction", hint, StringComparison.Ordinal);
        // One bad path and nothing is attached: an AI has to know that before it calls.
        Assert.Contains("NOTHING is attached", hint, StringComparison.Ordinal);
        // The paths that crash Outlook or that it does not attach.
        Assert.Contains(@"a path starting with \\?\", hint, StringComparison.Ordinal);
        Assert.Contains("named after a Windows device (CON", hint, StringComparison.Ordinal);
        Assert.Contains("an alternate data stream", hint, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task Attachments_QuestionMarkPath_IsRejectedBeforeAnyComWork_GivingTheOrdinaryPath(string toolName)
    {
        // Attachments.Add in Outlook crashes on a \\?\ path, whatever the file is called. The file is there and can be read, so
        // only the check of its path can refuse it.
        string file = Path.Combine(Path.GetTempPath(), "outlookai-ci-question-mark-" + Guid.NewGuid().ToString("N") + ".txt");
        File.WriteAllText(file, "a file the draft tools must refuse to hand Outlook through \\\\?\\");
        try
        {
            await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
            await client.PrimeWritingRulesGateAsync();

            JsonElement result = await client.CallToolAsync(toolName, ArgumentsFor(toolName, new[] { @"\\?\" + file }));

            JsonElement error = result.GetProperty("error");
            Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
            string message = error.GetProperty("message").GetString()!;
            Assert.Contains(@"'\\?\" + file + @"': is a \\?\ path, and Outlook crashes", message, StringComparison.Ordinal);
            Assert.Contains("give the file's ordinary path instead, '" + file + "'", message, StringComparison.Ordinal);
            Assert.Contains("no draft was changed", message, StringComparison.Ordinal);
        }
        finally
        {
            File.Delete(file);
        }
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task Attachments_RelativePath_IsRejectedBeforeAnyComWork_NamingThePath(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        // The first drafting call of every server is refused with the user's writing rules. This takes that one, so that the
        // next meets the check of its paths.
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync(toolName, ArgumentsFor(toolName, new[] { "documents\\offer.pdf" }));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("documents\\offer.pdf", message, StringComparison.Ordinal);
        Assert.Contains("absolute path", message, StringComparison.Ordinal);
        Assert.Contains("no draft was changed", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task Attachments_MissingFile_IsRejected_AndEveryBadPathIsNamed(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        string missingA = Path.Combine(Path.GetTempPath(), "outlookai-ci-absent-a.pdf");
        string missingB = Path.Combine(Path.GetTempPath(), "outlookai-ci-absent-b.pdf");

        JsonElement result = await client.CallToolAsync(toolName, ArgumentsFor(toolName, new[] { missingA, missingB }));

        string message = result.GetProperty("error").GetProperty("message").GetString()!;
        // Both are named, so that one more call can put everything right.
        Assert.Contains(missingA, message, StringComparison.Ordinal);
        Assert.Contains(missingB, message, StringComparison.Ordinal);
        Assert.Contains("no such file", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task Attachments_Directory_IsRejectedWithADirectorySpecificReason(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync(
            toolName, ArgumentsFor(toolName, new[] { Path.GetTempPath().TrimEnd(Path.DirectorySeparatorChar) }));

        string message = result.GetProperty("error").GetProperty("message").GetString()!;
        Assert.Contains("is a directory", message, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ update_draft

    [Fact]
    public async Task UpdateDraft_Schema_RequiresOnlyId_AndOffersTheRevisableParts()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "update_draft");
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        string[] required = schema.GetProperty("required").EnumerateArray().Select(r => r.GetString()!).ToArray();
        Assert.Equal(new[] { "id" }, required);

        foreach (string name in new[]
                 {
                     "body", "body_html", "subject", "to", "cc", "bcc", "importance",
                     "request_read_receipt", "signature", "attachments", "remove_attachments", "remove_objects", "display",
                 })
        {
            Assert.True(properties.TryGetProperty(name, out _), $"update_draft must expose {name}");
        }

        Assert.Equal("array", TypeOf(properties.GetProperty("remove_attachments")));
        Assert.Equal("array", TypeOf(properties.GetProperty("remove_objects")));
    }

    [Fact]
    public async Task UpdateDraft_Description_SpellsOutReplaceSemantics_AndTheSurvivingRegions()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        string description = (await GetToolAsync(client, "update_draft")).GetProperty("description").GetString()!;

        // The body is replaced; the signature and the quoted mail stay.
        Assert.Contains("REPLACED, NOT APPENDED", description, StringComparison.Ordinal);
        Assert.Contains("signature", description, StringComparison.Ordinal);
        Assert.Contains("quoted original", description, StringComparison.Ordinal);

        // Recipients are replaced too. The tools that make a draft add them, and an AI that expects the same here would drop
        // recipients without knowing it.
        Assert.Contains("RECIPIENTS ARE REPLACED", description, StringComparison.Ordinal);
        Assert.Contains("pass the full new list", description, StringComparison.Ordinal);

        // Attachments are added.
        Assert.Contains("ATTACHMENTS ARE ADDED", description, StringComparison.Ordinal);
        Assert.Contains("remove_attachments", description, StringComparison.Ordinal);

        // Only a draft can be changed, and a code to send it holds for the draft as it was.
        Assert.Contains("UNSENT", description, StringComparison.Ordinal);
        Assert.Contains("confirm_token", description, StringComparison.Ordinal);
        Assert.Contains("NOTHING IS SENT", description, StringComparison.Ordinal);

        // The pictures of a signature stay. Where they cannot, the text says when that is and how it shows.
        Assert.Contains("SIGNATURE IMAGES survive a revision", description, StringComparison.Ordinal);
        Assert.Contains("older version of this server", description, StringComparison.Ordinal);
        Assert.Contains("inlineImagesDropped reports it", description, StringComparison.Ordinal);

        Assert.DoesNotContain("images are not preserved", description, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task UpdateDraft_Cc_DescribesReplaceNotAppend()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement properties = (await GetToolAsync(client, "update_draft"))
            .GetProperty("inputSchema").GetProperty("properties");

        string cc = properties.GetProperty("cc").GetString2("description");
        Assert.Contains("REPLACEMENT", cc, StringComparison.Ordinal);
        Assert.Contains("Omit to keep", cc, StringComparison.Ordinal);

        string to = properties.GetProperty("to").GetString2("description");
        Assert.Contains("REPLACEMENT", to, StringComparison.Ordinal);
    }

    [Fact]
    public async Task UpdateDraft_WithNothingToChange_IsRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("update_draft", new { id = "h424242" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Nothing to update", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task UpdateDraft_EmptyToList_IsRejected_BecauseItWouldStripEveryRecipient()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("update_draft", new { id = "h424242", to = "   " });

        string message = result.GetProperty("error").GetProperty("message").GetString()!;
        Assert.Contains("REPLACES the To list", message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task UpdateDraft_UnknownSignature_IsRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync(
            "update_draft", new { id = "h424242", signature = "OutlookAI-NoSuchSignature-CI" });

        // The same refusal as of the tools that make a draft. It comes before the id is looked up.
        JsonElement error = result.GetProperty("error");
        Assert.Equal("SignatureRefused", error.GetProperty("type").GetString());
        Assert.Equal("signature_not_usable", error.GetProperty("reason").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Contains("was not found", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task UpdateDraft_UnknownId_FailsAtIdResolution_ProvingEverythingElsePassedPreComValidation()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("update_draft", new { id = "h424242", subject = "New subject" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ discard_draft

    [Fact]
    public async Task DiscardDraft_Schema_TakesExactlyOneRequiredId()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement schema = (await GetToolAsync(client, "discard_draft")).GetProperty("inputSchema");

        Assert.Equal(
            new[] { "id" },
            schema.GetProperty("required").EnumerateArray().Select(r => r.GetString()!).ToArray());
        Assert.Single(schema.GetProperty("properties").EnumerateObject());
    }

    [Fact]
    public async Task DiscardDraft_Description_StatesBothWhatItCanAndCannotTouch()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        string description = (await GetToolAsync(client, "discard_draft")).GetProperty("description").GetString()!;

        Assert.Contains("DESTRUCTIVE", description, StringComparison.Ordinal);

        // The three conditions for a draft that it deletes.
        Assert.Contains("THIS server session", description, StringComparison.Ordinal);
        Assert.Contains("UNSENT", description, StringComparison.Ordinal);
        Assert.Contains("Drafts folder", description, StringComparison.Ordinal);

        // What it never reaches.
        Assert.Contains("CAN NEVER TOUCH", description, StringComparison.Ordinal);
        Assert.Contains("already sent", description, StringComparison.Ordinal);
        Assert.Contains("Deleted Items", description, StringComparison.Ordinal);
        Assert.Contains("cannot delete permanently", description, StringComparison.Ordinal);

        // It can be undone: the draft goes to Deleted Items, and move_mail brings it back.
        Assert.Contains("SOFT delete", description, StringComparison.Ordinal);
        Assert.Contains("move_mail", description, StringComparison.Ordinal);

        Assert.Contains("never silently does nothing", description, StringComparison.Ordinal);
    }

    [Fact]
    public async Task DiscardDraft_UnknownId_IsRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("discard_draft", new { id = "h424242" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    // The refusal for an EntryID that the server did not make is tested in the test's own process, by T1/DraftValidationTests:
    // over the wire the server would write it into the machine's real audit log. McpStdioClient refuses to send such a call.

    // ------------------------------------------------------------------ helpers

    private static string TypeOf(JsonElement property)
    {
        // The MCP package writes "array", or ["array","null"] for an argument that may be null.
        JsonElement type = property.GetProperty("type");
        return type.ValueKind == JsonValueKind.Array
            ? type.EnumerateArray().Select(t => t.GetString()!).First(t => t != "null")
            : type.GetString()!;
    }

    private static object ArgumentsFor(string toolName, string[] attachments)
    {
        Dictionary<string, object?> arguments = new(StringComparer.Ordinal)
        {
            ["display"] = false,
            ["attachments"] = attachments,
            ["body"] = "body",
        };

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

internal static class JsonElementDescriptionExtensions
{
    /// <summary>A text property. Throws when it is null.</summary>
    internal static string GetString2(this JsonElement element, string propertyName)
    {
        return element.GetProperty(propertyName).GetString()
            ?? throw new InvalidOperationException($"'{propertyName}' is null");
    }
}
