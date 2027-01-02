// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The list of tools, and the arguments and descriptions of list_folders, read, thread and the tools for signatures, as an AI app
/// gets them: what an AI has to know before it calls, and the refusals that come before anything is done. No Outlook is needed.
/// </summary>
public sealed class SoakToolSurfaceCiTests
{
    /// <summary>Every tool there is. A change here is a change of what every AI app gets.</summary>
    private static readonly string[] ExpectedTools =
    [
        "search", "thread", "read", "save_attachment",
        "move_mail", "archive_mail",
        "list_accounts", "list_folders", "find_folder", "create_folder", "list_signatures", "manage_signature",
        "open_in_outlook", "goto_folder", "show_search_results",
        "new_draft", "reply_draft", "replyall_draft", "forward_draft",
        "update_draft", "discard_draft",
        "send", "outlook_health", "audit_log", "wait_for_result", "fix_search",
        "list_contacts", "read_contacts", "change_contacts", "undo_contact_changes",
    ];

    [Fact]
    public async Task ToolCount_IsExactlyThirty_WithTheExpectedRoster()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        var names = list.GetProperty("result").GetProperty("tools").EnumerateArray()
            .Select(t => t.GetProperty("name").GetString()!)
            .OrderBy(n => n, StringComparer.Ordinal)
            .ToArray();

        Assert.Equal(ExpectedTools.OrderBy(n => n, StringComparer.Ordinal).ToArray(), names);
        Assert.Equal(30, names.Length);
    }

    [Fact]
    public async Task ListFolders_Schema_HasOffset_AndNoDepth()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "list_folders");
        JsonElement properties = tool.GetProperty("inputSchema").GetProperty("properties");

        Assert.False(properties.TryGetProperty("depth", out _), "list_folders must not expose a depth parameter (D37)");
        Assert.True(properties.TryGetProperty("offset", out JsonElement offset), "list_folders must expose offset paging");
        Assert.Equal("integer", offset.GetProperty("type").GetString());

        // Paging works only because the order never changes, so an AI has to know that.
        string description = tool.GetProperty("description").GetString()!;
        Assert.Contains("stable", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("nextOffset", description, StringComparison.Ordinal);
        Assert.Contains("FULL", description, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Read_Schema_HasBodyOffset_AndDocumentsContinuation()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "read");
        JsonElement properties = tool.GetProperty("inputSchema").GetProperty("properties");

        Assert.True(properties.TryGetProperty("body_offset", out JsonElement bodyOffset), "read must expose body_offset paging");
        Assert.Equal("integer", bodyOffset.GetProperty("type").GetString());

        string description = tool.GetProperty("description").GetString()!;
        Assert.Contains("body_offset", description, StringComparison.Ordinal);
        Assert.Contains("bodyTruncated", description, StringComparison.Ordinal);
        Assert.Contains("CONTINUE", description, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Thread_Description_ExplainsBothLookupKeys()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "thread");
        string description = tool.GetProperty("description").GetString()!;

        // Why there are two: conversation_id is looked up in the index, and id is the mail from which Outlook finds its
        // conversation, because Outlook cannot look one up by its id.
        Assert.Contains("BOTH", description, StringComparison.Ordinal);
        Assert.Contains("fast", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("id lets Outlook read the conversation itself", description, StringComparison.Ordinal);
        Assert.Contains("cannot look up a conversation", description, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("new_draft")]
    [InlineData("reply_draft")]
    [InlineData("replyall_draft")]
    [InlineData("forward_draft")]
    public async Task DraftTools_CarryOptionalSignatureParameter_WithSteeringHint(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, toolName);
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.True(properties.TryGetProperty("signature", out JsonElement signature),
            $"{toolName} must expose the signature parameter (D37)");

        // It may be left out, and then the account's default signature goes in.
        if (schema.TryGetProperty("required", out JsonElement required))
        {
            Assert.DoesNotContain("signature",
                required.EnumerateArray().Select(r => r.GetString()), StringComparer.Ordinal);
        }

        // An AI should choose the signature that fits the mail, by its language for one.
        string hint = signature.GetProperty("description").GetString()!;
        Assert.Contains("BEST", hint, StringComparison.Ordinal);
        Assert.Contains("language", hint, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("list_signatures", hint, StringComparison.Ordinal);
        Assert.Contains("default", hint, StringComparison.OrdinalIgnoreCase);

        // What it means to leave it out, what "none" does, and that the answer says which signature went in and why.
        Assert.Contains("OMIT", hint, StringComparison.Ordinal);
        Assert.Contains("\"none\"", hint, StringComparison.Ordinal);
        Assert.Contains("signatureReason", hint, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ListSignatures_IsCallableOnAnyMachine_AndAdvertisesLanguageSteering()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "list_signatures");
        string description = tool.GetProperty("description").GetString()!;
        Assert.Contains("language", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("excerpt", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("never starts Outlook", description, StringComparison.OrdinalIgnoreCase);

        // It reads only files and the registry, so it can be called on a machine without signatures too.
        JsonElement result = await client.CallToolAsync("list_signatures", new { });
        Assert.Equal(JsonValueKind.Array, result.GetProperty("signatures").ValueKind);
    }

    [Fact]
    public async Task NewDraft_UnknownSignature_IsRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        // The first drafting call of every server is refused with the user's writing rules; this takes that one.
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync("new_draft", new
        {
            account = "someone@example.com",
            to = "target@example.com",
            subject = "x",
            body = "y",
            display = false,
            signature = "OutlookAI-NoSuchSignature-424242",
        });

        // A refusal with a reason that a program can read.
        JsonElement error = result.GetProperty("error");
        Assert.Equal("SignatureRefused", error.GetProperty("type").GetString());
        Assert.Equal("signature_not_usable", error.GetProperty("reason").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Contains("signature", error.GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task UpdateDraft_SignatureParameter_ExplainsSwapAndNone()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "update_draft");
        string hint = tool.GetProperty("inputSchema").GetProperty("properties").GetProperty("signature")
            .GetProperty("description").GetString()!;
        Assert.Contains("\"none\"", hint, StringComparison.Ordinal);
        Assert.Contains("REMOVE", hint, StringComparison.Ordinal);
        Assert.Contains("Omit to keep", hint, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ManageSignature_Description_CarriesDestructiveWarning_AndBackupContract()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "manage_signature");
        string description = tool.GetProperty("description").GetString()!;

        // That it can destroy something, and that there is a backup and where.
        Assert.Contains("DESTRUCTIVE", description, StringComparison.Ordinal);
        Assert.Contains("delete", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("backed up", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("backupPath", description, StringComparison.Ordinal);
        Assert.Contains("audit", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("default_for", description, StringComparison.Ordinal);

        // That it can edit a signature in place, and set the default signatures on their own.
        Assert.Contains("IN PLACE", description, StringComparison.Ordinal);
        Assert.Contains("set_default", description, StringComparison.Ordinal);
        Assert.Contains("clear_default", description, StringComparison.Ordinal);
        Assert.Contains("EXPLICIT profile", description, StringComparison.Ordinal);
        Assert.Contains("REFUSED", description, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ManageSignature_Schema_RequiresActionAndName_WithObjectShapedDefaults()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "manage_signature");
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.True(properties.TryGetProperty("action", out _));
        Assert.True(properties.TryGetProperty("name", out _));
        Assert.True(properties.TryGetProperty("body_text", out _));
        Assert.True(properties.TryGetProperty("body_html", out _));
        Assert.True(properties.TryGetProperty("body_rtf", out _), "Q159: the RTF rendition is edited in its own right");
        Assert.True(properties.TryGetProperty("replace", out _), "Q159: in-place text edits");
        Assert.True(properties.TryGetProperty("pictures", out _), "Q159: pictures added, replaced, removed");
        Assert.True(properties.TryGetProperty("default_for", out JsonElement setDefault),
            "manage_signature must expose the default_for object");

        // A default is for one profile, one account and new mail or replies. The profile is never guessed.
        JsonElement setDefaultProps = setDefault.GetProperty("properties");
        Assert.True(setDefaultProps.TryGetProperty("profile", out _));
        Assert.True(setDefaultProps.TryGetProperty("account", out _));
        Assert.True(setDefaultProps.TryGetProperty("scope", out _));

        var required = schema.GetProperty("required").EnumerateArray().Select(r => r.GetString()).ToArray();
        Assert.Contains("action", required);
        Assert.Contains("name", required);
        Assert.DoesNotContain("body_text", required);
        Assert.DoesNotContain("default_for", required);
    }

    [Theory]
    [InlineData("destroy")]
    [InlineData("")]
    public async Task ManageSignature_UnknownAction_IsRejectedBeforeAnyWork(string action)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("manage_signature", new { action, name = "X" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("create", error.GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ManageSignature_DeleteUnknownName_IsRejected_WithoutTouchingAnything()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("manage_signature", new
        {
            action = "delete",
            name = "OutlookAI-NoSuchSignature-424242",
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("not found", error.GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ManageSignature_InvalidDefaultScope_IsRejectedBeforeAnyWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        // The scope is checked first, so the signature is not made either.
        JsonElement result = await client.CallToolAsync("manage_signature", new
        {
            action = "create",
            name = "OutlookAI-NoSuchSignature-424242",
            body_text = "x",
            default_for = new { profile = "Outlook", account = "someone@example.com", scope = "everything" },
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("scope", error.GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ManageSignature_DeleteWithDefaultAssignment_IsRejected()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("manage_signature", new
        {
            action = "delete",
            name = "OutlookAI-NoSuchSignature-424242",
            default_for = new { profile = "Outlook", account = "someone@example.com", scope = "new" },
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("delete", error.GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }
}
