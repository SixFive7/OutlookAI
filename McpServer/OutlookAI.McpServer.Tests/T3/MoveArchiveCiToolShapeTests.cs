// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T1;
using System.Text.Json;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// move_mail, archive_mail and find_folder as an AI app gets them: their arguments, what their descriptions promise (moves stay
/// in one mailbox and can be undone, a move changes an EntryID, nothing is deleted, the Archive folder is Outlook's own), the
/// refusals, and the answer for an id that is not known. Needs no Outlook: each call fails before it gets there.
/// </summary>
public sealed class MoveArchiveCiToolShapeTests
{
    [Fact]
    public async Task MoveMail_Schema_IdsArrayAndFolderIdRequired_NothingElse()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "move_mail");
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.Equal("array", properties.GetProperty("ids").GetProperty("type").GetString());
        Assert.True(properties.TryGetProperty("folder_id", out _));

        // It makes no folder and names no mailbox: a folder_id says both which folder and in which mailbox.
        Assert.False(properties.TryGetProperty("create_folder", out _));
        Assert.False(properties.TryGetProperty("store", out _));
        Assert.False(properties.TryGetProperty("folder", out _));

        var required = schema.GetProperty("required").EnumerateArray().Select(r => r.GetString()).ToArray();
        Assert.Contains("ids", required);
        Assert.Contains("folder_id", required);
    }

    [Fact]
    public async Task MoveMail_Description_CarriesSameStoreUndoAndNoDeleteContracts()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        string description = (await GetToolAsync(client, "move_mail")).GetProperty("description").GetString()!;

        Assert.Contains("SAME-STORE", description, StringComparison.Ordinal);
        Assert.Contains("REVERSIBLE", description, StringComparison.Ordinal);
        Assert.Contains("fromFolderId", description, StringComparison.Ordinal);
        Assert.Contains("create_folder", description, StringComparison.Ordinal);
        Assert.Contains("newEntryId", description, StringComparison.Ordinal);
        Assert.Contains("CHANGES an item's EntryID", description, StringComparison.Ordinal);
        Assert.Contains("re-run search", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Deleted Items", description, StringComparison.Ordinal);
        Assert.Contains("cannot delete", description, StringComparison.Ordinal);
        Assert.Contains("1-50", description, StringComparison.Ordinal);
        Assert.Contains("never opens windows", description, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ArchiveMail_Schema_RequiresOnlyIds()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "archive_mail");
        JsonElement schema = tool.GetProperty("inputSchema");

        Assert.Equal("array", schema.GetProperty("properties").GetProperty("ids").GetProperty("type").GetString());
        var required = schema.GetProperty("required").EnumerateArray().Select(r => r.GetString()).ToArray();
        Assert.Equal(new[] { "ids" }, required);
    }

    [Fact]
    public async Task ArchiveMail_Description_CarriesDesignatedFolderSemantics()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        string description = (await GetToolAsync(client, "archive_mail")).GetProperty("description").GetString()!;

        // The Archive folder is the one that Outlook's own Archive button uses, whatever its name in the user's language.
        Assert.Contains("DESIGNATED Archive folder", description, StringComparison.Ordinal);
        Assert.Contains("Archive button", description, StringComparison.Ordinal);
        Assert.Contains("Backspace", description, StringComparison.Ordinal);
        Assert.Contains("localization-proof", description, StringComparison.Ordinal);
        Assert.Contains("never guessed by name", description, StringComparison.Ordinal);

        // In a POP or IMAP mailbox or a data file, the first archiving makes that folder, and the answer has to say so.
        Assert.Contains("createdFolders", description, StringComparison.Ordinal);
        Assert.DoesNotContain("NOTHING is created", description, StringComparison.Ordinal);
        Assert.Contains("fromFolderId", description, StringComparison.Ordinal);
        Assert.Contains("newEntryId", description, StringComparison.Ordinal);
    }

    [Fact]
    public async Task MoveMail_EmptyIds_IsRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("move_mail", new { ids = Array.Empty<string>(), folder_id = "X" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("ids", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task MoveMail_OverFiftyIds_IsRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        string[] tooMany = Enumerable.Range(0, 51).Select(i => "h" + i).ToArray();
        JsonElement result = await client.CallToolAsync("move_mail", new { ids = tooMany, folder_id = "X" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("50", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task MoveMail_MissingFolder_IsRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("move_mail", new { ids = new[] { "h1" }, folder_id = "  " });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("folder_id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ArchiveMail_DuplicateIds_AreRejectedBeforeAnyComWork()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("archive_mail", new { ids = new[] { "h7", "h7" } });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Duplicate", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task MoveMail_AFolderPathInsteadOfAnId_IsRefusedBeforeAnyComWork_WithAPointerToFindFolder()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync(
            "move_mail", new { ids = new[] { "h999999" }, folder_id = "Archive/2026" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("find_folder", message, StringComparison.Ordinal);
        Assert.Contains("\"2026\"", message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("folder", "Inbox/Projects", "find_folder")]
    [InlineData("create_folder", "true", "create_folder(parent_id, name)")]
    [InlineData("store", "Mailbox", "folder_id names its store")]
    public async Task MoveMail_RetiredArguments_AreRefused_NeverIgnored(string argument, string value, string pointer)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        Dictionary<string, object> arguments = new()
        {
            ["ids"] = new[] { "h999999" },
            ["folder_id"] = TestFolders.FolderId("Work", "Projects"),
            [argument] = argument == "create_folder" ? (object)true : value,
        };
        JsonElement result = await client.CallToolAsync("move_mail", arguments);

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("no longer takes '" + argument + "'", message, StringComparison.Ordinal);
        Assert.Contains(pointer, message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ArchiveMail_UnknownHitId_FailsPerItem_WithGoldenOutcomeShape()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("archive_mail", new { ids = new[] { "h999999" } });

        Assert.Equal(1, result.GetProperty("requested").GetInt32());
        Assert.Equal(0, result.GetProperty("archived").GetInt32());
        Assert.Equal(1, result.GetProperty("failed").GetInt32());

        JsonElement item = result.GetProperty("items").EnumerateArray().Single();
        Assert.False(item.GetProperty("ok").GetBoolean());
        Assert.Contains("Unknown id", item.GetProperty("error").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task FindFolder_IsAnnotatedReadOnly_OnTheWire()
    {
        // It gives candidates and never acts, and a client that goes by the tools' annotations reads that here.
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "find_folder");
        Assert.True(tool.TryGetProperty("annotations", out JsonElement annotations), "find_folder carries no annotations: " + tool.GetRawText());
        Assert.True(annotations.GetProperty("readOnlyHint").GetBoolean());
        Assert.False(annotations.GetProperty("destructiveHint").GetBoolean());
        Assert.True(annotations.GetProperty("idempotentHint").GetBoolean());
        Assert.False(annotations.GetProperty("openWorldHint").GetBoolean());
    }
}
