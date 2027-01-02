// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T1;
using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of move_mail and archive_mail, the arguments move_mail no longer has among them, and the answer for an id that is
/// not known, as an AI app gets them. They come before Outlook is asked.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class MoveArchiveCiToolShapeTests
{
    private readonly SharedServer _server;

    public MoveArchiveCiToolShapeTests(SharedServer server)
    {
        _server = server;
    }

    [Fact]
    public async Task MoveMail_EmptyIds_IsRejectedBeforeAnyComWork()
    {
        JsonElement result = await _server.Client.CallToolAsync("move_mail", new { ids = Array.Empty<string>(), folder_id = "X" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("ids", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task MoveMail_OverFiftyIds_IsRejectedBeforeAnyComWork()
    {
        string[] tooMany = Enumerable.Range(0, 51).Select(i => "h" + i).ToArray();
        JsonElement result = await _server.Client.CallToolAsync("move_mail", new { ids = tooMany, folder_id = "X" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("50", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task MoveMail_MissingFolder_IsRejectedBeforeAnyComWork()
    {
        JsonElement result = await _server.Client.CallToolAsync("move_mail", new { ids = new[] { "h1" }, folder_id = "  " });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("folder_id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ArchiveMail_DuplicateIds_AreRejectedBeforeAnyComWork()
    {
        JsonElement result = await _server.Client.CallToolAsync("archive_mail", new { ids = new[] { "h7", "h7" } });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Duplicate", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task MoveMail_AFolderPathInsteadOfAnId_IsRefusedBeforeAnyComWork_WithAPointerToFindFolder()
    {
        JsonElement result = await _server.Client.CallToolAsync(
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
        Dictionary<string, object> arguments = new()
        {
            ["ids"] = new[] { "h999999" },
            ["folder_id"] = TestFolders.FolderId("Work", "Projects"),
            [argument] = argument == "create_folder" ? (object)true : value,
        };
        JsonElement result = await _server.Client.CallToolAsync("move_mail", arguments);

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("no longer takes '" + argument + "'", message, StringComparison.Ordinal);
        Assert.Contains(pointer, message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ArchiveMail_UnknownHitId_IsAFailedItem_InAnOrdinaryAnswer()
    {
        JsonElement result = await _server.Client.CallToolAsync("archive_mail", new { ids = new[] { "h999999" } });

        Assert.Equal(1, result.GetProperty("requested").GetInt32());
        Assert.Equal(0, result.GetProperty("archived").GetInt32());
        Assert.Equal(1, result.GetProperty("failed").GetInt32());

        JsonElement item = result.GetProperty("items").EnumerateArray().Single();
        Assert.False(item.GetProperty("ok").GetBoolean());
        Assert.Contains("Unknown id", item.GetProperty("error").GetString(), StringComparison.Ordinal);
    }
}
