// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T1;
using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// open_in_outlook, goto_folder and show_search_results as an AI app gets them: the refusals for bad arguments, which come
/// before Outlook is asked, and what show_search_results says about its scope and its advice. What they do in a real Outlook is
/// in <see cref="Phase3LiveMcpToolShapeTests"/>.
/// </summary>
public sealed class Phase3CiToolShapeTests
{
    [Fact]
    public async Task OpenInOutlook_UnknownHitId_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("open_in_outlook", new { id = "h424242" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task GotoFolder_BlankFolderId_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("goto_folder", new { folder_id = " " });

        Assert.Equal("InvalidArgument", result.GetProperty("error").GetProperty("type").GetString());
    }

    [Fact]
    public async Task ShowSearchResults_UnknownScope_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("show_search_results", new { query = "term", scope = "everywhere" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("current_folder", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ShowSearchResults_AFolderName_IsRefused_AndTheRetiredArgumentToo()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement byName = await client.CallToolAsync("show_search_results", new { query = "term", folder_id = "Inbox" });
        Assert.Equal("InvalidArgument", byName.GetProperty("error").GetProperty("type").GetString());
        Assert.Contains("find_folder", byName.GetProperty("error").GetProperty("message").GetString(), StringComparison.Ordinal);

        JsonElement retired = await client.CallToolAsync("show_search_results", new { query = "term", folder = "Inbox" });
        Assert.Equal("InvalidArgument", retired.GetProperty("error").GetProperty("type").GetString());
        Assert.Contains(
            "no longer takes 'folder'", retired.GetProperty("error").GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ShowSearchResults_Description_AdvertisesTheServerAssistedAdvice()
    {
        // Outlook's window can show other results than the search tool gave. An AI that knows this passes the note on.
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        string? description = null;
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == "show_search_results")
            {
                description = tool.GetProperty("description").GetString();
                break;
            }
        }

        Assert.NotNull(description);
        Assert.Contains("server-assisted", description!, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("advice", description!, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("diverge", description!, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The default scope leaves subfolders out and a search in a folder does not. An AI that is not told so shows the user fewer
    /// mails than it found.
    /// </summary>
    [Fact]
    public async Task ShowSearchResults_ScopeDescription_StatesTheSubfolderBehavior()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        string? scopeDescription = null;
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == "show_search_results")
            {
                scopeDescription = tool.GetProperty("inputSchema").GetProperty("properties")
                    .GetProperty("scope").GetProperty("description").GetString();
                break;
            }
        }

        Assert.NotNull(scopeDescription);
        Assert.Contains("no subfolders", scopeDescription!, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("pass subfolders", scopeDescription!, StringComparison.OrdinalIgnoreCase);

        foreach (string value in new[] { "current_folder", "subfolders", "all_folders", "all_outlook" })
        {
            Assert.Contains(value, scopeDescription!, StringComparison.Ordinal);
        }
    }
}
