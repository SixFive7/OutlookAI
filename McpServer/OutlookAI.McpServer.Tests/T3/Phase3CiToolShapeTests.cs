// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of open_in_outlook, goto_folder and show_search_results for bad arguments, as an AI app gets them. They come
/// before Outlook is asked. What the tools do in a real Outlook is in <see cref="Phase3LiveMcpToolShapeTests"/>.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class Phase3CiToolShapeTests
{
    private readonly SharedServer _server;

    public Phase3CiToolShapeTests(SharedServer server)
    {
        _server = server;
    }

    [Fact]
    public async Task OpenInOutlook_UnknownHitId_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("open_in_outlook", new { id = "h424242" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task GotoFolder_BlankFolderId_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("goto_folder", new { folder_id = " " });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("folder_id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ShowSearchResults_UnknownScope_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("show_search_results", new { query = "term", scope = "everywhere" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("current_folder", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ShowSearchResults_AFolderName_IsRefused_AndTheRetiredArgumentToo()
    {
        JsonElement byName = await _server.Client.CallToolAsync("show_search_results", new { query = "term", folder_id = "Inbox" });
        Assert.Equal("InvalidArgument", byName.GetProperty("error").GetProperty("type").GetString());
        Assert.Contains("find_folder", byName.GetProperty("error").GetProperty("message").GetString(), StringComparison.Ordinal);

        JsonElement retired = await _server.Client.CallToolAsync("show_search_results", new { query = "term", folder = "Inbox" });
        Assert.Equal("InvalidArgument", retired.GetProperty("error").GetProperty("type").GetString());
        Assert.Contains(
            "no longer takes 'folder'", retired.GetProperty("error").GetProperty("message").GetString(), StringComparison.Ordinal);
    }
}
