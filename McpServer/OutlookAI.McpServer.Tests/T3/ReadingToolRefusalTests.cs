// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of read, save_attachment, search and thread for bad arguments, as an AI app gets them. Each comes before Outlook
/// is asked, so these tests need none. What the tools answer on real data is in <see cref="LiveMcpToolShapeTests"/>.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class ReadingToolRefusalTests
{
    private readonly SharedServer _server;

    public ReadingToolRefusalTests(SharedServer server)
    {
        _server = server;
    }

    [Fact]
    public async Task Read_UnknownHitId_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("read", new { id = "h999999" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task SaveAttachment_InvalidIndex_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("save_attachment", new { id = "h1", attachment_index = 0 });

        // By its words: the id is refused with the same type, and would hide that the index is not looked at.
        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.StartsWith("attachment_index", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Search_AskedForTheFullScan_IsRefusedOverTheWire()
    {
        // The MCP package drops an argument that a tool does not have without a word, so this refusal is the server's own
        // (RetiredArguments). An AI that asked for a scan of every folder must not take an ordinary search for one.
        JsonElement result = await _server.Client.CallToolAsync("search", new { query = "anything", exhaustive = true });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.StartsWith("search no longer takes 'exhaustive'", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Thread_WithoutAnyReference_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("thread", new { });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("conversation_id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }
}
