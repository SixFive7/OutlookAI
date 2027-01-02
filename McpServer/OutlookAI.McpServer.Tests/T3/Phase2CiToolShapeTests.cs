// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of read, save_attachment, search and thread for bad arguments, as an AI app gets them. Each comes before Outlook
/// is asked, so these tests need none. What the tools answer on real data is in <see cref="LiveMcpToolShapeTests"/>.
/// </summary>
public sealed class Phase2CiToolShapeTests
{
    [Fact]
    public async Task Read_UnknownHitId_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("read", new { id = "h999999" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task SaveAttachment_InvalidIndex_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("save_attachment", new { id = "h1", attachment_index = 0 });

        Assert.Equal("InvalidArgument", result.GetProperty("error").GetProperty("type").GetString());
    }

    [Fact]
    public async Task Search_AskedForTheFullScan_IsRefusedOverTheWire()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        // The MCP package drops an argument that a tool does not have without a word, so this refusal is the server's own
        // (RetiredArguments). An AI that asked for a scan of every folder must not take an ordinary search for one.
        JsonElement result = await client.CallToolAsync("search", new { query = "anything", exhaustive = true });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.StartsWith("search no longer takes 'exhaustive'", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Thread_WithoutAnyReference_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement result = await client.CallToolAsync("thread", new { });

        Assert.Equal("InvalidArgument", result.GetProperty("error").GetProperty("type").GetString());
    }
}
