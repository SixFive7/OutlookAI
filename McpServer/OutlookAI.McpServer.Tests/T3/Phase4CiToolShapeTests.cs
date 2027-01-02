// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of the tools that make a draft for bad arguments, as an AI app gets them. They come before Outlook is asked, and
/// each test goes by the words: every one of them has the same type. The drafts themselves are in
/// <see cref="Phase4LiveMcpToolShapeTests"/>.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class Phase4CiToolShapeTests
{
    private readonly SharedServer _server;

    public Phase4CiToolShapeTests(SharedServer server)
    {
        _server = server;
    }

    [Fact]
    public async Task NewDraft_BlankAccount_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("new_draft", new
        {
            account = " ",
            to = "a@b.example",
            subject = "s",
            body = "b",
            display = false,
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("account", error.GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task NewDraft_NoRecipients_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("new_draft", new
        {
            account = "someone@example.com",
            to = " ; ",
            subject = "s",
            body = "b",
            display = false,
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.StartsWith("to is required", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ReplyDraft_UnknownHitId_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("reply_draft", new
        {
            id = "h424242",
            body = "b",
            display = false,
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ReplyAllDraft_BlankBody_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("replyall_draft", new
        {
            id = "h1",
            body = " ",
            display = false,
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.StartsWith("A body is required", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ForwardDraft_NoRecipients_ReturnsStructuredErrorJson()
    {
        JsonElement result = await _server.Client.CallToolAsync("forward_draft", new
        {
            id = "h1",
            body = "b",
            to = " , ",
            display = false,
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.StartsWith("to is required", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }
}
