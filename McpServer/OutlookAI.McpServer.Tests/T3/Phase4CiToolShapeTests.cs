// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The tools that make a draft as an AI app gets them: that they are there, and their refusals for bad arguments, which come
/// before Outlook is asked. The drafts they make are in <see cref="Phase4LiveMcpToolShapeTests"/>.
/// </summary>
public sealed class Phase4CiToolShapeTests
{
    [Fact]
    public async Task ToolsList_AdvertisesAllFourDraftTools()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        IReadOnlyList<string> names = await client.ListToolNamesAsync();

        foreach (string expected in new[] { "new_draft", "reply_draft", "replyall_draft", "forward_draft" })
        {
            Assert.Contains(expected, names);
        }
    }

    [Fact]
    public async Task NewDraft_BlankAccount_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        // The first drafting call of every server is refused with the user's writing rules. This takes that one, so that the
        // next meets the check of its arguments.
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync("new_draft", new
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
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync("new_draft", new
        {
            account = "someone@example.com",
            to = " ; ",
            subject = "s",
            body = "b",
            display = false,
        });

        Assert.Equal("InvalidArgument", result.GetProperty("error").GetProperty("type").GetString());
    }

    [Fact]
    public async Task ReplyDraft_UnknownHitId_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync("reply_draft", new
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
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync("replyall_draft", new
        {
            id = "h1",
            body = " ",
            display = false,
        });

        Assert.Equal("InvalidArgument", result.GetProperty("error").GetProperty("type").GetString());
    }

    [Fact]
    public async Task ForwardDraft_NoRecipients_ReturnsStructuredErrorJson()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        JsonElement result = await client.CallToolAsync("forward_draft", new
        {
            id = "h1",
            body = "b",
            to = " , ",
            display = false,
        });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("to", error.GetProperty("message").GetString(), StringComparison.OrdinalIgnoreCase);
    }
}
