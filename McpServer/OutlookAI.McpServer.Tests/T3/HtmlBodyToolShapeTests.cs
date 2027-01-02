// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of the tools that write a draft for a text given twice, not at all, or as HTML that holds nothing, as an AI app gets
/// them. They come before Outlook is asked. update_draft needs no text; <see cref="UpdateAndDiscardDraftToolTests"/> has its refusal
/// of a call that changes nothing.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class HtmlBodyToolShapeTests
{
    private readonly SharedServer _server;

    public HtmlBodyToolShapeTests(SharedServer server)
    {
        _server = server;
    }

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task SupplyingBothBodies_IsRejectedAsAStructuredError_NamingBoth(string toolName)
    {
        JsonElement result = await _server.Client.CallToolAsync(
            toolName, DraftCalls.Arguments(toolName, ("body", "text"), ("body_html", "<p>x</p>")));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("body_html", message, StringComparison.Ordinal);
        Assert.Contains("mutually exclusive", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(DraftCalls.ToolsThatMakeADraft), MemberType = typeof(DraftCalls))]
    public async Task SupplyingNeitherBody_IsRejectedAsAStructuredError_NamingBoth(string toolName)
    {
        JsonElement result = await _server.Client.CallToolAsync(toolName, DraftCalls.Arguments(toolName));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("body", message, StringComparison.Ordinal);
        Assert.Contains("body_html", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task BodyHtmlThatNormalizesToNothing_IsRejectedAsAStructuredError(string toolName)
    {
        JsonElement result = await _server.Client.CallToolAsync(
            toolName, DraftCalls.Arguments(toolName, ("body_html", "<script>alert(1)</script>")));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("no usable content", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }
}
