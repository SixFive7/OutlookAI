// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// That the server looks at the arguments before the tool and before the writing rules, and that what it lets through can be
/// given to the tool. <c>T1/ToolArgumentsTests</c> holds what is refused, and in which words. No Outlook is needed.
/// </summary>
public sealed class ToolArgumentsStdioTests
{
    [Fact]
    public async Task EveryTool_RefusesAnArgumentItDoesNotHave_OnTheWire()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        // The client here sends none of those that always reach Outlook or the audit log, whatever the arguments.
        string[] tools = [.. (await client.ListToolNamesAsync()).Except([.. McpStdioClient.ToolsThatAlwaysReachOutlook, "audit_log"])];
        Assert.True(tools.Length >= 25, "asked only " + tools.Length + " tools");
        foreach (string tool in tools)
        {
            JsonElement result = await CallRawAsync(client, tool, new { zzz = "x" });

            Assert.True(result.GetProperty("isError").GetBoolean(), tool);
            JsonElement error = PayloadOf(result).GetProperty("error");
            Assert.Equal(
                ("InvalidArgument", "unchanged"), (error.GetProperty("type").GetString(), error.GetProperty("outcome").GetString()));
            Assert.StartsWith(tool + " has no 'zzz'", error.GetProperty("message").GetString(), StringComparison.Ordinal);
        }
    }

    /// <summary>A null for every argument with a default, a number in a text, and one id that is not in a list.</summary>
    [Fact]
    public async Task WhatIsPutRight_ReachesTheTool()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement read = await client.CallToolAsync("read", new
        {
            id = "h999999", max_body_chars = "100", include_headers = (bool?)null, body_offset = (int?)null, include_html = (bool?)null,
        });
        Assert.StartsWith("Unknown id 'h999999'", read.GetProperty("error").GetProperty("message").GetString(), StringComparison.Ordinal);

        JsonElement archived = await client.CallToolAsync("archive_mail", new { ids = "h999999" });
        Assert.Contains("Unknown id", Assert.Single(archived.GetProperty("items").EnumerateArray()).GetProperty("error").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task AMissingAndANullArgument_AreNamed()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement waited = await client.CallToolAsync("wait_for_result", new { call = (string?)null });
        Assert.Equal("wait_for_result needs call, a text. Nothing was done.", waited.GetProperty("error").GetProperty("message").GetString());

        JsonElement moved = await client.CallToolAsync("move_mail", new { ids = new[] { "h1" }, folderId = "P1" });
        Assert.StartsWith(
            "move_mail has no 'folderId': it is called 'folder_id'. move_mail needs folder_id, a text.",
            moved.GetProperty("error").GetProperty("message").GetString(),
            StringComparison.Ordinal);
    }
}
