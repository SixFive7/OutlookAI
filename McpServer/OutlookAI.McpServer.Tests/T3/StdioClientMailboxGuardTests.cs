// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// <see cref="McpStdioClient"/> refuses a tool that always reaches the machine's own Outlook, unless the test declared it. No
/// other test meets that refusal, so without this class nobody would see it go.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class StdioClientMailboxGuardTests
{
    private readonly SharedServer _server;

    public StdioClientMailboxGuardTests(SharedServer server)
    {
        _server = server;
    }

    /// <summary>
    /// Each has its own reason: outlook_health asks for the mailboxes and the search index, list_accounts asks for the accounts
    /// and starts an Outlook that is closed, and list_folders and find_folder walk the folders of every mailbox.
    /// </summary>
    [Theory]
    [InlineData("outlook_health")]
    [InlineData("list_accounts")]
    [InlineData("list_folders")]
    [InlineData("find_folder")]
    public async Task AnUndeclaredClient_RefusesEveryTool_ThatAlwaysReachesOutlook(string tool)
    {
        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => _server.Client.CallToolAsync(tool, new { }));

        // The refusal names the tool and the way out, so that whoever meets it marks the test and keeps the check.
        Assert.Contains(tool, refused.Message, StringComparison.Ordinal);
        Assert.Contains("Category=Live", refused.Message, StringComparison.Ordinal);
        Assert.Contains(nameof(McpStdioClient.OutlookReachingToolsAllowed), refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task AnUndeclaredClient_StillCallsToolsWhoseArgumentsAreRefusedBeforeAnyComWork()
    {
        // It goes by the tool's name. A tool that can be refused before Outlook is asked has to go through, because the tests
        // without Outlook are built on those refusals.
        JsonElement result = await _server.Client.CallToolAsync("thread", new { });

        Assert.Equal("InvalidArgument", result.GetProperty("error").GetProperty("type").GetString());
    }
}
