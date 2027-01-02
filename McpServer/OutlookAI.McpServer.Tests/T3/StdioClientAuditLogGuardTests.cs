// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// <see cref="McpStdioClient"/> refuses a call for which the server would write or read the machine's real audit log, unless the
/// test declared that it reaches the machine's own data.
/// <para>
/// A test here that fails leaves nothing in that log: the ids it sends are refused by the server too, before it writes or reads
/// anything. The id of a real mail, which the server would write down, is only given to the check itself, without a server.
/// </para>
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class StdioClientAuditLogGuardTests
{
    private readonly SharedServer _server;

    public StdioClientAuditLogGuardTests(SharedServer server)
    {
        _server = server;
    }

    [Fact]
    public async Task AnUndeclaredClient_RefusesADiscardWhoseIdIsNotAHitId_BeforeSendingIt()
    {
        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => _server.Client.CallToolAsync("discard_draft", new { id = "not-a-hit-id" }));

        // The refusal names the tool, the log and the way out, so that whoever meets it moves the test and keeps the check.
        Assert.Contains("discard_draft", refused.Message, StringComparison.Ordinal);
        Assert.Contains("audit log", refused.Message, StringComparison.Ordinal);
        Assert.Contains("T1", refused.Message, StringComparison.Ordinal);
        Assert.Contains(nameof(McpStdioClient.OutlookReachingToolsAllowed), refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task AnUndeclaredClient_RefusesAuditLog_BeforeSendingIt()
    {
        // The server itself refuses a hit id here, so the real log is not read even if this client sent the call.
        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => _server.Client.CallToolAsync("audit_log", new { entry_id = "h12" }));

        Assert.Contains("audit_log", refused.Message, StringComparison.Ordinal);
        Assert.Contains("audit log", refused.Message, StringComparison.Ordinal);
        Assert.Contains(nameof(McpStdioClient.OutlookReachingToolsAllowed), refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task AnUndeclaredClient_StillSendsADiscardOfAHitId()
    {
        // A new server knows no hit, so this call ends before anything is written. Tests without Outlook are built on that.
        JsonElement result = await _server.Client.CallToolAsync("discard_draft", new { id = "h424242" });

        Assert.Equal("InvalidArgument", result.GetProperty("error").GetProperty("type").GetString());
    }

    [Theory]
    [InlineData("discard_draft", "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA", true)]
    [InlineData("discard_draft", "00000000ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789", true)]
    [InlineData("discard_draft", "not-a-hit-id", true)]
    [InlineData("discard_draft", "h424242", false)]
    [InlineData("discard_draft", "h1", false)]
    [InlineData("discard_draft", "", false)]
    [InlineData("discard_draft", "   ", false)]
    [InlineData("update_draft", "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA", false)]
    public void ThePredicate_RefusesExactlyTheCallsTheServerAuditsWithoutOutlook(string tool, string id, bool refused)
    {
        JsonElement arguments = JsonSerializer.SerializeToElement(new { id });

        Assert.Equal(refused, McpStdioClient.DescribeAuditLogContact(tool, arguments) != null);
    }

    [Fact]
    public void ThePredicate_IgnoresACallWithNoArguments()
    {
        Assert.Null(McpStdioClient.DescribeAuditLogContact("discard_draft", default));
    }

    [Fact]
    public void ThePredicate_RefusesToDeleteASignature_WhateverItIsCalled()
    {
        static string? Said(object arguments) => McpStdioClient.DescribeAuditLogContact("manage_signature", JsonSerializer.SerializeToElement(arguments));

        Assert.NotNull(Said(new { action = "delete", name = "OutlookAI-NoSuchSignature-424242" }));
        Assert.NotNull(Said(new { action = "Delete", name = "OutlookAI-NoSuchSignature-424242" }));

        // These are refused by the server before it does anything.
        Assert.Null(Said(new { action = "delete", name = "X", default_for = new { scope = "new" } }));
        Assert.Null(Said(new { action = "destroy", name = "X" }));
    }

    [Fact]
    public void ThePredicate_RefusesAuditLog_WhateverItsArguments()
    {
        // By its name alone: which arguments the server accepts is not for this client to judge.
        Assert.NotNull(McpStdioClient.DescribeAuditLogContact("audit_log", default));
        Assert.NotNull(McpStdioClient.DescribeAuditLogContact("audit_log", JsonSerializer.SerializeToElement(new { top = 1 })));
        Assert.NotNull(McpStdioClient.DescribeAuditLogContact("audit_log", JsonSerializer.SerializeToElement(new { entry_id = "h12" })));
    }
}
