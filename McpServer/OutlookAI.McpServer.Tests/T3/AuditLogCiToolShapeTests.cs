// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// What only the wire shows of audit_log: that the tool is there, its arguments, and that the read-only mark reaches a client as
/// an MCP annotation.
/// <para>
/// These tests never call the tool. A server that a T3 test starts would read the real audit log of whoever runs the tests, and
/// <see cref="McpStdioClient"/> refuses to send such a call. What a call answers is held by <c>T1/AuditLogToolTests</c>, over a
/// log of its own.
/// </para>
/// </summary>
public sealed class AuditLogCiToolShapeTests
{
    [Fact]
    public async Task AuditLog_IsAnnotatedReadOnly_OnTheWire()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, "audit_log");
        Assert.True(
            tool.TryGetProperty("annotations", out JsonElement annotations),
            "audit_log carries no annotations on the wire: " + tool.GetRawText());

        // All four, because each says something different and a client may read any one of them.
        Assert.True(annotations.GetProperty("readOnlyHint").GetBoolean(), "readOnlyHint must be true");
        Assert.False(annotations.GetProperty("destructiveHint").GetBoolean(), "destructiveHint must be false");
        Assert.True(annotations.GetProperty("idempotentHint").GetBoolean(), "idempotentHint must be true");
        Assert.False(annotations.GetProperty("openWorldHint").GetBoolean(), "openWorldHint must be false");
    }

    [Fact]
    public async Task AuditLog_Schema_TakesTheFiveFilters_AndTheResumeToken_NoneRequired()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement schema = (await GetToolAsync(client, "audit_log")).GetProperty("inputSchema");
        string[] properties = schema.GetProperty("properties").EnumerateObject().Select(p => p.Name).OrderBy(n => n, StringComparer.Ordinal).ToArray();

        Assert.Equal(new[] { "after", "before", "entry_id", "operation", "resume_token", "top" }, properties);
        if (schema.TryGetProperty("required", out JsonElement required))
        {
            Assert.Empty(required.EnumerateArray());
        }

        Assert.Equal("integer", schema.GetProperty("properties").GetProperty("top").GetProperty("type").GetString());
    }

    [Fact]
    public async Task AuditLog_Description_SaysReadOnly_AndHowToFollowAnItem()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        string description = (await GetToolAsync(client, "audit_log")).GetProperty("description").GetString()!;

        // The read-only promise in words, for a client that ignores annotations.
        Assert.Contains("Read-only", description, StringComparison.Ordinal);
        Assert.Contains("never starts or touches Outlook", description, StringComparison.Ordinal);

        // The two uses a model has to be told about: a change of which the outcome is not known, and an item that got
        // another EntryID.
        Assert.Contains("outcome \"unknown\"", description, StringComparison.Ordinal);
        Assert.Contains("newEntryId", description, StringComparison.Ordinal);
        Assert.Contains("truncated=true", description, StringComparison.Ordinal);

        // A tool that only reads has no outcome to explain.
        Assert.DoesNotContain("the error says in outcome", description, StringComparison.Ordinal);
    }
}
