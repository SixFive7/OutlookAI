// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The report of <c>outlook_health</c> over the wire. It asks the machine's own Outlook for the mailboxes and the Windows Search
/// index for the newest mail of each, so these tests are live. They hold in any state of the machine.
/// </summary>
[Collection(LiveCollections.McpToolShape)]
[Trait("Category", "Live")]
public sealed class OutlookHealthLiveToolShapeTests
{
    private static Task<McpStdioClient> StartAsync()
    {
        return McpStdioClient.StartAndInitializeAsync(
            timeout: null, environment: null, McpStdioClient.OutlookReachingToolsAllowed);
    }

    /// <summary>What it says of the index, with one that holds mail, one that holds none, and none that answers.</summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Writes", "Nothing")]
    public async Task OutlookHealth_CarriesTheFreshnessBlock_WithOrWithoutAnIndex()
    {
        await using McpStdioClient client = await StartAsync();

        JsonElement result = await client.CallToolAsync("outlook_health", new { });

        // An index that cannot be reached is named in provider, and then there may be no advice. One that answers and holds no
        // mail is a problem, and has to be said as one: an unindexed test machine has such an index.
        JsonElement index = result.GetProperty("index");
        string provider = index.GetProperty("provider").GetString()!;
        Assert.False(string.IsNullOrWhiteSpace(provider));
        JsonElement outlook = result.GetProperty("outlook");
        Assert.True(outlook.GetProperty("running").ValueKind is JsonValueKind.True or JsonValueKind.False);
        Assert.True(outlook.TryGetProperty("installerMutexHeld", out _));
        if (!provider.StartsWith("unavailable", StringComparison.Ordinal))
        {
            bool indexHoldsMail = index.TryGetProperty("newestIndexedUtc", out JsonElement newest)
                && newest.ValueKind is not JsonValueKind.Null;
            if (indexHoldsMail)
            {
                Assert.True(result.GetProperty("advice").GetArrayLength() >= 1);
            }
            else
            {
                Assert.Equal("degraded", result.GetProperty("status").GetString());
                Assert.Contains(
                    result.GetProperty("problems").EnumerateArray(),
                    p => p.GetString()?.Contains("holds NO mail", StringComparison.Ordinal) == true);
            }
        }
    }

    /// <summary>
    /// The whole report. outlook_health never starts Outlook, and where something does not work it says so instead of failing, so
    /// the report is complete on any machine.
    /// </summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Writes", "Nothing")]
    public async Task OutlookHealth_OnAnyMachine_ReturnsWellFormedReport()
    {
        await using McpStdioClient client = await StartAsync();

        JsonElement report = await client.CallToolAsync("outlook_health", new { });

        string status = report.GetProperty("status").GetString()!;
        Assert.True(status is "ok" or "degraded", $"unexpected status '{status}'");

        JsonElement outlook = report.GetProperty("outlook");
        bool running = outlook.GetProperty("running").GetBoolean();
        Assert.True(outlook.GetProperty("installerMutexHeld").ValueKind is JsonValueKind.True or JsonValueKind.False);

        // comConnected is asked at that moment, so it is never true of an Outlook that does not run. Whether Outlook shows a
        // window is only said of one that runs.
        bool comConnected = outlook.GetProperty("comConnected").GetBoolean();
        bool hasHeadless = outlook.TryGetProperty("headless", out JsonElement headless);
        if (!running)
        {
            Assert.False(comConnected, "comConnected=true while Outlook is not running (SF-1 regression)");
            Assert.False(hasHeadless && headless.ValueKind is not JsonValueKind.Null,
                "headless must be omitted when Outlook is not running");
        }
        else if (hasHeadless)
        {
            Assert.True(headless.ValueKind is JsonValueKind.True or JsonValueKind.False);
        }

        JsonElement index = report.GetProperty("index");
        Assert.False(string.IsNullOrWhiteSpace(index.GetProperty("provider").GetString()));
        Assert.False(string.IsNullOrWhiteSpace(index.GetProperty("wSearchStartMode").GetString()));

        JsonElement audit = report.GetProperty("audit");
        Assert.False(string.IsNullOrWhiteSpace(audit.GetProperty("path").GetString()));
        Assert.True(audit.GetProperty("writable").ValueKind is JsonValueKind.True or JsonValueKind.False);

        JsonElement tuning = report.GetProperty("tuning");
        Assert.True(tuning.GetProperty("managed").ValueKind is JsonValueKind.True or JsonValueKind.False);

        // Which search Outlook's own window uses, as it is in force. It is there on a PC where the add-in never ran too.
        string? uiSearchBackend = tuning.GetProperty("uiSearchBackend").GetString();
        Assert.True(uiSearchBackend is "local" or "server-assisted",
            $"unexpected tuning.uiSearchBackend '{uiSearchBackend}'");

        // Always there, also on a machine without RegisterAI.
        JsonElement registration = report.GetProperty("registration");
        Assert.False(string.IsNullOrWhiteSpace(registration.GetProperty("runningFrom").GetString()));

        // It has to say what is wrong.
        if (status == "degraded")
        {
            Assert.True(report.GetProperty("problems").GetArrayLength() > 0);
        }
    }

    /// <summary>
    /// <c>outlook_health</c> as a plain <c>tools/call</c>, and not marked as an error. What
    /// <see cref="McpStdioConformanceTests"/> calls never reaches Outlook.
    /// </summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Writes", "Nothing")]
    public async Task OutlookHealth_IsCallableOverRawStdio_AndAnswersWithAStatus()
    {
        await using McpStdioClient client = await StartAsync();

        (JsonElement payload, bool isError) = await client.CallToolWithIsErrorAsync("outlook_health", new { });

        Assert.False(isError, "outlook_health tool call reported isError=true.");
        string? status = payload.GetProperty("status").GetString();
        Assert.True(status is "ok" or "degraded", $"unexpected outlook_health status '{status}'");
    }
}
