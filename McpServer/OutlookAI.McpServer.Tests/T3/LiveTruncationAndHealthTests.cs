// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// Two things over the wire on a real machine: truncated says exactly whether there are more hits than were asked for, on the hub,
/// which holds fewer than a hundred mails; and outlook_health reports the version of Outlook and its settings.
/// </summary>
[Trait("Category", "Live")]
[Collection(LiveCollections.McpToolShape)]
public sealed class LiveTruncationAndHealthTests
{
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "SmallHubStore")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public async Task Search_TopOne_OnHubStore_SetsTruncated_AndTopHundredDoesNot()
    {
        LiveTestSettings settings = LiveTestSettings.Load();
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(6));

        // The hub has more than one mail, so one hit is not all.
        JsonElement capped = await client.CallWhenReadyAsync("search", new
        {
            store_id = WireIds.StoreId(settings.TestHubStoreDisplayName),
            top = 1,
        });

        Assert.Equal(1, capped.GetProperty("hits").GetArrayLength());
        Assert.True(capped.GetProperty("truncated").GetBoolean(),
            "top=1 on the multi-item hub store must report truncated=true");
        // The advice says what to do about it.
        bool adviceMentionsTop = capped.GetProperty("advice").EnumerateArray()
            .Any(a => a.GetString()!.Contains("top", StringComparison.OrdinalIgnoreCase));
        Assert.True(adviceMentionsTop, "truncated results must carry raise-top/narrow advice");

        // A hundred is more than the hub holds.
        JsonElement uncapped = await client.CallWhenReadyAsync("search", new
        {
            store_id = WireIds.StoreId(settings.TestHubStoreDisplayName),
            top = 100,
        });

        // With another number the failure says where the hits came from, in counts, never with a subject.
        JsonElement hits = uncapped.GetProperty("hits");
        int hubCount = hits.GetArrayLength();
        Assert.True(hubCount >= 2 && hubCount <= 99,
            $"top=100 on the hub returned {hubCount} hit(s), expected 2-99 - by store|source|folder|itemClass: {DescribeHitShape(hits)}");
        Assert.False(uncapped.GetProperty("truncated").GetBoolean(),
            "the whole hub corpus fits in top=100 - truncated must be false");
    }

    /// <summary>The hits counted by mailbox, source, folder and kind of item, without a subject.</summary>
    private static string DescribeHitShape(JsonElement hits) =>
        string.Join(", ", hits.EnumerateArray()
            .GroupBy(h => $"{Field(h, "store")}|{Field(h, "source")}|{Field(h, "folder")}|{Field(h, "itemClass")}", StringComparer.Ordinal)
            .OrderByDescending(g => g.Count())
            .Select(g => $"{g.Key}={g.Count()}"));

    private static string Field(JsonElement hit, string name) =>
        hit.TryGetProperty(name, out JsonElement value) && value.ValueKind == JsonValueKind.String
            ? value.GetString() ?? "?"
            : "?";

    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Writes", "Nothing")]
    public async Task Health_OverStdio_OnThisMachine_HasOutlookVersionAndTuning()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            timeout: null, environment: null, McpStdioClient.OutlookReachingToolsAllowed);

        JsonElement report = await client.CallToolAsync("outlook_health", new { });

        // What holds on this machine whether Outlook runs or not. tuning.managed is true where the add-in has run.
        Assert.StartsWith("16.", report.GetProperty("outlook").GetProperty("version").GetString(), StringComparison.Ordinal);
        Assert.Equal("automatic", report.GetProperty("index").GetProperty("wSearchStartMode").GetString());
        Assert.True(report.GetProperty("audit").GetProperty("writable").GetBoolean());
        Assert.True(report.GetProperty("tuning").GetProperty("managed").GetBoolean());
    }
}
