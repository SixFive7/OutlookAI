// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// What the descriptions of outlook_health, search and thread have to say. They are only read here, which reaches no Outlook;
/// <see cref="OutlookHealthLiveToolShapeTests"/> calls outlook_health.
/// </summary>
public sealed class Phase7CiToolShapeTests
{
    [Fact]
    public async Task ToolsList_AdvertisesOutlookHealth_AsReadOnly()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        JsonElement? healthTool = null;
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == "outlook_health")
            {
                healthTool = tool;
                break;
            }
        }

        Assert.True(healthTool != null, "the outlook_health tool must be advertised");
        string description = healthTool!.Value.GetProperty("description").GetString()!;

        // No answer says that it only reads and never starts Outlook, so an AI can learn that only here.
        Assert.Contains("read-only", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("NEVER starts", description, StringComparison.Ordinal);
        Assert.Contains("Outlook", description, StringComparison.Ordinal);
        Assert.Contains("index", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("audit", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("tuning", description, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task SearchAndThread_Descriptions_CarryHasMoreContract()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        var tools = list.GetProperty("result").GetProperty("tools").EnumerateArray()
            .ToDictionary(t => t.GetProperty("name").GetString()!, t => t);

        // search says it at top, the argument that cuts the list.
        string searchTop = tools["search"].GetProperty("inputSchema").GetProperty("properties")
            .GetProperty("top").GetProperty("description").GetString()!;
        Assert.Contains("truncated", searchTop, StringComparison.OrdinalIgnoreCase);

        Assert.Contains("truncated", tools["thread"].GetProperty("description").GetString()!, StringComparison.OrdinalIgnoreCase);
    }
}
