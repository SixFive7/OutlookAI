// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// What the tests over the wire read of a tool: its entry in the list, the type of an argument, its answer as it came, and the
/// JSON in that answer. They import it with <c>using static</c>. No tool is named here and nothing is declared to
/// <see cref="McpStdioClient"/>: <c>T1/LiveTierInventoryTests</c> looks for both in the compiled code of the test classes.
/// </summary>
internal static class ToolShapes
{
    /// <summary>The entry of a tool in <c>tools/list</c>, a copy that outlives the answer it came in.</summary>
    public static async Task<JsonElement> GetToolAsync(McpStdioClient client, string name)
    {
        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == name)
            {
                return tool.Clone();
            }
        }

        throw new InvalidOperationException($"tool '{name}' is not advertised");
    }

    /// <summary>
    /// The type of an argument as its schema gives it: <c>string</c>, <c>integer</c>, <c>object</c>, and <c>string[]</c> for a list
    /// of texts. One that may be null has <c>null</c> beside its type, which is left out here.
    /// </summary>
    public static string TypeOf(JsonElement argument)
    {
        JsonElement type = argument.GetProperty("type");
        string name = type.ValueKind == JsonValueKind.Array
            ? type.EnumerateArray().Select(t => t.GetString()!).First(t => t != "null")
            : type.GetString()!;
        return name == "array" ? TypeOf(argument.GetProperty("items")) + "[]" : name;
    }

    /// <summary>The <c>result</c> of a tool call as the server sent it, an error too.</summary>
    public static async Task<JsonElement> CallRawAsync(McpStdioClient client, string tool, object arguments)
    {
        JsonElement envelope = await client.RoundTripAsync("tools/call", new { name = tool, arguments });
        return envelope.GetProperty("result");
    }

    /// <summary>The JSON in the answer of a tool.</summary>
    public static JsonElement PayloadOf(JsonElement result)
    {
        string text = result.GetProperty("content")[0].GetProperty("text").GetString()!;
        return JsonDocument.Parse(text).RootElement;
    }
}
