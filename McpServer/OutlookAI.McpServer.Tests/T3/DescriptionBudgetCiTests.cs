// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text;
using System.Text.Json;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// Holds the texts this server sends an AI app to the length that the app passes on.
/// <para>
/// Claude Code cuts a tool's <c>description</c> and the server's <c>instructions</c> at 2,048 UTF-16 code units
/// (<see cref="ClientTruncationBudget"/>). It cuts where the limit falls, in the middle of a word too, and puts
/// <see cref="ClientTruncationMarker"/> behind it. The model sees that and the server never does: no error, no message. So a
/// description that is too long looks right in the source and on the wire, while its last paragraphs, often the ones about
/// what went wrong and what to do, never reach the AI.
/// </para>
/// <para>
/// It does not cut the descriptions of parameters at any length, so those are measured and printed here and never fail.
/// Neither does a text that comes near the limit: a warning that stands there on every run is no longer read on the day that
/// it counts.
/// </para>
/// <para>
/// Measured on the wire and not in the source, because the descriptions are put together from parts that several tools share.
/// A new tool or parameter is found by itself. It needs neither Outlook nor the search index.
/// </para>
/// <para>
/// For somebody who writes another program that talks to the server: a stdin that comes from a file ends at once, and then the
/// server exits before it answers. The pipe has to stay open, as in <see cref="McpStdioClient"/>.
/// </para>
/// </summary>
public sealed class DescriptionBudgetCiTests
{
    /// <summary>
    /// The longest <c>instructions</c> and tool <c>description</c> that Claude Code passes on whole, in UTF-16 code units
    /// (<c>string.Length</c>).
    /// </summary>
    /// <remarks>
    /// <para>
    /// Measured with Claude Code 2.1.234 on Windows 11, on the request that it sends to the model. Its documentation says
    /// "truncates tool descriptions and server instructions at 2KB each", which leaves open what is counted:
    /// </para>
    /// <list type="bullet">
    /// <item><description>
    /// It counts per text, not per tool: whole tools of 17,411 and 20,172 bytes came through uncut.
    /// </description></item>
    /// <item><description>
    /// It counts UTF-16 code units, not bytes and not characters: 2,048 units of 6,004 UTF-8 bytes came through, and 3,000 units
    /// of 1,539 characters were cut. It never cuts a surrogate pair in two.
    /// </description></item>
    /// <item><description>
    /// 2,048 units come through whole, and 2,049 are cut.
    /// </description></item>
    /// <item><description>
    /// No limit on all tools together was met: 202 tools of 348,314 bytes came through in one request.
    /// </description></item>
    /// </list>
    /// <para>
    /// The MCP specification sets no such limit, other apps were not measured, and nothing tells a server when an app changes
    /// its own. So measure again when a new version of Claude Code might count per tool: a tool with a large schema would then
    /// lose a part of it with nobody told.
    /// </para>
    /// </remarks>
    internal const int ClientTruncationBudget = 2048;

    /// <summary>
    /// What Claude Code puts behind a text that it cut: U+2026 (the ellipsis character), a space and <c>[truncated]</c>, 13
    /// code units. It is added after the answer has left the server, so no test and no log here can see a cut. In a chat's
    /// record this is the text to search for.
    /// </summary>
    internal const string ClientTruncationMarker = "\u2026 [truncated]";

    /// <summary>The length at which a cut text reaches the model.</summary>
    internal static readonly int TruncatedStringLength = ClientTruncationBudget + ClientTruncationMarker.Length;

    /// <summary>The limit for a kind of text; null for one that is not cut, which is measured and never fails.</summary>
    private static int? BudgetFor(string surface) =>
        surface == "parameter" ? null : ClientTruncationBudget;

    private readonly ITestOutputHelper _output;

    public DescriptionBudgetCiTests(ITestOutputHelper output)
    {
        _output = output;
    }

    /// <summary>
    /// Every text on the wire is measured and printed: the <c>instructions</c>, each tool's <c>description</c> and each
    /// parameter's, at any depth of the <c>inputSchema</c>. Only the first two have a limit.
    /// </summary>
    [Fact]
    public async Task EveryDescriptionOnTheWire_FitsTheClientTruncationBudget()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        JsonElement toolsResult = await client.RoundTripAsync("tools/list", new { });

        IReadOnlyList<WireString> measured = CollectWireStrings(client.InitializeResult, toolsResult);

        // A search that finds no descriptions any more would pass for ever. The numbers are far below the real ones, so that
        // only a broken search fails here.
        Assert.Contains(measured, s => s.Surface == "instructions");
        Assert.True(
            measured.Count(s => s.Surface == "tool") >= 20,
            $"expected every advertised tool to carry a description; found {measured.Count(s => s.Surface == "tool")}");
        Assert.True(
            measured.Count(s => s.Surface == "parameter") >= 50,
            $"expected the parameter walk to reach the whole schema surface; found {measured.Count(s => s.Surface == "parameter")}");

        ReportTable(measured);

        // A text copied out of a chat's record that was cut there brings the marker with it, and it would then go to every
        // app. That is all this can find: a cut of our own text happens after it has left the server.
        List<WireString> carryingMarker = measured
            .Where(s => s.Text.Contains(ClientTruncationMarker, StringComparison.Ordinal))
            .ToList();

        Assert.True(
            carryingMarker.Count == 0,
            $"a shipped string contains the client's truncation marker (\"{ClientTruncationMarker}\"), "
            + "which means already-truncated text was copied back into source: "
            + string.Join(", ", carryingMarker.Select(s => $"{s.Surface} '{s.Label}'")));

        // Exactly the limit passes.
        List<WireString> overBudget = measured
            .Where(s => s.Budget is int budget && s.Measured > budget)
            .OrderByDescending(s => s.Measured - s.Budget!.Value)
            .ToList();

        Assert.True(overBudget.Count == 0, DescribeOverBudget(overBudget));
    }

    /// <summary>
    /// Prints every text's size, largest first, on a run that passes too: the numbers to hold against a new limit. UTF-8 bytes
    /// are there for an app that counts those.
    /// </summary>
    private void ReportTable(IReadOnlyList<WireString> measured)
    {
        _output.WriteLine(
            $"MCP description sizes, in UTF-16 code units (string.Length). Budget: {ClientTruncationBudget} "
            + "for the initialize instructions and each tool description (MEASURED Claude Code 2.1.234 "
            + "truncation, 2026-08-18). Parameter descriptions are measured and reported but have NO budget: "
            + "the same capture put 20,000 characters through one intact. UTF-8 bytes shown for information "
            + "only: the client never counts them.");
        _output.WriteLine(
            "If a cut ever happens it is invisible here and visible to the model: the string arrives as a "
            + $"{ClientTruncationBudget}-unit prefix plus the marker \"{ClientTruncationMarker}\", "
            + $"{TruncatedStringLength} units in total. That marker is what to grep a transcript for.");
        _output.WriteLine(string.Empty);

        IReadOnlyList<string> rows = TableRows(measured);
        foreach (string row in rows)
        {
            _output.WriteLine(row);
        }

        PublishToCiJobSummary(rows);
    }

    /// <summary>
    /// The size table as text, header first. One renderer for both channels, so the CI
    /// summary cannot drift from what the test log says.
    /// </summary>
    private static IReadOnlyList<string> TableRows(IReadOnlyList<WireString> measured)
    {
        var rows = new List<string> { $"{"units",6}  {"bytes",6}  {"budget",6}  surface     name" };

        foreach (WireString entry in measured.OrderByDescending(s => s.Measured).ThenBy(s => s.Label, StringComparer.Ordinal))
        {
            // "none" rather than a blank or a dash: a surface with no budget is a measured
            // fact about this client, not a column somebody forgot to fill in.
            string budget = entry.Budget is int b ? b.ToString(CultureInfo.InvariantCulture) : "none";
            rows.Add($"{entry.Measured,6}  {entry.Utf8Bytes,6}  {budget,6}  {entry.Surface,-10}  {entry.Label}");
        }

        return rows;
    }

    /// <summary>
    /// The size table only earns its keep if a PASSING run shows it, and `dotnet test` at its
    /// default verbosity shows a passing test's output nowhere at all. On GitHub Actions the
    /// job summary is the channel that does not need the whole suite switched to a verbose
    /// logger, so the table is written there when CI provides it - collapsed, because it is a
    /// record to consult and not a thing to act on. Purely additive and best-effort: no CI, or
    /// an unwritable summary file, changes nothing.
    /// </summary>
    private static void PublishToCiJobSummary(IReadOnlyList<string> rows)
    {
        string? summaryPath = Environment.GetEnvironmentVariable("GITHUB_STEP_SUMMARY");
        if (string.IsNullOrWhiteSpace(summaryPath))
        {
            return;
        }

        try
        {
            var summary = new StringBuilder();
            summary.AppendLine("<details><summary>MCP description sizes (UTF-16 code units)</summary>");
            summary.AppendLine();
            summary.AppendLine(
                $"Budget {ClientTruncationBudget} for the initialize instructions and each tool description "
                + "(measured Claude Code 2.1.234 truncation, 2026-08-18). Parameter descriptions are not cut "
                + "by the client at any length, so they are reported without a budget. The run fails only on "
                + "a string that would actually be truncated.");
            summary.AppendLine();
            summary.AppendLine("```");
            foreach (string row in rows)
            {
                summary.AppendLine(row);
            }

            summary.AppendLine("```");
            summary.AppendLine();
            summary.AppendLine("</details>");

            File.AppendAllText(summaryPath, summary.ToString());
        }
        catch (Exception)
        {
            // A diagnostic channel must never be able to fail a test run.
        }
    }

    private static string DescribeOverBudget(IReadOnlyList<WireString> overBudget)
    {
        var message = new StringBuilder();
        message.Append(overBudget.Count.ToString(CultureInfo.InvariantCulture));
        message.Append(overBudget.Count == 1 ? " description exceeds " : " descriptions exceed ");
        message.AppendLine("its budget, measured in UTF-16 code units:");

        foreach (WireString entry in overBudget)
        {
            // Only a text with a limit comes here.
            int budget = entry.Budget!.Value;

            message.AppendLine(
                $"  {entry.Surface} '{entry.Label}': {entry.Measured} units "
                + $"({entry.Utf8Bytes} UTF-8 bytes, which the client never counts) - "
                + $"{entry.Measured - budget} OVER the MEASURED client cap of {budget}. Claude Code cuts "
                + "this silently and mid-sentence, and everything past the cut never reaches the model. "
                + $"The cut would land at: \"...{Excerpt(entry.Text, budget)}\"");
        }

        message.AppendLine("Shorten the description, or move the detail into the tool's runtime payload");
        message.Append("(advice/scope/sweep blocks) or onto per-parameter descriptions, which carry their own budget.");
        return message.ToString();
    }

    /// <summary>Where the cut falls: the 40 code units on either side of it, of a text that is longer than the limit.</summary>
    private static string Excerpt(string text, int budget)
    {
        int start = Math.Max(0, budget - 40);
        int end = Math.Min(text.Length, budget + 40);
        return (text[start..budget] + " | " + text[budget..end]).ReplaceLineEndings(" ");
    }

    /// <summary>The three kinds of text, from the server's own answers, so that a new tool or parameter is in it by itself.</summary>
    private static IReadOnlyList<WireString> CollectWireStrings(JsonElement initializeResult, JsonElement toolsResult)
    {
        var collected = new List<WireString>();

        // The server's instructions, which an app puts into every chat.
        if (initializeResult.TryGetProperty("instructions", out JsonElement instructions)
            && instructions.ValueKind == JsonValueKind.String)
        {
            collected.Add(new WireString("instructions", "initialize.instructions", instructions.GetString()!));
        }

        foreach (JsonElement tool in toolsResult.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            string name = tool.GetProperty("name").GetString()!;

            // The tool's description.
            if (tool.TryGetProperty("description", out JsonElement toolDescription)
                && toolDescription.ValueKind == JsonValueKind.String)
            {
                collected.Add(new WireString("tool", name, toolDescription.GetString()!));
            }

            // The descriptions in its schema, at any depth.
            if (tool.TryGetProperty("inputSchema", out JsonElement inputSchema))
            {
                CollectSchemaDescriptions(inputSchema, name, collected);
            }
        }

        return collected;
    }

    /// <summary>Goes into nested parameters too: manage_signature's <c>default_for</c> is an object with described members.</summary>
    private static void CollectSchemaDescriptions(JsonElement schema, string path, List<WireString> into)
    {
        if (schema.ValueKind != JsonValueKind.Object)
        {
            return;
        }

        if (schema.TryGetProperty("description", out JsonElement description)
            && description.ValueKind == JsonValueKind.String)
        {
            into.Add(new WireString("parameter", path, description.GetString()!));
        }

        if (schema.TryGetProperty("properties", out JsonElement properties)
            && properties.ValueKind == JsonValueKind.Object)
        {
            foreach (JsonProperty property in properties.EnumerateObject())
            {
                CollectSchemaDescriptions(property.Value, path + "." + property.Name, into);
            }
        }

        if (schema.TryGetProperty("items", out JsonElement items))
        {
            CollectSchemaDescriptions(items, path + "[]", into);
        }

        if (schema.TryGetProperty("additionalProperties", out JsonElement additional))
        {
            CollectSchemaDescriptions(additional, path + ".*", into);
        }

        foreach (string keyword in new[] { "anyOf", "oneOf", "allOf" })
        {
            if (!schema.TryGetProperty(keyword, out JsonElement branch) || branch.ValueKind != JsonValueKind.Array)
            {
                continue;
            }

            int index = 0;
            foreach (JsonElement alternative in branch.EnumerateArray())
            {
                CollectSchemaDescriptions(alternative, $"{path}.{keyword}[{index++}]", into);
            }
        }

        foreach (string keyword in new[] { "$defs", "definitions" })
        {
            if (!schema.TryGetProperty(keyword, out JsonElement defs) || defs.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            foreach (JsonProperty definition in defs.EnumerateObject())
            {
                CollectSchemaDescriptions(definition.Value, $"{path}.{keyword}.{definition.Name}", into);
            }
        }
    }

    /// <summary>One measured string from the wire.</summary>
    private sealed record WireString(string Surface, string Label, string Text)
    {
        /// <summary>Printed only: Claude Code does not count bytes.</summary>
        public int Utf8Bytes => Encoding.UTF8.GetByteCount(Text);

        /// <summary>
        /// The size that counts, in UTF-16 code units: <c>string.Length</c> counts those in C# and in the app's own JavaScript.
        /// </summary>
        public int Measured => Text.Length;

        /// <summary>The limit that holds for it; null when there is none.</summary>
        public int? Budget => BudgetFor(Surface);
    }
}
