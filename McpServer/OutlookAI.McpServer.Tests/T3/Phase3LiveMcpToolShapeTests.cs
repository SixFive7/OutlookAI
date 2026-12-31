// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// T3 live acceptance for the Phase-3 tools (v3.MD section 0.6): open_in_outlook,
/// goto_folder and show_search_results called over REAL stdio
/// MCP against the built server exe with golden-shape asserts. All UI targets the
/// test-hub store (S2/S5). The test uses its own COM session to verify/close windows
/// the server opened on its behalf (closing test-caused windows is allowed, S7) and to
/// clear the search UI afterwards. Output stays content-free for business stores (S4).
/// </summary>
[Trait("Category", "Live")]
[Collection(LiveCollections.McpToolShape)]
public sealed class Phase3LiveMcpToolShapeTests
{
    private readonly ITestOutputHelper _output;
    private readonly LiveTestSettings _settings;

    public Phase3LiveMcpToolShapeTests(ITestOutputHelper output)
    {
        _output = output;
        _settings = LiveTestSettings.Load();
    }

    [Fact]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "GeneratedPopulation")]
    public async Task ShowMe_GoldenShapes_OverRealStdio()
    {
        string hub = _settings.TestHubStoreDisplayName;

        // The session budget bounds EVERY read and write for this client's whole lifetime.
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(6),
            environment: null,
            McpStdioClient.OutlookReachingToolsAllowed);
        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);

        // --- goto_folder: golden shape + explorer folder path.
        JsonElement gone = await client.CallToolAsync("goto_folder", new { store_id = WireIds.StoreId(hub) });
        Assert.True(gone.GetProperty("displayed").GetBoolean());
        string? explorerPath = gone.GetProperty("explorerFolderPath").GetString();
        Assert.False(string.IsNullOrEmpty(explorerPath));
        Assert.StartsWith("\\\\" + hub, explorerPath!, StringComparison.OrdinalIgnoreCase);
        _output.WriteLine($"goto_folder: displayed=true pathInHub=true");

        // --- open_in_outlook: a hub mail, display it, verify + close the Inspector. Taken from a search; where the
        // index does not hold the hub, which refuses that search, by the EntryID Outlook gives.
        string? mailId;
        if (LiveSearches.IndexHoldsTheHub(_settings))
        {
            // Skip test artifacts: an earlier test's deleted item can still have its index row.
            JsonElement search = await client.CallWhenReadyAsync("search", new { store_id = WireIds.StoreId(hub), include_attachment_hits = false, top = 10 });
            mailId = search.GetProperty("hits").EnumerateArray()
                .Where(hit => !LiveOutlookTestMailer.MentionsSubjectTag(hit.TryGetProperty("subject", out JsonElement subject) ? subject.GetString() : null))
                .Select(hit => hit.GetProperty("id").GetString())
                .FirstOrDefault();
        }
        else
        {
            mailId = session.WalkStoreMailItems(hub).FirstOrDefault(mail => !LiveOutlookTestMailer.MentionsSubjectTag(mail.Subject))?.EntryId;
        }

        Assert.True(mailId != null, "no non-artifact hub mail for open_in_outlook");

        JsonElement opened = await client.CallToolAsync("open_in_outlook", new { id = mailId });
        Assert.True(opened.GetProperty("displayed").GetBoolean());
        string entryId = opened.GetProperty("entryId").GetString()!;
        Assert.True(entryId.Length >= 48, "open_in_outlook must return the real EntryID");

        try
        {
            bool inspectorSeen = false;
            for (int i = 0; i < 30 && !inspectorSeen; i++)
            {
                inspectorSeen = session.GetOpenInspectors()
                    .Any(x => x.EntryId != null && string.Equals(x.EntryId, entryId, StringComparison.OrdinalIgnoreCase));
                if (!inspectorSeen)
                {
                    await Task.Delay(500);
                }
            }

            Assert.True(inspectorSeen, "no Inspector for the opened EntryID within 15 s");
            _output.WriteLine("open_in_outlook: inspector verified for the requested EntryID");
        }
        finally
        {
            session.TryCloseInspectorByEntryId(entryId, out _);
        }

        // --- show_search_results: drive the search UI (nonsense query - nothing shown).
        JsonElement shown = await client.CallToolAsync("show_search_results", new
        {
            query = "OutlookAiMcpNoSuchTerm7391",
            scope = "current_folder",
            store_id = WireIds.StoreId(hub),
        });
        Assert.True(shown.GetProperty("displayed").GetBoolean());
        Assert.Equal("current_folder", shown.GetProperty("scope").GetString());
        _output.WriteLine("show_search_results: displayed=true scope echoed");
        await Task.Delay(500);
        session.TryClearSearch(out _);

        // --- D35 cross-assert over the SAME wire: the show_search_results advice must
        // exactly track health's effective tuning.uiSearchBackend (machine-agnostic:
        // whichever state the machine is in, advice presence has to match it; the
        // both-states flip proof is T2 LiveUiSearchBackendTests).
        JsonElement health = await client.CallToolAsync("outlook_health", new { });
        string? backend = health.GetProperty("tuning").GetProperty("uiSearchBackend").GetString();
        bool hasAdvice = shown.TryGetProperty("advice", out JsonElement advice)
            && advice.ValueKind == JsonValueKind.Array
            && advice.GetArrayLength() > 0;
        if (backend == "server-assisted")
        {
            Assert.True(hasAdvice, "server-assisted UI search must put the divergence advice on show_search_results");
            string note = advice.EnumerateArray().First().GetString()!;
            Assert.Contains("RECOMMENDED", note, StringComparison.Ordinal);
            Assert.Contains("server-assisted", note, StringComparison.Ordinal);
        }
        else
        {
            Assert.Equal("local", backend);
            Assert.False(hasAdvice, "local UI search must not carry the server-assisted advice");
        }

        _output.WriteLine($"show_search_results advice tracks uiSearchBackend={backend}: advicePresent={hasAdvice}");

        Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "server must exit on stdin close");
    }
}
