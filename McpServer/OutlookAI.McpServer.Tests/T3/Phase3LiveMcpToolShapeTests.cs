// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// goto_folder, open_in_outlook and show_search_results over the wire, on the hub in a real Outlook. The test looks through an
/// Outlook session of its own whether the window is there, and closes only what the server opened for it.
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
    public async Task ShowMe_Answers_OverRealStdio()
    {
        string hub = _settings.TestHubStoreDisplayName;

        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(6),
            environment: null,
            McpStdioClient.OutlookReachingToolsAllowed);
        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);

        // --- goto_folder: the folder that Outlook shows is in the hub.
        JsonElement gone = await client.CallToolAsync("goto_folder", new { store_id = WireIds.StoreId(hub) });
        Assert.True(gone.GetProperty("displayed").GetBoolean());
        string? explorerPath = gone.GetProperty("explorerFolderPath").GetString();
        Assert.False(string.IsNullOrEmpty(explorerPath));
        Assert.StartsWith("\\\\" + hub, explorerPath!, StringComparison.OrdinalIgnoreCase);
        _output.WriteLine($"goto_folder: displayed=true pathInHub=true");

        // --- open_in_outlook: a mail of the hub gets a window, which is closed again. The mail comes from a search, or from
        // Outlook where the index does not hold the hub, because there the search is refused.
        string? mailId;
        if (LiveSearches.IndexHoldsTheHub(_settings))
        {
            // Not a test's own mail: one that was deleted can still be in the index.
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

        bool closed;
        string? closeError;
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
            closed = session.TryCloseInspectorByEntryId(entryId, out closeError);
        }

        Assert.True(closed, "the mail's window is still open: " + closeError);

        // --- show_search_results, with a word that no mail has.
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
        _output.WriteLine($"search cleared={session.TryClearSearch(out string? clearError)} {clearError}");

        // The note about other results has to be there exactly when outlook_health says that Outlook's own search asks the
        // mail server, whichever it is on this machine. T2/LiveUiSearchBackendTests tries both.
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
