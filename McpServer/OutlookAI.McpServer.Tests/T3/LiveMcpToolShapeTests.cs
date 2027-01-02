// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The answers of the tools that read, over the wire on real data. Each test has a server of its own, because hit ids hold in
/// the session that gave them. It may start Outlook. What it prints is counts and times, never anything of a mail.
/// </summary>
[Trait("Category", "Live")]
[Collection(LiveCollections.McpToolShape)]
public sealed class LiveMcpToolShapeTests
{
    private readonly ITestOutputHelper _output;
    private readonly LiveTestSettings _settings;

    public LiveMcpToolShapeTests(ITestOutputHelper output)
    {
        _output = output;
        _settings = LiveTestSettings.Load();
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "GeneratedPopulation")]
    public async Task Search_Read_SaveAttachment_Thread_Answers_OverRealStdio()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(6));

        // --- search: hits with ids, and what the check of new mail did.
        JsonElement search = await client.CallWhenReadyAsync("search", new
        {
            query = _settings.ProbeTerm,
            top = 10,
        });
        JsonElement hits = search.GetProperty("hits");
        Assert.True(hits.GetArrayLength() >= 1, "probe term must hit");
        JsonElement firstIndexHit = hits.EnumerateArray()
            .First(h => h.GetProperty("source").GetString() == "index");
        string hitId = firstIndexHit.GetProperty("id").GetString()!;
        Assert.Matches("^h[0-9]+$", hitId);
        Assert.False(string.IsNullOrEmpty(firstIndexHit.GetProperty("store").GetString()));
        Assert.True(search.GetProperty("indexElapsedMs").GetInt64() >= 0);
        JsonElement sweep = search.GetProperty("sweep");
        Assert.True(sweep.GetProperty("performed").GetBoolean(), "gap sweep must run live");
        Assert.True(sweep.GetProperty("foldersSwept").GetInt32() >= 1);
        _output.WriteLine($"search: hits={hits.GetArrayLength()} indexMs={search.GetProperty("indexElapsedMs").GetInt64()} "
            + $"sweepMs={sweep.GetProperty("elapsedMs").GetInt64()} folders={sweep.GetProperty("foldersSwept").GetInt32()}");

        // --- read, on the first hit from the index.
        JsonElement read = await client.CallToolAsync("read", new { id = hitId, max_body_chars = 1500 });
        Assert.True(read.GetProperty("entryId").GetString()!.Length >= 48);
        Assert.True(read.TryGetProperty("body", out _));
        Assert.True(read.GetProperty("bodyTotalChars").GetInt64() >= 0);
        Assert.True(read.TryGetProperty("bodyTruncated", out _));
        Assert.True(read.TryGetProperty("recipients", out JsonElement recipients));
        Assert.Equal(JsonValueKind.Array, recipients.ValueKind);
        Assert.True(read.TryGetProperty("attachments", out JsonElement attachments));
        Assert.Equal(JsonValueKind.Array, attachments.ValueKind);
        _output.WriteLine($"read: locatedVia={read.GetProperty("locatedVia").GetString()} bodyChars={read.GetProperty("bodyTotalChars").GetInt64()}");

        // --- thread, by the hit's conversation id, or by the mail where it has none.
        object threadArgs = firstIndexHit.TryGetProperty("conversationId", out JsonElement conv)
            ? new { conversation_id = conv.GetString(), id = hitId, store_id = firstIndexHit.GetProperty("storeId").GetString() }
            : new { id = hitId };
        JsonElement thread = await client.CallWhenReadyAsync("thread", threadArgs);
        Assert.True(thread.GetProperty("hits").GetArrayLength() >= 1);
        string threadSource = thread.GetProperty("source").GetString()!;
        Assert.True(threadSource is "index" or "com");
        _output.WriteLine($"thread: source={threadSource} members={thread.GetProperty("hits").GetArrayLength()} ms={thread.GetProperty("elapsedMs").GetInt64()}");

        // --- save_attachment, of the first mail that has one.
        JsonElement withAttachments = await client.CallWhenReadyAsync("search", new
        {
            has_attachments = true,
            include_attachment_hits = false,
            top = 8,
        });
        string? savedPath = null;
        foreach (JsonElement hit in withAttachments.GetProperty("hits").EnumerateArray())
        {
            JsonElement candidate = await client.CallToolAsync("read", new
            {
                id = hit.GetProperty("id").GetString(),
                max_body_chars = 0,
            });
            if (candidate.TryGetProperty("error", out _))
            {
                continue;
            }

            if (candidate.GetProperty("attachments").GetArrayLength() >= 1)
            {
                int index = candidate.GetProperty("attachments")[0].GetProperty("index").GetInt32();
                JsonElement saved = await client.CallToolAsync("save_attachment", new
                {
                    id = hit.GetProperty("id").GetString(),
                    attachment_index = index,
                });
                if (saved.TryGetProperty("error", out JsonElement saveError))
                {
                    _output.WriteLine($"save_attachment skipped candidate: {saveError.GetProperty("type").GetString()}");
                    continue;
                }

                savedPath = saved.GetProperty("savedPath").GetString();
                Assert.NotNull(savedPath);
                try
                {
                    Assert.True(File.Exists(savedPath), "saved attachment must exist on disk");
                    Assert.Equal(new FileInfo(savedPath).Length, saved.GetProperty("sizeBytes").GetInt64());
                }
                finally
                {
                    File.Delete(savedPath); // out of a mail that is not the test's own
                }

                _output.WriteLine("save_attachment: file exists=true");
                break;
            }
        }

        Assert.True(savedPath != null, "no mail whose attachment could be saved");

        // --- The server ends with its client, so that no chat leaves one behind.
        Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "server must exit on stdin close");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public async Task Status_Accounts_Folders_Answers_OverRealStdio()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(6), environment: null, McpStdioClient.OutlookReachingToolsAllowed);

        // --- outlook_health: what the index holds, per mailbox.
        JsonElement status = await client.CallToolAsync("outlook_health", new { });
        JsonElement index = status.GetProperty("index");
        Assert.True(index.GetProperty("provider").GetString() is "OleDb" or "AdodbCom");
        Assert.True(index.TryGetProperty("newestIndexedUtc", out _));
        Assert.True(index.GetProperty("perStore").GetArrayLength() >= _settings.IndexedStores.Count);
        Assert.True(status.GetProperty("advice").GetArrayLength() >= 1);
        _output.WriteLine($"outlook_health: perStore={index.GetProperty("perStore").GetArrayLength()}");

        // --- list_accounts: every account, and the shared mailboxes marked as such.
        JsonElement accounts = await client.CallToolAsync("list_accounts", new { });
        Assert.Equal(_settings.ExpectedStoreDisplayNames.Count, accounts.GetProperty("accounts").GetArrayLength());
        JsonElement stores = accounts.GetProperty("stores");
        Assert.True(stores.GetArrayLength() >= _settings.ExpectedStoreDisplayNames.Count + _settings.ExpectedDelegateStoreDisplayNames.Count);
        int delegates = 0;
        foreach (JsonElement store in stores.EnumerateArray())
        {
            Assert.False(string.IsNullOrEmpty(store.GetProperty("displayName").GetString()));
            Assert.True(store.TryGetProperty("locallySearchable", out _));
            Assert.True(store.TryGetProperty("onlineOnly", out _));
            if (store.GetProperty("isDelegate").GetBoolean())
            {
                delegates++;
            }
        }

        _output.WriteLine($"list_accounts: stores={stores.GetArrayLength()} delegates={delegates}");
        Assert.Equal(_settings.ExpectedDelegateStoreDisplayNames.Count, delegates);

        // --- list_folders of the hub.
        JsonElement folders = await client.CallToolAsync("list_folders", new
        {
            store_id = WireIds.StoreId(_settings.TestHubStoreDisplayName),
        });
        JsonElement storeFolders = folders.GetProperty("stores")[0].GetProperty("folders");
        Assert.True(storeFolders.GetArrayLength() >= 1);
        Assert.False(string.IsNullOrEmpty(storeFolders[0].GetProperty("path").GetString()));
        Assert.Equal(JsonValueKind.False, folders.GetProperty("truncated").ValueKind);
        Assert.True(folders.GetProperty("folderTotal").GetInt32() >= storeFolders.GetArrayLength());
        _output.WriteLine($"list_folders: folders={storeFolders.GetArrayLength()} total={folders.GetProperty("folderTotal").GetInt32()}");

        // offset=1 gives the same list without its first folder.
        JsonElement page1 = await client.CallToolAsync("list_folders", new
        {
            store_id = WireIds.StoreId(_settings.TestHubStoreDisplayName),
            offset = 1,
        });
        Assert.Equal(1, page1.GetProperty("offset").GetInt32());
        Assert.Equal(
            storeFolders[1].GetProperty("path").GetString(),
            page1.GetProperty("stores")[0].GetProperty("folders")[0].GetProperty("path").GetString());
        _output.WriteLine("list_folders offset paging: wire-consistent");

        Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "server must exit on stdin close");
    }
}
