// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A refused search as an agent receives it (question 260): an error with its text, and beside it what a program can go by.</summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchToolRefusalTests
{
    private static async Task<JsonElement> Answer(MailService service, bool isError)
    {
        CallToolResult result = await OutlookTools.GuardAsync(CancellationToken.None, () => service.Search(Request()));
        Assert.Equal(isError, result.IsError == true);
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        return parsed.RootElement.Clone();
    }

    [Fact]
    public async Task ARefusedSearch_IsAnError_WithTheRepairReadyToPassOn()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();

        JsonElement first = await Answer(service, isError: true);
        JsonElement error = first.GetProperty("error");
        Assert.Equal(
            ("SearchRefused", "behind", "unchanged"),
            (error.GetProperty("type").GetString(), error.GetProperty("reason").GetString(), error.GetProperty("outcome").GetString()));
        Assert.StartsWith("No answer, because mail could be missing from it: ", error.GetProperty("message").GetString(), StringComparison.Ordinal);

        // The search has waited for that, so there is no time after which it is to be called again.
        Assert.Contains(" Search again later.", error.GetProperty("message").GetString(), StringComparison.Ordinal);
        Assert.False(error.TryGetProperty("retryAfterSeconds", out _));

        world.StaysOut(service);
        JsonElement refused = (await Answer(service, isError: true)).GetProperty("refused");
        Assert.Equal(("unreadableMails", "Inbox", 6, 5, 1), (
            refused.GetProperty("reason").GetString(), refused.GetProperty("folder").GetString(), refused.GetProperty("inOutlook").GetInt32(),
            refused.GetProperty("inIndex").GetInt32(), refused.GetProperty("mailsInAll").GetInt32()));
        Assert.Equal("Damaged offer", refused.GetProperty("mails")[0].GetProperty("subject").GetString());

        JsonElement repair = refused.GetProperty("repair");
        Assert.Equal((SearchFixNames.Tool, true), (repair.GetProperty("tool").GetString(), repair.GetProperty("needsUsersYes").GetBoolean()));
        Assert.Equal((SearchFixNames.MoveUnreadableMail, inbox.Id), (
            repair.GetProperty("arguments").GetProperty("fix").GetString(), repair.GetProperty("arguments").GetProperty("folder_id").GetString()));
        Assert.True(refused.GetProperty("leaveOut").GetProperty("arguments").GetProperty("other_fix_refused").GetBoolean());
        Assert.False(refused.TryGetProperty("hits", out _));
    }

    [Fact]
    public async Task AnAnswer_CarriesNoRefusal_AndNamesTheMailboxItLeftOut()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        Mailbox archive = world.DataFile("Archive", indexedFrom: @"C:\Old\Archive.pst");
        archive.Holding(world, "Inbox", 5);
        using MailService service = world.Service(new LeftOutInMemory(archive));

        JsonElement answer = await Answer(service, isError: false);
        Assert.False(answer.TryGetProperty("refused", out _));
        Assert.False(answer.TryGetProperty("error", out _));
        Assert.Equal(1, answer.GetProperty("hits").GetArrayLength());
        JsonElement named = answer.GetProperty("notSearched")[0];
        Assert.Equal(("Archive", archive.Id, "notInTheIndex"), (
            named.GetProperty("store").GetString(), named.GetProperty("storeId").GetString(), named.GetProperty("reason").GetString()));
        Assert.StartsWith("2026-06-28T12:00:00", named.GetProperty("since").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task AnotherError_HasNoRefusedPart()
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(CancellationToken.None, () => throw new ArgumentException("query is empty"));
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        Assert.False(parsed.RootElement.TryGetProperty("refused", out _));
    }
}
