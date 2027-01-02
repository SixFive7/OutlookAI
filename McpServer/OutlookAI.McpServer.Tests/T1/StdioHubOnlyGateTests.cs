// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.TestAccountRun;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What the tests' MCP client may ask of the server on the Exchange VM's test account (<see cref="StdioHubOnlyGate"/>).</summary>
public sealed class StdioHubOnlyGateTests
{
    private static JsonElement Args(object arguments) => JsonSerializer.SerializeToElement(arguments);

    [Fact]
    public void ANewDraft_ComesFromTheHub_GoesToTheHub_AndCarriesTheTagAndTheMarker()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => null);
        Assert.Null(gate.RefusalFor("new_draft", Args(new { account = Hub, to = Hub, cc = Hub, subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = "real-mailbox@example.invalid", to = Hub, subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = Hub, to = "person@example.invalid", subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = Hub, to = Hub, bcc = "person@example.invalid", subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = Hub, to = Hub, subject = "no tag" })));
    }

    [Fact]
    public void AReplyToAHit_NeedsAHitThisClientSaw_ThisRunsAndFromTheHub()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => null);
        Assert.Contains("no search or thread result", gate.RefusalFor("reply_draft", Args(new { id = "h12" }))!, StringComparison.Ordinal);

        gate.Observe(Args(new
        {
            hits = new object[]
            {
                new { id = "h12", subject = Subject, store = Hub, fromAddress = Hub },
                new { id = "h13", subject = Subject, store = Hub, fromAddress = "person@example.invalid" },
                new { id = "h14", subject = "Real mail", store = Hub, fromAddress = Hub },
                new { id = "h15", subject = Subject, store = "real-mailbox@example.invalid", fromAddress = Hub },
            },
        }));

        Assert.Null(gate.RefusalFor("reply_draft", Args(new { id = "h12" })));
        Assert.Null(gate.RefusalFor("replyall_draft", Args(new { id = "h12", cc = Hub })));
        Assert.NotNull(gate.RefusalFor("replyall_draft", Args(new { id = "h12", cc = "person@example.invalid" })));
        Assert.NotNull(gate.RefusalFor("reply_draft", Args(new { id = "h13" })));
        Assert.Null(gate.RefusalFor("forward_draft", Args(new { id = "h13", to = Hub })));
        Assert.NotNull(gate.RefusalFor("forward_draft", Args(new { id = "h12", to = "person@example.invalid" })));
        Assert.NotNull(gate.RefusalFor("open_in_outlook", Args(new { id = "h14" })));
        Assert.NotNull(gate.RefusalFor("move_mail", Args(new { ids = new[] { "h12", "h15" }, folder = "x" })));
        Assert.Null(gate.RefusalFor("archive_mail", Args(new { ids = new[] { "h12" } })));
        Assert.Contains("EntryID", gate.RefusalFor("send", Args(new { id = "h12" }))!, StringComparison.Ordinal);
    }

    [Fact]
    public void AMove_GoesToAFolderOfTheHubAlone_AndAnIdThatIsNoFolderIdIsTheServersToRefuse()
    {
        string inHub = TestFolders.FolderId(Hub, "Inbox/Test folder");
        string elsewhere = TestFolders.FolderId("real-mailbox@example.invalid", "Inbox");
        StdioHubOnlyGate Gate(Func<string, string?> folderStore) => new(Check, (_, _, _) => null, folderStore);
        string? Move(StdioHubOnlyGate gate, string? folder) => gate.RefusalFor("move_mail", Args(new { ids = new[] { EntryId }, folder_id = folder }));
        StdioHubOnlyGate gate = Gate(hex => TestFolders.Describe(new object?[] { hex })?.StoreDisplayName);

        Assert.Null(Move(gate, inHub));
        Assert.StartsWith(StdioHubOnlyGate.Refused, Move(gate, elsewhere)!, StringComparison.Ordinal);
        Assert.StartsWith(StdioHubOnlyGate.Refused, Move(Gate(_ => null), inHub)!, StringComparison.Ordinal);
        Assert.Null(Move(gate, "made up"));
        Assert.Null(Move(gate, null));
    }

    [Fact]
    public void AnEntryId_IsJudgedByReadingTheItem_ASendAsMail()
    {
        List<(string Tool, bool AddressesMail)> asked = new();
        StdioHubOnlyGate gate = new(Check, (id, tool, addressesMail) =>
        {
            asked.Add((tool, addressesMail));
            return tool == "discard_draft" ? "judged no" : null;
        });

        Assert.Null(gate.RefusalFor("send", Args(new { id = EntryId, confirm_token = "t" })));
        Assert.Equal("judged no", gate.RefusalFor("discard_draft", Args(new { id = EntryId })));
        Assert.Equal(new[] { ("send", true), ("discard_draft", false) }, asked);
    }

    [Fact]
    public void ReadsAndToolsThatAddressNoMailPass_AndAToolNobodyJudgedIsRefused()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => "never asked");
        foreach (string tool in new[] { "search", "read", "thread", "list_accounts", "list_folders", "list_signatures", "outlook_health", "audit_log", "goto_folder", "show_search_results", "save_attachment", "find_folder", "wait_for_result" })
        {
            Assert.Null(gate.RefusalFor(tool, Args(new { })));
        }

        Assert.StartsWith(StdioHubOnlyGate.Refused, gate.RefusalFor("brand_new_tool", Args(new { }))!, StringComparison.Ordinal);
    }

    [Fact]
    public void ARepairOfTheSearch_IsRefused_BecauseASecondCallLikeTheFirstCarriesItOut()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => "never asked");
        foreach (object call in new object[]
                 {
                     new { fix = "keep_all_mail", store_id = "x" },
                     new { fix = "move_unreadable_mail", folder_id = "x", user_direction = "repair it" },
                     new { fix = "leave_mailbox_out", store_id = "x", undo = true },
                 })
        {
            Assert.StartsWith(StdioHubOnlyGate.Refused, gate.RefusalFor("fix_search", Args(call))!, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void CreateFolder_MakesAFolderOnlyInTheHub_AndLeavesAnUnopenableParentToTheServer()
    {
        // An Exchange folder's entry id, as the ID tests build one, and the folder ID the tools take for it.
        byte[] entryId = new byte[46];
        byte[] uid = { 0x02, 0x60, 0x47, 0xAA, 0x10, 0x20, 0x30, 0x40, 0x50, 0x60, 0x70, 0x80, 0x90, 0xA0, 0xB0, 0xC0 };
        Array.Copy(uid, 0, entryId, 4, 16);
        entryId[20] = 0x01;
        for (int i = 0; i < 16; i++)
        {
            entryId[22 + i] = (byte)(0xD0 + i);
        }

        entryId[43] = 0x2A;
        string parentId = OutlookAI.Core.Mapi.OutlookIds.FolderIdFromEntryId(entryId);
        string? askedFor = null;

        StdioHubOnlyGate inHub = new(Check, (_, _, _) => "never asked", hex => { askedFor = hex; return Hub; });
        Assert.Null(inHub.RefusalFor("create_folder", Args(new { parent_id = parentId, name = "x" })));
        Assert.Equal(Convert.ToHexString(entryId), askedFor);

        StdioHubOnlyGate elsewhere = new(Check, (_, _, _) => "never asked", _ => "real-mailbox@example.invalid");
        string? refusal = elsewhere.RefusalFor("create_folder", Args(new { parent_id = parentId, name = "x" }));
        Assert.StartsWith(StdioHubOnlyGate.Refused, refusal!, StringComparison.Ordinal);
        Assert.Contains("only in the hub", refusal, StringComparison.Ordinal);

        // A parent that nothing can open, or an id that is no folder ID, is left to the server, which refuses it.
        StdioHubOnlyGate unopenable = new(Check, (_, _, _) => "never asked", _ => null);
        Assert.Null(unopenable.RefusalFor("create_folder", Args(new { parent_id = parentId, name = "x" })));
        Assert.Null(elsewhere.RefusalFor("create_folder", Args(new { parent_id = "not-a-folder-id", name = "x" })));
    }

    [Theory]
    [InlineData("create")]
    [InlineData("update")]
    [InlineData("delete")]
    [InlineData("set_default")]
    [InlineData("")]
    public void ManageSignature_IsRefused_WhateverItsAction(string action)
    {
        // Office LTSC 2024 can carry a signature, and a default set on the test account, into the mailbox, where no sweep removes
        // it. The whole tool is refused, so that a new action gets no further either.
        StdioHubOnlyGate gate = new(Check, (_, _, _) => "never asked");
        string? refusal = gate.RefusalFor("manage_signature", Args(new { action, name = "OutlookAI-McpTest-x" }));
        Assert.NotNull(refusal);
        Assert.StartsWith(StdioHubOnlyGate.Refused, refusal!, StringComparison.Ordinal);
        Assert.Contains(LiveRunFilters.LocalSignatures, refusal!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TheClient_RefusesBeforeSending_UnderTheHubOnlyPosture()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => null);
        await using McpStdioClient client = McpStdioClient.Unstarted(StdioWritePosture.WritableHubOnly, outlookReachingToolsAllowed: true, gate);
        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.CallToolAsync("new_draft", new { account = Hub, to = "person@example.invalid", subject = Subject, body = "x", display = false }));
        Assert.StartsWith(RecipientAllowlist.Refused, refused.Message, StringComparison.Ordinal);

        await using McpStdioClient gateless = McpStdioClient.Unstarted(StdioWritePosture.WritableHubOnly, outlookReachingToolsAllowed: true);
        InvalidOperationException noGate = await Assert.ThrowsAsync<InvalidOperationException>(
            () => gateless.CallToolAsync("send", new { id = EntryId }));
        Assert.StartsWith(StdioHubOnlyGate.Refused, noGate.Message, StringComparison.Ordinal);
    }
}
