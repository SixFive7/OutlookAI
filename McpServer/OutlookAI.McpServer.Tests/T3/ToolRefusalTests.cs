// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// A call that cannot work, as an AI app gets it back: an error of the tool, which the AI gets to read, of the kind
/// <c>InvalidArgument</c>, that says what is wrong with the call and that nothing was changed. Each of these comes before Outlook
/// is asked, so no Outlook is needed. The tests without the wire hold every rule of each tool; here is that its refusal arrives.
/// <para>
/// The refusal for an EntryID that the server did not make is not here: the server writes it into the machine's real audit log,
/// so <see cref="McpStdioClient"/> does not send such a call, and <c>T1/DraftValidationTests</c> has it.
/// </para>
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class ToolRefusalTests
{
    private readonly SharedServer _server;

    public ToolRefusalTests(SharedServer server)
    {
        _server = server;
    }

    [Theory]
    [InlineData("read", """{"id":"h999999"}""", "Unknown id 'h999999'")]
    // By its words: the id is refused with the same kind, and would hide that the index is not looked at.
    [InlineData("save_attachment", """{"id":"h1","attachment_index":0}""", "attachment_index")]
    [InlineData("thread", "{}", "conversation_id")]
    // The MCP package drops an argument that a tool does not have without a word, so this refusal is the server's own. An AI that
    // asked for a scan of every folder must not take an ordinary search for one.
    [InlineData("search", """{"query":"anything","exhaustive":true}""", "search no longer takes 'exhaustive'")]
    [InlineData("open_in_outlook", """{"id":"h424242"}""", "Unknown id 'h424242'")]
    [InlineData("goto_folder", """{"folder_id":" "}""", "folder_id")]
    [InlineData("show_search_results", """{"query":"term","scope":"everywhere"}""", "scope must be one of current_folder")]
    [InlineData("show_search_results", """{"query":"term","folder_id":"Inbox"}""", "find_folder")]
    [InlineData("show_search_results", """{"query":"term","folder":"Inbox"}""", "no longer takes 'folder'")]
    [InlineData("move_mail", """{"ids":[],"folder_id":"X"}""", "ids is required")]
    [InlineData("move_mail", """{"ids":["h1"],"folder_id":"  "}""", "folder_id is required")]
    [InlineData("move_mail", """{"ids":["h999999"],"folder_id":"Archive/2026"}""", "find_folder", "\"2026\"")]
    [InlineData("move_mail", """{"ids":["h999999"],"folder_id":"X","folder":"Inbox/Projects"}""", "no longer takes 'folder'", "find_folder")]
    [InlineData("move_mail", """{"ids":["h999999"],"folder_id":"X","create_folder":true}""", "no longer takes 'create_folder'", "create_folder(parent_id, name)")]
    [InlineData("move_mail", """{"ids":["h999999"],"folder_id":"X","store":"Mailbox"}""", "no longer takes 'store'", "folder_id names its store")]
    [InlineData("archive_mail", """{"ids":["h7","h7"]}""", "Duplicate id 'h7'")]
    [InlineData("new_draft", """{"account":" ","to":"a@b.example","subject":"s","body":"b"}""", "account is required")]
    [InlineData("new_draft", """{"account":"someone@example.com","to":" ; ","subject":"s","body":"b"}""", "to is required")]
    [InlineData("reply_draft", """{"id":"h424242","body":"b"}""", "Unknown id 'h424242'")]
    [InlineData("replyall_draft", """{"id":"h1","body":" "}""", "A body is required")]
    [InlineData("forward_draft", """{"id":"h1","body":"b","to":" , "}""", "to is required")]
    [InlineData("update_draft", """{"id":"h424242"}""", "Nothing to update: supply at least one of body / body_html / ")]
    // An empty list would take away every recipient.
    [InlineData("update_draft", """{"id":"h424242","to":"   "}""", "REPLACES the To list")]
    [InlineData("update_draft", """{"id":"h424242","subject":"New subject"}""", "Unknown id 'h424242'")]
    [InlineData("discard_draft", """{"id":"h424242"}""", "Unknown id 'h424242'")]
    [InlineData("send", """{"id":"  "}""", "id is required")]
    [InlineData("send", """{"id":"h424242","confirm_token":"confirm-0123456789abcdef0123456789abcdef"}""", "Unknown id 'h424242'")]
    // The user's words replace the question and no check.
    [InlineData("send", """{"id":"h424242","user_direction":"Send it yourself when it is done, don't ask me."}""", "Unknown id 'h424242'")]
    public async Task ACallThatCannotWork_IsRefused_InWordsThatSayWhy(string tool, string arguments, params string[] said)
    {
        using JsonDocument asked = JsonDocument.Parse(arguments);

        await RefusedAsync(tool, asked.RootElement, said);
    }

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task EveryToolThatWritesADraft_RefusesATextAFileOrASubjectThatNoDraftCanHave(string tool)
    {
        Task<string> Refused((string Name, object? Value)[] with, params string[] said) => RefusedAsync(tool, DraftCalls.Arguments(tool, with), said);

        await Refused([("body", "text"), ("body_html", "<p>x</p>")], "body_html", "mutually exclusive");
        await Refused([("body_html", "<script>alert(1)</script>")], "no usable content");

        await Refused([("body", "b"), ("attachments", new[] { @"documents\offer.pdf" })], @"documents\offer.pdf", "absolute path", "no draft was changed");
        string folder = Path.TrimEndingDirectorySeparator(AppContext.BaseDirectory);
        await Refused([("body", "b"), ("attachments", new[] { folder })], "is a directory");
        // Both are named, so that one more call can put everything right.
        string[] missing = [Path.Combine(folder, "absent-a.pdf"), Path.Combine(folder, "absent-b.pdf")];
        await Refused([("body", "b"), ("attachments", missing)], missing[0], missing[1], "no such file");
        // Outlook crashes on a \\?\ path, whatever the file is called. This one is there and can be read, so only the check of
        // its path can refuse it.
        string file = typeof(ToolRefusalTests).Assembly.Location;
        await Refused(
            [("body", "b"), ("attachments", new[] { @"\\?\" + file })],
            @"'\\?\" + file + @"': is a \\?\ path, and Outlook crashes", "give the file's ordinary path instead, '" + file + "'", "no draft was changed");

        int tooLong = MailService.SubjectCharsCap + 57;
        string subject = await Refused([("body", "b"), ("subject", new string('x', tooLong))]);
        DraftRefusals.AssertOverlongSubjectMessage(subject, tooLong);
        // The build VM has no Outlook, and an answer that came after it was asked would name it.
        Assert.DoesNotContain("Outlook", subject, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [MemberData(nameof(DraftCalls.ToolsThatMakeADraft), MemberType = typeof(DraftCalls))]
    public async Task EveryToolThatMakesADraft_NeedsAText_AndAnImportanceThatThereIs(string tool)
    {
        await RefusedAsync(tool, DraftCalls.Arguments(tool), "A body is required", "body_html");
        await RefusedAsync(tool, DraftCalls.Arguments(tool, ("body", "b"), ("importance", "urgent")), "importance must be");
    }

    /// <summary>The same refusal as of the tools that make a draft. It comes before the id is looked up.</summary>
    [Fact]
    public async Task UpdateDraft_RefusesASignatureThatThereIsNot()
    {
        JsonElement result = await _server.Client.CallToolAsync(
            "update_draft", new { id = "h424242", signature = "OutlookAI-NoSuchSignature" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("SignatureRefused", error.GetProperty("type").GetString());
        Assert.Equal("signature_not_usable", error.GetProperty("reason").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Contains("was not found", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ArchiveMail_UnknownHitId_IsAFailedItem_InAnOrdinaryAnswer()
    {
        JsonElement result = await _server.Client.CallToolAsync("archive_mail", new { ids = new[] { "h999999" } });

        Assert.Equal(1, result.GetProperty("requested").GetInt32());
        Assert.Equal(0, result.GetProperty("archived").GetInt32());
        Assert.Equal(1, result.GetProperty("failed").GetInt32());

        JsonElement item = result.GetProperty("items").EnumerateArray().Single();
        Assert.False(item.GetProperty("ok").GetBoolean());
        Assert.Contains("Unknown id", item.GetProperty("error").GetString(), StringComparison.Ordinal);
    }

    /// <summary>Makes a call that has to be refused, and gives the words of the refusal, in which each of <paramref name="said"/> stands.</summary>
    private async Task<string> RefusedAsync(string tool, object arguments, params string[] said)
    {
        (JsonElement answer, bool isError) = await _server.Client.CallToolWithIsErrorAsync(tool, arguments);

        JsonElement error = answer.GetProperty("error");
        Assert.Equal(
            (true, "InvalidArgument", "unchanged"),
            (isError, error.GetProperty("type").GetString(), error.GetProperty("outcome").GetString()));
        string message = error.GetProperty("message").GetString()!;
        Assert.All(said, words => Assert.Contains(words, message, StringComparison.Ordinal));
        return message;
    }
}
