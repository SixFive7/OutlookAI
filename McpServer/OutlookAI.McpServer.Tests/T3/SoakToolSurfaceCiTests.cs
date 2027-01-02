// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The list of tools as an AI app gets it: which there are, which are marked as only reading, and the arguments an app or an AI
/// counts on; and the refusals of the tools for signatures, which come before anything is done. No Outlook is needed.
/// <para>
/// No test here calls audit_log: the server would read the real log of whoever runs the tests, and <see cref="McpStdioClient"/>
/// refuses to send such a call. What it answers is held by <c>T1/AuditLogToolTests</c>, over a log of its own.
/// </para>
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class SoakToolSurfaceCiTests
{
    /// <summary>Every tool there is. A change here is a change of what every AI app gets.</summary>
    private static readonly string[] ExpectedTools =
    [
        "search", "thread", "read", "save_attachment",
        "move_mail", "archive_mail",
        "list_accounts", "list_folders", "find_folder", "create_folder", "list_signatures", "manage_signature",
        "open_in_outlook", "goto_folder", "show_search_results",
        "new_draft", "reply_draft", "replyall_draft", "forward_draft",
        "update_draft", "discard_draft",
        "send", "outlook_health", "audit_log", "wait_for_result", "fix_search",
        "list_contacts", "read_contacts", "change_contacts", "undo_contact_changes",
    ];

    private readonly SharedServer _server;

    public SoakToolSurfaceCiTests(SharedServer server)
    {
        _server = server;
    }

    [Fact]
    public void TheServerHasTheseTools_AndNoOther()
    {
        Assert.Equal(ExpectedTools.Order(StringComparer.Ordinal), _server.Tools.Select(NameOf).Order(StringComparer.Ordinal));
    }

    /// <summary>
    /// An app that goes by the annotations runs a tool that is marked as only reading without asking. So no tool that changes
    /// something may be marked so, and the marks have to arrive.
    /// </summary>
    [Fact]
    public void OnlyTheseToolsAreMarkedAsReading_WithEveryHint()
    {
        JsonElement[] reading =
            [.. _server.Tools.Where(tool => tool.TryGetProperty("annotations", out JsonElement hints) && Hint(hints, "readOnlyHint") == true)];

        Assert.Equal(
            ["audit_log", "find_folder", "list_contacts", "read_contacts", "wait_for_result"],
            reading.Select(NameOf).Order(StringComparer.Ordinal));
        foreach (JsonElement tool in reading)
        {
            JsonElement hints = tool.GetProperty("annotations");
            Assert.Equal((NameOf(tool), false), (NameOf(tool), Hint(hints, "destructiveHint")));
            Assert.Equal((NameOf(tool), false), (NameOf(tool), Hint(hints, "openWorldHint")));

            // The result of a slow call is given once.
            Assert.Equal((NameOf(tool), NameOf(tool) != "wait_for_result"), (NameOf(tool), Hint(hints, "idempotentHint")));
        }
    }

    /// <summary>
    /// An argument that an app holds to be required is one that an AI has to make up. Where one of two is needed, such as body or
    /// body_html, neither may be required, because a schema cannot say so; the server refuses a call without either.
    /// </summary>
    [Theory]
    [InlineData("search", "")]
    [InlineData("audit_log", "")]
    [InlineData("list_folders", "")]
    [InlineData("read", "id")]
    [InlineData("move_mail", "folder_id ids")]
    [InlineData("archive_mail", "ids")]
    [InlineData("new_draft", "account subject to")]
    [InlineData("reply_draft", "id")]
    [InlineData("replyall_draft", "id")]
    [InlineData("forward_draft", "id to")]
    [InlineData("update_draft", "id")]
    [InlineData("discard_draft", "id")]
    [InlineData("send", "id")]
    [InlineData("manage_signature", "action name")]
    public void TheseArgumentsAreRequired_AndNoOther(string tool, string required)
    {
        JsonElement schema = _server.Tool(tool).GetProperty("inputSchema");

        string[] names = schema.TryGetProperty("required", out JsonElement list) ? [.. list.EnumerateArray().Select(name => name.GetString()!)] : [];
        Assert.Equal(required, string.Join(' ', names.Order(StringComparer.Ordinal)));
    }

    [Theory]
    [InlineData("search", "search_in:string store_id:string folder_id:string include_subfolders:boolean top:integer")]
    [InlineData("audit_log", "operation:string entry_id:string after:string before:string top:integer resume_token:string")]
    [InlineData("list_folders", "store_id:string offset:integer")]
    [InlineData("read", "body_offset:integer include_html:boolean max_html_chars:integer")]
    [InlineData("new_draft", DraftArguments)]
    [InlineData("reply_draft", "subject:string " + DraftArguments)]
    [InlineData("replyall_draft", "subject:string " + DraftArguments)]
    [InlineData("forward_draft", "subject:string " + DraftArguments)]
    [InlineData("update_draft", "subject:string to:string remove_attachments:string[] remove_objects:string[] " + DraftArguments)]
    [InlineData("send", "confirm_token:string user_direction:string sent_on_behalf_of:string")]
    [InlineData("manage_signature", "body_text:string body_html:string body_rtf:string replace:object[] pictures:object[] default_for:object")]
    public void TheToolTakesTheseArguments_OfTheseTypes(string tool, string arguments)
    {
        JsonElement has = _server.Tool(tool).GetProperty("inputSchema").GetProperty("properties");

        Assert.Equal(
            arguments.Split(' '),
            arguments.Split(' ').Select(argument => argument.Split(':')[0])
                .Select(name => name + ":" + (has.TryGetProperty(name, out JsonElement argument) ? TypeOf(argument) : "none")));
    }

    private const string DraftArguments =
        "body:string body_html:string cc:string bcc:string importance:string request_read_receipt:boolean signature:string attachments:string[] display:boolean";

    /// <summary>
    /// move_mail names no mailbox and makes no folder, because a folder_id says both which folder and in which mailbox; and
    /// discard_draft, which deletes, takes one draft and nothing that could widen it.
    /// </summary>
    [Theory]
    [InlineData("move_mail", "folder_id ids")]
    [InlineData("archive_mail", "ids")]
    [InlineData("discard_draft", "id")]
    [InlineData("audit_log", "after before entry_id operation resume_token top")]
    public void TheToolTakesNoOtherArgument(string tool, string arguments)
    {
        IEnumerable<string> names = _server.Tool(tool).GetProperty("inputSchema").GetProperty("properties").EnumerateObject().Select(argument => argument.Name);

        Assert.Equal(arguments, string.Join(' ', names.Order(StringComparer.Ordinal)));
    }

    /// <summary>A schema does not say which words an argument takes, so its description has to name them.</summary>
    [Theory]
    [InlineData("search", "search_in", "everywhere subject body")]
    [InlineData("show_search_results", "scope", "current_folder subfolders all_folders all_outlook")]
    [InlineData("new_draft", "importance", "'low' 'normal' 'high'")]
    [InlineData("reply_draft", "importance", "'low' 'normal' 'high'")]
    [InlineData("replyall_draft", "importance", "'low' 'normal' 'high'")]
    [InlineData("forward_draft", "importance", "'low' 'normal' 'high'")]
    [InlineData("update_draft", "importance", "'low' 'normal' 'high'")]
    [InlineData("new_draft", "signature", "\"none\" list_signatures")]
    [InlineData("update_draft", "signature", "\"none\"")]
    [InlineData("manage_signature", "action", "'create' 'update' 'delete' 'set_default' 'clear_default'")]
    public void TheArgumentNamesTheWordsItTakes(string tool, string argument, string words)
    {
        string description = _server.Tool(tool).GetProperty("inputSchema").GetProperty("properties")
            .GetProperty(argument).GetProperty("description").GetString()!;

        Assert.All(words.Split(' '), word => Assert.Contains(word, description, StringComparison.Ordinal));
    }

    /// <summary>A default is for one profile, one account, and new mail or replies. The profile is never guessed.</summary>
    [Fact]
    public void ADefaultSignature_NamesItsProfileItsAccountAndItsScope()
    {
        JsonElement defaultFor = _server.Tool("manage_signature").GetProperty("inputSchema").GetProperty("properties").GetProperty("default_for");

        Assert.Equal(
            ["account", "profile", "scope"],
            defaultFor.GetProperty("properties").EnumerateObject().Select(member => member.Name).Order(StringComparer.Ordinal));
    }

    [Fact]
    public async Task NewDraft_UnknownSignature_IsRefused()
    {
        JsonElement result = await _server.Client.CallToolAsync(
            "new_draft", DraftCalls.Arguments("new_draft", ("body", "y"), ("signature", "OutlookAI-NoSuchSignature-424242")));

        // A refusal with a reason that a program can read.
        JsonElement error = result.GetProperty("error");
        Assert.Equal("SignatureRefused", error.GetProperty("type").GetString());
        Assert.Equal("signature_not_usable", error.GetProperty("reason").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Contains("OutlookAI-NoSuchSignature-424242", error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("destroy")]
    [InlineData("")]
    public async Task ManageSignature_UnknownAction_IsRefused_NamingTheActions(string action)
    {
        await RefusedAsync(new { action, name = "X" }, "'create'");
    }

    [Fact]
    public async Task ManageSignature_DeleteOfAnUnknownName_IsRefused()
    {
        await RefusedAsync(new { action = "delete", name = "OutlookAI-NoSuchSignature-424242" }, "not found");
    }

    [Fact]
    public async Task ManageSignature_UnknownScope_IsRefused_BeforeTheSignatureIsMade()
    {
        await RefusedAsync(
            new
            {
                action = "create",
                name = "OutlookAI-NoSuchSignature-424242",
                body_text = "x",
                default_for = new { profile = "Outlook", account = "someone@example.com", scope = "everything" },
            },
            "scope");

        JsonElement list = await _server.Client.CallToolAsync("list_signatures", new { });
        Assert.DoesNotContain("OutlookAI-NoSuchSignature-424242", list.GetRawText(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ManageSignature_DeleteWithADefault_IsRefused()
    {
        await RefusedAsync(
            new
            {
                action = "delete",
                name = "OutlookAI-NoSuchSignature-424242",
                default_for = new { profile = "Outlook", account = "someone@example.com", scope = "new" },
            },
            "default_for");
    }

    private async Task RefusedAsync(object arguments, string says)
    {
        JsonElement error = (await _server.Client.CallToolAsync("manage_signature", arguments)).GetProperty("error");

        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains(says, error.GetProperty("message").GetString(), StringComparison.Ordinal);
    }

    private static string NameOf(JsonElement tool) => tool.GetProperty("name").GetString()!;

    private static bool? Hint(JsonElement hints, string name) =>
        hints.TryGetProperty(name, out JsonElement hint) ? hint.GetBoolean() : null;
}
