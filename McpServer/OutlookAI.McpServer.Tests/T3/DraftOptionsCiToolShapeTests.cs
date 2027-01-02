// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.Json;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.T3.ToolShapes;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The options of the draft tools as an AI app gets them: cc and bcc, another subject on a reply or a forward, importance and the
/// read receipt. They are optional, so that a plain draft needs none of them, and their descriptions say what an AI cannot
/// guess: that cc and bcc add and never replace, and that a reply under another subject stays in its thread. Needs no Outlook:
/// each call is refused before it gets there.
/// </summary>
public sealed class DraftOptionsCiToolShapeTests
{
    private readonly Xunit.Abstractions.ITestOutputHelper _output;

    public DraftOptionsCiToolShapeTests(Xunit.Abstractions.ITestOutputHelper output)
    {
        _output = output;
    }

    private static readonly string[] AllDraftTools =
    [
        "new_draft", "reply_draft", "replyall_draft", "forward_draft",
    ];

    private static readonly string[] DerivedDraftTools =
    [
        "reply_draft", "replyall_draft", "forward_draft",
    ];

    public static TheoryData<string> AllDraftToolNames => new(AllDraftTools);

    public static TheoryData<string> DerivedDraftToolNames => new(DerivedDraftTools);

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task DraftTools_ExposeOptionalCcAndBcc_DocumentingAppendAndUnresolvedReporting(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, toolName);
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.True(properties.TryGetProperty("cc", out JsonElement cc), $"{toolName} must expose cc");
        Assert.True(properties.TryGetProperty("bcc", out JsonElement bcc), $"{toolName} must expose bcc");
        AssertOptional(schema, toolName, "cc", "bcc");

        // What an AI cannot guess: these add and never replace, and an address that does not resolve comes back in the answer.
        string ccHint = cc.GetProperty("description").GetString()!;
        Assert.Contains("ADDED", ccHint, StringComparison.Ordinal);
        Assert.Contains("never replaced", ccHint, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("unresolvedRecipients", ccHint, StringComparison.Ordinal);

        string bccHint = bcc.GetProperty("description").GetString()!;
        Assert.Contains("ADDED", bccHint, StringComparison.Ordinal);
        Assert.Contains("unresolvedRecipients", bccHint, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(DerivedDraftToolNames))]
    public async Task DerivedDraftTools_ExposeOptionalSubjectOverride_StatingThreadingSurvives(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, toolName);
        JsonElement schema = tool.GetProperty("inputSchema");

        Assert.True(schema.GetProperty("properties").TryGetProperty("subject", out JsonElement subject),
            $"{toolName} must expose the subject override");
        AssertOptional(schema, toolName, "subject");

        string hint = subject.GetProperty("description").GetString()!;
        Assert.Contains("RE:/FW:", hint, StringComparison.Ordinal);
        Assert.Contains("threading", hint, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("keeps its threading either way", hint, StringComparison.Ordinal);
        Assert.Contains("conversationTopicPreserved", hint, StringComparison.Ordinal);
        // The number in the description is the limit the service keeps to.
        Assert.Contains(
            MailService.SubjectCharsCap.ToString(CultureInfo.InvariantCulture), hint, StringComparison.Ordinal);
    }

    [Fact]
    public async Task NewDraft_KeepsSubjectRequired_AndDoesNotAdvertiseAnOverride()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement schema = (await GetToolAsync(client, "new_draft")).GetProperty("inputSchema");
        Assert.True(schema.TryGetProperty("required", out JsonElement required), "new_draft must declare required args");
        Assert.Contains("subject", required.EnumerateArray().Select(r => r.GetString()), StringComparer.Ordinal);

        string hint = schema.GetProperty("properties").GetProperty("subject").GetProperty("description").GetString()!;
        Assert.DoesNotContain("RE:/FW:", hint, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task DraftTools_ExposeImportanceAndReadReceipt_WithTheAllowedValues(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement tool = await GetToolAsync(client, toolName);
        JsonElement schema = tool.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        Assert.True(properties.TryGetProperty("importance", out JsonElement importance), $"{toolName} must expose importance");
        Assert.True(properties.TryGetProperty("request_read_receipt", out JsonElement receipt),
            $"{toolName} must expose request_read_receipt");
        AssertOptional(schema, toolName, "importance", "request_read_receipt");

        string importanceHint = importance.GetProperty("description").GetString()!;
        Assert.Contains("'low'", importanceHint, StringComparison.Ordinal);
        Assert.Contains("'normal'", importanceHint, StringComparison.Ordinal);
        Assert.Contains("'high'", importanceHint, StringComparison.Ordinal);

        string receiptHint = receipt.GetProperty("description").GetString()!;
        Assert.Contains("read receipt", receiptHint, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("recipients see", receiptHint, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [MemberData(nameof(AllDraftToolNames))]
    public async Task DraftTools_RejectUnknownImportance_AsAStructuredError_BeforeAnyComWork(string toolName)
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        // The first drafting call of a server is answered with the user's writing rules; the second does the work.
        await client.PrimeWritingRulesGateAsync();

        object arguments = toolName switch
        {
            "new_draft" => new
            {
                account = "hub@example.com",
                to = "a@b.example",
                subject = "s",
                body = "b",
                display = false,
                importance = "urgent",
            },
            "forward_draft" => new
            {
                id = "h424242",
                body = "b",
                to = "a@b.example",
                display = false,
                importance = "urgent",
            },
            _ => new { id = "h424242", body = "b", display = false, importance = "urgent" },
        };

        JsonElement result = await client.CallToolAsync(toolName, arguments);
        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("importance", error.GetProperty("message").GetString()!, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The tools that refuse a subject of more than 255 characters; update_draft among them.</summary>
    public static TheoryData<string> SubjectCapToolNames =>
        new(["new_draft", "reply_draft", "replyall_draft", "forward_draft", "update_draft"]);

    [Theory]
    [MemberData(nameof(SubjectCapToolNames))]
    public async Task DraftTools_RefuseAnOverlongSubject_WithAnErrorTheModelCanSelfCorrectFrom(string toolName)
    {
        // new_draft and update_draft do not name the limit in their descriptions: a subject that long is rare, and the words
        // would cost every chat. So the refusal has to carry all that a second try needs, and it has to come as the answer of
        // a tool, which the model gets to read.
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        await client.PrimeWritingRulesGateAsync();

        int supplied = MailService.SubjectCharsCap + 57;
        string tooLong = new('x', supplied);
        object arguments = toolName switch
        {
            "new_draft" => new
            {
                account = "hub@example.com",
                to = "a@b.example",
                subject = tooLong,
                body = "b",
                display = false,
            },
            "forward_draft" => new { id = "h424242", body = "b", to = "a@b.example", display = false, subject = tooLong },
            "update_draft" => new { id = "h424242", display = false, subject = tooLong },
            _ => (object)new { id = "h424242", body = "b", display = false, subject = tooLong },
        };

        (JsonElement payload, bool isError) = await client.CallToolWithIsErrorAsync(toolName, arguments);
        _output.WriteLine($"{toolName} isError={isError} payload={payload.GetRawText()}");

        Assert.True(isError, $"{toolName} must flag an over-long subject as a tool error");
        JsonElement error = payload.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());

        string message = error.GetProperty("message").GetString()!;
        DraftRefusals.AssertOverlongSubjectMessage(message, supplied);

        // Refused before Outlook is asked: the build VM has none, and the answer would name it.
        Assert.DoesNotContain("Outlook", message, StringComparison.OrdinalIgnoreCase);
    }

}
