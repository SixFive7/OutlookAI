// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// T1 for the text in a tool's answer: it stands there as somebody typed it, except for what an AI could not see, which stays a
/// code. Every answer goes through the tool layer, as it does when an app asks.
/// </summary>
public sealed class AnswerTextTests
{
    [Theory]
    [InlineData("Zo\u00EB's caf\u00E9 + <b>R&D</b> `x` \u20AC 5 \u2013 \u5C71\u7530 \U0001F600", null)]
    [InlineData("100\u00A0km \u2764\uFE0F", null)]
    [InlineData("He said \"yes\"\r\nC:\\Temp\t.", "He said \\\"yes\\\"\\r\\nC:\\\\Temp\\t.")]
    // What nobody sees: control characters, marks for the direction of the text and of no width, tags, private characters.
    [InlineData("a\u0000\u001B\u0085b", "a\\u0000\\u001B\\u0085b")]
    [InlineData("invoice\u202Efdp.exe\u200B\u200F\u2066\u00AD\uFEFF\u2028", "invoice\\u202Efdp.exe\\u200B\\u200F\\u2066\\u00AD\\uFEFF\\u2028")]
    [InlineData("\uF0B7 \U000E0041\U000E0100", "\\uF0B7 \\uDB40\\uDC41\\uDB40\\uDD00")]
    public async Task AMail_ReadsAsTyped_AndWhatNobodySeesIsACode(string text, string? written)
    {
        CallToolResult read = await Read(text);

        string json = TextOf(read);
        Assert.Contains("\"body\":\"" + (written ?? text) + "\"", json, StringComparison.Ordinal);
        using JsonDocument parsed = JsonDocument.Parse(json);
        Assert.Equal(text, parsed.RootElement.GetProperty("body").GetString());
    }

    [Fact]
    public async Task HalfAnEmoji_CostsOnlyItself()
    {
        Assert.Contains("\"body\":\"caf\u00E9 \\uFFFD.\"", TextOf(await Read("caf\u00E9 \uD83D.")), StringComparison.Ordinal);
    }

    [Fact]
    public async Task AnError_ReadsAsTypedToo()
    {
        const string message = "The folder \u00ABCaf\u00E9 & R\u00F6sti\u00BB isn't there \U0001F600.";
        CallToolResult failed = await OutlookTools.GuardAsync<int>(CancellationToken.None, () => throw new InvalidOperationException(message));

        Assert.True(failed.IsError);
        Assert.Contains(message, TextOf(failed), StringComparison.Ordinal);
    }

    private static string TextOf(CallToolResult answer) => Assert.IsType<TextContentBlock>(Assert.Single(answer.Content)).Text;

    private static async Task<CallToolResult> Read(string text)
    {
        ComItemDetail mail = new(
            entryId: "00000000AA", storeDisplayName: "Work", folderPath: "\\\\Work\\Inbox", itemClass: 43, subject: "Order 4711",
            senderName: null, senderAddress: null, receivedTime: null, sentTime: null, recipients: Array.Empty<ComRecipientInfo>(),
            body: text, bodyTotalChars: text.Length, bodyOrigin: "text", attachments: Array.Empty<ComAttachmentInfo>(),
            sizeBytes: null, isRead: true, conversationId: null, internetMessageId: null, headers: null);
        using MailService service = new(new DirectGateway(ForwardingSession.Create(
            (method, _) => method.Name == nameof(IOutlookSession.TryReadItem) ? mail : null, defaultsForTheRest: true)));
        return await OutlookTools.GuardAsync(CancellationToken.None, () => service.Read(new string('A', 48)));
    }
}
