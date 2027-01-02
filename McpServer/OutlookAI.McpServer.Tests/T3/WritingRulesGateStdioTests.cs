// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.McpServer.Tools;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The writing rules that the user typed into OutlookAI Settings reach an AI app word for word, with the refusal of the first
/// drafting call, and they come only once. T1 tests when a call is refused; this tests what goes over the wire.
/// <para>
/// The rules are read from the registry, and the other arguments here are refused before Outlook is asked, so no Outlook is
/// needed.
/// </para>
/// </summary>
public sealed class WritingRulesGateStdioTests
{
    private readonly ITestOutputHelper _output;

    public WritingRulesGateStdioTests(ITestOutputHelper output)
    {
        _output = output;
    }

    /// <summary>
    /// A drafting call with a blank account, which is refused before Outlook is asked. So the call after the rules has an answer
    /// of its own on a machine without Outlook, and the test starts none.
    /// </summary>
    private static object DraftArguments => new
    {
        account = " ",
        to = "someone@example.com",
        subject = "Quarterly update",
        body = "Hi, here is the quarterly update.",
        display = false,
    };

    [Fact]
    public async Task FirstDraftingCall_IsRefused_AndCarriesTheUsersWritingRulesVerbatim()
    {
        // From where the server reads them too: the user's own rules on this machine, or the ones that come with OutlookAI.
        string expected = PromptStore.Live.GetSection(PromptSection.Preamble);

        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
        (JsonElement payload, bool isError) = await client.CallToolWithIsErrorAsync("new_draft", DraftArguments);
        JsonElement error = payload.GetProperty("error");

        if (string.IsNullOrWhiteSpace(expected))
        {
            // A user who emptied them has nothing to hand over, and then no call is refused for it.
            Assert.False(IsTheGate(error), error.GetRawText());
            return;
        }

        // Marked as an error, because a model reads those and puts its call right.
        Assert.True(isError, "the gate rejection must be flagged as an MCP tool error");
        Assert.Equal("HeldBack", error.GetProperty("type").GetString());
        Assert.Equal("writing_rules", error.GetProperty("reason").GetString());

        // What the user sees in the settings is what the AI gets.
        Assert.Equal(expected, error.GetProperty("writingRules").GetString());

        // It reads as a call to make again and not as a failure. It does not say "the same call", because the second one has
        // another body.
        string message = error.GetProperty("message").GetString()!;
        Assert.StartsWith(HeldBackException.Opening + "nothing was changed, ", message, StringComparison.Ordinal);
        Assert.Contains("make the call again: it goes through", message, StringComparison.Ordinal);
        Assert.DoesNotContain("exactly the same call", message, StringComparison.Ordinal);

        // The rules are written for plain text in Outlook's side pane. An AI that reads them as a ban on HTML needs to hear that
        // body_html stays allowed.
        string advice = error.GetProperty("advice").GetString()!;
        Assert.Contains("body_html", advice, StringComparison.Ordinal);
        Assert.Contains("exactly one of body or body_html", advice, StringComparison.Ordinal);

        // What the refused call left behind: nothing, because Outlook was not asked.
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());

        _output.WriteLine($"gate rejection: {payload.GetRawText()}");
    }

    [Fact]
    public async Task TheRetry_IsNoLongerRefusedByTheGate()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement first = await client.CallToolAsync("new_draft", DraftArguments);
        JsonElement second = await client.CallToolAsync("new_draft", DraftArguments);

        // Another answer than the rules: the call is judged by its arguments now. That it then makes a draft needs an Outlook,
        // and is in LiveDraftToolTests.
        string secondType = second.GetProperty("error").GetProperty("type").GetString()!;
        Assert.Equal("InvalidArgument", secondType);
        Assert.Contains("account", second.GetProperty("error").GetProperty("message").GetString()!, StringComparison.OrdinalIgnoreCase);

        _output.WriteLine($"first: {first.GetProperty("error").GetProperty("type").GetString()} -> second: {secondType}");
    }

    [Fact]
    public async Task ARevisionThatWritesNoBody_IsNeverGated()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        // A new subject writes no text, so the rules have nothing to say about it, although this server has not handed them
        // over yet.
        JsonElement result = await client.CallToolAsync("update_draft", new { id = "h424242", subject = "New subject" });

        Assert.False(IsTheGate(result.GetProperty("error")), result.GetRawText());
    }

    private static bool IsTheGate(JsonElement error)
    {
        return error.TryGetProperty("reason", out JsonElement reason) && reason.GetString() == WritingRulesGate.Reason;
    }
}
