// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A valid call held back once: the same call goes through, and the answer says so in the same words for every tool.</summary>
public sealed class HeldBackOnceTests
{
    [Fact]
    public void TheSameCall_IsHeldBackOnce_UntilItHasGoneThrough()
    {
        HeldBackOnce held = new HeldBackOnce();

        Assert.False(held.WasTold("search a"));
        Assert.True(held.WasTold("search a"));

        // The repeat failed for another reason: it is not held back a second time.
        Assert.True(held.WasTold("search a"));

        held.WentThrough("search a");
        Assert.False(held.WasTold("search a"));
    }

    [Fact]
    public void EachCall_IsRememberedByItself()
    {
        // An AI sends several at once and repeats them in any order.
        HeldBackOnce held = new HeldBackOnce();
        Assert.False(held.WasTold("search a"));
        Assert.False(held.WasTold("search b"));

        Assert.True(held.WasTold("search a"));
        held.WentThrough("search a");
        Assert.True(held.WasTold("search b"));
        Assert.False(new HeldBackOnce().WasTold("search b"));
    }

    [Fact]
    public async Task ACallSentBeforeTheAnswerWentOut_IsHeldBackToo()
    {
        HeldBackOnce held = new HeldBackOnce();
        ServedCall first = new(), beside = new(), alsoBeside = new();

        Assert.False(await WasTold(held, first));
        Assert.False(await WasTold(held, beside));

        // Whichever answer goes out first has been read by whoever calls after it, also when another never goes out.
        beside.Answered();
        Assert.False(await WasTold(held, alsoBeside));
        Assert.True(await WasTold(held, new ServedCall()));
    }

    private static Task<bool> WasTold(HeldBackOnce held, ServedCall by)
    {
        return Task.Run(() =>
        {
            ServedCall.Current = by;
            return held.WasTold("search a");
        });
    }

    [Fact]
    public void WhatCallsWereHeldBackFor_CanBeOver_ForThoseAlone()
    {
        HeldBackOnce held = new HeldBackOnce();
        held.WasTold("mailbox 1, search a");
        held.WasTold("mailbox 1, search b");
        held.WasTold("mailbox 2, search a");

        held.Forget(call => call.StartsWith("mailbox 1,", StringComparison.Ordinal));

        Assert.False(held.WasTold("mailbox 1, search a"));
        Assert.False(held.WasTold("mailbox 1, search b"));
        Assert.True(held.WasTold("mailbox 2, search a"));
    }

    [Fact]
    public void WhatTheAnswerWillLack_StandsRightBeforeTheEnding()
    {
        Assert.Equal(
            "Held back once, and the call is valid: nothing was searched, because of this. Mail after 10:00 will not be in it. "
            + "If you meant it, send exactly the same call again and it will go through.",
            new HeldBackException("nothing was searched, because of this.", "Mail after 10:00 will not be in it.").Message);
    }

    [Fact]
    public async Task TheAnswer_SaysTheCallIsValid_ThatNothingChanged_AndHowItGoesThrough()
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(
            CancellationToken.None, () => throw new HeldBackException("the mail was not sent, because of this."));

        Assert.True(result.IsError);
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("HeldBack", error.GetProperty("type").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Equal(
            "Held back once, and the call is valid: the mail was not sent, because of this. "
            + "If you meant it, send exactly the same call again and it will go through.",
            error.GetProperty("message").GetString());
    }
}
