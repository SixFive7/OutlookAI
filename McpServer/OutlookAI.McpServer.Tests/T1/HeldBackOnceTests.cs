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
    public void TheSameCall_GoesThroughTheSecondTime_AndEveryTimeAfterIt()
    {
        HeldBackOnce held = new HeldBackOnce();

        Assert.False(held.WasTold("send draft-1", "content-1"));
        Assert.True(held.WasTold("send draft-1", "content-1"));

        // A send that went through and then failed is repeated without being held back again.
        Assert.True(held.WasTold("send draft-1", "content-1"));
    }

    [Fact]
    public void SomethingElse_IsHeldBackAnew()
    {
        HeldBackOnce held = new HeldBackOnce();
        held.WasTold("send draft-1", "content-1");

        Assert.False(held.WasTold("send draft-1", "content-2"));
        Assert.False(held.WasTold("send draft-1", "content-1"));
        Assert.False(held.WasTold("send draft-2", "content-1"));
        Assert.False(new HeldBackOnce().WasTold("send draft-2", "content-1"));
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
            + "If it is right, make exactly the same call again: it goes through.",
            error.GetProperty("message").GetString());
    }
}
