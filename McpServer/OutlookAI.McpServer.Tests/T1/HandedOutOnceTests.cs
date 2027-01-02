// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A text an AI app has to read before its call is done: whoever calls after an answer with it has read it, and nobody else.</summary>
public sealed class HandedOutOnceTests
{
    private readonly HandedOutOnce _handedOut = new();

    [Fact]
    public void ATextIsHandedOutOnce_AndAgainWhenItChanged()
    {
        Assert.False(_handedOut.BeforeThisCall("the rules"));
        Assert.True(_handedOut.BeforeThisCall("the rules"));
        Assert.True(_handedOut.BeforeThisCall("the rules"));

        Assert.False(_handedOut.BeforeThisCall("other rules"));
        Assert.True(_handedOut.BeforeThisCall("other rules"));
        Assert.False(_handedOut.BeforeThisCall("the rules"));
    }

    [Fact]
    public async Task ACallSentBeforeTheAnswerWentOut_GetsTheTextToo()
    {
        ServedCall first = new(), beside = new(), alsoBeside = new();
        Assert.False(await BeforeThis(first));
        Assert.False(await BeforeThis(beside));

        // Whichever answer goes out first has been read by whoever calls after it, also when another never goes out.
        beside.Answered();
        Assert.False(await BeforeThis(alsoBeside));
        Assert.True(await BeforeThis(new ServedCall()));
    }

    private Task<bool> BeforeThis(ServedCall call)
    {
        return Task.Run(() =>
        {
            ServedCall.Current = call;
            return _handedOut.BeforeThisCall("the rules");
        });
    }
}
