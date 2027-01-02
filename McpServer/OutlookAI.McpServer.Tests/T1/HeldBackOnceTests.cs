// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A valid call held back once: the same call goes through with the code of that answer, which says so in the same words for every tool.</summary>
public sealed class HeldBackOnceTests
{
    private const string Search = "search a";

    private const int Patiently = 30_000;

    private readonly HeldBackOnce _calls = new();

    /// <summary>The code a call is held back with.</summary>
    private string HeldBack(string? code = null, string call = Search, params string[] because)
    {
        using HeldBackOnce.Attempt attempt = _calls.Begin(code);
        string? needed = attempt.HoldBack(call, because);
        Assert.NotNull(needed);
        return needed;
    }

    /// <summary>A call that is not held back, and does what it was sent for.</summary>
    private void GoesThrough(string? code, string call = Search, params string[] because)
    {
        using HeldBackOnce.Attempt attempt = _calls.Begin(code);
        Assert.Null(attempt.HoldBack(call, because));
        attempt.WentThrough(call);
    }

    [Fact]
    public void TheFirstCall_IsHeldBack_AndTheSameOneWithItsCodeGoesThrough()
    {
        string code = HeldBack();
        Assert.Matches("^[0-9a-f]{32}$", code);
        GoesThrough(code);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("00000000000000000000000000000000")]
    public void TheRepeatWithoutTheCode_OrWithAWrongOne_IsHeldBackAgainWithTheSameCode(string? given)
    {
        string code = HeldBack();
        Assert.Equal(code, HeldBack(given));
        Assert.Equal(code, HeldBack(given));
        GoesThrough(code);
    }

    [Fact]
    public void TheCode_CountsWithSpacesAroundIt_AndNotInCapitals()
    {
        string code = HeldBack();
        Assert.Equal(code, HeldBack(code.ToUpperInvariant()));
        GoesThrough(" \t" + code + "\r\n");
    }

    [Fact]
    public void TheCodeOfAnotherCall_LetsNothingThrough()
    {
        string code = HeldBack();
        string other = HeldBack(call: "search b");
        Assert.NotEqual(code, other);

        Assert.Equal(other, HeldBack(code, "search b"));
        Assert.Equal(code, HeldBack(other));

        // Each is remembered by itself, whatever comes in between and in whichever order the repeats come.
        GoesThrough(other, "search b");
        GoesThrough(code);
    }

    [Fact]
    public void AnotherServer_KnowsNoCodeOfThisOne()
    {
        string code = HeldBack();
        using HeldBackOnce.Attempt elsewhere = new HeldBackOnce().Begin(code);
        Assert.NotEqual(code, elsewhere.HoldBack(Search));
    }

    [Fact]
    public void TwoEqualCallsSideBySide_AreBothHeldBack_WithOneCode()
    {
        using HeldBackOnce.Attempt first = _calls.Begin(null);
        using HeldBackOnce.Attempt second = _calls.Begin(null);

        string? code = first.HoldBack(Search);
        Assert.NotNull(code);
        Assert.Equal(code, second.HoldBack(Search));
    }

    [Fact]
    public void OfTwoRepeatsSideBySideWithTheCode_OneGoesThrough_AndTheOtherIsHeldBack()
    {
        string code = HeldBack();
        using (HeldBackOnce.Attempt first = _calls.Begin(code))
        {
            Assert.Null(first.HoldBack(Search));
            Assert.Equal(code, HeldBack(code));
            first.WentThrough(Search);
        }

        Assert.NotEqual(code, HeldBack(code));
    }

    [Fact]
    public async Task OfManyRepeatsAtTheSameMoment_OneGoesThrough()
    {
        string code = HeldBack();
        using Barrier together = new(8);
        Task<bool>[] repeats = Enumerable.Range(0, 8).Select(_ => Task.Factory.StartNew(
            () =>
            {
                using HeldBackOnce.Attempt attempt = _calls.Begin(code);

                // They ask at one moment, and none gives the code back before all have asked. When one of them fails, the others
                // wait for it no longer than this, and the test then ends with its error.
                together.SignalAndWait(Patiently);
                bool goesOn = attempt.HoldBack(Search) == null;
                together.SignalAndWait(Patiently);
                return goesOn;
            },
            CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default)).ToArray();

        Assert.Single(await Task.WhenAll(repeats), goesOn => goesOn);
    }

    [Fact]
    public void ARepeatThatFailsForAnotherReason_GivesTheCodeBack_SoALaterOneGoesThrough()
    {
        string code = HeldBack();
        for (int failed = 0; failed < 2; failed++)
        {
            using HeldBackOnce.Attempt attempt = _calls.Begin(code);
            Assert.Null(attempt.HoldBack(Search));
        }

        Assert.Equal(code, HeldBack());
        GoesThrough(code);
    }

    [Fact]
    public void OnceItWentThrough_TheCodeIsUsedUp_AndTheNextOneIsHeldBackWithANewOne()
    {
        string code = HeldBack();
        GoesThrough(code);

        string next = HeldBack(code);
        Assert.NotEqual(code, next);
        Assert.Equal(next, HeldBack(code));
        GoesThrough(next);
    }

    /// <summary>As with the user's own words: the call was carried out, so what was told before it is over.</summary>
    [Fact]
    public void ACallThatWentThroughWithoutTheCode_UsesItUpToo()
    {
        string code = HeldBack();
        using (HeldBackOnce.Attempt allowed = _calls.Begin(null))
        {
            allowed.WentThrough(Search);
        }

        Assert.NotEqual(code, HeldBack(code));
    }

    /// <summary>It is at work with the code, and is the one that says whether that is used up.</summary>
    [Fact]
    public void ACallThatWentThroughWithoutTheCode_TakesItFromNoRepeatAtWork()
    {
        string code = HeldBack();
        using (HeldBackOnce.Attempt repeat = _calls.Begin(code))
        {
            Assert.Null(repeat.HoldBack(Search));
            using HeldBackOnce.Attempt allowed = _calls.Begin(null);
            allowed.WentThrough(Search);
            Assert.Null(repeat.HoldBack(Search));
        }

        GoesThrough(code);
    }

    [Fact]
    public void ARepeatAtWork_MayAskAsOftenAsItNeeds()
    {
        using HeldBackOnce.Attempt attempt = _calls.Begin(HeldBack());
        Assert.Null(attempt.HoldBack(Search));
        Assert.Null(attempt.HoldBack(Search));
    }

    /// <summary>An app that gives up on a call sends it again at once, while the first one is still on its way to its end.</summary>
    [Fact]
    public void ARepeatWhoseCallerLeft_KeepsTheCodeFromNoOtherRepeat()
    {
        string code = HeldBack();
        using CancellationTokenSource left = new();
        using HeldBackOnce.Attempt first = _calls.Begin(code, left.Token);
        Assert.Null(first.HoldBack(Search));
        left.Cancel();

        using HeldBackOnce.Attempt second = _calls.Begin(code);
        Assert.Null(second.HoldBack(Search));

        // What the first does on its way out leaves the second one's code alone.
        first.WentThrough(Search);
        first.Dispose();
        Assert.Null(second.HoldBack(Search));
        Assert.Equal(code, HeldBack(code));
        second.WentThrough(Search);
        Assert.NotEqual(code, HeldBack(code));
    }

    [Fact]
    public void WhatACallIsHeldBackFor_CanBecomeMore_AndThenItsCodeIsAnother()
    {
        string one = HeldBack(null, Search, "mailbox 1");
        string both = HeldBack(one, Search, "mailbox 1", "mailbox 2");
        Assert.NotEqual(one, both);

        // Less than the caller was told of is no reason to hold it back again.
        Assert.Equal(both, HeldBack(null, Search, "mailbox 2"));
        GoesThrough(both, Search, "mailbox 1");
    }

    [Fact]
    public void WhatCallsWereHeldBackFor_CanBeOver_ForThoseAlone()
    {
        string first = HeldBack(null, "search a", "mailbox 1"), second = HeldBack(null, "search b", "mailbox 1"), both = HeldBack(null, "search c", "mailbox 1", "mailbox 2");
        string other = HeldBack(null, "search d", "mailbox 2"), send = HeldBack(null, "send a draft");

        _calls.Forget(reason => reason == "mailbox 1");

        Assert.NotEqual(first, HeldBack(first, "search a", "mailbox 1"));
        Assert.NotEqual(second, HeldBack(second, "search b", "mailbox 1"));
        GoesThrough(both, "search c", "mailbox 2");
        GoesThrough(other, "search d", "mailbox 2");
        GoesThrough(send, "send a draft");
    }

    // ==================================================================== the words

    [Fact]
    public void WhatTheAnswerWillLack_StandsRightBeforeTheEnding()
    {
        Assert.Equal(
            "Held back once, and the call is valid: nothing was searched, because of this. Mail after 10:00 will not be in it. "
            + "If you meant it, send the same call again with this code in 'held_back_code', and it will go through: 5f0c2a9be1d34786a0b1c2d3e4f50617",
            HeldBackException.Say("nothing was searched, because of this.", "5f0c2a9be1d34786a0b1c2d3e4f50617", "Mail after 10:00 will not be in it."));
    }

    [Fact]
    public async Task TheAnswer_SaysTheCallIsValid_ThatNothingChanged_AndHowItGoesThrough()
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(
            CancellationToken.None, () => throw new HeldBackException("the mail was not sent, because of this.", "5f0c2a9be1d34786a0b1c2d3e4f50617"));

        Assert.True(result.IsError);
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("HeldBack", error.GetProperty("type").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Equal(
            "Held back once, and the call is valid: the mail was not sent, because of this. "
            + "If you meant it, send the same call again with this code in 'held_back_code', and it will go through: 5f0c2a9be1d34786a0b1c2d3e4f50617",
            error.GetProperty("message").GetString());
    }

    /// <summary>The argument the answer names is there, in the tools that hold a call back and in no other, and nobody has to give it.</summary>
    [Fact]
    public void TheFourToolsThatHoldBack_TakeTheCode_AndNoOtherDoes()
    {
        Assert.Equal(
            new[] { "fix_search", "search", "send", "thread" },
            typeof(OutlookTools).GetMethods()
                .Where(m => m.GetParameters().Any(p => p is { Name: HeldBackException.CodeArgument, HasDefaultValue: true, DefaultValue: null }))
                .Select(m => m.GetCustomAttributes(typeof(ModelContextProtocol.Server.McpServerToolAttribute), false).Cast<ModelContextProtocol.Server.McpServerToolAttribute>().Single().Name)
                .Order());
    }
}
