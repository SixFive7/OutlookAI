// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The user's writing rules reach an agent in a refusal (<see cref="WritingRulesGate"/>): the first call of a server
/// process that writes a mail is refused with the rules, and the same call goes through after that. A tool's
/// description cannot carry them, because it is fixed when the server is built and Claude Code cuts it at 2048
/// characters, while the user can change the rules at any moment.
/// <para>
/// Each refusal costs the agent a call. So there is one for a session and one more after each change of the rules, also
/// for calls that were sent before the rules had gone out, and none for a call that writes no text. The rules are a
/// stand-in here, and no registry is read.
/// </para>
/// </summary>
public sealed class WritingRulesGateTests
{
    private const string Rules =
        "You are an email writing assistant.\r\n\r\nOutput format:\r\n- Return only the draft text.";

    /// <summary>Rules that the test can change, as the user does in OutlookAI Settings.</summary>
    private sealed class FakeRules
    {
        internal FakeRules(string text)
        {
            Text = text;
        }

        internal string Text { get; set; }

        internal int Reads { get; private set; }

        internal Func<string> Source => () =>
        {
            Reads++;
            return Text;
        };
    }

    [Fact]
    public void FirstDraftingCall_IsGated_AndCarriesTheRulesVerbatim()
    {
        var rules = new FakeRules(Rules);
        var gate = new WritingRulesGate(rules.Source);

        Assert.True(gate.TryClaimDelivery(composesBody: true, out string delivered));

        // Word for word, with its line ends.
        Assert.Equal(Rules, delivered);
    }

    [Fact]
    public void TheRetry_IsNotGated()
    {
        var rules = new FakeRules(Rules);
        var gate = new WritingRulesGate(rules.Source);

        Assert.True(gate.TryClaimDelivery(composesBody: true, out _));

        Assert.False(gate.TryClaimDelivery(composesBody: true, out string second));
        Assert.Equal(string.Empty, second);

        // One refusal for a session, not one for each call.
        for (int i = 0; i < 5; i++)
        {
            Assert.False(gate.TryClaimDelivery(composesBody: true, out _));
        }
    }

    [Fact]
    public void EditedRules_CostExactlyOneMoreRejection()
    {
        var rules = new FakeRules(Rules);
        var gate = new WritingRulesGate(rules.Source);
        Assert.True(gate.TryClaimDelivery(composesBody: true, out _));
        Assert.False(gate.TryClaimDelivery(composesBody: true, out _));

        rules.Text = Rules + "\r\n- Always sign off with 'Kind regards'.";

        // An edit while the server runs reaches the agent without a restart,
        Assert.True(gate.TryClaimDelivery(composesBody: true, out string delivered));
        Assert.Equal(rules.Text, delivered);

        // and costs one refusal.
        Assert.False(gate.TryClaimDelivery(composesBody: true, out _));
    }

    [Fact]
    public void RulesThatOnlyChangedTheirLineEndings_DoNotCostASecondRejection()
    {
        var rules = new FakeRules(Rules);
        var gate = new WritingRulesGate(rules.Source);
        Assert.True(gate.TryClaimDelivery(composesBody: true, out _));

        // A text box gives CRLF where the text had LF, and often one line end more. No word of it has changed.
        rules.Text = Rules.Replace("\r\n", "\n") + "\n";
        Assert.False(gate.TryClaimDelivery(composesBody: true, out _));

        rules.Text = "  " + Rules.Replace("\r\n", "\r") + "  ";
        Assert.False(gate.TryClaimDelivery(composesBody: true, out _));
    }

    [Fact]
    public void ACallThatWritesNoBody_IsNeverGated_AndDoesNotSpendTheDelivery()
    {
        var rules = new FakeRules(Rules);
        var gate = new WritingRulesGate(rules.Source);

        // update_draft can change only the recipients, the subject or the attachments.
        Assert.False(gate.TryClaimDelivery(composesBody: false, out string nothing));
        Assert.Equal(string.Empty, nothing);
        Assert.Equal(0, rules.Reads);

        // The next call that does write a text still gets the rules.
        Assert.True(gate.TryClaimDelivery(composesBody: true, out string delivered));
        Assert.Equal(Rules, delivered);
    }

    [Fact]
    public async Task EveryCallThatCameInBeforeTheRulesWentOut_GetsThem_AndNoneAfter()
    {
        // An agent can send three replies at once, and has then written all three without the rules.
        var gate = new WritingRulesGate(new FakeRules(Rules).Source);
        ServedCall first = new(), second = new(), third = new();

        Assert.All(
            await Task.WhenAll(DeliveredTo(gate, first), DeliveredTo(gate, second)),
            delivered => Assert.Equal(Rules, delivered));
        first.Answered();
        Assert.Equal(Rules, await DeliveredTo(gate, third));

        Assert.Null(await DeliveredTo(gate, new ServedCall()));
    }

    private static Task<string?> DeliveredTo(WritingRulesGate gate, ServedCall call)
    {
        return Task.Run(() =>
        {
            ServedCall.Current = call;
            return gate.TryClaimDelivery(composesBody: true, out string rules) ? rules : null;
        });
    }

    [Theory]
    [InlineData("")]
    [InlineData("   \r\n  ")]
    public void RulesTheUserCleared_AreNeverDelivered(string cleared)
    {
        var gate = new WritingRulesGate(new FakeRules(cleared).Source);

        // Who empties the rules has none: there is nothing to refuse a draft for.
        Assert.False(gate.TryClaimDelivery(composesBody: true, out string delivered));
        Assert.Equal(string.Empty, delivered);
    }

    [Fact]
    public void ARulesSourceThatFails_CostsTheRulesAndNotTheDraft()
    {
        var gate = new WritingRulesGate(() => throw new InvalidOperationException("fabricated read failure"));

        // The draft is then written without the rules. Otherwise a registry key that cannot be read would stop every
        // draft.
        Assert.False(gate.TryClaimDelivery(composesBody: true, out _));
    }

    [Fact]
    public void RulesThatCannotBeRead_AreNotReplacedByTheShippedOnes()
    {
        var registry = new FakePromptRegistry();
        var store = new PromptStoreCore(registry);
        string? Delivered() => new WritingRulesGate(() => store.ReadSection(PromptSection.Preamble)).TryClaimDelivery(composesBody: true, out string rules) ? rules : null;

        // Somebody who never touched them has the shipped ones, and who emptied them has none.
        Assert.Equal(PromptDefaults.GetSection(PromptSection.Preamble), Delivered());
        Assert.True(store.SetSection(PromptSection.Preamble, string.Empty));
        Assert.Null(Delivered());

        // While they cannot be read nobody knows which, and the shipped text would be handed out as the user's own.
        registry.ThrowOnRead = true;
        Assert.Null(Delivered());
    }

    [Fact]
    public void TheRulesAreReadOnEveryGatedCall_NotCachedAtStartup()
    {
        var rules = new FakeRules(Rules);
        var gate = new WritingRulesGate(rules.Source);

        Assert.True(gate.TryClaimDelivery(composesBody: true, out _));
        Assert.False(gate.TryClaimDelivery(composesBody: true, out _));
        Assert.False(gate.TryClaimDelivery(composesBody: true, out _));

        // Once for each call, so an edit counts from the next one.
        Assert.Equal(3, rules.Reads);
    }
}
