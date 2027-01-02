// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The words of the pane's requests: all of them in the first message of a conversation, and in a later one the draft as it
/// stands and what changed around it.
/// </summary>
public sealed class DraftPromptTests
{
    private const string Later = "The user goes on with the same email.";

    private readonly Dictionary<PromptSection, string> _sections = new()
    {
        [PromptSection.Preamble] = "RULE ONE\n",
        [PromptSection.ReplyRules] = "RULE OF A REPLY",
        [PromptSection.SignatureRule] = "RULE OF A SIGNATURE",
    };

    private static readonly EditTurn[] History = { new("Shorten\n", null, "first answer"), new("Draft: \"x\"", "a part", "second answer") };

    private DraftPrompt New() => new(section => _sections[section]);

    private static DraftRound Round(string text, string signature = "", string thread = "", string? selected = null, bool startsOver = false) =>
        DraftRound.First(new DraftVersion(text, signature, thread, selected), startsOver);

    private static int Count(string text, string what) => text.Split(what).Length - 1;

    private static void InOrder(string text, params string[] parts)
    {
        int at = -1;
        foreach (string part in parts)
        {
            int next = text.IndexOf(part, at + 1, StringComparison.Ordinal);
            Assert.True(next > at, "\"" + part + "\" is not there or not in its place in:\n" + text);
            at = next;
        }
    }

    [Fact]
    public void TheFirstMessage_HasTheRulesTheEditsBeforeItAndAllOfTheMail()
    {
        string prompt = New().Edit(" Fix it ", History, Round("Dear Anna", "Kind regards", "Are you there?"), first: true);

        InOrder(
            prompt, "RULE ONE", "RULE OF A REPLY", "RULE OF A SIGNATURE", "## Edit History", "### Turn 1 - Shorten", "first answer",
            "### Turn 2 - Draft: \"x\" (only for the part of the draft that was selected then)", "second answer",
            "## Current Draft", "Dear Anna", "## Signature (for context", "Kind regards", "## Quoted Thread (for context", "Are you there?",
            "## Current Request", "Action: Fix it", "Write the updated draft text only.");
        Assert.DoesNotContain(Later, prompt, StringComparison.Ordinal);
        Assert.DoesNotContain("## Your Previous Answer", prompt, StringComparison.Ordinal);
    }

    [Fact]
    public void WhatIsNotInTheMail_IsNotSpokenOf_AndAClearedRuleLeavesNoLine()
    {
        _sections[PromptSection.Preamble] = " ";
        string prompt = New().Edit("Fix it", null, Round("", " \r", ""), first: true);

        Assert.StartsWith("## Current Draft", prompt, StringComparison.Ordinal);
        Assert.Contains("(empty - write it from scratch)", prompt, StringComparison.Ordinal);
        Assert.DoesNotContain("RULE", prompt, StringComparison.Ordinal);
        Assert.DoesNotContain("Signature", prompt, StringComparison.Ordinal);
        Assert.DoesNotContain("Quoted Thread", prompt, StringComparison.Ordinal);
        Assert.DoesNotContain("Edit History", prompt, StringComparison.Ordinal);
    }

    [Fact]
    public void ALaterMessage_HasTheDraftAsItStandsAndTheRequest_AndNothingThatDidNotChange()
    {
        DraftPrompt words = New();
        words.Edit("Fix it", null, Round("Dear Anna", "Kind regards", "Are you there?"), first: true);
        string later = words.Edit("Shorten", History, Round("Dear Anna, hello", "Kind regards", "Are you there?"), first: false);

        Assert.StartsWith(Later, later, StringComparison.Ordinal);
        InOrder(later, "## Current Draft", "Dear Anna, hello", "## Current Request", "Action: Shorten");
        foreach (string known in new[] { "RULE", "Edit History", "first answer", "Kind regards", "Are you there?" })
        {
            Assert.DoesNotContain(known, later, StringComparison.Ordinal);
        }
    }

    /// <summary>The AI's own signature choice comes after the first answer, so the second message is the first to have one.</summary>
    [Fact]
    public void ALaterMessage_HasWhatCameOrChanged_AndSaysWhatWent()
    {
        DraftPrompt words = New();
        words.Edit("Fix it", null, Round("Dear Anna", "", "Are you there?"), first: true);

        string signed = words.Edit("Fix it", null, Round("Dear Anna", "Kind regards", "Are you there?"), first: false);
        InOrder(signed, "RULE OF A SIGNATURE", "## Current Draft", "## Signature", "Kind regards");
        Assert.Equal(1, Count(signed, "RULE"));
        Assert.DoesNotContain("Quoted Thread", signed, StringComparison.Ordinal);

        string cut = words.Edit("Fix it", null, Round("Dear Anna", "Kind regards", ""), first: false);
        InOrder(cut, "## Quoted Thread", "(no longer in the email)");
        Assert.DoesNotContain("## Signature", cut, StringComparison.Ordinal);

        _sections[PromptSection.Preamble] = "RULE NEW";
        string ruled = words.Edit("Fix it", null, Round("Dear Anna", "Kind regards", ""), first: false);
        InOrder(ruled, "From now on, in place of what you were told about this:", "RULE NEW", "## Current Draft");
        Assert.Equal(1, Count(ruled, "RULE"));
    }

    /// <summary>Left out and no more, Claude would go on following a rule that the person cleared, or that went with the signature.</summary>
    [Fact]
    public void ARuleThatNoLongerHolds_IsTakenBackInSoManyWords_AndOnce()
    {
        DraftPrompt words = New();
        DraftRound all = Round("Dear Anna", "Kind regards", "Are you there?");
        words.Edit("Fix it", null, all, first: true);

        _sections[PromptSection.ReplyRules] = " ";
        string cleared = words.Edit("Fix it", null, all, first: false);
        InOrder(cleared, "This no longer applies:", "RULE OF A REPLY", "## Current Draft");
        Assert.Equal(1, Count(cleared, "RULE"));
        Assert.DoesNotContain("RULE", words.Edit("Fix it", null, all, first: false), StringComparison.Ordinal);

        string unsigned = words.Edit("Fix it", null, Round("Dear Anna", "", "Are you there?"), first: false);
        InOrder(unsigned, "This no longer applies:", "RULE OF A SIGNATURE", "## Current Draft");

        string signed = words.Edit("Fix it", null, all, first: false);
        InOrder(signed, "RULE OF A SIGNATURE", "## Current Draft");
        Assert.DoesNotContain("no longer applies", signed, StringComparison.Ordinal);
        Assert.DoesNotContain("From now on", signed, StringComparison.Ordinal);
    }

    [Fact]
    public void AnotherConversation_IsToldEverythingAgain()
    {
        DraftPrompt words = New();
        DraftRound round = Round("Dear Anna", "Kind regards", "Are you there?");
        words.Edit("Fix it", null, round, first: true);
        words.Edit("Fix it", null, round, first: false);
        InOrder(words.Edit("Fix it", History, round, first: true), "RULE ONE", "## Edit History", "Kind regards", "Are you there?");
    }

    [Fact]
    public void ACallAfterTheFirst_NamesTheAnswerThatWasNotUsed_AndRepeatsItOnlyToAConversationThatDoesNotHaveIt()
    {
        DraftPrompt words = New();
        DraftRound first = Round("Dear Anna");
        words.Edit("Fix it", null, first, first: true);
        DraftRound next = first.After("an answer", new DraftVersion("Dear Anna\rP.S.", "", ""))!;

        string goesOn = words.Edit("Fix it", null, next, first: false);
        InOrder(goesOn, "## Your Previous Answer", "so your last answer was not used.", "## Changes Since", "Added:", "P.S.", "Adapt your previous answer");
        Assert.DoesNotContain("an answer", goesOn, StringComparison.Ordinal);

        InOrder(words.Edit("Fix it", null, next, first: true), "so this answer was not used:", "an answer", "## Changes Since", "P.S.");
    }

    [Fact]
    public void ANewEmail_SaysWhereWhatWasTypedCameFrom()
    {
        DraftRound first = Round("old text", startsOver: true);
        Assert.Contains("(empty - write it from scratch)", New().Edit("Draft", null, first, first: true), StringComparison.Ordinal);
        DraftRound next = first.After("an answer", new DraftVersion("old text\rAsk for a discount.", "", ""))!;
        string prompt = New().Edit("Draft", null, next, first: false);
        InOrder(prompt, DraftRound.TypedIntoANewEmail, "Ask for a discount.");
        Assert.DoesNotContain("old text", prompt, StringComparison.Ordinal);

        // It can be a reply, with the mail it answers and the rules for one in the same message.
        Assert.DoesNotContain("new email", prompt, StringComparison.Ordinal);
    }

    [Fact]
    public void ASelection_IsTheOnlyPartThatIsAskedFor()
    {
        string prompt = New().Edit("Fix it", null, Round("Dear Anna, one two", selected: "two"), first: true);
        InOrder(prompt, "## Current Request", "The user selected this part of the draft.", "two", "Write only the new text for that part.");
        Assert.DoesNotContain("Write the updated draft text only.", prompt, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null, "Draft")]
    [InlineData("  ", "Draft")]
    [InlineData(" Say yes ", "Draft: \"Say yes\"")]
    public void WhatAPersonTyped_StandsInQuotes(string? typed, string label)
    {
        Assert.Equal(label, DraftPrompt.LabelFor(typed));
    }

    [Fact]
    public void TheChoiceOfASignature_HasTheListAndTheMail_AndSaysOnceAndLastHowToAnswer()
    {
        SignatureInfo[] signatures = { new("Work", "Kind regards", null, null, null), new("Home", null, null, null, null) };
        string last = PromptDefaults.SignatureSelectionClosingLine;
        string prompt = DraftPrompt.ChooseSignature("CHOOSE ONE\n" + last.ToUpperInvariant() + "\n", signatures, "", "Are you there?", "Anna <anna@example.com>");

        InOrder(
            prompt, "CHOOSE ONE", "## Available Signatures (name + excerpt)", "Name: Work", "Excerpt: Kind regards", "Name: Home",
            "## Recipients", "Anna <anna@example.com>", "## Current Draft", "(empty - nothing typed yet)", "## Quoted Thread", "Are you there?", last);
        Assert.EndsWith(last, prompt.TrimEnd(), StringComparison.Ordinal);
        Assert.DoesNotContain(last.ToUpperInvariant(), prompt, StringComparison.Ordinal);
        Assert.DoesNotContain("## Recipients", DraftPrompt.ChooseSignature("", signatures, "Dear Anna", null, " "), StringComparison.Ordinal);
    }
}
