using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in's own signature choice (Q158, Q162 (b), narrowed by Q225, Q226 and Q231): when its AI's
/// choice goes into a draft, from which signatures, and how its answer is matched. The signatures it
/// chooses among are <see cref="SignatureSelector.Candidates"/>'s, pinned by <c>SignatureSelectionTests</c>;
/// what is pinned here is what only the add-in decides. That the pane asks only after it wrote the body
/// is pinned by <c>TaskPaneSignatureChoiceTests</c>.
/// </summary>
public sealed class SignatureAutoChoiceTests
{
    private static SignatureInfo Signature(string name) =>
        new SignatureInfo(name, name + " excerpt", @"C:\sig\" + name + ".htm", null, null, null, 0);

    private static SignatureCandidates Candidates(int usable = 2, bool disabled = false)
    {
        List<SignatureInfo> list = new List<SignatureInfo>();
        for (int i = 0; i < usable; i++)
        {
            list.Add(Signature("Sig" + i));
        }

        return new SignatureCandidates("Outlook", list, "Sig0", "Sig0", disabled);
    }

    // ===== The tick box =====

    [Theory]
    [InlineData(null, true)]   // never set: on, as the maintainer asked
    [InlineData(1, true)]
    [InlineData(2, true)]
    [InlineData(0, false)]
    public void TheTickBox_IsOnUnlessUnticked(int? stored, bool expected)
    {
        Assert.Equal(expected, SignatureAutoChoice.IsOn(stored));
    }

    // ===== A person's signature =====

    [Theory]
    [InlineData("Kind regards\r\nJane", null, false)]                    // nothing to compare with
    [InlineData("Kind regards\r\nJane", "Kind regards\r\nJane", false)]
    [InlineData("Kind regards\r\nJane\r\n", "Kind regards\r\nJane", false)] // Word's trailing marks
    [InlineData("Vriendelijke groeten\r\nJane", "Kind regards\r\nJane", true)]
    [InlineData("", "Kind regards\r\nJane", true)]                        // a person deleted it
    [InlineData("Kind regards\r\nJane", "", true)]                        // a person added one where there was none
    public void ASignatureChangedSinceItWasPut_IsAPersons(string now, string? before, bool expected)
    {
        Assert.Equal(expected, SignatureAutoChoice.ChangedByPerson(now, before));
    }

    // ===== Whether the AI's choice goes in =====

    [Fact]
    public void WithEverythingInPlace_TheAIChoosesAmongTheAccountsSignatures()
    {
        SignatureCandidates candidates = Candidates(usable: 3);

        SignatureAutoChoicePlan plan = SignatureAutoChoice.Plan(true, candidates, draftHasSignature: true, changedByPerson: false);

        Assert.Equal(SignatureAutoChoiceOutcome.Choose, plan.Outcome);
        Assert.Same(candidates.Usable, plan.Candidates);
    }

    [Fact]
    public void TheTickBoxOff_LeavesItAlone() =>
        AssertLeft(SignatureAutoChoiceOutcome.SettingOff, SignatureAutoChoice.Plan(false, Candidates(), true, false));

    [Fact]
    public void PolicyDisablingSignatures_LeavesItAlone() =>
        AssertLeft(SignatureAutoChoiceOutcome.SignaturesDisabled, SignatureAutoChoice.Plan(true, Candidates(disabled: true), true, false));

    [Fact]
    public void APersonsSignature_IsNeverReplaced() =>
        AssertLeft(SignatureAutoChoiceOutcome.ChosenByPerson, SignatureAutoChoice.Plan(true, Candidates(), true, changedByPerson: true));

    [Fact]
    public void ADraftWithoutASignature_GetsTheAIsChoiceAdded()
    {
        // Q226: where the pane wrote the body of a draft that has no signature, its AI's choice is added.
        SignatureCandidates candidates = Candidates(usable: 2);

        SignatureAutoChoicePlan plan = SignatureAutoChoice.Plan(true, candidates, draftHasSignature: false, changedByPerson: false);

        Assert.Equal(SignatureAutoChoiceOutcome.Choose, plan.Outcome);
        Assert.Same(candidates.Usable, plan.Candidates);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NoSignatureToUse_IsNothingToChooseBetween(bool draftHasSignature) =>
        AssertLeft(SignatureAutoChoiceOutcome.NothingToChooseBetween, SignatureAutoChoice.Plan(true, Candidates(0), draftHasSignature, false));

    [Fact]
    public void OneSignature_GoesInWhereThereIsNone_AndIsLeftWhereThereIsOne()
    {
        SignatureAutoChoicePlan added = SignatureAutoChoice.Plan(true, Candidates(1), draftHasSignature: false, changedByPerson: false);
        Assert.Equal(SignatureAutoChoiceOutcome.Choose, added.Outcome);
        Assert.Equal("Sig0", Assert.Single(added.Candidates).Name);

        AssertLeft(SignatureAutoChoiceOutcome.NothingToChooseBetween, SignatureAutoChoice.Plan(true, Candidates(1), true, false));
    }

    [Fact]
    public void ThePolicyRules_ComeBeforeAPersonsChoice()
    {
        // Disabled by policy: nothing may be inserted, whoever chose what.
        AssertLeft(SignatureAutoChoiceOutcome.SignaturesDisabled,
            SignatureAutoChoice.Plan(true, Candidates(disabled: true), false, true));
    }

    // ===== An administrator's setting, read through the rule the server's drafts use =====

    [Theory]
    [InlineData(SignaturePolicySource.CloudPolicy)]
    [InlineData(SignaturePolicySource.GroupPolicy)]
    [InlineData(SignaturePolicySource.Preference)] // a deployed default, which Outlook's own dialog treats as a policy (Q156 (d))
    public void ASettingNamingADefault_LeavesTheChoiceForOneMessage_PolicyOrDeployed(SignaturePolicySource source)
    {
        // Q231: the choice is the one message's, as Outlook lets a person choose per message under such a setting
        // (measured 2026-11-18, Q200 (a)); only the stored signatures and defaults are shut (Q228 (b)).
        SignatureCandidates candidates = CandidatesRead(new FakeSignatureSettings().Policy(source, newMessage: "Kind regards", reply: "Kind regards"));

        foreach (bool draftHasSignature in new[] { true, false })
        {
            SignatureAutoChoicePlan plan = SignatureAutoChoice.Plan(true, candidates, draftHasSignature, false);
            Assert.Equal(SignatureAutoChoiceOutcome.Choose, plan.Outcome);
            Assert.Equal(new[] { "Kind regards", "Vriendelijke groeten" }, plan.Candidates.Select(s => s.Name).OrderBy(n => n, StringComparer.Ordinal));
        }
    }

    [Fact]
    public void WithNoSetting_TheSameSignaturesAreAChoice() =>
        Assert.Equal(SignatureAutoChoiceOutcome.Choose,
            SignatureAutoChoice.Plan(true, CandidatesRead(new FakeSignatureSettings()), true, false).Outcome);

    /// <summary>Two signatures on disk and one POP3 account, read by <see cref="SignatureSelector.Candidates"/>.</summary>
    private static SignatureCandidates CandidatesRead(FakeSignatureSettings settings)
    {
        const string address = "jane@example.com";
        using TempSignatureFolder folder = new TempSignatureFolder();
        foreach (string name in new[] { "Kind regards", "Vriendelijke groeten" })
        {
            folder.Write(name + ".htm", "<html><body><p>" + name + "</p></body></html>", System.Text.Encoding.ASCII);
        }

        FakeProfileAccountRegistry accounts = new FakeProfileAccountRegistry()
            .Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(address, newSignature: "Kind regards"));
        SignatureEnvironment environment = SignatureEnvironment.Read(settings, accounts, "16.0", folder.Root, folder.Directory);
        return SignatureSelector.Candidates(environment, new SignatureSendingAccount(address, null), "Outlook");
    }

    private static void AssertLeft(SignatureAutoChoiceOutcome expected, SignatureAutoChoicePlan plan)
    {
        Assert.Equal(expected, plan.Outcome);
        Assert.Empty(plan.Candidates);
    }

    // ===== The AI's answer =====

    [Theory]
    [InlineData("Vriendelijke groeten", "Vriendelijke groeten")]
    [InlineData("  vriendelijke GROETEN \n", "Vriendelijke groeten")]
    [InlineData("\"Kind regards\"", "Kind regards")]
    [InlineData("'Kind regards'.", "Kind regards")]
    public void TheAnswer_IsMatchedToANameOnTheList(string answer, string expected)
    {
        IReadOnlyList<SignatureInfo> signatures = new[] { Signature("Kind regards"), Signature("Vriendelijke groeten") };

        Assert.Equal(expected, SignatureAutoChoice.FindNamed(signatures, answer)?.Name);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("Best wishes")]
    [InlineData("Kind regards, Jane")]
    public void AnAnswerNamingNothingOnTheList_ChoosesNothing(string? answer)
    {
        IReadOnlyList<SignatureInfo> signatures = new[] { Signature("Kind regards"), Signature("Vriendelijke groeten") };

        Assert.Null(SignatureAutoChoice.FindNamed(signatures, answer));
    }
}
