// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in's own signature choice (Q158, Q162 (b), narrowed by Q225, Q226 and Q231, and widened by Q248): when its
/// AI's choice goes into a draft, from which signatures, and how its answer is matched. The signatures it chooses among
/// are <see cref="SignatureSelector.Candidates"/>'s, pinned by <c>SignatureSelectionTests</c>; what is pinned here is
/// what only the add-in decides. That the pane asks only after it wrote the body, and lets <see cref="SignatureAutoChoice.GoesIn"/>
/// alone decide once the AI answered, is pinned by <c>TaskPaneSignatureChoiceTests</c>.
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

        return new SignatureCandidates(list, disabled);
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

    // ===== A signature a person changed =====

    [Theory]
    [InlineData("Kind regards\r\nJane", null, false)]                    // nothing to compare with
    [InlineData("Kind regards\r\nJane", "Kind regards\r\nJane", false)]
    [InlineData("Kind regards\r\nJane\r\n", "Kind regards\r\nJane", false)] // Word's trailing marks
    [InlineData("Vriendelijke groeten\r\nJane", "Kind regards\r\nJane", true)]
    [InlineData("", "Kind regards\r\nJane", true)]                        // a person deleted it
    [InlineData("Kind regards\r\nJane", "", true)]                        // a person added one where there was none
    public void ASignatureChangedSinceItWasPut_WasChangedByAPerson(string now, string? before, bool expected)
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
    public void ASignatureAPersonChanged_IsNeverReplaced() =>
        AssertLeft(SignatureAutoChoiceOutcome.ChangedByPerson, SignatureAutoChoice.Plan(true, Candidates(), true, changedByPerson: true));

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
        SignatureEnvironment environment = SignatureEnvironment.Read(settings, accounts, folder.Root, folder.Directory);
        return SignatureSelector.Candidates(environment, new SignatureSendingAccount(address, null));
    }

    private static void AssertLeft(SignatureAutoChoiceOutcome expected, SignatureAutoChoicePlan plan)
    {
        Assert.Equal(expected, plan.Outcome);
        Assert.Empty(plan.Candidates);
    }

    // ===== Whether the AI's choice goes in, once it has answered (Q248) =====

    /// <summary>
    /// The maintainer's words of 2026-12-21: "If the user has "auto signature" swithced on the signature may be changed.
    /// Even if the current version was chosen by an agent before." Until then the pane took any signature it had not put
    /// in itself for the account's default, so when the AI chose the default, an agent's other signature stayed.
    /// </summary>
    [Fact]
    public void AnAgentsSignature_GivesWayToTheAIsChoice_TheAccountsDefaultIncluded()
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = WordSignatures(folder);
        string agents = "Kind regards,\rAlex Example | Sales\r";

        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Default"), agents, agents, null, candidates));
        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Agent"), DefaultAsWordShowsIt, DefaultAsWordShowsIt, null, candidates));
    }

    [Fact]
    public void TheAIsChoice_IsNotPutInOverItself_WhoeverPutItThere()
    {
        // As Word shows the default it was given: its own spacing, the link's text, the accent from windows-1252.
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = WordSignatures(folder);
        string region = DefaultAsWordShowsIt;

        Assert.False(SignatureAutoChoice.GoesIn(Named(candidates, "Default"), region, region, null, candidates));
        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Agent"), region, region, null, candidates));
    }

    [Fact]
    public void WhatThePanePut_IsNotPutInOverItself_ButAnotherChoiceGoesIn()
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = WordSignatures(folder);
        const string put = "Kind regards,\rAlex Example";

        Assert.False(SignatureAutoChoice.GoesIn(Named(candidates, "Agent"), put, put, "agent", candidates));
        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Default"), put, put, "Agent", candidates));
    }

    [Fact]
    public void ASignatureAPersonChanged_Stays_WhateverTheAIChose()
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = WordSignatures(folder);
        string put = DefaultAsWordShowsIt;

        foreach (string name in new[] { "Default", "Agent", "Logo" })
        {
            Assert.False(SignatureAutoChoice.GoesIn(Named(candidates, name), put + "Ext. 12\r", put, "Default", candidates));
            Assert.False(SignatureAutoChoice.GoesIn(Named(candidates, name), string.Empty, put, null, candidates));
        }
    }

    [Fact]
    public void TwoSignaturesWithTheSameWords_CannotBeToldApart_SoTheAIsChoiceGoesIn()
    {
        // The same words, one with a banner: the draft's signature reads as both, so neither counts as in already.
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = WordSignatures(folder, ("Default banner", DefaultHtml.Replace("</div>", "<p><img src=\"Default%20banner_files/image001.png\" alt=\"Banner\"></p></div>", StringComparison.Ordinal)));
        string region = DefaultAsWordShowsIt;

        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Default banner"), region, region, null, candidates));
        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Default"), region, region, null, candidates));
    }

    [Theory]
    [InlineData("")]        // no signature in the draft
    [InlineData("\r/\r")]   // a picture alone, as Word shows it: nothing to read it by
    public void ASignatureWithoutWords_IsNeverTakenForTheAIsChoice(string region)
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = WordSignatures(folder);

        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Logo"), region, region, null, candidates));
        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Default"), region, region, null, candidates));
    }

    // ===== Words a person may have typed in the signature =====

    /// <summary>
    /// Word takes text typed right in front of the signature into the signature's region, and until 2026-12-28 the AI's
    /// choice then replaced both: only a change made after the pane last looked kept it out. Now a region with any word
    /// that is no signature's stays, whatever the AI chose.
    /// </summary>
    [Theory]
    [InlineData("as Outlook put it in", "Met vriendelijke groet,\rJane", true)]
    [InlineData("one that holds another one's words", "Met vriendelijke groet,\rJane\rExample Ltd", true)]
    [InlineData("no signature", "", true)]
    [InlineData("laid out Word's way", " Met  vriendelijke groet\r\r\u00a0Jane\r", true)]
    [InlineData("with its picture and its line", "Groeten,\rJane\r/\r/\r", true)]
    [InlineData("without its picture", "Groeten,\rJane\r", true)]
    [InlineData("a picture pasted in front", "/\rMet vriendelijke groet,\rJane", false)]
    [InlineData("a picture pasted in front of one with a picture", "/\rGroeten,\rJane\r/\r/\r", false)]
    [InlineData("a picture alone that no signature has", "/", false)]
    [InlineData("an accent its file spells as a name", "Andr\u00e9\rwww.example.com", true)]
    [InlineData("in a plain-text mail, from the .txt", "Andr\u00e9\rwww.example.com <https://www.example.com/>", true)]
    [InlineData("typed in front", "Bring the contract with you on Friday.\rMet vriendelijke groet,\rJane", false)]
    [InlineData("typed in front of the longer one", "See you then.\rMet vriendelijke groet,\rJane\rExample Ltd", false)]
    [InlineData("typed behind", "Met vriendelijke groet,\rJane\rPS call me", false)]
    [InlineData("typed in the middle", "Met vriendelijke groet,\rand thank you again\rJane", false)]
    [InlineData("a time typed in front", "10:30\rMet vriendelijke groet,\rJane", false)]
    [InlineData("an emoji typed in front", "\U0001F44D\rMet vriendelijke groet,\rJane", false)]
    [InlineData("another name typed in it", "Met vriendelijke groet,\rAlex", false)]
    [InlineData("other capitals", "Met Vriendelijke Groet,\rJANE", false)]
    [InlineData("a line taken out", "Met vriendelijke groet,", false)]
    [InlineData("a second signature under it", "Met vriendelijke groet,\rJane\rKind regards,\rJane", false)]
    [InlineData("a signature in no file", "Groeten, J. 12", false)]
    [InlineData("its file has changed since", "Met vriendelijke groet,\rJane\rOld Example Ltd", false)]
    public void ASignature_GivesWay_OnlyWhenEveryWordInItIsASignatures(string what, string region, bool replaced)
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = PlainSignatures(folder);

        Assert.True(replaced == SignatureAutoChoice.MayBeReplaced(region, region, null, candidates), what);
        Assert.True(replaced == SignatureAutoChoice.GoesIn(Named(candidates, "EN"), region, region, null, candidates), what);

        // Nor does "Select the best signature" put another one in its place before it has asked.
        Assert.True(replaced == SignatureAutoChoice.IsNothingButASignature(region, null, null, candidates), what);
        if (!replaced)
        {
            Assert.All(candidates, chosen => Assert.False(SignatureAutoChoice.GoesIn(chosen, region, region, null, candidates), what + ", " + chosen.Name));
        }
    }

    [Fact]
    public void WhatThePanePutIn_GivesWayWhileItReadsAsItDidThen_WhateverItsFileSaysNow()
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = PlainSignatures(folder);
        const string put = "Met vriendelijke groet,\rJane\rOld Example Ltd";
        const string typedInFront = "Bring the contract.\r" + put;

        Assert.True(SignatureAutoChoice.MayBeReplaced(put, put, "NL", candidates));
        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "EN"), put, put, "NL", candidates));
        Assert.False(SignatureAutoChoice.MayBeReplaced(typedInFront, put, "NL", candidates));
        Assert.False(SignatureAutoChoice.GoesIn(Named(candidates, "EN"), typedInFront, put, "NL", candidates));

        // Pressed for, one that somebody put in since through Outlook goes too, and so does an empty place.
        Assert.True(SignatureAutoChoice.IsNothingButASignature(put, put, "NL", candidates));
        Assert.False(SignatureAutoChoice.IsNothingButASignature(typedInFront, put, "NL", candidates));
        Assert.True(SignatureAutoChoice.IsNothingButASignature("Kind regards,\rJane", put, "NL", candidates));
        Assert.True(SignatureAutoChoice.IsNothingButASignature("", put, "NL", candidates));
    }

    /// <summary>
    /// A Dutch and an English signature, a longer Dutch one that holds the first, one with an accent and a link, and one
    /// with a line across the page and a picture, which Word writes twice.
    /// </summary>
    private static IReadOnlyList<SignatureInfo> PlainSignatures(TempSignatureFolder folder)
    {
        folder.Write("NL.htm", "<html><body><p>Met vriendelijke groet,</p><p>Jane</p></body></html>", Encoding.ASCII);
        folder.Write("NL long.htm", "<html><body><p>Met vriendelijke groet,</p><p>Jane</p><p>Example Ltd</p></body></html>", Encoding.ASCII);
        folder.Write("EN.htm", "<html><body><p>Kind regards,</p><p>Jane</p></body></html>", Encoding.ASCII);
        folder.Write("Link.htm", "<html><body><p>Andr&eacute;</p><p><a href=\"https://www.example.com/\">www.example.com</a></p></body></html>", Encoding.ASCII);
        folder.Write("Link.txt", "Andr\u00e9\r\nwww.example.com <https://www.example.com/>\r\n", Encoding.UTF8);
        folder.Write("Picture.htm", "<html><body><p>Groeten,</p><p>Jane</p><hr><p><!--[if gte vml 1]><v:shape><v:imagedata src=\"p.png\"/></v:shape><![endif]-->"
            + "<![if !vml]><img src=\"p.png\"><![endif]></p></body></html>", Encoding.ASCII);
        return SignatureCatalog.ListSignatures(folder.Directory);
    }

    private const string DefaultHtml =
        "<html><head><meta http-equiv=Content-Type content=\"text/html; charset=windows-1252\"><style><!-- p.MsoNormal {margin:0cm;} --></style></head>"
        + "<body lang=NL><div class=WordSection1><p class=MsoNormal>Met vriendelijke groet,<o:p></o:p></p>"
        + "<p class=MsoNormal>Jane&nbsp;Example | Caf\u00e9 de Buren<o:p></o:p></p>"
        + "<p class=MsoNormal><a href=\"https://www.example.com/\"><span style='color:#0563C1'>www.example.com</span></a><o:p></o:p></p></div></body></html>";

    /// <summary>
    /// The account's default, an agent's and a picture alone, written as Word writes a signature: windows-1252, a
    /// non-breaking space as an entity, the accent as its byte, a link. And any more, written the same way.
    /// </summary>
    private static IReadOnlyList<SignatureInfo> WordSignatures(TempSignatureFolder folder, params (string Name, string Html)[] more)
    {
        Encoding windows1252 = SignatureText.CodePage(1252);
        folder.Write("Default.htm", DefaultHtml, windows1252);
        folder.Write("Agent.htm", "<html><head><meta charset=windows-1252></head><body><p>Kind regards,</p><p>Alex Example | Sales</p></body></html>", windows1252);
        folder.Write("Logo.htm", "<html><body><p><img src=\"Logo_files/image001.png\" alt=\"Logo\"></p></body></html>", windows1252);
        foreach ((string name, string html) in more)
        {
            folder.Write(name + ".htm", html, windows1252);
        }

        return SignatureCatalog.ListSignatures(folder.Directory);
    }

    /// <summary>
    /// The default's signature region as Word shows it once put in from its file: its paragraph marks, the space it does
    /// not break, and of the link the text it shows - the field's result, which is what the region's text holds of a
    /// field. The live pane test reads that on a test machine, with a link in the default.
    /// </summary>
    private const string DefaultAsWordShowsIt = "Met vriendelijke groet,\rJane\u00a0Example | Caf\u00e9 de Buren\rwww.example.com\r";

    private static SignatureInfo Named(IReadOnlyList<SignatureInfo> signatures, string name) => signatures.Single(s => s.Name == name);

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

    /// <summary>
    /// A name can end in a full stop or stand in quotes itself. Until 2026-12-29 those were taken off the answer alone, so
    /// such a signature was never matched. Where two names differ in nothing else, an answer that is neither names none.
    /// </summary>
    [Theory]
    [InlineData("Example B.V.", "Example B.V.")]
    [InlineData("\"Example B.V.\"", "Example B.V.")]
    [InlineData("Example B.V", "Example B.V.")]
    [InlineData("the 'short'", "the 'short'")]
    [InlineData("Sales", "Sales")]
    [InlineData("Sales.", "Sales.")]
    [InlineData("'Sales.'", "Sales")]
    [InlineData("Team.", "Team.")]
    [InlineData("Team", null)]
    public void AName_WithAFullStopOrQuotesOfItsOwn_IsMatchedToo(string answer, string? expected)
    {
        IReadOnlyList<SignatureInfo> signatures =
            new[] { "Example B.V.", "the 'short'", "Sales.", "Sales", "Team.", "'Team'" }.Select(name => Signature(name)).ToArray();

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
