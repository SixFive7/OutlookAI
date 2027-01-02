// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in's own signature choice: when its AI's choice goes into a draft, from which signatures, and how its answer is
/// matched. Which signatures an account can use is in <c>SignatureSelectionTests</c>. That the pane asks only after it wrote the
/// body, and lets <see cref="SignatureAutoChoice.GoesIn"/> alone decide once the AI answered, is in
/// <c>TaskPaneSignatureChoiceTests</c>.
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
    [InlineData(null, true)] // never set: on
    [InlineData(1, true)]
    [InlineData(2, true)]
    [InlineData(0, false)]
    [InlineData("0", false)] // what somebody else put there is no yes
    public void ATickBox_IsOnUnlessUnticked(object? stored, bool expected)
    {
        FakeRegistry registry = new();
        if (stored != null)
        {
            registry.Set(@"Software\OutlookAI", "Box", stored);
        }

        Assert.Equal(expected, registry.ReadSwitch(@"Software\OutlookAI", "Box"));
        Assert.Equal(expected, registry.TryReadSwitch(@"Software\OutlookAI", "Box"));
    }

    [Fact]
    public void ATickBoxThatCannotBeRead_IsNoYes()
    {
        FakeRegistry registry = new() { RefusesRead = (_, _) => new UnauthorizedAccessException("Access is denied.") };

        Assert.Null(registry.TryReadSwitch(@"Software\OutlookAI", "Box"));
        Assert.Throws<UnauthorizedAccessException>(() => registry.ReadSwitch(@"Software\OutlookAI", "Box"));
    }

    /// <summary>The pane reads its switches where a refusal is told from a yes, each time it is about to act on one.</summary>
    [Fact]
    public void ThePaneReadsItsSwitches_WhereARefusalIsNoYes()
    {
        string service = SourceText.CodeOnly(SourceText.OfType("Services/ClaudeServices"));

        Assert.Contains("WindowsRegistry.Live.TryReadSwitch(AppKeyPath, DraftSession.FilesSettingValueName);", service, StringComparison.Ordinal);
        Assert.Contains("WindowsRegistry.Live.TryReadSwitch(AppKeyPath, SignatureAutoChoice.SettingValueName) == true;", service, StringComparison.Ordinal);
    }

    // ===== A signature a person changed =====

    [Theory]
    [InlineData("Kind regards\r\nJane", null, false)] // nothing to compare with
    [InlineData("Kind regards\r\nJane", "Kind regards\r\nJane", false)]
    [InlineData("Kind regards\r\nJane\r\n", "Kind regards\r\nJane", false)] // Word's trailing marks
    [InlineData("Vriendelijke groeten\r\nJane", "Kind regards\r\nJane", true)]
    [InlineData("", "Kind regards\r\nJane", true)] // a person deleted it
    [InlineData("Kind regards\r\nJane", "", true)] // a person added one where there was none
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
    [InlineData(SignaturePolicySource.Preference)] // a deployed default, which Outlook's own dialog treats as a policy
    public void ASettingNamingADefault_LeavesTheChoiceForOneMessage_PolicyOrDeployed(SignaturePolicySource source)
    {
        // The choice is for one message, and Outlook lets a person make it under such a setting. Only the stored signatures and
        // defaults are shut.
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
        SignatureEnvironment environment = SignatureEnvironment.Read(accounts.With(settings), folder.Root, folder.Directory);
        return SignatureSelector.Candidates(environment, new SignatureSendingAccount(address, null));
    }

    private static void AssertLeft(SignatureAutoChoiceOutcome expected, SignatureAutoChoicePlan plan)
    {
        Assert.Equal(expected, plan.Outcome);
        Assert.Empty(plan.Candidates);
    }

    // ===== Whether the AI's choice goes in, once it has answered =====

    /// <summary>
    /// With the tick box on, the AI's choice replaces a signature that an agent chose before, also when the choice is the
    /// account's default.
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
    [InlineData("")] // no signature in the draft
    [InlineData("\r/\r")] // a picture alone, as Word shows it: nothing to read it by
    public void ASignatureWithoutWords_IsNeverTakenForTheAIsChoice(string region)
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        IReadOnlyList<SignatureInfo> candidates = WordSignatures(folder);

        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Logo"), region, region, null, candidates));
        Assert.True(SignatureAutoChoice.GoesIn(Named(candidates, "Default"), region, region, null, candidates));
    }

    // ===== Words a person may have typed in the signature =====

    /// <summary>
    /// Word takes text typed right in front of the signature into the signature's region. So a region with any word that is no
    /// signature's stays, whatever the AI chose: replacing it would delete what a person typed.
    /// </summary>
    [Theory]
    [InlineData("as Outlook put it in", "Met vriendelijke groet,\rJane", true)]
    [InlineData("one that holds another one's words", "Met vriendelijke groet,\rJane\rExample Ltd", true)]
    [InlineData("no signature", "", true)]
    [InlineData("laid out Word's way", " Met  vriendelijke groet,\r\r\u00a0Jane\r", true)]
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

    /// <summary>An accent and a vowel sign are part of a word, however the text writes them.</summary>
    [Theory]
    [InlineData("\u0930\u093E\u092E", "\u0930\u093E\u092E", true)] // two names in Hindi that differ in their vowel signs only
    [InlineData("\u0930\u093E\u092E", "\u0930\u0940\u092E", false)]
    [InlineData("Andr\u00e9", "Andre\u0301", true)]
    [InlineData("M\u0300", "M", false)] // no one letter stands for these two
    public void TwoWordsThatDifferInASign_AreTwoWords(string file, string region, bool replaced)
    {
        using TempSignatureFolder folder = new();
        folder.Write("Name.htm", "<html><body><p>" + file + "</p></body></html>", Encoding.Unicode);
        folder.Write("EN.htm", "<html><body><p>Kind regards,</p><p>Jane</p></body></html>", Encoding.ASCII);

        Assert.Equal(replaced, SignatureAutoChoice.MayBeReplaced(region, region, null, SignatureCatalog.ListSignatures(folder.Directory)));
    }

    /// <summary>
    /// A sign at a word is part of what a person reads, and so is a mark on a letter: with one more or less, or another one, it is
    /// the person's own signature.
    /// </summary>
    [Theory]
    [InlineData("Tel 12345", "Tel +12345")]
    [InlineData("Fee 10.00", "Fee 100.0")]
    [InlineData("a.b@example.com", "ab@example.com")]
    [InlineData("50% off", "50 off")]
    [InlineData("\u0915\u093F", "\u0915\u0940")]
    public void ASignChangedByHand_IsAPersonsChange(string signature, string changed)
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        folder.Write("Mine.htm", "<html><body><p>Kind regards,</p><p>" + signature + "</p></body></html>", Encoding.UTF8);
        IReadOnlyList<SignatureInfo> installed = SignatureCatalog.ListSignatures(folder.Directory);

        Assert.True(SignatureAutoChoice.IsNothingButASignature("Kind regards,\r" + signature, null, null, installed));
        Assert.False(SignatureAutoChoice.IsNothingButASignature("Kind regards,\r" + changed, null, null, installed));
        Assert.True(SignatureAutoChoice.ChangedByPerson("Kind regards,\r" + changed, "Kind regards,\r" + signature));
    }

    /// <summary>What Word gives of a signature as it was put in is no change: its own hyphen, its bullets, cells, lines and an accent in two characters.</summary>
    [Theory]
    [InlineData("<ul><li>Sales</li><li>Service</li></ul>", "Sales\rService\r")]
    [InlineData("<p style='mso-list:l0 level1 lfo1'><span style='font-family:Symbol'>\u00B7<span>&nbsp; </span></span>Sales</p>", "Sales\r")]
    [InlineData("<table><tr><td>Tel</td><td>+31 1</td></tr></table>", "Tel\r\a+31 1\r\a\r\a")]
    [InlineData("<p>T&#8209;shirts</p>", "T\u001Eshirts\r")]
    [InlineData("<p>Jos&eacute;<br>Sales</p>", "Jose\u0301\vSales\r")]
    [InlineData("<p>extra&shy;ordinary</p>", "extra\u001Fordinary\r")]
    [InlineData("<p>Call \u260E\uFE0F me</p>", "Call \u260E me\r")]
    [InlineData("<p>sales@<b>example</b>.com</p>", "sales@example.com\r")]
    [InlineData("<p><img src=\"Mine_files/p.png\"> Jane</p>", "/ Jane\r")]
    public void WordsOwnWayToWriteASignature_IsNoChange(string html, string inWord)
    {
        using TempSignatureFolder folder = new TempSignatureFolder();
        folder.Write("Mine.htm", "<html><body>" + html + "</body></html>", Encoding.UTF8);

        Assert.True(SignatureAutoChoice.IsNothingButASignature(inWord, null, null, SignatureCatalog.ListSignatures(folder.Directory)));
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
    /// A name can end in a full stop or stand in quotes itself, and is matched with them. Where two names differ in nothing else,
    /// an answer that is neither of them names none.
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
