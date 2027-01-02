// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which signature a draft gets, and why: the one decision that the COM host composes by and that new_draft checks before it
/// asks Outlook anything. On fakes: the running profile against the default one, an Exchange account known by an alias, an
/// administrator's settings, roaming, somebody else's mailbox, "none", and the suggestion that a draft's result carries.
/// </summary>
public sealed class SignatureSelectionTests : IDisposable
{
    private const string Jan = "jan@example.com";
    private readonly TempSignatureFolder _folder = new TempSignatureFolder();

    public SignatureSelectionTests()
    {
        foreach (string name in new[] { "Home", "Office", "Office short", "Corporate", "Nederlands", "Roam (jan@example.com)", "Roam (other@example.com)" })
        {
            _folder.Write(name + ".htm", "<html><body><p>" + name + "</p></body></html>", System.Text.Encoding.ASCII);
        }
    }

    public void Dispose() => _folder.Dispose();

    // ------------------------------------------------------------------ parsing

    [Theory]
    [InlineData(null, SignatureRequestKind.AccountDefault, null)]
    [InlineData("", SignatureRequestKind.AccountDefault, null)]
    [InlineData("  ", SignatureRequestKind.AccountDefault, null)]
    [InlineData("none", SignatureRequestKind.None, null)]
    [InlineData(" NONE ", SignatureRequestKind.None, null)]
    [InlineData("None", SignatureRequestKind.None, null)]
    [InlineData(" Office ", SignatureRequestKind.Named, " Office ")]
    [InlineData("none of these", SignatureRequestKind.Named, "none of these")]
    public void TheArgument_LeftOut_None_OrAName(string? argument, SignatureRequestKind kind, string? name)
    {
        SignatureRequest request = SignatureRequest.Parse(argument);

        Assert.Equal(kind, request.Kind);
        Assert.Equal(name, request.Name);
    }

    // ------------------------------------------------------------------ left out: the effective default

    [Fact]
    public void LeftOut_TheRunningProfilesDefault_NotTheDefaultProfiles()
    {
        // DefaultProfile names one profile, and Outlook runs on another.
        SignatureEnvironment environment = Environment(Accounts()
            .Profile("Corpus", isDefault: true)
            .Add("Corpus", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Home"))
            .Add("Tier", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Office", replySignature: "Office short")));

        SignatureDecision newMail = Decide(environment, SignatureRequest.AccountDefault, false, running: "Tier");
        SignatureDecision reply = Decide(environment, SignatureRequest.AccountDefault, true, running: "Tier");

        Assert.Equal("Office", newMail.Name);
        Assert.Equal(SignatureDecision.SourceAccountDefault, newMail.Source);
        Assert.Equal("Tier", newMail.Profile);
        Assert.Contains("the profile Outlook is running, 'Tier'", newMail.Reason, StringComparison.Ordinal);
        Assert.Equal(_folder.PathOf("Office.htm"), newMail.FilePath, ignoreCase: true);
        Assert.Equal("Office short", reply.Name);
        Assert.True(newMail.IsDefault);
    }

    [Fact]
    public void LeftOut_WithoutARunningProfile_TheRecordedDefaultProfile_SaidSo()
    {
        SignatureEnvironment environment = Environment(Accounts()
            .Profile("Tier", isDefault: true)
            .Add("Corpus", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Home"))
            .Add("Tier", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Office")));

        SignatureDecision decision = Decide(environment, SignatureRequest.AccountDefault, false, running: null);

        Assert.Equal("Office", decision.Name);
        Assert.Contains("the default profile 'Tier'", decision.Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void LeftOut_SeveralProfiles_NoneRecordedAsDefault_NoRunningOne_NoSignature_NeverTheFirstMatch()
    {
        // Both profiles have the address. Whichever is read first must not win.
        SignatureEnvironment environment = Environment(Accounts()
            .Add("A", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Home"))
            .Add("B", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Office")));

        SignatureDecision decision = Decide(environment, SignatureRequest.AccountDefault, false, running: null);

        Assert.Null(decision.Name);
        Assert.Equal(SignatureDecision.SourceNone, decision.Source);
        Assert.Null(decision.Profile);
        Assert.Contains("none of the 2 profiles is recorded as the default", decision.Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void LeftOut_TheOnlyProfile_IsUsed()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Solo", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Home")));

        Assert.Equal("Home", Decide(environment, SignatureRequest.AccountDefault, false, running: null).Name);
    }

    [Fact]
    public void LeftOut_AnExchangeAccountAddedUnderAnAlias_IsFoundByTheNameOutlookShows()
    {
        // The profile entry is named after the alias; Outlook's Account.SmtpAddress is the primary.
        SignatureEnvironment environment = Environment(Accounts()
            .Add("Outlook", 1, FakeProfileAccountRegistry.Exchange("jan@alias.example.com", newSignature: "Corporate")));

        SignatureDecision byAddressOnly = SignatureSelector.Decide(environment, SignatureRequest.AccountDefault,
            new SignatureSendingAccount("jan.modaal@example.com", null), false, "Outlook");
        SignatureDecision withName = SignatureSelector.Decide(environment, SignatureRequest.AccountDefault,
            new SignatureSendingAccount("jan.modaal@example.com", "jan@alias.example.com"), false, "Outlook");

        // Without that name no entry matches, and the reason says so.
        Assert.Null(byAddressOnly.Name);
        Assert.Contains("no account of profile 'Outlook' matches jan.modaal@example.com", byAddressOnly.Reason, StringComparison.Ordinal);
        Assert.Equal("Corporate", withName.Name);
    }

    [Fact]
    public void LeftOut_NoDefault_OrItsFilesGone_NoSignature_WithTheReason()
    {
        SignatureEnvironment environment = Environment(Accounts()
            .Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan))
            .Add("Outlook", 2, FakeProfileAccountRegistry.Pop3("ghost@example.com", newSignature: "Deleted Long Ago")));

        SignatureDecision none = Decide(environment, SignatureRequest.AccountDefault, false, running: "Outlook");
        SignatureDecision gone = SignatureSelector.Decide(environment, SignatureRequest.AccountDefault,
            new SignatureSendingAccount("ghost@example.com", null), false, "Outlook");

        Assert.Null(none.Name);
        Assert.Contains(Jan + " has no default signature for new messages", none.Reason, StringComparison.Ordinal);
        Assert.Null(gone.Name);
        Assert.Contains("no signature of that name is in", gone.Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void LeftOut_WhereNoAccountIsKnown_GetsNone_AndTheResultSaysWhy()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Home")));

        SignatureDecision decision = SignatureSelector.Decide(environment, SignatureRequest.AccountDefault, null, true, "Outlook");

        Assert.Null(decision.Name);
        Assert.Contains("Outlook names none that the draft goes out from", decision.Reason, StringComparison.Ordinal);
        Assert.Contains("name one with signature to add it", decision.Reason, StringComparison.Ordinal);
        Assert.Null(decision.Refusal);
    }

    [Fact]
    public void MailInSomebodyElsesMailbox_GetsTheSignaturesOfTheAccountOutlookAnswersWith()
    {
        // No account delivers to such a mailbox. Outlook puts in the own default of the account it gives the reply.
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, replySignature: "Office short")));
        StandInAccount own = new(Jan, "Jan Modaal");
        StandInAccount other = new("other@example.com", "Other");

        SignatureSendingAccount? shared = OutlookComSession.SignatureAccountOf(null, new StandInMail(own));
        SignatureDecision decision = SignatureSelector.Decide(environment, SignatureRequest.AccountDefault, shared, true, "Outlook");

        Assert.Equal((Jan, "Jan Modaal"), (shared!.SmtpAddress, shared.DisplayName));
        Assert.Equal("Office short", decision.Name);
        Assert.Equal(SignatureDecision.SourceAccountDefault, decision.Source);
        Assert.Equal(Jan, OutlookComSession.SignatureAccountOf(own, new StandInMail(other))!.SmtpAddress);
        Assert.Null(OutlookComSession.SignatureAccountOf(null, new StandInMail(null)));
        Assert.Null(OutlookComSession.SignatureAccountOf(null, new object()));
    }

    /// <summary>An account and a mail as the product asks Outlook's objects about them.</summary>
    public sealed record StandInAccount(string SmtpAddress, string DisplayName);

    /// <inheritdoc cref="StandInAccount"/>
    public sealed record StandInMail(StandInAccount? SendUsingAccount);

    /// <summary>
    /// A default can go on naming a roaming signature of an account that is gone, or of another one: Outlook offers that to its own
    /// account alone, so no other one gets it by leaving the argument out.
    /// </summary>
    [Fact]
    public void LeftOut_AnotherAccountsRoamingSignature_IsNoDefault_ForADraftNorForASuggestion()
    {
        FakeProfileAccountRegistry accounts = Accounts()
            .Add("Outlook", 1, FakeProfileAccountRegistry.Exchange("other@example.com"))
            .Add("Outlook", 2, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Roam (other@example.com)"));
        SignatureEnvironment environment = Environment(accounts, new FakeSignatureSettings().Microsoft365());

        SignatureDecision left = Decide(environment, SignatureRequest.AccountDefault, false, running: "Outlook");

        Assert.Equal((null, null, SignatureDecision.SourceNone), (left.Name, left.FilePath, left.Source));
        Assert.Contains("a roaming signature of other@example.com", left.Reason, StringComparison.Ordinal);
        Assert.Null(Decide(environment, SignatureRequest.NoSignature, false, running: "Outlook").Suggestion);
        Assert.Null(Decide(environment, SignatureRequest.Named("Home"), false, running: "Outlook").Suggestion);

        // Its own it gets, and so does any account where nothing roams.
        SignatureDecision own = SignatureSelector.Decide(
            Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Exchange("other@example.com", newSignature: "Roam (other@example.com)")),
                new FakeSignatureSettings().Microsoft365()),
            SignatureRequest.AccountDefault, new SignatureSendingAccount("other@example.com", null), false, "Outlook");
        Assert.Equal("Roam (other@example.com)", own.Name);
        Assert.Equal("Roam (other@example.com)", Decide(Environment(accounts), SignatureRequest.AccountDefault, false, running: "Outlook").Name);
    }

    // ------------------------------------------------------------------ named

    [Fact]
    public void Named_GoesIn_AndTheAccountsOwnDefaultIsSuggested()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Office")));

        SignatureDecision decision = Decide(environment, SignatureRequest.Named("nederlands"), false, running: "Outlook");

        Assert.Equal("Nederlands", decision.Name);
        Assert.Equal(SignatureDecision.SourceRequested, decision.Source);
        Assert.Equal("Office", decision.Suggestion);
        Assert.Contains("'Office' is the default of " + Jan, decision.SuggestionReason, StringComparison.Ordinal);
        Assert.False(decision.IsDefault);
    }

    [Fact]
    public void Named_TheDefaultItself_SuggestsNothing()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Office")));

        Assert.Null(Decide(environment, SignatureRequest.Named("Office"), false, running: "Outlook").Suggestion);
    }

    /// <summary>A file's name may begin with a space, and a name sent with one too many still finds the signature without.</summary>
    [Fact]
    public void Named_IsTheSignatureOfExactlyThatName_WhenThereIsOne()
    {
        _folder.Write("\u3000Office.htm", "<p>another</p>", System.Text.Encoding.ASCII);
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "\u3000Office")));

        Assert.Equal("\u3000Office", Decide(environment, SignatureRequest.Parse("\u3000Office"), false, running: "Outlook").Name);
        Assert.Equal("Office", Decide(environment, SignatureRequest.Parse("Office"), false, running: "Outlook").Name);
        Assert.Equal("Home", Decide(environment, SignatureRequest.Parse("\u3000Home "), false, running: "Outlook").Name);
        Assert.Equal(_folder.PathOf("\u3000Office.htm"), Decide(environment, SignatureRequest.AccountDefault, false, running: "Outlook").FilePath);
    }

    [Fact]
    public void Named_Unknown_IsRefused_ListingWhatTheAccountCanUse()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan)));

        SignatureDecision decision = Decide(environment, SignatureRequest.Named("Nope"), false, running: "Outlook");

        Assert.NotNull(decision.Refusal);
        Assert.Contains("'Nope' was not found", decision.Refusal, StringComparison.Ordinal);
        Assert.Contains("Office short", decision.Refusal, StringComparison.Ordinal);
        Assert.Contains("\"none\"", decision.Refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void Named_AnotherAccountsRoamingSignature_IsRefused_WhileRoamingIsPossible_AndAllowedWhenItIsOff()
    {
        SignatureEnvironment roaming = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Exchange(Jan)), new FakeSignatureSettings().Microsoft365());
        SignatureEnvironment off = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Exchange(Jan)));

        SignatureDecision other = Decide(roaming, SignatureRequest.Named("Roam (other@example.com)"), false, running: "Outlook");
        SignatureDecision own = Decide(roaming, SignatureRequest.Named("Roam (jan@example.com)"), false, running: "Outlook");
        SignatureDecision device = Decide(roaming, SignatureRequest.Named("Home"), false, running: "Outlook");

        Assert.NotNull(other.Refusal);
        Assert.Contains("roaming signature of other@example.com", other.Refusal, StringComparison.Ordinal);
        Assert.DoesNotContain("Roam (other@example.com)", other.Refusal!.Substring(other.Refusal.IndexOf("can use", StringComparison.Ordinal)), StringComparison.Ordinal);
        Assert.Null(own.Refusal);
        Assert.Null(device.Refusal);
        Assert.Null(Decide(off, SignatureRequest.Named("Roam (other@example.com)"), false, running: "Outlook").Refusal);
    }

    [Fact]
    public void Named_WhereNoAccountIsKnown_ADeviceSignatureGoesIn()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan)));

        SignatureDecision decision = SignatureSelector.Decide(environment, SignatureRequest.Named("Corporate"), null, true, "Outlook");

        Assert.Equal("Corporate", decision.Name);
        Assert.Null(decision.Refusal);
    }

    // ------------------------------------------------------------------ none

    [Fact]
    public void None_NoSignature_RemovesAnExistingOne_AndSuggestsTheDefault()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, replySignature: "Office short")));

        SignatureDecision decision = Decide(environment, SignatureRequest.NoSignature, true, running: "Outlook");

        Assert.Null(decision.Name);
        Assert.True(decision.RemoveExisting);
        Assert.Equal(SignatureDecision.SourceNone, decision.Source);
        Assert.Equal("Office short", decision.Suggestion);
    }

    /// <summary>
    /// For a draft that is there already it is not known whether it is a reply. The account's default is suggested only when it is
    /// the same for both kinds: the one for new mail is none for a reply.
    /// </summary>
    [Theory]
    [InlineData("Office", "Office short", null)]
    [InlineData("Office", null, null)]
    [InlineData(null, "Office short", null)]
    [InlineData("Office", "office", "Office")]
    public void OfADraftOfUnknownKind_TheDefaultIsSuggested_OnlyWhereBothAreOne(string? newMail, string? reply, string? suggested)
    {
        SignatureEnvironment environment = Environment(
            Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: newMail, replySignature: reply)));

        foreach (SignatureRequest request in new[] { SignatureRequest.NoSignature, SignatureRequest.Named("Home") })
        {
            SignatureDecision decision = Decide(environment, request, null, running: "Outlook");
            Assert.Equal(suggested, decision.Suggestion);
            Assert.Equal(suggested == null, decision.SuggestionReason == null);
        }
    }

    // ------------------------------------------------------------------ policy

    [Fact]
    public void Policy_DisableSignatures_NoneByDefault_NamedRefused_NoneAllowed()
    {
        SignatureEnvironment environment = Environment(
            Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Office")),
            new FakeSignatureSettings().Policy(SignaturePolicySource.GroupPolicy, disable: true));

        SignatureDecision byDefault = Decide(environment, SignatureRequest.AccountDefault, false, "Outlook");
        SignatureDecision named = Decide(environment, SignatureRequest.Named("Office"), false, "Outlook");
        SignatureDecision none = Decide(environment, SignatureRequest.NoSignature, false, "Outlook");

        Assert.Null(byDefault.Name);
        Assert.Contains("disabled on this computer by Group Policy", byDefault.Reason, StringComparison.Ordinal);
        Assert.NotNull(named.Refusal);
        Assert.Null(none.Refusal);
        Assert.Empty(SignatureSelector.Candidates(environment, new SignatureSendingAccount(Jan, null)).Usable);
    }

    [Theory]
    [InlineData(SignaturePolicySource.CloudPolicy)]
    [InlineData(SignaturePolicySource.GroupPolicy)]
    [InlineData(SignaturePolicySource.Preference)]
    public void Policy_AnAdministratorsDefault_NeverDecidesTheDraftsDefault_TheAccountsOwnDoes(SignaturePolicySource source)
    {
        // Seen on Office LTSC 2024, under a policy and under a deployed setting alike: Outlook puts the account's own default in
        // a new mail, a reply and a forward, and nothing in a reply or a forward of an account without a default for those.
        SignatureEnvironment environment = Environment(
            Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Office")),
            new FakeSignatureSettings().Policy(source, newMessage: "Corporate", reply: "Office short"));

        SignatureDecision own = Decide(environment, SignatureRequest.AccountDefault, false, "Outlook");
        Assert.Equal("Office", own.Name);
        Assert.Equal(SignatureDecision.SourceAccountDefault, own.Source);

        SignatureDecision none = Decide(environment, SignatureRequest.AccountDefault, true, "Outlook");
        Assert.Null(none.Name);
        Assert.Equal(SignatureDecision.SourceNone, none.Source);
        Assert.Contains(Jan + " has no default signature for replies and forwards", none.Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void Policy_AForcedDefault_LeavesOneMessageAnotherSignature_OrNone()
    {
        // Under the policy Outlook's compose window keeps its Signature button open in a new mail, a reply and a forward (seen on
        // Office LTSC 2024), so one message may have another signature, or none.
        SignatureEnvironment environment = Environment(
            Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan, newSignature: "Home")),
            new FakeSignatureSettings().Policy(SignaturePolicySource.CloudPolicy, newMessage: "Corporate", reply: "Corporate"));

        Assert.Equal("Home", Decide(environment, SignatureRequest.AccountDefault, false, "Outlook").Name);
        foreach (bool? kind in new bool?[] { false, true, null })
        {
            SignatureDecision other = Decide(environment, SignatureRequest.Named("Office"), kind, "Outlook");
            Assert.Null(other.Refusal);
            Assert.Equal("Office", other.Name);
            Assert.Null(Decide(environment, SignatureRequest.NoSignature, kind, "Outlook").Refusal);
            Assert.Equal("Corporate", Decide(environment, SignatureRequest.Named("corporate"), kind, "Outlook").Name);
        }

        Assert.Equal("Home", Decide(environment, SignatureRequest.Named("Office"), false, "Outlook").Suggestion);

        // The add-in's own choice for one message is among the same signatures as without the policy.
        SignatureCandidates candidates = SignatureSelector.Candidates(environment, new SignatureSendingAccount(Jan, null));
        Assert.False(candidates.SignaturesDisabled);
        Assert.Contains(candidates.Usable, s => s.Name == "Office");
        Assert.Contains(candidates.Usable, s => s.Name == "Corporate");
    }

    // ------------------------------------------------------------------ the add-in's own choice

    [Fact]
    public void Candidates_WhatAnAccountMayChooseFrom()
    {
        SignatureEnvironment environment = Environment(
            Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Exchange(Jan, newSignature: "Office", replySignature: "Office short")),
            new FakeSignatureSettings().Microsoft365());

        SignatureCandidates candidates = SignatureSelector.Candidates(environment, new SignatureSendingAccount(Jan, null));

        // Every signature in the folder but the roaming ones of another account.
        Assert.Contains(candidates.Usable, s => s.Name == "Roam (jan@example.com)");
        Assert.DoesNotContain(candidates.Usable, s => s.Name == "Roam (other@example.com)");
        Assert.False(candidates.SignaturesDisabled);
    }

    /// <summary>
    /// What the pane's button puts in, and what it says when there is nothing to put in: of two accounts each has its own, and the
    /// account can be another one by the time the AI has answered.
    /// </summary>
    [Fact]
    public void Candidates_AreTheSendingAccounts_AndSayWhyThereAreNone()
    {
        SignatureCandidates Of(string account, FakeSignatureSettings settings) => SignatureSelector.Candidates(
            Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Exchange(Jan)).Add("Outlook", 2, FakeProfileAccountRegistry.Exchange("other@example.com")), settings),
            new SignatureSendingAccount(account, null));
        foreach (string device in new[] { "Home", "Office", "Office short", "Corporate", "Nederlands" })
        {
            File.Delete(_folder.PathOf(device + ".htm"));
        }

        SignatureCandidates jan = Of(Jan, new FakeSignatureSettings().Microsoft365());
        SignatureCandidates other = Of("other@example.com", new FakeSignatureSettings().Microsoft365());
        SignatureInfo chosen = Assert.Single(jan.Usable);

        Assert.Equal(("Roam (jan@example.com)", null), (chosen.Name, jan.WhyNone));
        Assert.Equal(chosen.HtmlPath, jan.Find(chosen)!.HtmlPath);
        Assert.Null(other.Find(chosen));
        Assert.Equal(2, other.Installed.Count); // the one in the draft is known by every signature there is

        SignatureCandidates disabled = Of(Jan, new FakeSignatureSettings().Microsoft365().Policy(SignaturePolicySource.GroupPolicy, disable: true));
        Assert.Contains("switched signatures off", disabled.WhyNone, StringComparison.Ordinal);
        Assert.Null(disabled.Find(chosen));
        Assert.Contains("for the account that sends this mail", Of("third@example.com", new FakeSignatureSettings().Microsoft365()).WhyNone, StringComparison.Ordinal);
        Assert.Contains("No signatures are installed", new SignatureCandidates(Array.Empty<SignatureInfo>(), false).WhyNone, StringComparison.Ordinal);
    }

    [Fact]
    public void Validate_BeforeComWork_ThrowsTheRefusal_AndHandsBackTheSignature()
    {
        SignatureEnvironment environment = Environment(Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Pop3(Jan)));

        Assert.Null(SignatureSelector.Validate(environment, SignatureRequest.AccountDefault, Jan, false));
        Assert.Null(SignatureSelector.Validate(environment, SignatureRequest.NoSignature, Jan, false));
        Assert.Equal("Office", SignatureSelector.Validate(environment, SignatureRequest.Named("office"), Jan, false)!.Name);
        SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(
            () => SignatureSelector.Validate(environment, SignatureRequest.Named("Nope"), Jan, false));
        Assert.Equal("signature_not_usable", refusal.Reason);
    }

    [Fact]
    public void Validate_AnUnknownName_WithTheAccountNotKnownYet_ListsTheRoamingSignaturesToo()
    {
        // A reply, a forward and update_draft name no account, so whose roaming signature may go in is not known. Left out, the
        // one of the draft's own account would be hidden from the AI that has to pick again.
        SignatureEnvironment environment = Environment(
            Accounts().Add("Outlook", 1, FakeProfileAccountRegistry.Exchange(Jan)), new FakeSignatureSettings().Microsoft365());

        string unknownAccount = Assert.Throws<SignatureRefusedException>(
            () => SignatureSelector.Validate(environment, SignatureRequest.Named("Nope"), null, true)).Message;
        Assert.Contains("'Nope' was not found", unknownAccount, StringComparison.Ordinal);
        Assert.Contains("Office short", unknownAccount, StringComparison.Ordinal);
        Assert.Contains("Roam (jan@example.com)", unknownAccount, StringComparison.Ordinal);
        Assert.Contains("Roam (other@example.com)", unknownAccount, StringComparison.Ordinal);

        // With the account known, as for new_draft, only what that account can use.
        string knownAccount = Assert.Throws<SignatureRefusedException>(
            () => SignatureSelector.Validate(environment, SignatureRequest.Named("Nope"), Jan, false)).Message;
        Assert.Contains("Roam (jan@example.com)", knownAccount, StringComparison.Ordinal);
        Assert.DoesNotContain("Roam (other@example.com)", knownAccount, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ helpers

    private static FakeProfileAccountRegistry Accounts() => new FakeProfileAccountRegistry();

    private SignatureEnvironment Environment(FakeProfileAccountRegistry accounts, FakeSignatureSettings? settings = null)
    {
        // Into the settings, so that the next call with the same accounts starts without them.
        return SignatureEnvironment.Read((settings ?? new FakeSignatureSettings()).With(accounts), _folder.Root, _folder.Directory);
    }

    private static SignatureDecision Decide(SignatureEnvironment environment, SignatureRequest request, bool? reply, string? running)
    {
        return SignatureSelector.Decide(environment, request, new SignatureSendingAccount(Jan, null), reply, running);
    }
}
