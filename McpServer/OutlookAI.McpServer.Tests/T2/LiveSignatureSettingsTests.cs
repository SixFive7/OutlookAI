// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Win32;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Which signature a draft gets under the settings that decide it: the defaults of the profile Outlook runs on when
/// another profile is recorded as the default, a default deployed in <c>Common\MailSettings</c> beside the account's
/// own, a signature folder in another place, and an administrator's policy. Each test asserts what OutlookAI does, and
/// writes what Outlook's own signature engine reports on a "MEASURED" line.
/// <para>
/// Outlook reads an administrator's policy, a deployed default and the accounts' own defaults when it starts. The live
/// runner's <c>-SignatureSettings</c> step makes those before that, and the tests that begin with
/// SetBeforeOutlookStarted need it. They read what Outlook itself does and hold OutlookAI to the same.
/// </para>
/// <para>
/// Every setting a test changes is one a user may write, is read first, and is put back exactly in finally; the
/// fixture's record of the registry fails the run when one is not. Signatures carry the test prefix; drafts carry the
/// tag and the run's marker and are deleted.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveSignatureSettingsTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSignatureSettingsTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void G1_ADraftGetsTheRunningProfilesDefault_WhicheverProfileIsRecordedAsTheDefault()
    {
        string running = _fixture.VerifySession.GetProfileName();
        SignaturesOutcome before = Service.ListSignatures();
        Assert.Equal(running, before.RunningProfile, ignoreCase: true);
        SignatureDefaultsRow? hubRow = _fixture.HubSignatureRow(running);
        if (hubRow == null)
        {
            _fixture.Settings.RequireProductionPopulation("the hub account in the running profile's account list");
            _output.WriteLine("PROVED NOTHING: the hub account is not in the running profile's account list.");
            return;
        }

        string? other = before.Profiles.Select(p => p.Name).FirstOrDefault(n => !ProfileAccountEntries.ProfileEquals(n, running));
        RawRegistryValues recordedDefault = RawRegistryValues.Capture(
            OutlookProfileRegistry.OutlookRootKeyPath, LiveProfileAccountRegistry.DefaultProfileValueName);
        RawRegistryValues hubDefaults = LivePhase4Fixture.CaptureDefaults(hubRow);
        using TestSignature sig = TestSignature.Create(Marker, "G1");
        string? draftId = null;
        try
        {
            _fixture.SetDefaultSignature(sig.Name, running, hubRow.Account, "new");
            if (other != null)
            {
                RawRegistryValues.Write(OutlookProfileRegistry.OutlookRootKeyPath, LiveProfileAccountRegistry.DefaultProfileValueName, other, RegistryValueKind.String);
            }
            else
            {
                _output.WriteLine("PROVED NOTHING (G1 half): this machine has one Outlook profile, so the running profile cannot differ "
                    + "from the recorded default here.");
            }

            SignaturesOutcome listing = Service.ListSignatures();
            Assert.Equal(running, listing.RunningProfile, ignoreCase: true);
            if (other != null)
            {
                Assert.Equal(other, listing.DefaultProfile, ignoreCase: true);
            }

            SignatureAccountView row = listing.Profiles.Single(p => p.Running == true).Accounts
                .Single(a => ProfileAccountEntries.AddressEquals(a.Account, hubRow.Account));
            Assert.Equal(sig.Name, row.NewMessage);
            Assert.Equal(sig.Name, row.EffectiveNewMessage);

            string agentText = "G1 default from the running profile " + Marker;
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null,
                _fixture.TaggedSubject("g1-running-profile"), agentText, display: false, signature: null);
            draftId = draft.EntryId;

            Assert.Equal(sig.Name, draft.Signature);
            Assert.Equal("accountDefault", draft.SignatureSource);
            Assert.Equal(running, draft.SignatureProfile, ignoreCase: true);
            Assert.True(draft.SignatureInjected, "the running profile's default must go in");
            ReadOutcome read = Service.Read(draft.EntryId);
            int agentAt = read.Body.IndexOf(agentText, StringComparison.Ordinal);
            int sigAt = read.Body.IndexOf(sig.BodyMarker, StringComparison.Ordinal);
            Assert.True(agentAt >= 0 && sigAt > agentAt, $"the default must follow the agent text (agent@{agentAt} sig@{sigAt})");

            OutlookSignatureEngineView engine = LiveOutlookTestMailer.ReadSignatureEngine(Hub, draft.EntryId, Marker);
            _output.WriteLine($"MEASURED G1: running='{running}' recordedDefault='{other ?? running}' draft={draft.Signature} "
                + $"source={draft.SignatureSource}; Outlook's engine new='{engine.NewMessageSignature ?? "-"}' "
                + $"reply='{engine.ReplyMessageSignature ?? "-"}' listsTestSignature={engine.Entries.Contains(sig.Name)} "
                + $"entries={engine.Entries.Count} error={engine.Error ?? "-"}");
        }
        finally
        {
            DeleteDraft(draftId);
            recordedDefault.Restore();
            hubDefaults.Restore();
        }

        LivePhase4Fixture.AssertDefaultsAre(hubRow);

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void G2_ADeployedDefault_GivesWayToTheAccountsOwn_AnotherChoiceStaysAllowed_AndOutlooksViewIsRecorded()
    {
        string running = _fixture.VerifySession.GetProfileName();
        SignatureDefaultsRow? hubRow = _fixture.HubSignatureRow(running);
        if (hubRow == null)
        {
            _fixture.Settings.RequireProductionPopulation("the hub account in the running profile's account list");
            _output.WriteLine("PROVED NOTHING: the hub account is not in the running profile's account list.");
            return;
        }

        string preferenceKey = SignaturePolicy.KeyPath(SignaturePolicySource.Preference);
        RawRegistryValues original = RawRegistryValues.Capture(preferenceKey, SignaturePolicy.NewSignatureValueName);
        if (SignaturePolicy.Read(new LiveSignatureSettingsRegistry()).NewMessage != null)
        {
            _output.WriteLine("PROVED NOTHING: this machine already deploys a new-message default in Common\\MailSettings; "
                + "the test does not overwrite a real setting.");
            return;
        }

        RawRegistryValues hubDefaults = LivePhase4Fixture.CaptureDefaults(hubRow);
        using TestSignature deployed = TestSignature.Create(Marker, "Pref");
        using TestSignature own = TestSignature.Create(Marker, "Own");
        List<string> drafts = new();
        try
        {
            // The account's own default, then a deployed one beside it, written while Outlook runs.
            _fixture.SetDefaultSignature(own.Name, running, hubRow.Account, "new");
            RawRegistryValues.Write(preferenceKey, SignaturePolicy.NewSignatureValueName, deployed.Name, RegistryValueKind.String);

            SignaturesOutcome listing = Service.ListSignatures();
            Assert.Equal(deployed.Name, listing.Policy!.NewMessage);
            Assert.Equal("preference", listing.Policy.NewMessageFrom);
            SignatureAccountView row = listing.Profiles.Single(p => p.Running == true).Accounts
                .Single(a => ProfileAccountEntries.AddressEquals(a.Account, hubRow.Account));
            Assert.Equal(own.Name, row.NewMessage);

            // The account's own default ranks above a deployed one, in Outlook too, so it is the one that counts. But
            // Outlook's own Signatures dialog shuts the choice of a default under a deployed setting as under a policy,
            // so OutlookAI refuses to change it.
            Assert.Equal(own.Name, row.EffectiveNewMessage);
            Assert.Equal("account", row.DefaultsFrom);
            Assert.False(row.DefaultsEditable);
            SignatureRefusedException locked = Assert.Throws<SignatureRefusedException>(() => _fixture.SetDefaultSignature(own.Name, running, hubRow.Account, "new"));
            Assert.Equal("default_set_by_policy", locked.Reason);

            // Nor is anything else written while the setting names one: no signature is created, changed or deleted,
            // whether the setting names it or not, and no default is set for the other kind of mail. Each refusal comes
            // before anything is written. A create that went through all the same would be removed with `deployed`,
            // whose name it starts with.
            string notCreated = deployed.Name + "-New";
            foreach (ManageSignatureRequest refused in new[]
            {
                new ManageSignatureRequest { Action = "create", Name = notCreated, BodyText = "G2 " + Marker },
                new ManageSignatureRequest { Action = "update", Name = own.Name, Replace = new[] { new SignatureTextEdit { Find = own.BodyMarker, Replace = "G2 changed" } } },
                new ManageSignatureRequest { Action = "delete", Name = own.Name },
                new ManageSignatureRequest { Action = "delete", Name = deployed.Name },
                new ManageSignatureRequest
                {
                    Action = "set_default", Name = own.Name, DefaultForProfile = running, DefaultForAccount = hubRow.Account, DefaultForScope = "reply",
                },
            })
            {
                SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(() => Service.ManageSignature(refused));
                Assert.Equal("default_set_by_policy", refusal.Reason);
            }

            Assert.False(File.Exists(Path.Combine(SignatureCatalog.DefaultSignatureDirectory, notCreated + ".htm")), "a refused create wrote a signature");
            Assert.Contains(own.BodyMarker, File.ReadAllText(own.FilePath), StringComparison.Ordinal);
            Assert.True(File.Exists(deployed.FilePath), "a refused delete removed the setting's signature");
            _output.WriteLine("MEASURED G2: with the deployed default written, manage_signature refused create, update, delete and a default "
                + "for the other scope (default_set_by_policy), and the signature folder kept both test signatures as they were");

            DraftOutcome byDefault = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null,
                _fixture.TaggedSubject("g2-own-default"), "G2 own default " + Marker, display: false, signature: null);
            drafts.Add(byDefault.EntryId);
            Assert.Equal(own.Name, byDefault.Signature);
            Assert.Equal("accountDefault", byDefault.SignatureSource);
            Assert.Contains(own.BodyMarker, Service.Read(byDefault.EntryId).Body, StringComparison.Ordinal);

            // Another choice stays allowed, the deployed one too, and the account's own default is suggested.
            DraftOutcome chosen = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null,
                _fixture.TaggedSubject("g2-chosen"), "G2 chosen " + Marker, display: false, signature: deployed.Name);
            drafts.Add(chosen.EntryId);
            Assert.Equal(deployed.Name, chosen.Signature);
            Assert.Equal(own.Name, chosen.SignatureSuggestion);

            OutlookSignatureEngineView engine = LiveOutlookTestMailer.ReadSignatureEngine(Hub, byDefault.EntryId, Marker);
            string verdict = engine.NewMessageSignature == null ? "unknown"
                : string.Equals(engine.NewMessageSignature, deployed.Name, StringComparison.OrdinalIgnoreCase) ? "deployed default"
                : string.Equals(engine.NewMessageSignature, own.Name, StringComparison.OrdinalIgnoreCase) ? "account's own default"
                : "something else";
            _output.WriteLine($"MEASURED G2 (preference, written while Outlook runs): OutlookAI uses the account's own default; "
                + $"Outlook's engine reports new='{engine.NewMessageSignature ?? "-"}' = {verdict}; error={engine.Error ?? "-"}");
        }
        finally
        {
            foreach (string draft in drafts)
            {
                DeleteDraft(draft);
            }

            original.Restore();
            hubDefaults.Restore();
        }

        LivePhase4Fixture.AssertDefaultsAre(hubRow);

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>
    /// With a signature setting an administrator made before Outlook started (<see cref="LiveSignatureSettingsStep"/>,
    /// which says what each of them sets): what Outlook itself puts in a new mail, a reply and a forward of the hub,
    /// whether its compose window leaves the signature of one message to the user (its Signature button), and that
    /// OutlookAI puts in the same and allows the same.
    /// <para>
    /// The hub account has an own default for one kind of mail only
    /// (<see cref="LiveSignatureSettingsStep.HubOwnDefaults"/>), so each run ranks the setting against the account's
    /// own default for that kind, and shows for the other what the setting does for an account without one.
    /// </para>
    /// <para>
    /// Outlook's side is read from compose windows opened on the objects Outlook's own commands make. Such a window can
    /// crash Outlook, and the runner keeps a full dump when one does. Everything measured is written down before the
    /// asserts. A run without the step proves nothing.
    /// </para>
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "LocalSignatures")]
    public void SetBeforeOutlookStarted_WhatOutlookInsertsInANewMailAReplyAndAForward_IsWhatOutlookAIInserts()
    {
        string? scenario = LiveSignatureSettingsStep.Current;
        if (scenario == null)
        {
            _fixture.Settings.RequireProductionPopulation(
                "a signature setting the live runner's -SignatureSettings step made before Outlook started");
            _output.WriteLine("PROVED NOTHING: what Outlook itself inserts under an administrator's signature setting (Q200, "
                + "Q201) needs the live runner's -SignatureSettings step, which makes the setting before Outlook starts; this run "
                + "had none.");
            return;
        }

        string running = _fixture.VerifySession.GetProfileName();
        SignatureDefaultsRow hubRow = _fixture.HubSignatureRow(running)
            ?? throw new InvalidOperationException("The hub account is not in the running profile's account list, where the "
                + "step set its own defaults.");

        // What the step promised, or there is nothing to read: both defaults of the setting from its own source, and
        // only test signatures named.
        SignaturePolicySource source = scenario == LiveSignatureSettingsStep.GroupPolicy
            ? SignaturePolicySource.GroupPolicy
            : SignaturePolicySource.Preference;
        SignaturePolicy policy = SignaturePolicy.Read(new LiveSignatureSettingsRegistry());
        Assert.False(policy.SignaturesDisabled, "the step never disables signatures");
        Dictionary<string, string> roles = new(StringComparer.Ordinal);
        if (LiveSignatureSettingsStep.WritesSetting(scenario))
        {
            Assert.Equal(source, policy.NewMessageSource);
            Assert.Equal(source, policy.ReplyForwardSource);
            roles[RequireTestSignature(policy.NewMessage, "the setting's new-mail default")] =
                source == SignaturePolicySource.GroupPolicy ? "the policy's new-mail default" : "the deployed new-mail default";
            roles[RequireTestSignature(policy.ReplyForward, "the setting's reply and forward default")] =
                source == SignaturePolicySource.GroupPolicy ? "the policy's reply default" : "the deployed reply default";
        }
        else
        {
            Assert.True(policy.NewMessage == null && policy.ReplyForward == null, "the control makes no setting, and OutlookAI reads none");
        }

        string? ownNew = hubRow.NewMessage == null ? null : RequireTestSignature(hubRow.NewMessage, "the hub account's own new-mail default");
        string? ownReply = hubRow.ReplyForward == null ? null : RequireTestSignature(hubRow.ReplyForward, "the hub account's own reply default");
        (bool ownNewPlanned, bool ownReplyPlanned) = LiveSignatureSettingsStep.HubOwnDefaults(scenario);
        Assert.True((ownNew != null) == ownNewPlanned && (ownReply != null) == ownReplyPlanned,
            $"the {scenario} step gives the hub its own defaults for {(ownNewPlanned ? "new mail" : string.Empty)}"
            + $"{(ownNewPlanned && ownReplyPlanned ? " and " : string.Empty)}{(ownReplyPlanned ? "replies" : string.Empty)}; "
            + $"the profile holds new '{ownNew ?? "-"}', reply '{ownReply ?? "-"}'");
        if (ownNew != null)
        {
            roles[ownNew] = "the account's own new-mail default";
        }

        if (ownReply != null)
        {
            roles[ownReply] = "the account's own reply default";
        }

        List<string> candidates = roles.Keys.ToList();
        foreach (string name in candidates)
        {
            Assert.True(File.Exists(Path.Combine(SignatureCatalog.DefaultSignatureDirectory, name + ".htm")), name + " is not in the signature folder");
        }

        string Role(string inserted) => roles.TryGetValue(inserted, out string? role) ? "'" + inserted + "' (" + role + ")" : inserted;

        // How the step wrote the two values: Outlook treats an expandable string and a plain one differently.
        string settingKey = SignaturePolicy.KeyPath(source);
        string valueKinds = RegistryValueKinds(settingKey, SignaturePolicy.NewSignatureValueName, SignaturePolicy.ReplySignatureValueName);
        _output.WriteLine($"MEASURED {scenario}: HKCU\\{settingKey} holds {valueKinds}; the hub's own defaults are new '{ownNew ?? "-"}', "
            + $"reply '{ownReply ?? "-"}'");

        string seedSubject = _fixture.TaggedSubject("signature-step-seed");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, "Seed for the signature setting measurement " + Marker, attachmentPath: null);
        ComMailBrief seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);

        List<string> drafts = new();
        try
        {
            // Outlook's side: what it puts in itself, and whether its compose window leaves the choice to the user.
            Dictionary<OutlookComposeKind, string> outlookInserted = new();
            Dictionary<OutlookComposeKind, bool?> signatureMenu = new();
            List<string> unread = new();
            foreach (OutlookComposeKind kind in new[] { OutlookComposeKind.New, OutlookComposeKind.Reply, OutlookComposeKind.Forward })
            {
                OutlookOwnSignatureReading reading = LiveOutlookTestMailer.ReadOutlookOwnSignature(
                    Hub, Hub, kind, kind == OutlookComposeKind.New ? null : seed.EntryId, Marker);
                string inserted = LiveSignatureSettingsStep.Classify(reading.SignatureRegionText, reading.DocumentText, candidates);
                outlookInserted[kind] = inserted;
                signatureMenu[kind] = reading.SignatureMenuEnabled;
                IReadOnlyList<string> listed = reading.Engine.Entries;
                _output.WriteLine($"MEASURED {scenario} {kind}: Outlook inserted {Role(inserted)}; its signature region "
                    + $"{(reading.SignatureRegionFound ? "is there" : "is not there")}; editor after {reading.EditorAttempts} attempt(s); "
                    + $"sends from {(ProfileAccountEntries.AddressEquals(reading.SendingAccount, Hub) ? "the hub" : reading.SendingAccount == null ? "(unread)" : "another account")}; "
                    + $"Signature button enabled={Show(reading.SignatureMenuEnabled)} visible={Show(reading.SignatureMenuVisible)}"
                    + (reading.SignatureMenuError == null ? string.Empty : " (" + reading.SignatureMenuError + ")")
                    + $"; Word's engine new='{ShowName(reading.Engine.NewMessageSignature)}' reply='{ShowName(reading.Engine.ReplyMessageSignature)}', "
                    + $"{listed.Count} listed, {listed.Count(n => candidates.Contains(n, StringComparer.Ordinal))} of the step's"
                    + (reading.Engine.Error == null ? string.Empty : " (" + reading.Engine.Error + ")")
                    + $"; error={reading.Error ?? "-"}");
                if (reading.Error != null || inserted == LiveSignatureSettingsStep.NotRead)
                {
                    unread.Add(kind + ": " + (reading.Error ?? "nothing to read"));
                }
            }

            // OutlookAI's side: the default a draft gets, and whether one message may have another signature or none.
            Dictionary<OutlookComposeKind, string> outlookAiInserted = new();
            DraftOutcome newDraft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null,
                _fixture.TaggedSubject("signature-step-new"), "Signature step new mail " + Marker, display: false, signature: null);
            drafts.Add(newDraft.EntryId);
            outlookAiInserted[OutlookComposeKind.New] = InsertedByOutlookAI(newDraft, candidates);
            DraftOutcome replyDraft = Service.ReplyDraft(seed.EntryId, "Signature step reply " + Marker, replyAll: false, display: false, signature: null);
            drafts.Add(replyDraft.EntryId);
            outlookAiInserted[OutlookComposeKind.Reply] = InsertedByOutlookAI(replyDraft, candidates);
            DraftOutcome forwardDraft = Service.ForwardDraft(seed.EntryId, "Signature step forward " + Marker, to: Hub, display: false, signature: null);
            drafts.Add(forwardDraft.EntryId);
            outlookAiInserted[OutlookComposeKind.Forward] = InsertedByOutlookAI(forwardDraft, candidates);

            // Another signature than the one the new mail got, in Outlook as in OutlookAI.
            string anotherNew = candidates.First(c => !string.Equals(c, outlookInserted[OutlookComposeKind.New], StringComparison.Ordinal)
                && !string.Equals(c, outlookAiInserted[OutlookComposeKind.New], StringComparison.Ordinal));
            (bool namedAllowed, string namedWhy) = TryDraft(drafts, () => Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null,
                _fixture.TaggedSubject("signature-step-named"), "Signature step named " + Marker, display: false, signature: anotherNew));
            (bool noneAllowed, string noneWhy) = TryDraft(drafts, () => Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null,
                _fixture.TaggedSubject("signature-step-none"), "Signature step none " + Marker, display: false, signature: SignatureRequest.NoSignatureKeyword));
            foreach (OutlookComposeKind kind in outlookAiInserted.Keys)
            {
                _output.WriteLine($"MEASURED {scenario} {kind}: OutlookAI inserts {Role(outlookAiInserted[kind])}");
            }

            _output.WriteLine($"MEASURED {scenario}: OutlookAI {(namedAllowed ? "allows" : "refuses")} '{anotherNew}' in one new mail ({namedWhy}) "
                + $"and {(noneAllowed ? "allows" : "refuses")} none ({noneWhy})");

            // OutlookAI must do what Outlook does.
            Assert.True(unread.Count == 0, "Outlook's side could not be read: " + string.Join("; ", unread));
            foreach (OutlookComposeKind kind in outlookInserted.Keys)
            {
                Assert.True(
                    string.Equals(outlookInserted[kind], outlookAiInserted[kind], StringComparison.Ordinal),
                    $"{kind}: Outlook inserts {Role(outlookInserted[kind])}, OutlookAI {Role(outlookAiInserted[kind])}");
            }

            bool? outlookLeavesTheChoice = signatureMenu[OutlookComposeKind.New];
            Assert.True(outlookLeavesTheChoice != null, "the Signature button of Outlook's new mail could not be read");
            Assert.True(namedAllowed == outlookLeavesTheChoice.Value,
                $"Outlook's Signature button is {(outlookLeavesTheChoice.Value ? "enabled" : "disabled")}, and OutlookAI "
                + $"{(namedAllowed ? "allows" : "refuses")} another signature in one message ({namedWhy})");
            Assert.True(noneAllowed == outlookLeavesTheChoice.Value,
                $"Outlook's Signature button is {(outlookLeavesTheChoice.Value ? "enabled" : "disabled")}, and OutlookAI "
                + $"{(noneAllowed ? "allows" : "refuses")} no signature in one message ({noneWhy})");
        }
        finally
        {
            foreach (string draft in drafts)
            {
                DeleteDraft(draft);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>
    /// With the same signature setting made before Outlook started: what Outlook's own Signatures dialog lets a user
    /// do, and that OutlookAI allows the same. The runner read the dialog before the tests
    /// (<c>Testbed/guest/Measure-SignatureDialog.ps1</c>, which closes it as Cancel does) and hands over the file in
    /// <see cref="LiveSignatureSettingsStep.DialogVariableName"/>.
    /// <para>
    /// While the dialog's New messages and Replies/forwards boxes, its signature list and its New button are shut,
    /// manage_signature must refuse every write. While they are open it may refuse none for the setting. OutlookAI's
    /// side is asked of the rule that the refusal itself asks, <see cref="SignaturePolicy.LocksSignatures"/>, which T1
    /// <c>SignatureManagerTests</c> holds to every action, so nothing is written here. Everything measured is written
    /// down before the asserts. A run without the step proves nothing.
    /// </para>
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void SetBeforeOutlookStarted_TheSignaturesDialog_LetsAUserChangeAndDeleteWhatOutlookAIDoes()
    {
        string? scenario = LiveSignatureSettingsStep.Current;
        if (scenario == null)
        {
            _fixture.Settings.RequireProductionPopulation(
                "a signature setting the live runner's -SignatureSettings step made before Outlook started");
            _output.WriteLine("PROVED NOTHING: what Outlook's own Signatures dialog allows under an administrator's signature "
                + "setting (Q156) needs the live runner's -SignatureSettings step, which reads the dialog before the suite; this "
                + "run had none.");
            return;
        }

        string path = LiveSignatureSettingsStep.DialogReadingPath
            ?? throw new InvalidOperationException("The runner made the " + scenario + " setting but read no Signatures dialog: "
                + LiveSignatureSettingsStep.DialogVariableName + " is not set in the guest task.");
        Assert.True(File.Exists(path), "The runner's reading of the Signatures dialog is missing: " + path
            + ". signature-dialog.log beside it says why.");
        SignatureDialogReading dialog = LiveSignatureSettingsStep.ParseDialogReading(File.ReadAllText(path));

        string running = _fixture.VerifySession.GetProfileName();
        SignatureDefaultsRow hubRow = _fixture.HubSignatureRow(running)
            ?? throw new InvalidOperationException("The hub account is not in the running profile's account list, where the "
                + "step set its own defaults.");
        SignaturePolicy policy = SignaturePolicy.Read(new LiveSignatureSettingsRegistry());
        string setting = policy.NewMessageSource == SignaturePolicySource.GroupPolicy ? "the policy's" : "the deployed";
        Dictionary<string, string> roles = new(StringComparer.Ordinal);
        if (LiveSignatureSettingsStep.WritesSetting(scenario))
        {
            roles[RequireTestSignature(policy.NewMessage, "the setting's new-mail default")] = setting + " new-mail default";
            roles[RequireTestSignature(policy.ReplyForward, "the setting's reply and forward default")] = setting + " reply default";
        }
        if (hubRow.NewMessage != null)
        {
            roles[RequireTestSignature(hubRow.NewMessage, "the hub account's own new-mail default")] = "the account's own new-mail default";
        }

        if (hubRow.ReplyForward != null)
        {
            roles[RequireTestSignature(hubRow.ReplyForward, "the hub account's own reply default")] = "the account's own reply default";
        }

        string Box(SignatureDialogControl? control) => control == null
            ? "not found"
            : $"'{control.Value ?? "-"}' ({control.Type}, enabled={Show(control.Enabled)})";

        _output.WriteLine($"MEASURED {scenario} Signatures dialog: found={dialog.DialogFound} class={dialog.DialogClass ?? "-"} "
            + $"settled after {(dialog.SettledAfterSeconds == null ? "- (read as it was)" : dialog.SettledAfterSeconds + " s")}; closed={dialog.Closed}; "
            + $"signature folder unchanged={Show(dialog.FolderUnchanged)}"
            + (dialog.FolderChanges.Count == 0 ? string.Empty : " (" + string.Join(", ", dialog.FolderChanges) + ")")
            + $"; signature defaults unchanged={Show(dialog.DefaultsUnchanged)}"
            + (dialog.DefaultsChanges.Count == 0 ? string.Empty : " (" + string.Join(", ", dialog.DefaultsChanges) + ")"));
        _output.WriteLine($"MEASURED {scenario} Signatures dialog: E-mail account {Box(dialog.Account)}; New messages {Box(dialog.NewMessages)}; "
            + $"Replies/forwards {Box(dialog.RepliesForwards)}; signature list enabled={Show(dialog.SignatureList?.Enabled)} "
            + $"(its items {(dialog.ItemsExposed == true ? "exposed" : "not exposed")}); New enabled={Show(dialog.NewButton?.Enabled)}; "
            + $"Delete enabled={Show(dialog.Delete?.Enabled)}");
        foreach (SignatureDialogEntry entry in dialog.Signatures)
        {
            _output.WriteLine($"MEASURED {scenario} Signatures dialog: '{entry.Name}' ({(roles.TryGetValue(entry.Name, out string? role) ? role : "another test signature")}) "
                + $"selected={entry.Selected}, then Delete enabled={Show(entry.DeleteEnabled)}" + (entry.Error == null ? string.Empty : " (" + entry.Error + ")"));
        }

        foreach (string change in dialog.DefaultsChanges)
        {
            _output.WriteLine($"MEASURED {scenario} Signatures dialog: opening it changed a signature default - {change}");
        }

        _output.WriteLine($"MEASURED {scenario} Signatures dialog: {dialog.Controls.Count} named controls - "
            + string.Join(" | ", dialog.Controls.Select(c => c.Type + " '" + c.Name + "'" + (c.Enabled == false ? " disabled" : string.Empty))));
        _output.WriteLine($"MEASURED {scenario}: OutlookAI "
            + (policy.LocksSignatures
                ? "refuses every manage_signature write - " + policy.DescribeNamedDefaults()
                : "refuses no manage_signature write for a setting - none names a default"));

        // The reading is whole, and the probe pressed nothing: the signature folder is as it was, and without a setting
        // so is every signature default. Under a setting the dialog itself rewrites the defaults as it opens.
        Assert.True(dialog.Refused == null, "the dialog probe refused: " + dialog.Refused);
        Assert.True(dialog.Errors.Count == 0, "the dialog probe failed: " + string.Join("; ", dialog.Errors));
        Assert.True(dialog.DialogFound && dialog.Closed, "the Signatures dialog was not both found and closed");
        Assert.True(dialog.FolderUnchanged == true, "the Signatures dialog changed the signature folder: " + string.Join(", ", dialog.FolderChanges));
        if (!LiveSignatureSettingsStep.WritesSetting(scenario))
        {
            Assert.True(dialog.DefaultsUnchanged == true, "without a setting the Signatures dialog changed signature defaults: "
                + string.Join(", ", dialog.DefaultsChanges));
        }

        Assert.True(dialog.NewMessages?.Enabled != null && dialog.RepliesForwards?.Enabled != null && dialog.SignatureList?.Enabled != null
            && dialog.NewButton?.Enabled != null,
            "the dialog's default boxes, its signature list or its New button could not be read");

        // OutlookAI must refuse what the dialog will not let a user do, and allow what it does: change each default in
        // its two boxes, make a signature with the New button, and edit, rename or delete one, which a user can do only
        // after picking it from the list.
        string verdict = policy.LocksSignatures ? "refuses every write" : "refuses no write for a setting";
        foreach ((string what, SignatureDialogControl control) in new[]
        {
            ("New messages box", dialog.NewMessages!),
            ("Replies/forwards box", dialog.RepliesForwards!),
            ("signature list", dialog.SignatureList!),
            ("New button", dialog.NewButton!),
        })
        {
            bool shut = control.Enabled == false;
            Assert.True(shut == policy.LocksSignatures,
                $"the dialog's {what} is {(shut ? "disabled" : "enabled")}, and OutlookAI {verdict} (SignaturePolicy.LocksSignatures)");
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void G3_ARelocatedSignatureFolder_IsWhereSignaturesAreListedWrittenAndInserted()
    {
        string key = SignatureFolder.RegistryKeyPath;
        RawRegistryValues original = RawRegistryValues.Capture(key, SignatureFolder.RegistryValueName);
        bool wasRecorded = SignatureFolder.Current().FromRegistry;
        string defaultFolder = SignatureCatalog.DefaultSignatureDirectory;
        string relocatedName = SignatureCatalog.TestSignaturePrefix + "Folder" + Marker;
        string relocatedPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", relocatedName);
        string name = SignatureCatalog.TestSignaturePrefix + "Reloc" + Marker;
        string bodyMarker = "OutlookAI MCP verplaatste handtekening " + Marker;
        string? draftId = null;
        try
        {
            RawRegistryValues.Write(key, SignatureFolder.RegistryValueName, relocatedName, RegistryValueKind.String);

            SignaturesOutcome listing = Service.ListSignatures();
            Assert.Equal("registry", listing.Folder.Source);
            Assert.Equal(relocatedPath, listing.Folder.Path, ignoreCase: true);

            ManageSignatureOutcome created = Service.ManageSignature(new ManageSignatureRequest
            {
                Action = "create",
                Name = name,
                BodyText = "Met vriendelijke groet,\r\n" + bodyMarker,
            });
            Assert.Equal(relocatedPath, created.Folder, ignoreCase: true);
            Assert.True(File.Exists(Path.Combine(relocatedPath, name + ".htm")), "the signature must land in the relocated folder");
            Assert.False(File.Exists(Path.Combine(defaultFolder, name + ".htm")), "and not in the default one");
            Assert.Contains(Service.ListSignatures().Signatures, s => s.Name == name);

            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null,
                _fixture.TaggedSubject("g3-relocated"), "G3 relocated folder " + Marker, display: false, signature: name);
            draftId = draft.EntryId;
            Assert.True(draft.SignatureApplied, $"the relocated signature must go in (error: {draft.SignatureError ?? "-"})");
            Assert.Contains(bodyMarker, Service.Read(draft.EntryId).Body, StringComparison.Ordinal);

            OutlookSignatureEngineView engine = LiveOutlookTestMailer.ReadSignatureEngine(Hub, draft.EntryId, Marker);
            _output.WriteLine($"MEASURED G3: value='{relocatedName}' (set while Outlook runs); Outlook's engine lists the relocated "
                + $"signature: {engine.Entries.Contains(name)}; lists {engine.Entries.Count} signature(s); error={engine.Error ?? "-"}");
        }
        finally
        {
            DeleteDraft(draftId);
            original.Restore();
            if (Directory.Exists(relocatedPath) && Path.GetFileName(relocatedPath).StartsWith(SignatureCatalog.TestSignaturePrefix, StringComparison.Ordinal))
            {
                Directory.Delete(relocatedPath, recursive: true);
            }
        }

        Assert.False(Directory.Exists(relocatedPath), "the relocated test folder must be gone");
        Assert.Equal(wasRecorded ? "registry" : "default", Service.ListSignatures().Folder.Source);
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>A name the step set, which must be that of a test signature, the only kind a test may name.</summary>
    private static string RequireTestSignature(string? name, string what)
    {
        Assert.True(name != null, what + " is not set - the step sets it");
        Assert.True(name!.StartsWith(SignatureCatalog.TestSignaturePrefix, StringComparison.Ordinal),
            what + " is not a test signature - the step names only " + SignatureCatalog.TestSignaturePrefix + "* ones");
        return name;
    }

    private string InsertedByOutlookAI(DraftOutcome draft, IReadOnlyList<string> candidates)
    {
        return LiveSignatureSettingsStep.Classify(null, Service.Read(draft.EntryId).Body, candidates);
    }

    private static (bool Allowed, string Why) TryDraft(List<string> drafts, Func<DraftOutcome> make)
    {
        try
        {
            DraftOutcome draft = make();
            drafts.Add(draft.EntryId);
            return (true, draft.SignatureSource ?? "-");
        }
        catch (SignatureRefusedException refusal)
        {
            return (false, refusal.Reason);
        }
    }

    private static string Show(bool? value) => value == null ? "(unread)" : value.Value ? "true" : "false";

    /// <summary>Each value's kind as it stands, or absent: "NewSignature REG_EXPAND_SZ, ReplySignature REG_EXPAND_SZ".</summary>
    private static string RegistryValueKinds(string keyPath, params string[] valueNames)
    {
        using RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: false);
        return string.Join(", ", valueNames.Select(name =>
        {
            if (key == null || key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames) == null)
            {
                return name + " absent";
            }

            return name + " " + (key.GetValueKind(name) switch
            {
                RegistryValueKind.String => "REG_SZ",
                RegistryValueKind.ExpandString => "REG_EXPAND_SZ",
                RegistryValueKind.Binary => "REG_BINARY",
                RegistryValueKind kind => kind.ToString(),
            });
        }));
    }

    /// <summary>A signature name as a log may show it: a test signature's whole, of any other only that it is another.</summary>
    private static string ShowName(string? name)
    {
        if (string.IsNullOrEmpty(name))
        {
            return "-";
        }

        return name.StartsWith(SignatureCatalog.TestSignaturePrefix, StringComparison.Ordinal) ? name : "(not a test signature)";
    }

    private void DeleteDraft(string? entryId)
    {
        if (entryId == null)
        {
            return;
        }

        LiveDraftCleanup.DeleteItem(Hub, Marker, entryId);
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
    }
}
