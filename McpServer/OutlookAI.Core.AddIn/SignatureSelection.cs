// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a draft tool's <c>signature</c> argument asks for.</summary>
    public enum SignatureRequestKind
    {
        /// <summary>Left out: the sending account's default; in update_draft the draft keeps its signature.</summary>
        AccountDefault,

        /// <summary>"none": no signature; update_draft takes the draft's away.</summary>
        None,

        Named,
    }

    public sealed class SignatureRequest
    {
        private SignatureRequest(SignatureRequestKind kind, string? name)
        {
            Kind = kind;
            Name = name;
        }

        public static SignatureRequest AccountDefault { get; } = new SignatureRequest(SignatureRequestKind.AccountDefault, null);

        public static SignatureRequest NoSignature { get; } = new SignatureRequest(SignatureRequestKind.None, null);

        public SignatureRequestKind Kind { get; }

        public string? Name { get; }

        public static SignatureRequest Named(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException("A named signature needs a name.", nameof(name));
            }

            return new SignatureRequest(SignatureRequestKind.Named, name);
        }

        /// <summary>What the draft tools read as "no signature"; never a signature's name.</summary>
        public const string NoSignatureKeyword = "none";

        /// <summary>Null or blank is the default, "none" in any case is no signature, anything else a name.</summary>
        public static SignatureRequest Parse(string? argument)
        {
            if (string.IsNullOrWhiteSpace(argument))
            {
                return AccountDefault;
            }

            return string.Equals(argument!.Trim(), NoSignatureKeyword, StringComparison.OrdinalIgnoreCase)
                ? NoSignature
                : Named(argument);
        }
    }

    /// <summary>The account a draft is written in, as Outlook names it.</summary>
    public sealed class SignatureSendingAccount
    {
        public SignatureSendingAccount(string? smtpAddress, string? displayName)
        {
            SmtpAddress = string.IsNullOrWhiteSpace(smtpAddress) ? null : smtpAddress!.Trim();
            DisplayName = string.IsNullOrWhiteSpace(displayName) ? null : displayName!.Trim();
        }

        public string? SmtpAddress { get; }

        /// <summary>
        /// <c>Account.DisplayName</c>. An Exchange account's entry in the profile has it as <c>Account Name</c>, so an account
        /// that is signed in under an alias is found by it.
        /// </summary>
        public string? DisplayName { get; }

        public string Label => SmtpAddress ?? DisplayName ?? "(unknown account)";
    }

    /// <summary>What goes into a draft, and why: every draft tool's answer carries it, and the COM host writes the draft by it.</summary>
    public sealed class SignatureDecision
    {
        /// <summary>The AI named it.</summary>
        public const string SourceRequested = "requested";

        /// <summary>It is the sending account's own default.</summary>
        public const string SourceAccountDefault = "accountDefault";


        /// <summary>No signature, and why is in <see cref="Reason"/>.</summary>
        public const string SourceNone = "none";

        internal SignatureDecision(
            SignatureRequestKind requested,
            string? name,
            string? filePath,
            string source,
            string reason,
            string? profile,
            string? suggestion,
            string? suggestionReason,
            string? refusal,
            bool removeExisting)
        {
            Requested = requested;
            Name = name;
            FilePath = filePath;
            Source = source;
            Reason = reason;
            Profile = profile;
            Suggestion = suggestion;
            SuggestionReason = suggestionReason;
            Refusal = refusal;
            RemoveExisting = removeExisting;
        }

        public SignatureRequestKind Requested { get; }

        /// <summary>The signature to insert, or null for none.</summary>
        public string? Name { get; }

        /// <summary>Its file to insert (.htm preferred), or null.</summary>
        public string? FilePath { get; }

        /// <summary><see cref="SourceRequested"/>, <see cref="SourceAccountDefault"/> or <see cref="SourceNone"/>.</summary>
        public string Source { get; }

        public string Reason { get; }

        /// <summary>The Outlook profile whose defaults were consulted, or null when none could be.</summary>
        public string? Profile { get; }

        /// <summary>The sending account's own default when the draft got something else, or null.</summary>
        public string? Suggestion { get; }

        public string? SuggestionReason { get; }

        /// <summary>Why the request is refused, and then nothing is written; null when it is not.</summary>
        public string? Refusal { get; }

        /// <summary>True when the draft's existing signature must go (signature="none").</summary>
        public bool RemoveExisting { get; }

        /// <summary>Whether it is a default: when Outlook put one in the draft itself, that one then stands.</summary>
        public bool IsDefault => Source == SourceAccountDefault;
    }

    /// <summary>
    /// The signature a draft gets. Left out, that is the sending account's own default, for new mail or for replies and
    /// forwards, in the profile Outlook runs on. A name is a signature of this PC, or a roaming copy for its own account only.
    /// <para>
    /// While a policy disables signatures there is none. A default that an administrator names limits nothing here: Outlook's
    /// own compose window lets one message have another signature, or none (<see cref="SignaturePolicy"/>). For mail in a
    /// mailbox that is somebody else's, the account Outlook answers with decides, as in Outlook itself.
    /// </para>
    /// </summary>
    public static class SignatureSelector
    {
        /// <summary>
        /// The decision for one draft. <paramref name="sendingAccount"/> is null for mail in a store no account delivers to and
        /// for which Outlook names no account either, <paramref name="runningProfile"/> when the profile Outlook runs on is not
        /// known, and <paramref name="replyOrForward"/> for a draft that was there already: the account's default is then suggested
        /// only when it is the same for new mail and for replies.
        /// </summary>
        public static SignatureDecision Decide(
            SignatureEnvironment environment,
            SignatureRequest request,
            SignatureSendingAccount? sendingAccount,
            bool? replyOrForward,
            string? runningProfile)
        {
            if (environment == null)
            {
                throw new ArgumentNullException(nameof(environment));
            }

            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            SignaturePolicy policy = environment.Policy;
            string? profile = ProfileFor(environment, runningProfile, out string profileNote);

            if (policy.SignaturesDisabled)
            {
                string disabled = "signatures are disabled on this computer by " + SignaturePolicy.Describe(policy.DisabledBy) + " (DisableSignatures)";
                return request.Kind == SignatureRequestKind.Named
                    ? Refuse(request, "signature '" + request.Name + "' was not added: " + disabled + ", so a draft carries none. "
                        + "Leave signature out, or pass \"none\".", profile)
                    : None(request, request.Kind == SignatureRequestKind.None ? "signature=\"none\" was asked for" : disabled, profile, null, null);
            }

            ProfileAccountEntry? entry = null;
            string? entryNote = null;
            if (sendingAccount != null && profile != null)
            {
                entry = FindAccountEntry(environment, profile, sendingAccount, out entryNote);
            }

            Effective effective = EffectiveDefault(environment, entry, sendingAccount, replyOrForward, profile, profileNote, entryNote);
            bool canSuggest = replyOrForward != null || entry == null
                || string.Equals(entry.NewSignature, entry.ReplyForwardSignature, StringComparison.OrdinalIgnoreCase);

            switch (request.Kind)
            {
                case SignatureRequestKind.Named:
                {
                    SignatureInfo? signature = environment.FindSignature(request.Name);
                    if (signature?.PreferredFilePath == null)
                    {
                        return Refuse(request, NotFound(request, environment, Usable(environment, sendingAccount), sendingAccount), profile);
                    }

                    string? otherAccount = OwnerIfNotUsable(environment, signature, sendingAccount);
                    if (otherAccount != null)
                    {
                        return Refuse(request, "signature '" + signature.Name + "' is a roaming signature of " + otherAccount
                            + ", and Outlook offers it only to that account"
                            + ListOf(environment, Usable(environment, sendingAccount), sendingAccount), profile);
                    }

                    (string? suggestion, string? why) = canSuggest ? Suggest(effective, signature.Name) : (null, null);
                    return new SignatureDecision(
                        request.Kind, signature.Name, signature.PreferredFilePath, SignatureDecision.SourceRequested,
                        "signature '" + signature.Name + "' was asked for", profile, suggestion, why, null, false);
                }

                case SignatureRequestKind.None:
                {
                    (string? suggestion, string? why) = canSuggest ? Suggest(effective, null) : (null, null);
                    return None(request, "signature=\"none\" was asked for", profile, suggestion, why);
                }

                default:
                {
                    if (effective.Name == null)
                    {
                        // Worth naming: the sending account's own roaming signature, when it has one.
                        SignatureInfo? own = sendingAccount?.SmtpAddress == null || !environment.Roaming.MayRoamFor(sendingAccount.SmtpAddress)
                            ? null
                            : environment.Signatures.FirstOrDefault(
                                s => ProfileAccountEntries.AddressEquals(s.ScopeAccount, sendingAccount.SmtpAddress));
                        return None(request, effective.Reason, profile, own?.Name,
                            own == null ? null : "'" + own.Name + "' is a roaming signature of " + sendingAccount!.Label);
                    }

                    SignatureInfo? signature = environment.FindSignature(effective.Name);
                    if (signature?.PreferredFilePath == null)
                    {
                        return None(request, effective.Reason + ", but no signature of that name is in " + environment.Folder.Path
                            + ", so none was added", profile, null, null);
                    }

                    return new SignatureDecision(
                        request.Kind, signature.Name, signature.PreferredFilePath, effective.Source, effective.Reason, profile, null, null,
                        null, false);
                }
            }
        }

        /// <summary>
        /// Checks a request before Outlook is asked anything: that a named signature exists, that policy allows it and, when the
        /// sending account is known (new_draft), that the account can use it. When it is not (a reply, a forward, update_draft), a
        /// roaming signature passes here as its own account's; the COM host, which learns whose draft it is, refuses by the same
        /// rule before anything is saved. Throws the refusal; returns the signature for the COM host.
        /// </summary>
        public static SignatureInfo? Validate(
            SignatureEnvironment environment, SignatureRequest request, string? knownSendingAccount, bool? replyOrForward)
        {
            if (request.Kind == SignatureRequestKind.AccountDefault)
            {
                return null;
            }

            SignatureInfo? named = request.Kind == SignatureRequestKind.Named ? environment.FindSignature(request.Name) : null;
            string? address = knownSendingAccount ?? named?.ScopeAccount;
            SignatureSendingAccount? account = address == null ? null : new SignatureSendingAccount(address, null);
            SignatureDecision decision = Decide(environment, request, account, replyOrForward, null);
            if (decision.Refusal != null)
            {
                // An unknown name with the account unknown too: "no account" would leave out every roaming signature,
                // the draft's own account's included, so the list names each with the account it belongs to.
                bool listAll = request.Kind == SignatureRequestKind.Named && named == null && account == null
                    && !environment.Policy.SignaturesDisabled;
                throw new SignatureRefusedException(
                    "signature_not_usable", listAll ? NotFound(request, environment, environment.Signatures, null) : decision.Refusal);
            }

            return named;
        }

        /// <summary>The signatures an account can use, and whether policy disables signatures: what the add-in puts one in from, pressed for or not.</summary>
        public static SignatureCandidates Candidates(SignatureEnvironment environment, SignatureSendingAccount? sendingAccount)
        {
            if (environment == null)
            {
                throw new ArgumentNullException(nameof(environment));
            }

            List<SignatureInfo> usable = environment.Policy.SignaturesDisabled
                ? new List<SignatureInfo>()
                : Usable(environment, sendingAccount);
            return new SignatureCandidates(usable, environment.Policy.SignaturesDisabled, environment.Signatures);
        }

        // ------------------------------------------------------------------ the parts

        private readonly struct Effective
        {
            public Effective(string? name, string source, string reason)
            {
                Name = name;
                Source = source;
                Reason = reason;
            }

            public string? Name { get; }

            public string Source { get; }

            public string Reason { get; }
        }

        /// <summary>
        /// The profile whose defaults apply: the running one, else the recorded default, else the only one. Null, with the
        /// reason, when there is none of those.
        /// </summary>
        private static string? ProfileFor(SignatureEnvironment environment, string? runningProfile, out string note)
        {
            string? running = environment.FindProfile(runningProfile) ?? (string.IsNullOrWhiteSpace(runningProfile) ? null : runningProfile!.Trim());
            if (running != null)
            {
                note = "the profile Outlook is running, '" + running + "'";
                return running;
            }

            string? recorded = environment.FindProfile(environment.Profiles.DefaultProfile);
            if (recorded != null)
            {
                note = "the default profile '" + recorded + "' (Outlook's running profile was not known)";
                return recorded;
            }

            IReadOnlyList<string> names = environment.Profiles.Names;
            if (names.Count == 1)
            {
                note = "the only profile, '" + names[0] + "'";
                return names[0];
            }

            note = names.Count == 0
                ? "no Outlook profile was found"
                : "Outlook's running profile was not known and none of the " + names.Count + " profiles is recorded as the default";
            return null;
        }

        /// <summary>
        /// The sending account's entry in one profile: by its address, or, for an Exchange account whose entry has another address
        /// of the mailbox (an alias), by the name Outlook shows it under. Null, with the reason, when neither finds exactly one.
        /// </summary>
        private static ProfileAccountEntry? FindAccountEntry(
            SignatureEnvironment environment, string profile, SignatureSendingAccount account, out string? note)
        {
            IReadOnlyList<ProfileAccountEntry> accounts = environment.MailAccountsOf(profile);
            List<ProfileAccountEntry> byAddress = accounts.Where(e => ProfileAccountEntries.AddressEquals(e.Address, account.SmtpAddress)).ToList();
            if (byAddress.Count == 1)
            {
                note = null;
                return byAddress[0];
            }

            List<ProfileAccountEntry> byName = byAddress.Count == 0 && account.DisplayName != null
                ? accounts.Where(e => e.AccountKind == MailAccountKind.Exchange
                    && string.Equals(e.AccountName, account.DisplayName, StringComparison.OrdinalIgnoreCase)).ToList()
                : new List<ProfileAccountEntry>();
            if (byName.Count == 1)
            {
                note = null;
                return byName[0];
            }

            int candidates = byAddress.Count > 0 ? byAddress.Count : byName.Count;
            note = candidates > 1
                ? candidates + " accounts of profile '" + profile + "' match " + account.Label + ", so OutlookAI cannot tell whose default applies"
                : "no account of profile '" + profile + "' matches " + account.Label + " (by address, or for Exchange by the name Outlook "
                    + "shows it under)";
            return null;
        }

        /// <summary>
        /// The account's own default, whatever an administrator names (<see cref="SignaturePolicy"/>), when it is a signature the
        /// account can use.
        /// </summary>
        private static Effective EffectiveDefault(
            SignatureEnvironment environment,
            ProfileAccountEntry? entry,
            SignatureSendingAccount? account,
            bool? replyOrForward,
            string? profile,
            string profileNote,
            string? entryNote)
        {
            bool reply = replyOrForward ?? false;
            string scope = reply ? "replies and forwards" : "new messages";
            if (account == null)
            {
                return new Effective(null, SignatureDecision.SourceNone,
                    "no account of the profile delivers to the mailbox the mail is in, and Outlook names none that the draft goes out "
                    + "from, so no account's default applies and none was added - name one with signature to add it");
            }

            if (profile == null)
            {
                return new Effective(null, SignatureDecision.SourceNone, profileNote + ", so no account default could be read");
            }

            if (entry == null)
            {
                return new Effective(null, SignatureDecision.SourceNone, (entryNote ?? "the account was not found in profile '" + profile + "'")
                    + ", so no default was added");
            }

            string? name = entry.DefaultFor(reply);
            if (name == null)
            {
                return new Effective(null, SignatureDecision.SourceNone,
                    account.Label + " has no default signature for " + scope + " in " + profileNote);
            }

            // An account that is signed in under an alias has that as its address in the profile, and then in its copies' names too.
            string? owner = environment.FindSignature(name) is SignatureInfo signature ? OwnerIfNotUsable(environment, signature, account) : null;
            if (owner != null && !ProfileAccountEntries.AddressEquals(owner, entry.Address))
            {
                return new Effective(null, SignatureDecision.SourceNone,
                    "'" + name + "' is the default of " + account.Label + " for " + scope + " in " + profileNote + ", but it is a roaming "
                    + "signature of " + owner + ", which Outlook offers only to that account, so none was added");
            }

            return new Effective(name, SignatureDecision.SourceAccountDefault,
                "'" + name + "' is the default of " + account.Label + " for " + scope + " in " + profileNote);
        }

        /// <summary>The account a roaming copy belongs to when it is not the sending account's, else null.</summary>
        private static string? OwnerIfNotUsable(SignatureEnvironment environment, SignatureInfo signature, SignatureSendingAccount? account)
        {
            string? owner = signature.ScopeAccount;
            if (owner == null || !environment.Roaming.MayRoamFor(owner))
            {
                return null;
            }

            return account?.SmtpAddress != null && ProfileAccountEntries.AddressEquals(owner, account.SmtpAddress) ? null : owner;
        }

        private static (string? Suggestion, string? Reason) Suggest(Effective effective, string? used)
        {
            if (effective.Name == null || string.Equals(effective.Name, used, StringComparison.OrdinalIgnoreCase))
            {
                return (null, null);
            }

            return (effective.Name, effective.Reason);
        }

        private static List<SignatureInfo> Usable(SignatureEnvironment environment, SignatureSendingAccount? account)
        {
            return environment.Signatures.Where(s => OwnerIfNotUsable(environment, s, account) == null).ToList();
        }

        private static string NotFound(
            SignatureRequest request, SignatureEnvironment environment, IReadOnlyList<SignatureInfo> signatures, SignatureSendingAccount? account)
        {
            return "signature '" + request.Name + "' was not found" + ListOf(environment, signatures, account);
        }

        private static string ListOf(
            SignatureEnvironment environment, IReadOnlyList<SignatureInfo> signatures, SignatureSendingAccount? account)
        {
            return signatures.Count > 0
                ? ". Signatures " + (account?.SmtpAddress != null ? account.SmtpAddress + " can use" : "available") + ": "
                    + string.Join(", ", signatures.Select(s => s.Name)) + " - or \"none\". See list_signatures."
                : " - no signatures are installed in " + environment.Folder.Path + " (see list_signatures).";
        }

        private static SignatureDecision Refuse(SignatureRequest request, string message, string? profile)
        {
            return new SignatureDecision(request.Kind, null, null, SignatureDecision.SourceNone, message, profile, null, null, message, false);
        }

        private static SignatureDecision None(SignatureRequest request, string reason, string? profile, string? suggestion, string? suggestionReason)
        {
            return new SignatureDecision(
                request.Kind, null, null, SignatureDecision.SourceNone, reason, profile, suggestion, suggestionReason, null,
                request.Kind == SignatureRequestKind.None);
        }
    }

    public sealed class SignatureCandidates
    {
        public SignatureCandidates(IReadOnlyList<SignatureInfo> usable, bool signaturesDisabled, IReadOnlyList<SignatureInfo>? installed = null)
        {
            Usable = usable;
            SignaturesDisabled = signaturesDisabled;
            Installed = installed ?? usable;
        }

        public IReadOnlyList<SignatureInfo> Usable { get; }

        /// <summary>Every signature there is, by which the one in the draft is known: it may be another account's.</summary>
        public IReadOnlyList<SignatureInfo> Installed { get; }

        public bool SignaturesDisabled { get; }

        /// <summary>The signature as it is now, or null when the account cannot use it, or not any more.</summary>
        public SignatureInfo? Find(SignatureInfo chosen) =>
            Usable.FirstOrDefault(signature => string.Equals(signature.Name, chosen.Name, StringComparison.OrdinalIgnoreCase));

        /// <summary>Why there is none to put in, for the person; null when there is one.</summary>
        public string? WhyNone =>
            SignaturesDisabled ? "Your organization has switched signatures off in Outlook."
            : Usable.Count > 0 ? null
            : Installed.Count > 0 ? "None of the signatures in Outlook is for the account that sends this mail."
            : "No signatures are installed in Outlook.";
    }

    /// <summary>A signature refused for a reason outside the request itself, such as a policy or roaming.</summary>
    public sealed class SignatureRefusedException : ArgumentException, IKnownFailure
    {
        public SignatureRefusedException(string reason, string message)
            : base(message)
        {
            Reason = reason;
        }

        /// <summary>
        /// One word for a program: <c>signatures_disabled_by_policy</c>; <c>default_set_by_policy</c>, for every write of
        /// manage_signature while an administrator names a default; <c>settings_unreadable</c>, for every write while Windows refuses
        /// the settings that could forbid it; <c>managed_in_mailbox</c>; <c>account_may_roam</c>;
        /// <c>signature_of_another_account</c>; and <c>signature_not_usable</c>, for a draft's signature that does not exist or
        /// that the sending account cannot use.
        /// </summary>
        public string Reason { get; }

        /// <summary>Each of these is decided before anything is written.</summary>
        public FailureAnswer Answer => new FailureAnswer(
            "SignatureRefused",
            "Nothing was written or created. The message says why and what is allowed instead; list_signatures shows "
                + "the policy, the roaming state and which signatures each account can use.",
            reason: Reason);
    }
}
