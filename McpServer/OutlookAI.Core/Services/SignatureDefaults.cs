// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>One default that was set or cleared, in one profile.</summary>
    public sealed class SignatureDefaultChange
    {
        /// <summary>Creates the description.</summary>
        public SignatureDefaultChange(string profile, string account, string scope, string? previous, string? now)
        {
            Profile = profile;
            Account = account;
            Scope = scope;
            Previous = previous;
            Now = now;
        }

        public string Profile { get; }

        public string Account { get; }

        /// <summary>"new" or "reply".</summary>
        public string Scope { get; }

        /// <summary>The value before the change, to put it back by (null = none).</summary>
        public string? Previous { get; }

        /// <summary>The value after the change (null = cleared).</summary>
        public string? Now { get; }
    }

    /// <summary>What default_for names, checked: the profile, the account's address, and new | reply | both.</summary>
    internal sealed record SignatureDefaultFor(string Profile, string Account, string Scope)
    {
        /// <summary>
        /// The three parts of a request, all there and with a known scope. It is checked before anything is read, so that a
        /// wrong request is refused the same on every PC. Whether the profile and the account exist is for
        /// <see cref="SignatureDefaults.ResolveTarget"/>.
        /// </summary>
        public static SignatureDefaultFor Of(ManageSignatureRequest request)
        {
            string? profile = Part(request.DefaultForProfile);
            string? account = Part(request.DefaultForAccount);
            string? scope = Part(request.DefaultForScope)?.ToLowerInvariant();
            if (scope != null && scope != "new" && scope != "reply" && scope != "both")
            {
                throw new ArgumentException("default_for.scope must be 'new', 'reply' or 'both'. Nothing was written.");
            }

            return new SignatureDefaultFor(
                profile ?? throw new ArgumentException(
                    "default_for.profile is required: a default belongs to one Outlook profile, and OutlookAI never guesses which. "
                    + "list_signatures lists the profiles. Nothing was written."),
                account ?? throw new ArgumentException(
                    "default_for.account is required: the address of the account whose default changes (list_signatures lists "
                    + "each profile's accounts). Nothing was written."),
                scope ?? throw new ArgumentException("default_for.scope is required: 'new', 'reply' or 'both'. Nothing was written."));
        }

        private static string? Part(string? value)
        {
            return string.IsNullOrWhiteSpace(value) ? null : value.Trim();
        }
    }

    /// <summary>The one account whose default a call sets or clears, and which of its two.</summary>
    internal sealed class SignatureDefaultTarget
    {
        public SignatureDefaultTarget(ProfileAccountEntry row, string scope)
        {
            Row = row;
            Scope = scope;
        }

        public ProfileAccountEntry Row { get; }

        /// <summary>new | reply | both.</summary>
        public string Scope { get; }
    }

    /// <summary>
    /// The mail accounts' default signatures in the registry: <c>New Signature</c> and <c>Reply-Forward Signature</c> in the
    /// entries of HKCU\Software\Microsoft\Office\&lt;major&gt;\Outlook\Profiles\&lt;profile&gt;\9375CFF0413111d3B88A00104B2A6676,
    /// in every profile. <see cref="ProfileAccountEntries"/> says which of them are accounts and what their addresses
    /// are. A write changes only the two known values, only on an entry that is still the same account with the same default when
    /// it is read again at that moment, and never makes an entry.
    /// </summary>
    public sealed class SignatureDefaults
    {
        /// <summary>The value with the default for new mail.</summary>
        public const string NewSignatureValueName = ProfileAccountEntries.NewSignatureValueName;

        /// <summary>The value with the default for replies and forwards.</summary>
        public const string ReplyForwardSignatureValueName = ProfileAccountEntries.ReplyForwardSignatureValueName;

        private readonly IWindowsRegistry _registry;

        /// <summary>The defaults in <paramref name="registry"/>.</summary>
        public SignatureDefaults(IWindowsRegistry registry)
        {
            _registry = registry ?? throw new ArgumentNullException(nameof(registry));
        }

        /// <summary>
        /// The mail accounts of every profile that have an address, with their defaults: never a data file or an address book,
        /// whatever it is named.
        /// </summary>
        public IReadOnlyList<ProfileAccountEntry> ReadAccounts()
        {
            return ProfileAccountEntries.ReadAll(_registry).Where(e => e.Kind == ProfileEntryKind.MailAccount && e.Address != null).ToList();
        }

        /// <summary>
        /// Reads one entry anew and says from its raw values what it is; null when it is in no profile's account list
        /// any more. So the check after a write learns what the written entry is, and not what the one the write was
        /// aimed with says.
        /// </summary>
        public ProfileAccountEntry? ReadEntry(string accountKey)
        {
            return ProfileAccountEntries.ReadAll(_registry)
                .FirstOrDefault(e => ProfileAccountEntries.KeyEquals(e.Key, accountKey));
        }

        /// <summary>
        /// Writes one default as REG_SZ, or takes it away when <paramref name="name"/> is null. Throws an
        /// <see cref="InvalidOperationException"/>, with nothing written, when the entry is no longer the account that
        /// <paramref name="known"/> is, or its default no longer the one <paramref name="known"/> has: then another program changed
        /// it after it was read.
        /// </summary>
        internal void Change(ProfileAccountEntry known, bool reply, string? name)
        {
            ProfileAccountEntry? now = ReadEntry(known.Key);
            string? changed = WhyNotTheAccount(now, known) ?? WhyNotTheDefault(now!, reply, known.DefaultFor(reply));
            if (changed != null)
            {
                throw new InvalidOperationException(changed + ", so nothing was written there");
            }

            if (name != null)
            {
                OutlookProfileRegistry.SetValue(_registry, known.Key, ValueNameOf(reply), name);
            }
            else
            {
                _registry.Delete(known.Key, ValueNameOf(reply));
            }
        }

        private static string ValueNameOf(bool reply) => reply ? ReplyForwardSignatureValueName : NewSignatureValueName;

        private static string? WhyNotTheAccount(ProfileAccountEntry? now, ProfileAccountEntry known)
        {
            return now == null ? "that entry is no longer in the profile's account list"
                : now.Kind != ProfileEntryKind.MailAccount
                    ? "that entry is a " + ProfileAccountEntries.Describe(now.Kind) + ", not a mail account"
                : !ProfileAccountEntries.AddressEquals(now.Address, known.Address)
                    ? "that entry belongs to " + Quote(now.Address) + ", not " + Quote(known.Address)
                : null;
        }

        private static string? WhyNotTheDefault(ProfileAccountEntry now, bool reply, string? expected)
        {
            return string.Equals(now.DefaultFor(reply), expected, StringComparison.Ordinal)
                ? null
                : "its '" + ValueNameOf(reply) + "' reads " + Quote(now.DefaultFor(reply)) + ", not " + Quote(expected);
        }

        /// <summary>
        /// The default this call sets or clears, decided before anything is written. Every doubt is a refusal: a profile that is
        /// not there, an account that is not one of its mail accounts, a default that Outlook keeps in a mailbox, and one to
        /// clear that does not stand there.
        /// </summary>
        internal SignatureDefaultTarget ResolveTarget(
            SignatureDefaultFor wanted,
            string action,
            string name,
            SignatureRoaming roaming,
            string? scopeAccount)
        {
            IReadOnlyList<ProfileAccountEntry> rows = ReadAccounts();
            IReadOnlyList<string> profiles = ProfileAccountEntries.ReadProfiles(_registry).Names;

            string? recordedProfile = profiles.FirstOrDefault(p => ProfileAccountEntries.ProfileEquals(p, wanted.Profile));
            if (recordedProfile == null)
            {
                throw new ArgumentException(
                    "Outlook profile '" + wanted.Profile + "' does not exist. Profiles on this computer: " + Describe(profiles) + ". Nothing was written.");
            }

            ProfileAccountEntry row = SelectDefaultTarget(rows, recordedProfile, wanted.Account);

            if (roaming.KeepsDefaultsOf(row))
            {
                throw new SignatureRefusedException("account_may_roam",
                    row.Address + " is an Exchange account, and on this Outlook its signatures and defaults may be kept in its "
                    + "mailbox (roaming signatures: " + roaming.Reason + "). A default written here could be overruled by the "
                    + "mailbox's or copied into it, and OutlookAI never writes a mailbox's signature data. Change it in Outlook "
                    + "(File > Options > Mail > Signatures). Nothing was written.");
            }

            if (action != "clear_default" && scopeAccount != null && roaming.MayRoamFor(scopeAccount)
                && !ProfileAccountEntries.AddressEquals(scopeAccount, row.Address))
            {
                throw new SignatureRefusedException("signature_of_another_account",
                    "'" + name + "' is a roaming signature of " + scopeAccount + ", so Outlook does not offer it to " + row.Address
                    + ". Nothing was written.");
            }

            if (action == "clear_default")
            {
                foreach (bool reply in ScopesOf(wanted.Scope))
                {
                    string? current = row.DefaultFor(reply);
                    if (!string.Equals(current, name, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new ArgumentException(
                            "The " + (reply ? "reply/forward" : "new-message") + " default of " + row.Address + " in profile '"
                            + row.ProfileName + "' is " + (current == null ? "not set" : "'" + current + "'") + ", not '" + name
                            + "'. clear_default clears only the default it names, so nothing is cleared by mistake. Nothing was written.");
                    }
                }
            }

            return new SignatureDefaultTarget(row, wanted.Scope);
        }

        private static IEnumerable<bool> ScopesOf(string scope)
        {
            if (scope == "new" || scope == "both")
            {
                yield return false;
            }

            if (scope == "reply" || scope == "both")
            {
                yield return true;
            }
        }

        private static string Describe(IReadOnlyList<string> profiles)
        {
            return profiles.Count == 0 ? "none found" : string.Join(", ", profiles.Select(p => "'" + p + "'"));
        }

        /// <summary>
        /// The one entry a default is written to: the mail account of <paramref name="profile"/> with the address
        /// <paramref name="address"/>. Another profile's account is never taken, and none or more than one is a
        /// refusal.
        /// </summary>
        private static ProfileAccountEntry SelectDefaultTarget(IReadOnlyList<ProfileAccountEntry> rows, string profile, string address)
        {
            List<ProfileAccountEntry> inProfile = rows.Where(r => ProfileAccountEntries.ProfileEquals(r.ProfileName, profile)).ToList();
            List<ProfileAccountEntry> matches = inProfile
                .Where(r => ProfileAccountEntries.AddressEquals(r.Address, address))
                .ToList();
            if (matches.Count == 1)
            {
                return matches[0];
            }

            if (matches.Count == 0)
            {
                string known = inProfile.Count > 0
                    ? " Mail accounts in profile '" + profile + "': "
                        + string.Join(", ", inProfile.Select(r => r.Address).Distinct(StringComparer.OrdinalIgnoreCase)) + "."
                    : " Profile '" + profile + "' lists no mail account this product recognises (POP3, IMAP or Exchange).";
                throw new ArgumentException(
                    "Account '" + address + "' is not a mail account of Outlook profile '" + profile + "' - default_for.account must "
                    + "be one of that profile's account addresses, in full." + known
                    + " Only mail-account entries count: a data file or address book named after an address is not an account. "
                    + "Nothing was written.");
            }

            throw new ArgumentException(
                matches.Count.ToString(CultureInfo.InvariantCulture) + " mail accounts in Outlook profile '" + profile + "' have the "
                + "address '" + address + "' (entries "
                + string.Join(", ", matches.Select(r => ProfileAccountEntries.ShortKey(r.Key)))
                + ") - refusing to guess which one to record the default on. Nothing was written. Set it in Outlook instead "
                + "(File > Options > Mail > Signatures), which lists each account separately.");
        }

        /// <summary>
        /// Writes the default, or clears it when <paramref name="name"/> is null, and reads it back. Each change goes into
        /// <paramref name="outcome"/> as it is made. What fails says how far it came, in which <paramref name="filesWritten"/>
        /// says whether the signature's files were written before it.
        /// </summary>
        internal void Apply(SignatureDefaultTarget target, string? name, bool filesWritten, ManageSignatureOutcome outcome)
        {
            List<SignatureDefaultChange> changes = new List<SignatureDefaultChange>();
            string going = string.Empty;
            try
            {
                foreach (bool reply in ScopesOf(target.Scope))
                {
                    going = MailOf(reply);
                    Change(target.Row, reply, name);
                    changes.Add(new SignatureDefaultChange(
                        target.Row.ProfileName ?? string.Empty, target.Row.Address!, reply ? "reply" : "new", target.Row.DefaultFor(reply), name));
                    outcome.DefaultsChanged = changes;
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.SecurityException
                or InvalidOperationException)
            {
                // The files may be on disk already, and with scope 'both' the first of the two values too.
                throw new OperationOutcomeException(
                    filesWritten || changes.Count > 0 ? Com.MutationOutcome.Applied
                        : ex is InvalidOperationException ? Com.MutationOutcome.Unchanged
                        : Com.MutationOutcome.Unknown,
                    (filesWritten ? "The signature files were written, but " : string.Empty)
                    + (name == null ? "clearing" : "recording") + " the default of '" + target.Row.Address + "' in profile '"
                    + target.Row.ProfileName + "' for " + going + " failed: " + ex.Message.TrimEnd('.', ' ') + "."
                    + (changes.Count > 0
                        ? " The default for " + MailOf(reply: false) + " was " + (name == null ? "cleared" : "recorded") + " before that."
                        : string.Empty), ex);
            }

            Verify(target, name, filesWritten);
        }

        private static string MailOf(bool reply)
        {
            return reply ? "replies and forwards" : "new messages";
        }

        /// <summary>
        /// Reads the default back before it is reported, all from the registry anew and not by the row the write was
        /// aimed with: the entry written is a mail account of that profile with that address, looking the account up
        /// again finds that one entry, and the values are what was written. When one of these is not so it throws, with
        /// <see cref="Com.MutationOutcome.Applied"/>.
        /// </summary>
        private void Verify(SignatureDefaultTarget target, string? name, bool filesWritten)
        {
            string? problem;
            try
            {
                problem = FindProblem(target, name);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                problem = "the profile registry could not be read back (" + ex.GetType().Name + ": " + ex.Message + ")";
            }

            if (problem != null)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    (filesWritten ? "The signature files were written and a" : "A") + " default was "
                    + (name == null ? "cleared" : "recorded") + " on profile entry " + ProfileAccountEntries.ShortKey(target.Row.Key)
                    + ", but reading it back did not confirm it, so it is NOT reported as " + (name == null ? "cleared" : "set") + ": "
                    + problem + ". Check the default for '"
                    + target.Row.Address + "' in Outlook (File > Options > Mail > Signatures).");
            }
        }

        private string? FindProblem(SignatureDefaultTarget target, string? name)
        {
            ProfileAccountEntry? entry = ReadEntry(target.Row.Key);
            if (WhyNotTheAccount(entry, target.Row) is string other)
            {
                return other;
            }

            List<ProfileAccountEntry> now = ReadAccounts()
                .Where(r => ProfileAccountEntries.ProfileEquals(r.ProfileName, target.Row.ProfileName)
                    && ProfileAccountEntries.AddressEquals(r.Address, target.Row.Address))
                .ToList();
            if (now.Count != 1 || !ProfileAccountEntries.KeyEquals(now[0].Key, target.Row.Key))
            {
                return "selecting the account for '" + target.Row.Address + "' again finds "
                    + (now.Count == 0
                        ? "no entry"
                        : "entr" + (now.Count == 1 ? "y " : "ies ")
                            + string.Join(", ", now.Select(r => ProfileAccountEntries.ShortKey(r.Key))));
            }

            return ScopesOf(target.Scope).Select(reply => WhyNotTheDefault(entry!, reply, name)).FirstOrDefault(why => why != null);
        }

        private static string Quote(string? value)
        {
            return value == null ? "nothing" : "'" + value + "'";
        }

        /// <summary>
        /// Clears every default, in every profile, that names a signature that was deleted, but for those that Outlook may keep in
        /// a mailbox. Null when none was cleared; what still stands is told in <paramref name="advice"/>.
        /// </summary>
        internal IReadOnlyList<SignatureDefaultChange>? ClearDangling(string name, SignatureRoaming roaming, List<string> advice)
        {
            List<SignatureDefaultChange> cleared = new List<SignatureDefaultChange>();
            List<string> failed = new List<string>();
            try
            {
                foreach (ProfileAccountEntry row in ReadAccounts())
                {
                    foreach (bool reply in ScopesOf("both"))
                    {
                        string? current = row.DefaultFor(reply);
                        if (!string.Equals(current, name, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        // One that cannot be cleared keeps neither the others from it nor the answer from naming them.
                        string? stands = roaming.KeepsDefaultsOf(row) ? "Outlook may keep it in the mailbox" : null;
                        try
                        {
                            if (stands == null)
                            {
                                Change(row, reply, null);
                                cleared.Add(new SignatureDefaultChange(
                                    row.ProfileName ?? string.Empty, row.Address!, reply ? "reply" : "new", current, null));
                            }
                        }
                        catch (Exception ex) when (ex is not OutOfMemoryException)
                        {
                            stands = ex.GetType().Name;
                        }

                        if (stands != null)
                        {
                            failed.Add("the " + (reply ? "reply/forward" : "new-message") + " default of " + row.Address
                                + " in profile '" + row.ProfileName + "' (" + stands + ")");
                        }
                    }
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                failed.Add("any default, because the accounts could not be read (" + ex.GetType().Name + ")");
            }

            if (failed.Count > 0)
            {
                // The files are gone, so a default that stays is reported and does not fail the delete.
                advice.Add("The deleted signature is still named where it could not be cleared: " + string.Join(", ", failed)
                    + ". Choose another there in Outlook (File > Options > Mail > Signatures).");
            }

            return cleared.Count > 0 ? cleared : null;
        }
    }
}
