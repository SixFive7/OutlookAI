// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Whether this Outlook keeps signatures in the mailbox and brings them to every PC.</summary>
    public enum SignatureRoamingState
    {
        /// <summary>
        /// It does not, as far as can be told: switched off, an Office older than the feature, or an Office bought once (LTSC,
        /// retail) without a sign of it. The signature files on this PC are the signatures.
        /// </summary>
        Off,

        /// <summary>Microsoft 365 Apps on a build that roams: an Exchange Online account's signatures may live in its mailbox.</summary>
        Possible,

        /// <summary>
        /// Outlook keeps local copies of roaming signatures here, named <c>Name (address)</c> after an Exchange account of this
        /// PC's profiles: those accounts' signatures live in their mailboxes, whatever the Office.
        /// </summary>
        Evident,
    }

    /// <summary>
    /// Roaming signatures, as far as this PC can say without the mailbox. Microsoft names build 2303 as the first that has them,
    /// for mailboxes on Microsoft 365 and Outlook.com. <c>DisableRoamingSignatures</c> (DWORD 1) under <c>Outlook\Setup</c> or
    /// its policy copy switches them off, and so does the older name <c>DisableRoamingSignaturesTemporaryToggle</c>. Outlook
    /// keeps a local copy of each, named <c>&lt;name&gt; (&lt;address&gt;)</c>.
    /// <para>
    /// The Office version does not settle it: Office LTSC 2024 roams too where the policies for connected experiences allow
    /// it. So an Office bought once counts as off until Outlook's own copies say otherwise, and then as evident for exactly the
    /// Exchange accounts that have them (<see cref="WithEvidence"/>). Microsoft 365 Apps counts as possible on Microsoft's word
    /// alone. Switched off, or an Office too old, stays off whatever files there are.
    /// </para>
    /// </summary>
    public sealed class SignatureRoaming
    {
        /// <summary>The first build that roams: Version 2303 is build 16227.</summary>
        public const int FirstRoamingBuild = 16227;

        public const string DisableValueName = "DisableRoamingSignatures";

        /// <summary>The switch's older name, which Outlook still follows.</summary>
        public const string DisableTemporaryToggleValueName = "DisableRoamingSignaturesTemporaryToggle";

        public SignatureRoaming(
            SignatureRoamingState state,
            string reason,
            string? switchedOffAt,
            OfficeBuildInfo build,
            bool evidenceDecides = false,
            IReadOnlyList<string>? evidentAccounts = null)
        {
            State = state;
            Reason = reason;
            SwitchedOffAt = switchedOffAt;
            Build = build;
            EvidenceDecides = evidenceDecides;
            EvidentAccounts = evidentAccounts ?? Array.Empty<string>();
        }

        public SignatureRoamingState State { get; }

        public string Reason { get; }

        /// <summary>The key and value that switched it off; null when none did.</summary>
        public string? SwitchedOffAt { get; }

        public OfficeBuildInfo Build { get; }

        /// <summary>Whether Outlook's own local copies decide it: an Office bought once, or a build that could not be read.</summary>
        public bool EvidenceDecides { get; }

        /// <summary>The Exchange accounts with local copies of roaming signatures on this computer.</summary>
        public IReadOnlyList<string> EvidentAccounts { get; }

        /// <summary>The word for it in the tools' answers.</summary>
        public string Token => State == SignatureRoamingState.Off ? "off" : State == SignatureRoamingState.Possible ? "possible" : "evident";

        /// <summary>
        /// Whether this account's signatures may live in its mailbox: every account where roaming is possible, only the accounts
        /// with copies where it is evident.
        /// </summary>
        public bool MayRoamFor(string? account)
        {
            return State == SignatureRoamingState.Possible
                || (State == SignatureRoamingState.Evident && EvidentAccounts.Any(a => ProfileAccountEntries.AddressEquals(a, account)));
        }

        /// <summary>
        /// Whether an account's default signatures may be kept in its mailbox, where a default written on this PC could be overruled
        /// or taken over: manage_signature changes none of them, and list_signatures says so.
        /// </summary>
        public bool KeepsDefaultsOf(ProfileAccountEntry account)
        {
            return account.AccountKind == MailAccountKind.Exchange && MayRoamFor(account.Address);
        }

        /// <summary>The keys under HKCU that can have the switch, the one that decides first.</summary>
        public static IReadOnlyList<string> SwitchKeyPaths()
        {
            return new OfficeSettingKeys(@"Outlook\Setup").InOrder;
        }

        /// <summary>
        /// What the settings say, before any local copy is looked at. <paramref name="unread"/> gets each key that Windows refuses,
        /// which here counts as not set.
        /// </summary>
        public static SignatureRoaming Read(IWindowsRegistry registry, ICollection<string>? unread = null)
        {
            string? switchedOffAt = null;
            foreach (string value in new[] { DisableValueName, DisableTemporaryToggleValueName })
            {
                foreach (string key in SwitchKeyPaths())
                {
                    object? raw = registry.TryRead(key, value, unread);
                    if (raw != null)
                    {
                        switchedOffAt ??= IsOne(raw) ? "HKCU\\" + key + "\\" + value : null;
                        break;
                    }
                }
            }

            return Decide(OfficeBuildInfo.Read(registry, unread), switchedOffAt);
        }

        private static bool IsOne(object? value)
        {
            return value is int number ? number == 1
                : value is long wide ? wide == 1
                : value is string text && string.Equals(text.Trim(), "1", StringComparison.Ordinal);
        }

        public static SignatureRoaming Decide(OfficeBuildInfo build, string? switchedOffAt)
        {
            if (build == null)
            {
                throw new ArgumentNullException(nameof(build));
            }

            if (switchedOffAt != null)
            {
                return new SignatureRoaming(SignatureRoamingState.Off,
                    "roaming signatures are switched off (" + switchedOffAt + " = 1); the signature files on this machine are authoritative",
                    switchedOffAt, build);
            }

            if (build.Build is int number && number < FirstRoamingBuild)
            {
                return new SignatureRoaming(SignatureRoamingState.Off,
                    "Office build " + build.Version + " predates Version 2303 (build " + FirstRoamingBuild.ToString(CultureInfo.InvariantCulture)
                    + "), the first that roams signatures; the signature files on this machine are authoritative", null, build);
            }

            if (build.Build != null && build.IsMicrosoft365)
            {
                return new SignatureRoaming(SignatureRoamingState.Possible,
                    "Microsoft 365 Apps " + build.Version + " roams the signatures of Exchange Online and Outlook.com accounts unless "
                    + DisableValueName + " is set", null, build);
            }

            return new SignatureRoaming(SignatureRoamingState.Off,
                (build.Build == null
                    ? "the Office build could not be read"
                    : "Office " + (build.ProductReleaseIds ?? "(product unknown)") + " " + build.Version + " is not Microsoft 365 Apps")
                + ", so the signature files on this machine are authoritative - unless Outlook keeps roaming copies here (signatures "
                + "named 'Name (address)' after an Exchange account): a perpetual Office roams too where policy allows it, and its "
                + "copies show it",
                null, build, evidenceDecides: true);
        }

        /// <summary>
        /// The same with Outlook's own local copies taken into account: where those decide, a signature named after an Exchange
        /// account of this PC's profiles, the only accounts that roam, makes it evident for that account.
        /// </summary>
        public SignatureRoaming WithEvidence(IEnumerable<string> signatureNames, IEnumerable<string> exchangeAccounts)
        {
            if (!EvidenceDecides)
            {
                return this;
            }

            List<string> exchange = (exchangeAccounts ?? Array.Empty<string>()).ToList();
            List<string> evident = (signatureNames ?? Array.Empty<string>())
                .Select(AccountSuffixOf)
                .Where(a => a != null && exchange.Any(e => ProfileAccountEntries.AddressEquals(e, a)))
                .Select(a => a!)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(a => a, StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (evident.Count == 0)
            {
                return this;
            }

            return new SignatureRoaming(SignatureRoamingState.Evident,
                "Outlook keeps local copies of roaming signatures of " + string.Join(", ", evident) + " here (signatures named "
                + "'Name (address)'), so those accounts' signatures live in their mailboxes",
                SwitchedOffAt, Build, evidenceDecides: true, evidentAccounts: evident);
        }

        /// <summary>The address in a name of the form <c>Name (address)</c>, as Outlook names its copy of a roaming signature; null for any other name.</summary>
        public static string? AccountSuffixOf(string? signatureName)
        {
            if (string.IsNullOrWhiteSpace(signatureName))
            {
                return null;
            }

            string name = signatureName!.Trim();
            if (!name.EndsWith(")", StringComparison.Ordinal))
            {
                return null;
            }

            int open = name.LastIndexOf(" (", StringComparison.Ordinal);
            if (open <= 0)
            {
                return null;
            }

            string inner = name.Substring(open + 2, name.Length - open - 3).Trim();
            int at = inner.IndexOf('@');
            return at > 0 && at < inner.Length - 1 && inner.IndexOf(' ') < 0 && inner.IndexOf('@', at + 1) < 0 ? inner : null;
        }
    }
}
