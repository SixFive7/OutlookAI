// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Win32;


namespace OutlookAI.Core.AddIn
{
    public enum SignatureRegistryHive
    {
        /// <summary>HKEY_CURRENT_USER: every per-user Outlook and Office setting, policy included.</summary>
        CurrentUser,

        /// <summary>HKEY_LOCAL_MACHINE: only the Click-to-Run configuration (the Office build and product).</summary>
        LocalMachine,
    }

    /// <summary>
    /// Read-only access to the registry values that decide about signatures, so that tests can give their own. OutlookAI never
    /// writes a policy value.
    /// </summary>
    public interface ISignatureSettingsRegistry
    {
        /// <summary>
        /// A value as stored: a string for REG_SZ (REG_EXPAND_SZ expanded), an int for REG_DWORD, a byte array for REG_BINARY, or
        /// null when the key or the value is absent or cannot be read.
        /// </summary>
        object? ReadValue(SignatureRegistryHive hive, string keyPath, string valueName);
    }

    /// <summary>The registry of this PC. What cannot be read counts as absent.</summary>
    public sealed class LiveSignatureSettingsRegistry : ISignatureSettingsRegistry
    {
        /// <inheritdoc />
        public object? ReadValue(SignatureRegistryHive hive, string keyPath, string valueName)
        {
            try
            {
                RegistryKey root = hive == SignatureRegistryHive.LocalMachine ? Registry.LocalMachine : Registry.CurrentUser;
                using RegistryKey? key = root.OpenSubKey(keyPath, writable: false);
                return key?.GetValue(valueName);
            }
            catch (Exception ex) when (ex is System.Security.SecurityException or UnauthorizedAccessException or System.IO.IOException)
            {
                return null;
            }
        }
    }

    /// <summary>Where the signature files are, and why there (list_signatures' <c>folder</c>).</summary>
    public sealed class SignatureFolderInfo
    {
        public SignatureFolderInfo(string path, bool fromRegistry, string? recordedValue)
        {
            Path = path;
            FromRegistry = fromRegistry;
            RecordedValue = recordedValue;
        }

        public string Path { get; }

        /// <summary>True when Outlook's recorded <c>Common\General\Signatures</c> value named it; false for the default.</summary>
        public bool FromRegistry { get; }

        public string? RecordedValue { get; }
    }

    /// <summary>The signature folder by the value Outlook records (<see cref="SignatureFolderLocation"/>), read on every call.</summary>
    public static class SignatureFolder
    {
        /// <summary>The key under HKCU whose <c>Signatures</c> value names the folder.</summary>
        public static string RegistryKeyPath => SignatureFolderLocation.GeneralKeyPath;

        public const string RegistryValueName = SignatureFolderLocation.ValueName;

        public static string CurrentPath => Current().Path;

        public static SignatureFolderInfo Current()
        {
            return Read(new LiveSignatureSettingsRegistry(),
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData));
        }

        /// <summary>The folder that <paramref name="registry"/> names.</summary>
        public static SignatureFolderInfo Read(ISignatureSettingsRegistry registry, string appDataRoaming)
        {
            if (registry == null)
            {
                throw new ArgumentNullException(nameof(registry));
            }

            string? recorded = registry.ReadValue(
                SignatureRegistryHive.CurrentUser, SignatureFolderLocation.GeneralKeyPath, SignatureFolderLocation.ValueName) as string;
            string path = SignatureFolderLocation.Resolve(appDataRoaming, recorded ?? string.Empty, out bool fromRegistry);
            return new SignatureFolderInfo(path, fromRegistry, string.IsNullOrWhiteSpace(recorded) ? null : recorded);
        }
    }

    /// <summary>Where a rule came from, strongest first.</summary>
    public enum SignaturePolicySource
    {
        /// <summary>Cloud Policy (<c>HKCU\Software\Policies\Microsoft\Cloud\Office\16.0</c>), which overrides Group Policy.</summary>
        CloudPolicy,

        /// <summary>Group Policy (<c>HKCU\Software\Policies\Microsoft\Office\16.0</c>).</summary>
        GroupPolicy,

        /// <summary>
        /// A deployed preference (<c>HKCU\Software\Microsoft\Office\16.0\Common\MailSettings</c>). It is no policy, but Outlook's
        /// own Signatures dialog treats it as one (<see cref="SignaturePolicy.LocksSignatures"/>).
        /// </summary>
        Preference,
    }

    /// <summary>
    /// The administrator's signature rules in the registry.
    /// <list type="bullet">
    /// <item><c>DisableSignatures</c> (DWORD 1, the Group Policy "Do not allow signatures for e-mail messages"): no
    /// signature at all.</item>
    /// <item><c>NewSignature</c> / <c>ReplySignature</c> (a string, a signature's name): the default an administrator names
    /// for new mail and for replies and forwards, in a policy or in the preference key. Under either of them
    /// manage_signature writes nothing (<see cref="LocksSignatures"/>).</item>
    /// </list>
    /// Cloud Policy goes before Group Policy, and that before the preference.
    /// <para>
    /// A default that an administrator names does not decide which signature a draft gets. Outlook (Office LTSC 2024) puts the
    /// account's own default in a new mail, a reply and a forward, nothing when the account has none, and keeps its Signature
    /// button open. But its Signatures dialog, once opened under such a setting, rewrites every account's own defaults to the
    /// setting's, and OutlookAI, which reads the account's own, then follows.
    /// </para>
    /// </summary>
    public sealed class SignaturePolicy
    {
        public const string DisableSignaturesValueName = "DisableSignatures";

        public const string NewSignatureValueName = "NewSignature";

        public const string ReplySignatureValueName = "ReplySignature";

        /// <summary>No policy and no preference.</summary>
        public static readonly SignaturePolicy None = new SignaturePolicy(false, null, null, null, null, null);

        public SignaturePolicy(
            bool signaturesDisabled,
            SignaturePolicySource? disabledBy,
            string? newMessage,
            SignaturePolicySource? newMessageSource,
            string? replyForward,
            SignaturePolicySource? replyForwardSource)
        {
            SignaturesDisabled = signaturesDisabled;
            DisabledBy = disabledBy;
            NewMessage = newMessage;
            NewMessageSource = newMessageSource;
            ReplyForward = replyForward;
            ReplyForwardSource = replyForwardSource;
        }

        public bool SignaturesDisabled { get; }

        public SignaturePolicySource? DisabledBy { get; }

        /// <summary>The default for new mail that a policy or the preference names, for every account.</summary>
        public string? NewMessage { get; }

        public SignaturePolicySource? NewMessageSource { get; }

        /// <summary>The same for replies and forwards.</summary>
        public string? ReplyForward { get; }

        public SignaturePolicySource? ReplyForwardSource { get; }

        /// <summary>Whether a policy, and not the preference, names the default for new mail.</summary>
        public bool NewMessageForced => NewMessage != null && IsPolicy(NewMessageSource);

        /// <summary>The same for replies and forwards.</summary>
        public bool ReplyForwardForced => ReplyForward != null && IsPolicy(ReplyForwardSource);

        /// <summary>Whether a policy or the preference names a default, for new mail, for replies and forwards, or for both.</summary>
        public bool AnyDefaultSet => NewMessage != null || ReplyForward != null;

        public string? DefaultFor(bool replyOrForward) => replyOrForward ? ReplyForward : NewMessage;

        public SignaturePolicySource? SourceFor(bool replyOrForward) => replyOrForward ? ReplyForwardSource : NewMessageSource;

        public bool ForcedFor(bool replyOrForward) => replyOrForward ? ReplyForwardForced : NewMessageForced;

        /// <summary>
        /// The default a draft of an account gets, given the account's own (null for none): the account's own, whatever an
        /// administrator names, as in Outlook itself.
        /// </summary>
        public string? EffectiveDefault(bool replyOrForward, string? accountsOwn) => accountsOwn;

        /// <summary>
        /// Whether an administrator names a default signature, for new mail, for replies and forwards or for both. Then
        /// manage_signature creates, changes, renames and deletes no signature, and sets or clears no default, as Outlook's own
        /// Signatures dialog allows nothing of it: that shuts its boxes, its list and its buttons (Office LTSC 2024, seen with both
        /// scopes named; one scope is taken to do the same). It limits what is stored, never one message: a draft may still get
        /// another signature, or none, as Outlook's compose window allows.
        /// </summary>
        public bool LocksSignatures => AnyDefaultSet;

        /// <summary>
        /// The defaults a setting names, in words, for answers and refusals - "Group Policy names the default signature
        /// 'Corporate' for new messages and 'Corporate reply' for replies and forwards". Null when it names none.
        /// </summary>
        public string? DescribeNamedDefaults()
        {
            string? Named(bool reply) => DefaultFor(reply) == null
                ? null
                : "'" + DefaultFor(reply) + "' for " + (reply ? "replies and forwards" : "new messages");

            string? forNew = Named(false);
            string? forReply = Named(true);
            if (forNew == null || forReply == null)
            {
                string? only = forNew ?? forReply;
                return only == null ? null : Describe(SourceFor(forNew == null)) + " names the default signature " + only;
            }

            return SourceFor(false) == SourceFor(true)
                ? Describe(SourceFor(false)) + " names the default signature " + forNew + " and " + forReply
                : Describe(SourceFor(false)) + " names the default signature " + forNew + ", and " + Describe(SourceFor(true))
                    + " " + forReply;
        }

        public static string Describe(SignaturePolicySource? source)
        {
            switch (source)
            {
                case SignaturePolicySource.CloudPolicy:
                    return "Cloud Policy";
                case SignaturePolicySource.GroupPolicy:
                    return "Group Policy";
                case SignaturePolicySource.Preference:
                    return "a deployed Outlook setting (Common\\MailSettings)";
                default:
                    return "no policy";
            }
        }

        /// <summary>The word for it in the tools' answers.</summary>
        public static string? Token(SignaturePolicySource? source)
        {
            switch (source)
            {
                case SignaturePolicySource.CloudPolicy:
                    return "cloudPolicy";
                case SignaturePolicySource.GroupPolicy:
                    return "groupPolicy";
                case SignaturePolicySource.Preference:
                    return "preference";
                default:
                    return null;
            }
        }

        public static string KeyPath(SignaturePolicySource source)
        {
            var keys = new OfficeSettingKeys(@"Common\MailSettings");
            switch (source)
            {
                case SignaturePolicySource.CloudPolicy:
                    return keys.CloudPolicy;
                case SignaturePolicySource.GroupPolicy:
                    return keys.GroupPolicy;
                default:
                    return keys.User;
            }
        }

        public static SignaturePolicy Read(ISignatureSettingsRegistry registry)
        {
            if (registry == null)
            {
                throw new ArgumentNullException(nameof(registry));
            }

            SignaturePolicySource[] order = { SignaturePolicySource.CloudPolicy, SignaturePolicySource.GroupPolicy, SignaturePolicySource.Preference };
            bool disabled = false;
            SignaturePolicySource? disabledBy = null;
            string? newMessage = null;
            SignaturePolicySource? newSource = null;
            string? reply = null;
            SignaturePolicySource? replySource = null;
            foreach (SignaturePolicySource source in order)
            {
                string key = KeyPath(source);

                // Only the two policies have this switch.
                if (!disabled && source != SignaturePolicySource.Preference
                    && IsOn(registry.ReadValue(SignatureRegistryHive.CurrentUser, key, DisableSignaturesValueName)))
                {
                    disabled = true;
                    disabledBy = source;
                }

                if (newMessage == null)
                {
                    newMessage = Name(registry.ReadValue(SignatureRegistryHive.CurrentUser, key, NewSignatureValueName));
                    newSource = newMessage != null ? source : null;
                }

                if (reply == null)
                {
                    reply = Name(registry.ReadValue(SignatureRegistryHive.CurrentUser, key, ReplySignatureValueName));
                    replySource = reply != null ? source : null;
                }
            }

            return new SignaturePolicy(disabled, disabledBy, newMessage, newSource, reply, replySource);
        }

        private static bool IsPolicy(SignaturePolicySource? source)
        {
            return source == SignaturePolicySource.CloudPolicy || source == SignaturePolicySource.GroupPolicy;
        }

        private static bool IsOn(object? value)
        {
            switch (value)
            {
                case int number:
                    return number != 0;
                case long wide:
                    return wide != 0;
                case string text:
                    return int.TryParse(text.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed != 0;
                case byte[] bytes:
                    return bytes.Any(b => b != 0);
                default:
                    return false;
            }
        }

        private static string? Name(object? value)
        {
            string? text = OutlookProfileRegistry.Text(value);
            return string.IsNullOrWhiteSpace(text) ? null : text!.Trim();
        }
    }

    /// <summary>The Office build and product, as Click-to-Run records them.</summary>
    public sealed class OfficeBuildInfo
    {
        public const string ClickToRunConfigurationKey = @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration";

        public static readonly OfficeBuildInfo Unknown = new OfficeBuildInfo(null, null);

        public OfficeBuildInfo(string? version, string? productReleaseIds)
        {
            Version = string.IsNullOrWhiteSpace(version) ? null : version!.Trim();
            ProductReleaseIds = string.IsNullOrWhiteSpace(productReleaseIds) ? null : productReleaseIds!.Trim();
            Build = ParseBuild(Version);
        }

        public string? Version { get; }

        /// <summary><c>ProductReleaseIds</c>, e.g. ProPlus2024Volume or O365ProPlusRetail.</summary>
        public string? ProductReleaseIds { get; }

        public int? Build { get; }

        public bool IsMicrosoft365 => ProductReleaseIds != null
            && ProductReleaseIds.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                .Any(id => id.Trim().StartsWith("O365", StringComparison.OrdinalIgnoreCase)
                    || id.Trim().StartsWith("Microsoft365", StringComparison.OrdinalIgnoreCase));

        /// <summary>Reads Click-to-Run's configuration. What cannot be read is unknown.</summary>
        public static OfficeBuildInfo Read(ISignatureSettingsRegistry registry)
        {
            if (registry == null)
            {
                throw new ArgumentNullException(nameof(registry));
            }

            return new OfficeBuildInfo(
                registry.ReadValue(SignatureRegistryHive.LocalMachine, ClickToRunConfigurationKey, "VersionToReport") as string,
                registry.ReadValue(SignatureRegistryHive.LocalMachine, ClickToRunConfigurationKey, "ProductReleaseIds") as string);
        }

        private static int? ParseBuild(string? version)
        {
            if (version == null)
            {
                return null;
            }

            string[] parts = version.Split('.');
            return parts.Length >= 3 && int.TryParse(parts[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out int build)
                ? build
                : (int?)null;
        }
    }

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

        public bool MayRoam => State != SignatureRoamingState.Off;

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

        /// <summary>The keys under HKCU that can have the switch, the one that decides first.</summary>
        public static IReadOnlyList<string> SwitchKeyPaths()
        {
            return new OfficeSettingKeys(@"Outlook\Setup").InOrder;
        }

        /// <summary>What the settings say, before any local copy is looked at.</summary>
        public static SignatureRoaming Read(ISignatureSettingsRegistry registry)
        {
            if (registry == null)
            {
                throw new ArgumentNullException(nameof(registry));
            }

            string? switchedOffAt = null;
            foreach (string value in new[] { DisableValueName, DisableTemporaryToggleValueName })
            {
                foreach (string key in SwitchKeyPaths())
                {
                    object? raw = registry.ReadValue(SignatureRegistryHive.CurrentUser, key, value);
                    if (raw != null)
                    {
                        switchedOffAt ??= IsOne(raw) ? "HKCU\\" + key + "\\" + value : null;
                        break;
                    }
                }
            }

            return Decide(OfficeBuildInfo.Read(registry), switchedOffAt);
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

    /// <summary>
    /// Everything that decides about signatures, read once: the folder, the profiles and their mail accounts, the policy,
    /// roaming, and the signatures in the folder. list_signatures, manage_signature's refusals and the signature of every draft
    /// go by it. A part that cannot be read comes back empty and is named in <see cref="Problems"/>.
    /// </summary>
    public sealed class SignatureEnvironment
    {
        private SignatureEnvironment(
            SignatureFolderInfo folder,
            ProfileList profiles,
            IReadOnlyList<ProfileAccountEntry> entries,
            SignaturePolicy policy,
            SignatureRoaming roaming,
            IReadOnlyList<SignatureInfo> signatures,
            IReadOnlyList<string> problems)
        {
            Folder = folder;
            Profiles = profiles;
            Entries = entries;
            Policy = policy;
            Roaming = roaming;
            Signatures = signatures;
            Problems = problems;
        }

        public SignatureFolderInfo Folder { get; }

        public ProfileList Profiles { get; }

        public IReadOnlyList<ProfileAccountEntry> Entries { get; }

        public SignaturePolicy Policy { get; }

        public SignatureRoaming Roaming { get; }

        public IReadOnlyList<SignatureInfo> Signatures { get; }

        /// <summary>Parts that could not be read, in words (empty when everything was).</summary>
        public IReadOnlyList<string> Problems { get; }

        /// <summary>Every profile name the model knows: the list, plus any an entry names that the list lacks.</summary>
        public IReadOnlyList<string> ProfileNames
        {
            get
            {
                List<string> names = new List<string>(Profiles.Names);
                foreach (string? name in Entries.Select(e => e.ProfileName))
                {
                    if (name != null && !names.Any(n => ProfileAccountEntries.ProfileEquals(n, name)))
                    {
                        names.Add(name);
                    }
                }

                return names.OrderBy(n => n, StringComparer.OrdinalIgnoreCase).ToList();
            }
        }

        public IReadOnlyList<ProfileAccountEntry> MailAccountsOf(string? profile)
        {
            return Entries
                .Where(e => e.Kind == ProfileEntryKind.MailAccount && ProfileAccountEntries.ProfileEquals(e.ProfileName, profile))
                .ToList();
        }

        /// <summary>The profile's name as recorded, found in any case; null when there is no such profile.</summary>
        public string? FindProfile(string? profile)
        {
            if (string.IsNullOrWhiteSpace(profile))
            {
                return null;
            }

            return ProfileNames.FirstOrDefault(n => ProfileAccountEntries.ProfileEquals(n, profile));
        }

        /// <summary>By its name, in any case; null when there is none.</summary>
        public SignatureInfo? FindSignature(string? name)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                return null;
            }

            string wanted = name!.Trim();
            return Signatures.FirstOrDefault(s => string.Equals(s.Name, wanted, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Whether a signature is Outlook's local copy of one that is kept in a mailbox: its name ends with an account's address,
        /// and that account's signatures may roam.
        /// </summary>
        public bool IsManagedInMailbox(SignatureInfo signature)
        {
            return signature != null && signature.ScopeAccount != null && Roaming.MayRoamFor(signature.ScopeAccount);
        }

        public static SignatureEnvironment ReadCurrent(string? directoryOverride = null)
        {
            return Read(
                new LiveSignatureSettingsRegistry(),
                new LiveProfileAccountRegistry(),
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                directoryOverride);
        }

        /// <summary><paramref name="directoryOverride"/> takes the folder's place, for tests.</summary>
        public static SignatureEnvironment Read(
            ISignatureSettingsRegistry settings,
            IProfileAccountRegistry accounts,
            string appDataRoaming,
            string? directoryOverride = null)
        {
            if (settings == null)
            {
                throw new ArgumentNullException(nameof(settings));
            }

            if (accounts == null)
            {
                throw new ArgumentNullException(nameof(accounts));
            }

            List<string> problems = new List<string>();
            SignatureFolderInfo folder = directoryOverride != null
                ? new SignatureFolderInfo(directoryOverride, false, null)
                : Guard(() => SignatureFolder.Read(settings, appDataRoaming),
                    SignatureFolder.Read(new EmptySettings(), appDataRoaming), "the signature folder value", problems);
            ProfileList profiles = Guard(accounts.ReadProfiles, new ProfileList(null, Array.Empty<string>()), "the Outlook profile list", problems);
            IReadOnlyList<ProfileAccountEntry> entries = Guard(
                () => ProfileAccountEntries.ReadAll(accounts), Array.Empty<ProfileAccountEntry>(), "the profiles' account lists", problems);
            SignaturePolicy policy = Guard(() => SignaturePolicy.Read(settings), SignaturePolicy.None, "the signature policy", problems);
            SignatureRoaming roaming = Guard(
                () => SignatureRoaming.Read(settings),
                SignatureRoaming.Decide(OfficeBuildInfo.Unknown, null), "the roaming-signature settings", problems);
            IReadOnlyList<SignatureInfo> signatures = Guard(
                () => SignatureCatalog.ListSignatures(folder.Path), Array.Empty<SignatureInfo>(), "the signature folder", problems);
            roaming = roaming.WithEvidence(signatures.Select(s => s.Name), ExchangeAddresses(entries));
            return new SignatureEnvironment(folder, profiles, entries, policy, roaming, signatures, problems);
        }

        /// <summary>The addresses of every profile's Exchange accounts: no other account's signatures roam.</summary>
        public static IEnumerable<string> ExchangeAddresses(IEnumerable<ProfileAccountEntry> entries)
        {
            return entries
                .Where(e => e.Kind == ProfileEntryKind.MailAccount && e.AccountKind == MailAccountKind.Exchange && e.Address != null)
                .Select(e => e.Address!);
        }

        private static T Guard<T>(Func<T> read, T fallback, string what, List<string> problems)
        {
            try
            {
                return read();
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                problems.Add(what + " could not be read (" + ex.GetType().Name + ")");
                return fallback;
            }
        }

        private sealed class EmptySettings : ISignatureSettingsRegistry
        {
            public object? ReadValue(SignatureRegistryHive hive, string keyPath, string valueName) => null;
        }
    }
}
