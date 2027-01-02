// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What one entry of a profile's account key is (<see cref="ProfileAccountEntries"/>).</summary>
    public enum ProfileEntryKind
    {
        /// <summary>
        /// A mail account Outlook sends from: POP3, IMAP or Exchange. Only of these are <c>New Signature</c> and
        /// <c>Reply-Forward Signature</c> a default signature.
        /// </summary>
        MailAccount,

        /// <summary>A data file: the MAPI-service entry of a .pst (<c>MSUPST MS</c> / <c>MSPST MS</c>).</summary>
        DataFile,

        /// <summary>An address book: <c>CONTAB</c>, <c>EMABLT</c>, <c>MSPST AB</c>, or an LDAP directory.</summary>
        AddressBook,

        /// <summary>
        /// Anything else: a service or an account class this code does not know, as Exchange ActiveSync, or an entry without a
        /// readable <c>clsid</c>. Never written and never reported as an account, because Outlook does not read a default
        /// signature there.
        /// </summary>
        Unrecognized,
    }

    /// <summary>Which kind of mail account a <see cref="ProfileEntryKind.MailAccount"/> entry is.</summary>
    public enum MailAccountKind
    {
        /// <summary>A POP3 account (CLSID_OlkPOP3Account).</summary>
        Pop3,

        /// <summary>An IMAP account (CLSID_OlkIMAP4Account).</summary>
        Imap,

        /// <summary>An Exchange account: the wrapper around the service <c>MSEMS</c>. Only these can have roaming signatures.</summary>
        Exchange,
    }

    /// <summary>One entry of the account key, classified.</summary>
    public sealed class ProfileAccountEntry
    {
        /// <summary>Creates a classified entry.</summary>
        public ProfileAccountEntry(
            string key,
            ProfileEntryKind kind,
            string? address,
            string? accountName,
            string? newSignature,
            string? replyForwardSignature,
            string? profileName = null,
            MailAccountKind? accountKind = null)
        {
            Key = key ?? throw new ArgumentNullException(nameof(key));
            Kind = kind;
            Address = address;
            AccountName = accountName;
            NewSignature = newSignature;
            ReplyForwardSignature = replyForwardSignature;
            ProfileName = profileName ?? ProfileAccountEntries.ProfileNameOf(key);
            AccountKind = accountKind;
        }

        /// <summary>
        /// The Outlook profile the entry belongs to: one address can be an account in two profiles, with two different default
        /// signatures.
        /// </summary>
        public string? ProfileName { get; }

        /// <summary>POP3, IMAP or Exchange for a mail account; null for every other kind.</summary>
        public MailAccountKind? AccountKind { get; }

        /// <summary>What the entry is found by: its path under HKEY_CURRENT_USER, or any unique text in a test.</summary>
        public string Key { get; }

        /// <summary>What the entry is.</summary>
        public ProfileEntryKind Kind { get; }

        /// <summary>
        /// The account's own address, which <c>list_accounts</c> reports and <c>default_for.account</c> is matched with. Null for
        /// every entry that is no mail account, and when the value that should hold it is no address.
        /// </summary>
        public string? Address { get; }

        /// <summary>
        /// The entry's <c>Account Name</c> as recorded, for messages. It is a display name: for a data file the store's name, and
        /// for a POP3 or IMAP account what the user called it. Only for Exchange is it the address.
        /// </summary>
        public string? AccountName { get; }

        /// <summary>Recorded new-message signature name (null = absent or blank).</summary>
        public string? NewSignature { get; }

        /// <summary>Recorded reply/forward signature name (null = absent or blank).</summary>
        public string? ReplyForwardSignature { get; }
    }

    /// <summary>One raw entry of a profile, an account or a section: its key and the values that were asked for.</summary>
    public sealed class ProfileRegistryEntry
    {
        /// <summary>A raw entry. Without <paramref name="profileName"/> it is the profile that the key names.</summary>
        public ProfileRegistryEntry(string key, IReadOnlyDictionary<string, object?> values, string? profileName = null)
        {
            Key = key ?? throw new ArgumentNullException(nameof(key));
            Values = values ?? throw new ArgumentNullException(nameof(values));
            ProfileName = profileName ?? ProfileAccountEntries.ProfileNameOf(key);
        }

        /// <summary>The profile the entry belongs to; null only in a test, for a key that names none.</summary>
        public string? ProfileName { get; }

        /// <summary>What the entry is found by: its path under HKEY_CURRENT_USER.</summary>
        public string Key { get; }

        /// <summary>The raw values by name, a string or bytes as stored.</summary>
        public IReadOnlyDictionary<string, object?> Values { get; }

        /// <summary>The raw value with this name; null when there is none.</summary>
        internal object? Value(string name) => ValueIn(Values, name);

        /// <summary>Names compare as in the registry, whatever comparer the dictionary was made with.</summary>
        internal static object? ValueIn(IReadOnlyDictionary<string, object?> values, string name)
        {
            return values.FirstOrDefault(value => string.Equals(value.Key, name, StringComparison.OrdinalIgnoreCase)).Value;
        }
    }

    /// <summary>The Outlook profiles of the Windows user, and the one recorded as the default.</summary>
    public sealed class ProfileList
    {
        /// <summary>Creates the list.</summary>
        public ProfileList(string? defaultProfile, IReadOnlyList<string> names)
        {
            DefaultProfile = defaultProfile;
            Names = names ?? throw new ArgumentNullException(nameof(names));
        }

        /// <summary>
        /// The profile Outlook starts with unless it is told otherwise (<c>/profile</c>, or the choice at its start). Null when none
        /// is recorded.
        /// </summary>
        public string? DefaultProfile { get; }

        /// <summary>Every profile, sorted by name.</summary>
        public IReadOnlyList<string> Names { get; }
    }

    /// <summary>
    /// The entries of every profile's account key, as they are stored. <see cref="LiveProfileAccountRegistry"/> is the real
    /// registry; a test replaces it with the names and shapes Outlook writes.
    /// </summary>
    public interface IProfileAccountRegistry
    {
        /// <summary>
        /// Every entry of every profile, each with its profile, read at this moment and never cached, so that a read-back sees what
        /// the registry holds. Never merge two profiles.
        /// </summary>
        IReadOnlyList<ProfileRegistryEntry> ReadEntries();

        /// <summary>The profiles and the recorded default, read at this moment.</summary>
        ProfileList ReadProfiles();

        /// <summary>Sets a REG_SZ value on an entry that exists; never makes an entry.</summary>
        void SetString(string key, string valueName, string value);

        /// <summary>Removes one value; nothing when the value or the entry is absent.</summary>
        void DeleteValue(string key, string valueName);
    }

    /// <summary>
    /// The live registry: every subkey of
    /// HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles\&lt;profile&gt;\9375CFF0413111d3B88A00104B2A6676, for every profile,
    /// because Outlook can run with another than the default one. Reads only
    /// <see cref="ProfileAccountEntries.ValueNamesRead"/>: an account's entry also holds its sealed password, which must not be
    /// loaded.
    /// </summary>
    public sealed class LiveProfileAccountRegistry : IProfileAccountRegistry
    {
        /// <summary>The value naming the profile Outlook starts with.</summary>
        public const string DefaultProfileValueName = "DefaultProfile";

        /// <inheritdoc />
        public ProfileList ReadProfiles()
        {
            using RegistryKey? outlook = Registry.CurrentUser.OpenSubKey(OutlookProfileRegistry.OutlookRootKeyPath);
            if (outlook == null)
            {
                return new ProfileList(null, Array.Empty<string>());
            }

            string? defaultProfile = outlook.GetValue(DefaultProfileValueName) as string;
            using RegistryKey? profiles = outlook.OpenSubKey(OutlookProfileRegistry.ProfilesSubKeyName);
            string[] names = profiles?.GetSubKeyNames() ?? Array.Empty<string>();
            Array.Sort(names, StringComparer.OrdinalIgnoreCase);
            return new ProfileList(string.IsNullOrWhiteSpace(defaultProfile) ? null : defaultProfile, names);
        }

        /// <inheritdoc />
        public IReadOnlyList<ProfileRegistryEntry> ReadEntries()
        {
            return ReadProfiles().Names
                .SelectMany(profile => OutlookProfileRegistry.ReadSubKeys(
                    WindowsRegistry.Live,
                    OutlookProfileRegistry.ProfileKeyPath(profile) + "\\" + OutlookProfileRegistry.AccountsSubKeyName,
                    name => ProfileAccountEntries.ValueNamesRead.Contains(name, StringComparer.OrdinalIgnoreCase)))
                .ToList();
        }

        /// <inheritdoc />
        public void SetString(string key, string valueName, string value)
        {
            OutlookProfileRegistry.SetValue(WindowsRegistry.Live, key, valueName, value);
        }

        /// <inheritdoc />
        public void DeleteValue(string key, string valueName)
        {
            using RegistryKey? entry = Registry.CurrentUser.OpenSubKey(key, writable: true);
            entry?.DeleteValue(valueName, throwOnMissingValue: false);
        }
    }

    /// <summary>
    /// Which entries of a profile's account key are mail accounts, and which address each has. Everything that reads or writes a
    /// default signature goes by this.
    /// <para>
    /// The key lists every MAPI service of the profile, data files and address books included. What an entry is, its <c>clsid</c>
    /// tells - an account class of Microsoft's Account Management API - and for the class that wraps a MAPI service its
    /// <c>Service Name</c>. Never its <c>Account Name</c>: Outlook names a data file after its address by default, so a default
    /// signature written by that name can land on a data file, where Outlook does not read it.
    /// </para>
    /// <list type="bullet">
    /// <item><b>POP3 account</b>: <c>{ED475411-B0D6-11D2-8C3B-00104B2A6676}</c> (CLSID_OlkPOP3Account). Its address is
    /// <c>Email</c>, and its <c>Account Name</c> what the user called it (seen with 16.0.17932).</item>
    /// <item><b>IMAP account</b>: <c>{ED475412-B0D6-11D2-8C3B-00104B2A6676}</c> (CLSID_OlkIMAP4Account). Its address is
    /// <c>Email</c>. From Microsoft's documentation; not seen in a profile.</item>
    /// <item><b>Exchange account</b>: <c>{ED475414-B0D6-11D2-8C3B-00104B2A6676}</c> (CLSID_OlkMAPIAccount, the wrapper) with
    /// <c>Service Name</c> <c>MSEMS</c>. Its address is <c>Email</c> when there is one, and otherwise <c>Account Name</c>: the
    /// entries seen have no <c>Email</c>, and an address as their name. Not known: whether that name is always the address
    /// <c>list_accounts</c> reports, as for a mailbox signed into by an alias. Where it is not, the request is refused.</item>
    /// <item><b>Data file</b>: the wrapper with <c>MSUPST MS</c> (Unicode .pst) or <c>MSPST MS</c> (ANSI).</item>
    /// <item><b>Address book</b>: the wrapper with <c>CONTAB</c>, <c>EMABLT</c> or <c>MSPST AB</c>, or an LDAP directory,
    /// <c>{4DB5CBF2-3B77-4852-BC8E-BB81908861F3}</c> (CLSID_OlkLDAPAccount).</item>
    /// <item><b>Anything else</b>: <see cref="ProfileEntryKind.Unrecognized"/>, which is never written.</item>
    /// </list>
    /// <para>
    /// An address matches as a whole, trimmed and without regard to case, never in part. When no account has the address that was
    /// asked for, or several have, the caller refuses; nothing here picks one.
    /// </para>
    /// </summary>
    public static class ProfileAccountEntries
    {
        /// <summary>The account class: a GUID in braces.</summary>
        public const string ClsidValueName = "clsid";

        /// <summary>The name of the wrapped MAPI service, on entries of <see cref="MapiServiceClsid"/>.</summary>
        public const string ServiceNameValueName = "Service Name";

        /// <summary>PROP_ACCT_NAME: the entry's display name.</summary>
        public const string AccountNameValueName = "Account Name";

        /// <summary>PROP_ACCT_USER_EMAIL_ADDR: the address of a POP3 or IMAP account. The Exchange entries seen do not have it.</summary>
        public const string EmailValueName = "Email";

        /// <summary>The default signature for new mail: REG_SZ as written here, REG_BINARY in UTF-16LE by some other writers.</summary>
        public const string NewSignatureValueName = "New Signature";

        /// <summary>The default signature for replies and forwards.</summary>
        public const string ReplyForwardSignatureValueName = "Reply-Forward Signature";

        /// <summary>The <c>Service Name</c> of an Exchange mailbox.</summary>
        public const string ExchangeServiceName = "MSEMS";

        /// <summary>CLSID_OlkPOP3Account.</summary>
        public static readonly Guid Pop3AccountClsid = new Guid("ED475411-B0D6-11D2-8C3B-00104B2A6676");

        /// <summary>CLSID_OlkIMAP4Account.</summary>
        public static readonly Guid Imap4AccountClsid = new Guid("ED475412-B0D6-11D2-8C3B-00104B2A6676");

        /// <summary>CLSID_OlkMAPIAccount, the wrapper around a MAPI service: Exchange, data files and address books.</summary>
        public static readonly Guid MapiServiceClsid = new Guid("ED475414-B0D6-11D2-8C3B-00104B2A6676");

        /// <summary>CLSID_OlkLDAPAccount, an LDAP address book.</summary>
        public static readonly Guid LdapDirectoryClsid = new Guid("4DB5CBF2-3B77-4852-BC8E-BB81908861F3");

        /// <summary>The only values the live reader loads.</summary>
        public static readonly IReadOnlyList<string> ValueNamesRead = Array.AsReadOnly(new[]
        {
            ClsidValueName,
            ServiceNameValueName,
            AccountNameValueName,
            EmailValueName,
            NewSignatureValueName,
            ReplyForwardSignatureValueName,
        });

        // Testbed/guest/ScriptHelpers.ps1 has a copy of both, and T1 ScriptConstantCopyTests holds it to them.
        internal static readonly string[] DataFileServiceNames = { "MSUPST MS", "MSPST MS" };

        internal static readonly string[] AddressBookServiceNames = { "CONTAB", "EMABLT", "MSPST AB" };

        /// <summary>What an entry is, by its class and its wrapped service alone. Pure.</summary>
        public static ProfileEntryKind ClassifyKind(string? clsid, string? serviceName)
        {
            if (!Guid.TryParse(clsid?.Trim(), out Guid type))
            {
                return ProfileEntryKind.Unrecognized;
            }

            if (type == Pop3AccountClsid || type == Imap4AccountClsid)
            {
                return ProfileEntryKind.MailAccount;
            }

            if (type == LdapDirectoryClsid)
            {
                return ProfileEntryKind.AddressBook;
            }

            if (type != MapiServiceClsid)
            {
                return ProfileEntryKind.Unrecognized;
            }

            string service = serviceName?.Trim() ?? string.Empty;
            if (string.Equals(service, ExchangeServiceName, StringComparison.OrdinalIgnoreCase))
            {
                return ProfileEntryKind.MailAccount;
            }

            if (DataFileServiceNames.Contains(service, StringComparer.OrdinalIgnoreCase))
            {
                return ProfileEntryKind.DataFile;
            }

            return AddressBookServiceNames.Contains(service, StringComparer.OrdinalIgnoreCase)
                ? ProfileEntryKind.AddressBook
                : ProfileEntryKind.Unrecognized;
        }

        /// <summary>Classifies one raw entry, and takes its address and default signatures from it. Pure.</summary>
        public static ProfileAccountEntry Classify(string key, IReadOnlyDictionary<string, object?> values, string? profileName = null)
        {
            if (values == null)
            {
                throw new ArgumentNullException(nameof(values));
            }

            string? clsid = Text(values, ClsidValueName);
            string? serviceName = Text(values, ServiceNameValueName);
            string? accountName = Blank(Text(values, AccountNameValueName));
            ProfileEntryKind kind = ClassifyKind(clsid, serviceName);

            string? address = null;
            MailAccountKind? accountKind = null;
            if (kind == ProfileEntryKind.MailAccount)
            {
                string? email = Blank(Text(values, EmailValueName));
                bool exchange = Guid.TryParse(clsid?.Trim(), out Guid type) && type == MapiServiceClsid;
                accountKind = exchange ? MailAccountKind.Exchange : type == Imap4AccountClsid ? MailAccountKind.Imap : MailAccountKind.Pop3;

                // POP3 and IMAP: Email only, because their Account Name is a display name. An Exchange entry has no Email, and its
                // Account Name is the address.
                string? candidate = IsAddressShaped(email) ? email : exchange ? accountName : null;
                address = IsAddressShaped(candidate) ? candidate : null;
            }

            return new ProfileAccountEntry(
                key ?? string.Empty,
                kind,
                address,
                accountName,
                Blank(Text(values, NewSignatureValueName)),
                Blank(Text(values, ReplyForwardSignatureValueName)),
                profileName ?? ProfileNameOf(key),
                accountKind);
        }

        /// <summary>Every entry of <paramref name="registry"/>, read now and classified.</summary>
        public static IReadOnlyList<ProfileAccountEntry> ReadAll(IProfileAccountRegistry registry)
        {
            if (registry == null)
            {
                throw new ArgumentNullException(nameof(registry));
            }

            return registry.ReadEntries().Select(e => Classify(e.Key, e.Values, e.ProfileName)).ToList();
        }

        /// <summary>
        /// The profile an entry's key names: what comes after <c>\Profiles\</c>. Null when the key has another shape, as a test's
        /// own. Pure.
        /// </summary>
        public static string? ProfileNameOf(string? key)
        {
            if (string.IsNullOrEmpty(key))
            {
                return null;
            }

            string marker = "\\" + OutlookProfileRegistry.ProfilesSubKeyName + "\\";
            int at = key!.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            if (at < 0)
            {
                return null;
            }

            int start = at + marker.Length;
            int end = key.IndexOf('\\', start);
            string name = end < 0 ? key.Substring(start) : key.Substring(start, end - start);
            return name.Length == 0 ? null : name;
        }

        /// <summary>Profile names compare as Outlook compares them: without regard to case, and trimmed.</summary>
        public static bool ProfileEquals(string? left, string? right)
        {
            return left != null && right != null
                && string.Equals(left.Trim(), right.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>The whole address, trimmed and without regard to case. Null or blank never matches.</summary>
        public static bool AddressEquals(string? left, string? right)
        {
            if (string.IsNullOrWhiteSpace(left) || string.IsNullOrWhiteSpace(right))
            {
                return false;
            }

            return string.Equals(left!.Trim(), right!.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>Keys compare as registry paths do: without regard to case.</summary>
        public static bool KeyEquals(string? left, string? right)
        {
            return left != null && right != null && string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>The kind of an entry in words, for refusals and failure messages.</summary>
        public static string Describe(ProfileEntryKind kind)
        {
            switch (kind)
            {
                case ProfileEntryKind.MailAccount:
                    return "mail account";
                case ProfileEntryKind.DataFile:
                    return "data file";
                case ProfileEntryKind.AddressBook:
                    return "address book";
                default:
                    return "profile entry this product does not recognise as a mail account";
            }
        }

        /// <summary>The last part of an entry's key, the numbered subkey, for short messages.</summary>
        public static string ShortKey(string key)
        {
            if (string.IsNullOrEmpty(key))
            {
                return key ?? string.Empty;
            }

            int slash = key.LastIndexOf('\\');
            return slash >= 0 && slash < key.Length - 1 ? key.Substring(slash + 1) : key;
        }

        private static bool IsAddressShaped(string? value)
        {
            if (value == null)
            {
                return false;
            }

            int at = value.IndexOf('@');
            return at > 0 && at < value.Length - 1;
        }

        private static string? Blank(string? value)
        {
            return string.IsNullOrWhiteSpace(value) ? null : value!.Trim();
        }

        private static string? Text(IReadOnlyDictionary<string, object?> values, string name)
        {
            return OutlookProfileRegistry.Text(ProfileRegistryEntry.ValueIn(values, name));
        }
    }
}
