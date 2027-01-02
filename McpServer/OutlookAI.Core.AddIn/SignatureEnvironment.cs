// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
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
            bool settingsAreRead,
            IReadOnlyList<string> problems)
        {
            Folder = folder;
            Profiles = profiles;
            Entries = entries;
            Policy = policy;
            Roaming = roaming;
            Signatures = signatures;
            SettingsAreRead = settingsAreRead;
            Problems = problems;
        }

        public SignatureFolderInfo Folder { get; }

        public ProfileList Profiles { get; }

        public IReadOnlyList<ProfileAccountEntry> Entries { get; }

        public SignaturePolicy Policy { get; }

        public SignatureRoaming Roaming { get; }

        public IReadOnlyList<SignatureInfo> Signatures { get; }

        /// <summary>
        /// False when Windows refused a setting that says whether a signature may be changed or where the signatures are. For a
        /// draft it counts as not set; manage_signature changes nothing then.
        /// </summary>
        public bool SettingsAreRead { get; }

        /// <summary>Parts that could not be read, in words (empty when everything was).</summary>
        public IReadOnlyList<string> Problems { get; }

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

            return Profiles.Names.FirstOrDefault(n => ProfileAccountEntries.ProfileEquals(n, profile));
        }

        /// <summary>
        /// By its name, in any case; null when there is none. Spaces around the name count while a signature is called exactly
        /// that, because Windows lets a file's name begin with some, and are taken off otherwise.
        /// </summary>
        public SignatureInfo? FindSignature(string? name)
        {
            return new[] { name, name?.Trim() }
                .Select(wanted => Signatures.FirstOrDefault(s => string.Equals(s.Name, wanted, StringComparison.OrdinalIgnoreCase)))
                .FirstOrDefault(found => found != null);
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
            return Read(WindowsRegistry.Live, AppDataFolders.Roaming, directoryOverride);
        }

        /// <summary><paramref name="directoryOverride"/> takes the folder's place, for tests.</summary>
        public static SignatureEnvironment Read(IWindowsRegistry registry, string appDataRoaming, string? directoryOverride = null)
        {
            // A setting that Windows does not let us read counts as not set. That is told, like a list that does not read.
            List<string> problems = new List<string>();
            List<string> unread = new List<string>();
            SignatureFolderInfo folder = directoryOverride != null
                ? new SignatureFolderInfo(directoryOverride, false, null)
                : SignatureFolder.Read(registry, appDataRoaming, unread);
            ProfileList profiles = Guard(
                () => ProfileAccountEntries.ReadProfiles(registry), new ProfileList(null, Array.Empty<string>()), "the Outlook profile list", problems);
            IReadOnlyList<ProfileAccountEntry> entries = Guard(
                () => ProfileAccountEntries.ReadAll(registry), Array.Empty<ProfileAccountEntry>(), "the profiles' account lists", problems);
            IReadOnlyList<SignatureInfo> signatures = Guard(
                () => SignatureCatalog.ListSignatures(folder.Path), Array.Empty<SignatureInfo>(), "the signature folder", problems);
            SignatureRoaming roaming = SignatureRoaming.Read(registry, unread)
                .WithEvidence(signatures.Select(s => s.Name), ExchangeAddresses(entries));
            SignaturePolicy policy = SignaturePolicy.Read(registry, unread);
            problems.AddRange(unread.Select(key => "the settings in " + key + " could not be read and count as not set"));
            return new SignatureEnvironment(folder, profiles, entries, policy, roaming, signatures, unread.Count == 0, problems);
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
    }
}
