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
            return Read(WindowsRegistry.Live, Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), directoryOverride);
        }

        /// <summary><paramref name="directoryOverride"/> takes the folder's place, for tests.</summary>
        public static SignatureEnvironment Read(IWindowsRegistry registry, string appDataRoaming, string? directoryOverride = null)
        {
            // A setting that Windows does not let us read counts as not set. A list that does not read is a problem that is told.
            List<string> problems = new List<string>();
            SignatureFolderInfo folder = directoryOverride != null
                ? new SignatureFolderInfo(directoryOverride, false, null)
                : SignatureFolder.Read(registry, appDataRoaming);
            ProfileList profiles = Guard(
                () => ProfileAccountEntries.ReadProfiles(registry), new ProfileList(null, Array.Empty<string>()), "the Outlook profile list", problems);
            IReadOnlyList<ProfileAccountEntry> entries = Guard(
                () => ProfileAccountEntries.ReadAll(registry), Array.Empty<ProfileAccountEntry>(), "the profiles' account lists", problems);
            IReadOnlyList<SignatureInfo> signatures = Guard(
                () => SignatureCatalog.ListSignatures(folder.Path), Array.Empty<SignatureInfo>(), "the signature folder", problems);
            SignatureRoaming roaming = SignatureRoaming.Read(registry).WithEvidence(signatures.Select(s => s.Name), ExchangeAddresses(entries));
            return new SignatureEnvironment(folder, profiles, entries, SignaturePolicy.Read(registry), roaming, signatures, problems);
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
