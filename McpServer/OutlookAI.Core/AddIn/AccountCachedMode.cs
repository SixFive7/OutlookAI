// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The sections of one Outlook profile, where Outlook keeps what an account that exists downloads. The tests replace it;
    /// <see cref="LiveProfileSectionRegistry"/> is the real one.
    /// </summary>
    public interface IProfileSectionRegistry
    {
        /// <summary>Every section, read NOW - never cached, so a read-back sees what the registry holds.</summary>
        IReadOnlyList<ProfileRegistryEntry> ReadSections();

        /// <summary>Sets a REG_BINARY value in an EXISTING section; never creates a section.</summary>
        void SetBinary(string key, string valueName, byte[] value);
    }

    /// <summary>
    /// The live registry: every subkey of the profile its maker names - the one Outlook runs with, and not the default one,
    /// because Outlook can be started with another. Loads only the values <see cref="AccountCachedMode"/> goes by.
    /// </summary>
    public sealed class LiveProfileSectionRegistry : IProfileSectionRegistry
    {
        private readonly string _profile;

        /// <summary>The sections of the profile with this name.</summary>
        public LiveProfileSectionRegistry(string profile)
        {
            _profile = string.IsNullOrWhiteSpace(profile) ? throw new ArgumentNullException(nameof(profile)) : profile;
        }

        /// <inheritdoc />
        public IReadOnlyList<ProfileRegistryEntry> ReadSections() =>
            OutlookProfileRegistry.ReadSubKeys(OutlookProfileRegistry.ProfileKeyPath(_profile), AccountCachedMode.IsValueRead);

        /// <inheritdoc />
        public void SetBinary(string key, string valueName, byte[] value) =>
            OutlookProfileRegistry.SetValue(key, valueName, value, RegistryValueKind.Binary);
    }

    /// <summary>What Outlook keeps of one Exchange account on this PC, as the account's own section of the profile says.</summary>
    public sealed class AccountCaching
    {
        internal AccountCaching(int? months, int? days, int? flags)
        {
            Months = months;
            Days = days;
            Flags = flags;
        }

        /// <summary>The months of its offline period; null when they do not read.</summary>
        public int? Months { get; }

        /// <summary>The days of its offline period; null when there are none.</summary>
        public int? Days { get; }

        internal int? Flags { get; }

        /// <summary>The period as Outlook names it; null when it does not read or is not one of the eleven.</summary>
        public OfflinePeriod? Period =>
            Months.HasValue && OfflinePeriods.IndexOf(Months.Value, Days ?? 0) is int at && at >= 0 ? OfflinePeriods.At(at) : null;

        /// <summary>Whether Outlook keeps this account's mail on this PC at all: "Use Cached Exchange Mode". Null when it does not read.</summary>
        public bool? IsCached => Flags.HasValue ? (Flags.Value & AccountCachedMode.CachedExchangeMode) != 0 : (bool?)null;

        /// <summary>The account's box "Download shared folders". Null when it does not read.</summary>
        public bool? SharedFolders => Flags.HasValue ? (Flags.Value & AccountCachedMode.DownloadSharedFolders) != 0 : (bool?)null;
    }

    /// <summary>How one <see cref="AccountCachedMode.Write"/> ended.</summary>
    public enum AccountCachedModeOutcome
    {
        /// <summary>Written and read back. Outlook applies it at its next start.</summary>
        Written,

        /// <summary>The account already had it: nothing written.</summary>
        AlreadySet,

        /// <summary>Nothing was changed.</summary>
        NotWritten,

        /// <summary>Something was changed, and it is not what was asked for.</summary>
        PartlyWritten,
    }

    /// <summary>What one write did, and what it found before it.</summary>
    public sealed class AccountCachedModeResult
    {
        internal AccountCachedModeResult(AccountCachedModeOutcome outcome, string message = "", AccountCaching? before = null)
        {
            Outcome = outcome;
            Message = message;
            Before = before;
        }

        /// <summary>How it ended.</summary>
        public AccountCachedModeOutcome Outcome { get; }

        /// <summary>What went wrong, for the user; empty when nothing did.</summary>
        public string Message { get; }

        /// <summary>What the account had before; null when its section was not found.</summary>
        public AccountCaching? Before { get; }

        /// <summary>The account now has what was asked for.</summary>
        public bool Succeeded => Outcome == AccountCachedModeOutcome.Written || Outcome == AccountCachedModeOutcome.AlreadySet;
    }

    /// <summary>
    /// Reads and writes what Outlook keeps of an Exchange account that EXISTS: its offline period ("Download email for the past")
    /// and its box "Download shared folders". The user's own <c>SyncWindowSetting</c> and <c>DownloadSharedFolders</c> reach only
    /// accounts added later (KB 3115009); an account that exists has its own, in its Exchange provider section of the profile.
    /// The add-in sets them for a person (<see cref="ExistingAccounts"/>), the mail server's <c>keep_all_mail</c> for an agent.
    /// <para>
    /// <b>The period: MEASURED on the Exchange VM, 2026-11-17, Office LTSC 2024, the test account only
    /// (Testbed/guest/Measure-OfflineWindow.ps1).</b> The section holds it as two PT_LONG properties, REG_BINARY of four bytes
    /// little-endian: 0x6649 the months and 0x665A the days. Outlook's slider writes exactly the eleven pairs of
    /// <see cref="OfflinePeriods"/> (Q143) and changes no other value in the section. A pair written with Outlook closed was
    /// honoured at the next start and not rewritten, and so was one written while Outlook ran: it did not overwrite it on a
    /// graceful exit. Whether the running Outlook applies it before a restart was not measured, and its own dialog asks for one.
    /// </para>
    /// <para>
    /// <b>The box: bit 0x800 of PR_PROFILE_CONFIG_FLAGS (0x6601), MEASURED on that same account on 2026-12-29
    /// (T2/LiveAccountCachedModeTests).</b> Taken off and set again while Outlook ran, it stood so in the profile and in Outlook's
    /// own Account Settings after the next start. Microsoft's profile toolkit names the bit CONFIG_OST_CACHE_DELEGATE_PIM and sets it
    /// for "cached mode shared"; 0x180 is the account's own Cached Exchange Mode. The other bits are kept.
    /// </para>
    /// <para>
    /// <b>Which section.</b> The one that holds 0x6649 AND the account's address as a whole PT_UNICODE value
    /// (<see cref="ProfileAccountEntries.AddressEquals"/>, never a substring). None - a POP3 or IMAP account has no such section -
    /// or several: nothing is written, and nothing is guessed. When one of the values cannot be written, those before it are put back.
    /// </para>
    /// </summary>
    public static class AccountCachedMode
    {
        /// <summary>PT_LONG 0x6649: the period's months.</summary>
        public const string MonthsValueName = "00036649";

        /// <summary>PT_LONG 0x665A: the period's days.</summary>
        public const string DaysValueName = "0003665a";

        /// <summary>PT_LONG 0x6601, PR_PROFILE_CONFIG_FLAGS: among other things what the account caches.</summary>
        public const string FlagsValueName = "00036601";

        /// <summary>The value-name prefix of a PT_UNICODE property (type 0x001F) - where an address can be.</summary>
        private const string UnicodeValuePrefix = "001f";

        /// <summary>CONFIG_OST_CACHE_PRIVATE.</summary>
        internal const int CachedExchangeMode = 0x180;

        /// <summary>CONFIG_OST_CACHE_DELEGATE_PIM.</summary>
        internal const int DownloadSharedFolders = 0x800;

        /// <summary>The values the live reader loads.</summary>
        public static bool IsValueRead(string valueName)
        {
            return new[] { MonthsValueName, DaysValueName, FlagsValueName }.Contains(valueName, StringComparer.OrdinalIgnoreCase)
                || valueName.StartsWith(UnicodeValuePrefix, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>What Outlook keeps of the account with this address; null when none of the sections is its own, or more than one can be.</summary>
        public static AccountCaching? Read(IReadOnlyList<ProfileRegistryEntry> sections, string? address)
        {
            IReadOnlyList<ProfileRegistryEntry> own = SectionsOf(sections, address);
            return own.Count == 1 ? Read(own[0]) : null;
        }

        /// <summary>
        /// Writes the offline period, the box "Download shared folders", or both, for the Exchange account with this address; null
        /// leaves one as it is. Never throws for a registry failure: that is the result's.
        /// </summary>
        public static AccountCachedModeResult Write(IProfileSectionRegistry registry, string address, OfflinePeriod? period, bool? sharedFolders)
        {
            string account = address?.Trim() ?? string.Empty;
            IReadOnlyList<ProfileRegistryEntry> found;
            try
            {
                found = SectionsOf(registry.ReadSections(), account);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return NotWritten("The Outlook profile could not be read (" + ex.Message + "), so nothing was written.");
            }

            if (found.Count != 1)
            {
                return NotWritten(found.Count == 0
                    ? "No section of the Outlook profile holds the offline period of " + account + ": it is not an Exchange account of this profile. Nothing was written."
                    : found.Count + " sections of the Outlook profile hold the offline period of " + account + ", and which one is the account's is not guessed. Nothing was written.");
            }

            ProfileRegistryEntry section = found[0];
            AccountCaching before = Read(section);
            var wanted = new List<(string Name, int? Before, int Value)>();
            if (period != null)
            {
                wanted.Add((MonthsValueName, before.Months, period.Months));
                wanted.Add((DaysValueName, before.Days, period.Days));
            }

            if (sharedFolders != null)
            {
                if (before.Flags == null)
                {
                    return NotWritten("What Outlook caches of " + account + " could not be read, so nothing was written.", before);
                }

                wanted.Add((FlagsValueName, before.Flags, sharedFolders.Value ? before.Flags.Value | DownloadSharedFolders : before.Flags.Value & ~DownloadSharedFolders));
            }

            wanted.RemoveAll(value => value.Before == value.Value);
            if (wanted.Count == 0)
            {
                return new AccountCachedModeResult(AccountCachedModeOutcome.AlreadySet, before: before);
            }

            for (int i = 0; i < wanted.Count; i++)
            {
                try
                {
                    registry.SetBinary(section.Key, wanted[i].Name, EncodeLong(wanted[i].Value));
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    string failed = "The offline settings of " + account + " could not be written (" + ex.Message + ")";
                    return PutBack(registry, section.Key, wanted.Take(i))
                        ? NotWritten(failed + ". Nothing was changed.", before)
                        : new AccountCachedModeResult(AccountCachedModeOutcome.PartlyWritten, failed + ", and what was written before that could not be put back.", before);
                }
            }

            return ReadsBack(registry, section.Key, wanted, out string? instead)
                ? new AccountCachedModeResult(AccountCachedModeOutcome.Written, before: before)
                : new AccountCachedModeResult(AccountCachedModeOutcome.PartlyWritten, "The offline settings of " + account + " were written, but " + instead + ".", before);
        }

        /// <summary>A PT_LONG as the profile stores it: four bytes, little-endian.</summary>
        public static byte[] EncodeLong(int value)
        {
            return new[] { (byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24) };
        }

        /// <summary>A PT_LONG read back: four bytes, little-endian, or a REG_DWORD. Null for anything else.</summary>
        public static int? DecodeLong(object? raw)
        {
            if (raw is int number)
            {
                return number;
            }

            return raw is byte[] bytes && bytes.Length == 4
                ? bytes[0] | (bytes[1] << 8) | (bytes[2] << 16) | (bytes[3] << 24)
                : (int?)null;
        }

        private static IReadOnlyList<ProfileRegistryEntry> SectionsOf(IReadOnlyList<ProfileRegistryEntry> sections, string? address)
        {
            return sections.Where(section =>
                section.Value(MonthsValueName) != null
                && section.Values.Any(value => value.Key.StartsWith(UnicodeValuePrefix, StringComparison.OrdinalIgnoreCase)
                    && ProfileAccountEntries.AddressEquals(OutlookProfileRegistry.Text(value.Value), address))).ToList();
        }

        private static AccountCaching Read(ProfileRegistryEntry section)
        {
            return new AccountCaching(
                DecodeLong(section.Value(MonthsValueName)), DecodeLong(section.Value(DaysValueName)), DecodeLong(section.Value(FlagsValueName)));
        }

        private static bool PutBack(IProfileSectionRegistry registry, string key, IEnumerable<(string Name, int? Before, int Value)> written)
        {
            bool all = true;
            foreach ((string name, int? before, _) in written)
            {
                try
                {
                    // A value that was not there cannot be put back: nothing here deletes from a profile.
                    all &= before.HasValue;
                    if (before.HasValue)
                    {
                        registry.SetBinary(key, name, EncodeLong(before.Value));
                    }
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    all = false;
                }
            }

            return all;
        }

        /// <summary>From the registry itself, and not from what was handed to it.</summary>
        private static bool ReadsBack(IProfileSectionRegistry registry, string key, IEnumerable<(string Name, int? Before, int Value)> written, out string? instead)
        {
            try
            {
                ProfileRegistryEntry? after = registry.ReadSections().FirstOrDefault(s => ProfileAccountEntries.KeyEquals(s.Key, key));
                IReadOnlyList<string> wrong = written
                    .Select(value => (value.Name, value.Value, Now: DecodeLong(after?.Value(value.Name))))
                    .Where(value => value.Now != value.Value)
                    .Select(value => value.Name + " reads back as " + (value.Now?.ToString(CultureInfo.InvariantCulture) ?? "absent")
                        + " instead of " + value.Value.ToString(CultureInfo.InvariantCulture))
                    .ToList();
                instead = string.Join(" and ", wrong);
                return wrong.Count == 0;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                instead = "could not be read back (" + ex.Message + ")";
                return false;
            }
        }

        private static AccountCachedModeResult NotWritten(string message, AccountCaching? before = null) =>
            new AccountCachedModeResult(AccountCachedModeOutcome.NotWritten, message, before);
    }
}
