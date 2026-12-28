using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Win32;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Whether Outlook keeps ALL mail of an Exchange mailbox on this PC (question 260): the offline period in the
    /// account's own section of the Outlook profile, unless a policy sets one for every account. Reads only.
    /// </summary>
    public sealed class MailboxOfflinePeriods
    {
        private readonly IReadOnlyList<ProfileSection> _sections;
        private readonly int? _policyMonths;
        private readonly int? _policyDays;
        private readonly bool _sharedKeptWhole;

        /// <summary>
        /// Creates a reading. <paramref name="sharedKeptWhole"/> is Outlook's setting that a shared mailbox keeps all its
        /// mail whatever the offline period (<see cref="CachedModeSettings.DisableSyncSliderForSharedMailbox"/>).
        /// </summary>
        public MailboxOfflinePeriods(IReadOnlyList<ProfileSection> sections, int? policyMonths, int? policyDays, bool sharedKeptWhole)
        {
            _sections = sections ?? throw new ArgumentNullException(nameof(sections));
            _policyMonths = policyMonths;
            _policyDays = policyDays;
            _sharedKeptWhole = sharedKeptWhole;
        }

        /// <summary>Reads this PC's profile and policies. Null when the registry would not answer.</summary>
        public static MailboxOfflinePeriods? TryRead()
        {
            try
            {
                string version = OutlookProfileRegistry.OfficeVersion;
                string[] policies = { CachedModeSettings.CloudPolicyKeyPath(version), CachedModeSettings.GroupPolicyKeyPath(version) };
                return new MailboxOfflinePeriods(
                    new LiveProfileSectionRegistry().ReadSections(),
                    FirstDword(policies, CachedModeSettings.SyncWindowSetting),
                    FirstDword(policies, CachedModeSettings.SyncWindowSettingDays),
                    FirstDword(policies.Concat(new[] { CachedModeSettings.UserKeyPath(version) }), CachedModeSettings.DisableSyncSliderForSharedMailbox) == 1);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>
        /// For the account with this address: true when its period is All, false when it is shorter, null when it would
        /// not read or more than one section claims it.
        /// </summary>
        public bool? KeepsAllMail(string? accountAddress)
        {
            if (_policyMonths.HasValue || _policyDays.HasValue)
            {
                return IsAll(_policyMonths, _policyDays);
            }

            if (string.IsNullOrWhiteSpace(accountAddress))
            {
                return null;
            }

            IReadOnlyList<ProfileSection> own = AccountOfflinePeriodWriter.SectionsOf(_sections, accountAddress!);
            return own.Count == 1 ? PeriodOf(own[0]) : null;
        }

        /// <summary>
        /// For a shared mailbox, which follows the period of the account that opened it unless Outlook is set to keep
        /// shared mailboxes whole. Which account that is, Outlook does not say, so it is All only when every account's is.
        /// </summary>
        public bool? SharedMailboxKeepsAllMail(IEnumerable<string?> accountAddresses)
        {
            if (accountAddresses == null)
            {
                throw new ArgumentNullException(nameof(accountAddresses));
            }

            if (_sharedKeptWhole)
            {
                return true;
            }

            List<bool?> periods = accountAddresses.Select(KeepsAllMail).ToList();
            return periods.Contains(false) ? false : periods.Count > 0 && periods.All(p => p == true) ? true : (bool?)null;
        }

        private static bool? PeriodOf(ProfileSection section)
        {
            section.Values.TryGetValue(AccountOfflinePeriodWriter.MonthsValueName, out object? months);
            section.Values.TryGetValue(AccountOfflinePeriodWriter.DaysValueName, out object? days);
            return IsAll(AccountOfflinePeriodWriter.DecodeLong(months), AccountOfflinePeriodWriter.DecodeLong(days));
        }

        private static bool? IsAll(int? months, int? days)
        {
            return months == null && days == null
                ? (bool?)null
                : (months ?? 0) == OfflinePeriods.All.Months && (days ?? 0) == OfflinePeriods.All.Days;
        }

        private static int? FirstDword(IEnumerable<string> keyPaths, string valueName)
        {
            foreach (string path in keyPaths)
            {
                using RegistryKey? key = Registry.CurrentUser.OpenSubKey(path, writable: false);
                if (key?.GetValue(valueName) is int value)
                {
                    return value;
                }
            }

            return null;
        }
    }
}
