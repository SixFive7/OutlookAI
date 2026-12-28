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
        private readonly IReadOnlyCollection<string> _notTakenOver;

        /// <summary>
        /// Creates a reading. <paramref name="sharedKeptWhole"/> is Outlook's setting that a shared mailbox keeps all its
        /// mail whatever the offline period (<see cref="CachedModeSettings.DisableSyncSliderForSharedMailbox"/>).
        /// <paramref name="notTakenOver"/> are the accounts whose period was changed while the Outlook that runs now was
        /// running (<see cref="IOfflinePeriodChanges"/>).
        /// </summary>
        public MailboxOfflinePeriods(
            IReadOnlyList<ProfileSection> sections, int? policyMonths, int? policyDays, bool sharedKeptWhole, IReadOnlyCollection<string>? notTakenOver = null)
        {
            _sections = sections ?? throw new ArgumentNullException(nameof(sections));
            _policyMonths = policyMonths;
            _policyDays = policyDays;
            _sharedKeptWhole = sharedKeptWhole;
            _notTakenOver = notTakenOver ?? Array.Empty<string>();
        }

        /// <summary>Whether a policy sets the period for every account, so that an account's own does nothing.</summary>
        public bool SetByPolicy => _policyMonths.HasValue || _policyDays.HasValue;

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
                    FirstDword(policies.Concat(new[] { CachedModeSettings.UserKeyPath(version) }), CachedModeSettings.DisableSyncSliderForSharedMailbox) == 1,
                    new OfflinePeriodChanges().NotTakenOver());
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>
        /// For the account with this address: true when its period is All, false when it is shorter or was changed to All and
        /// Outlook has not been restarted since, null when it would not read or more than one section claims it.
        /// </summary>
        public bool? KeepsAllMail(string? accountAddress)
        {
            if (SetByPolicy)
            {
                return IsAll(_policyMonths, _policyDays);
            }

            bool? set = IsSetToAll(accountAddress);
            return set == true && IsNotTakenOver(accountAddress) ? false : set;
        }

        /// <summary>
        /// Of a mailbox that is not kept whole, by the accounts it follows: whether each of them is set to All, so that only
        /// a restart of Outlook is wanting.
        /// </summary>
        public bool WaitsForRestart(IEnumerable<string?> accountAddresses)
        {
            if (accountAddresses == null)
            {
                throw new ArgumentNullException(nameof(accountAddresses));
            }

            List<string?> addresses = accountAddresses.ToList();
            return !SetByPolicy && addresses.All(a => IsSetToAll(a) == true) && addresses.Any(IsNotTakenOver);
        }

        private bool? IsSetToAll(string? accountAddress)
        {
            if (string.IsNullOrWhiteSpace(accountAddress))
            {
                return null;
            }

            IReadOnlyList<ProfileSection> own = AccountOfflinePeriodWriter.SectionsOf(_sections, accountAddress!);
            return own.Count == 1 ? PeriodOf(own[0]) : null;
        }

        private bool IsNotTakenOver(string? accountAddress)
        {
            return _notTakenOver.Any(a => ProfileAccountEntries.AddressEquals(a, accountAddress));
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
