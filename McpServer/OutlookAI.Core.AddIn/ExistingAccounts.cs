// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One Exchange account of an Outlook profile, and what Outlook keeps of it on this PC.</summary>
    public sealed class ExistingAccount
    {
        internal ExistingAccount(string name, AccountCaching? caching)
        {
            Name = name;
            Caching = caching;
        }

        /// <summary>Its address.</summary>
        public string Name { get; }

        /// <summary>What its own settings say; null when they do not read.</summary>
        public AccountCaching? Caching { get; }

        /// <summary>Outlook keeps no mail of this account on the PC, so there is nothing to set.</summary>
        internal bool IsOnline => Caching?.IsCached == false;

        /// <summary>What it is set to keep on this PC, in one line of the window. Outlook follows it from its next start on.</summary>
        internal string Describe()
        {
            return Name + ": " + (IsOnline ? "nothing, because Cached Exchange Mode is off for it in Outlook."
                : Caching?.Period == null || Caching.SharedFolders == null ? "not known, because its settings could not be read."
                : (Caching.Period == OfflinePeriods.All ? "all mail" : Caching.Period.Label + " of mail")
                    + (Caching.SharedFolders.Value ? ", and shared folders." : ", no shared folders."));
        }

        /// <summary>Whether setting it to these would change it. Null leaves one as it is.</summary>
        internal bool DiffersFrom(OfflinePeriod? period, bool? sharedFolders)
        {
            return !IsOnline && ((period != null && Caching?.Period != period) || (sharedFolders != null && Caching?.SharedFolders != sharedFolders));
        }
    }

    /// <summary>What <see cref="ExistingAccounts.Set"/> did.</summary>
    public sealed class ExistingAccountsChange
    {
        internal ExistingAccountsChange(bool changed, IReadOnlyList<string> notDone)
        {
            Changed = changed;
            NotDone = notDone;
        }

        /// <summary>Something was written, which Outlook follows from its next start on.</summary>
        public bool Changed { get; }

        /// <summary>What did not go as asked, a sentence for each account; empty when every account has what was asked for.</summary>
        public IReadOnlyList<string> NotDone { get; }
    }

    /// <summary>
    /// The Exchange accounts that exist in one Outlook profile, and their own offline period and "Download shared folders" box.
    /// What OutlookAI Settings writes as the user's own setting reaches only accounts added later; this reaches the ones that
    /// are there. Outlook follows a change from its next start on, and OutlookAI never restarts Outlook.
    /// </summary>
    public sealed class ExistingAccounts
    {
        private readonly string? _profile;
        private readonly IWindowsRegistry _registry;
        private readonly OfflinePeriodHistory _history;

        /// <summary>
        /// The accounts of <paramref name="profile"/>: the profile Outlook runs with, because a PC can have several. Null when
        /// Outlook did not say which that is; nothing is read or written then.
        /// </summary>
        public ExistingAccounts(string? profile, IWindowsRegistry registry, OfflinePeriodHistory history)
        {
            _profile = string.IsNullOrWhiteSpace(profile) ? null : profile;
            _registry = registry ?? throw new ArgumentNullException(nameof(registry));
            _history = history ?? throw new ArgumentNullException(nameof(history));
        }

        /// <summary>The accounts of this user's profile with this name, for code inside the Outlook that runs.</summary>
        public static ExistingAccounts Of(string? profile) => new ExistingAccounts(
            profile, WindowsRegistry.Live, new OfflinePeriodHistory(WindowsRegistry.Live, () => new[] { ProcessStamp.Current() }, DateTime.UtcNow));

        /// <summary>The accounts of every profile of this user: a policy holds them all, so taking one away concerns them all.</summary>
        public static IReadOnlyList<ExistingAccounts> OfEveryProfile() => ProfileAccountEntries.ReadProfiles(WindowsRegistry.Live).Names.Select(Of).ToList();

        /// <summary>The accounts, read now; null when the profile is not known or does not read.</summary>
        public IReadOnlyList<ExistingAccount>? Read()
        {
            if (_profile == null)
            {
                return null;
            }

            try
            {
                IReadOnlyList<ProfileRegistryEntry> sections = AccountCachedMode.ReadSections(_registry, _profile);
                return ProfileAccountEntries.ReadAll(_registry)
                    .Where(entry => entry.AccountKind == MailAccountKind.Exchange && ProfileAccountEntries.ProfileEquals(entry.ProfileName, _profile))
                    .Select(entry => new ExistingAccount(entry.Address ?? entry.AccountName ?? "An Exchange account without an address", AccountCachedMode.Read(sections, entry.Address)))
                    .ToList();
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                System.Diagnostics.Debug.WriteLine("ExistingAccounts.Read: " + ex.Message);
                return null;
            }
        }

        /// <summary>Whether <see cref="Set"/> would change any of them.</summary>
        public static bool Differ(IEnumerable<ExistingAccount> accounts, OfflinePeriod? period, bool? sharedFolders) =>
            accounts.Any(account => account.DiffersFrom(period, sharedFolders));

        /// <summary>
        /// What the person has to agree to before <see cref="Set"/>, because it takes mail off the PC; null when it takes none
        /// off. A period that is not one of Outlook's eleven counts as longer, and so do settings that do not read.
        /// </summary>
        public static string? QuestionBefore(IEnumerable<ExistingAccount> accounts, OfflinePeriod? period, bool? sharedFolders)
        {
            var goes = new List<string>();
            foreach (ExistingAccount account in accounts.Where(a => !a.IsOnline))
            {
                OfflinePeriod? now = account.Caching?.Period;
                if (period != null && period != OfflinePeriods.All && (now == null || Position(now) > Position(period)))
                {
                    goes.Add(account.Name + ": mail older than " + period.Label + ".");
                }

                if (sharedFolders == false && account.Caching?.SharedFolders != false)
                {
                    goes.Add(account.Name + ": the shared folders it opens.");
                }
            }

            return goes.Count == 0 ? null
                : "Outlook will no longer keep this on your PC:\r\n\r\n" + string.Join("\r\n", goes)
                    + "\r\n\r\nIt stays on the mail server. OutlookAI searches only mailboxes that are on this PC in full, so it will not search these until you set "
                    + "them back. It happens when you restart Outlook; OutlookAI does not restart it for you.\r\n\r\nDo you want this?";
        }

        /// <summary>
        /// The same for what a person chose. <paramref name="asked"/> is what <see cref="Read"/> gave for the question before it;
        /// null means that nothing could be asked, and nothing is set then.
        /// </summary>
        public ExistingAccountsChange Set(IReadOnlyList<ExistingAccount>? asked, OfflinePeriod? period, bool? sharedFolders) =>
            asked == null ? NotRead : Set(period, sharedFolders);

        private static readonly ExistingAccountsChange NotRead = new ExistingAccountsChange(
            false, new[] { "Your Outlook accounts could not be read, so the ones you already have were not changed." });

        /// <summary>
        /// Sets the offline period, the box "Download shared folders", or both, of every account that Outlook keeps on this PC; null
        /// leaves one as it is. Never throws. Ask <see cref="QuestionBefore"/> first: this can take mail off the PC.
        /// <para>
        /// More mail on the PC is noted before it is written (<see cref="OfflinePeriodHistory"/>), because a search would otherwise
        /// call the mailbox complete before Outlook has fetched the rest. Not when that mail <paramref name="isHereAlready"/>.
        /// </para>
        /// </summary>
        public ExistingAccountsChange Set(OfflinePeriod? period, bool? sharedFolders, bool isHereAlready = false)
        {
            IReadOnlyList<ExistingAccount>? accounts = Read();
            if (accounts == null)
            {
                return NotRead;
            }

            bool changed = false;
            var notDone = new List<string>();
            foreach (ExistingAccount account in accounts.Where(a => a.DiffersFrom(period, sharedFolders)))
            {
                try
                {
                    if (period == OfflinePeriods.All && account.Caching?.Period != period && !isHereAlready)
                    {
                        _history.Note(account.Name);
                    }

                    if (sharedFolders == true && account.Caching?.SharedFolders != true && !isHereAlready)
                    {
                        _history.Note(OfflinePeriodHistory.SharedMailboxes);
                    }
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    notDone.Add(account.Name + " was not changed: OutlookAI could not note that Outlook has to be restarted after it (" + ex.Message.TrimEnd('.', ' ') + ").");
                    continue;
                }

                AccountCachedModeResult written = AccountCachedMode.Write(_registry, _profile!, account.Name, period, sharedFolders);
                changed |= written.Outcome == AccountCachedModeOutcome.Written || written.Outcome == AccountCachedModeOutcome.PartlyWritten;
                if (!written.Succeeded)
                {
                    notDone.Add(written.Message);
                }
            }

            return new ExistingAccountsChange(changed, notDone);
        }

        private static int Position(OfflinePeriod period) => OfflinePeriods.IndexOf(period.Months, period.Days);
    }
}
