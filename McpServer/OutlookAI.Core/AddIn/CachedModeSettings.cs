// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Outlook's Cached Mode settings that OutlookAI keeps applied: which they are, the values it writes, and who sets each one.
    /// The tuning catalog and OutlookAI Settings take them from here. It reads and writes through <see cref="ITuningStore"/>.
    ///
    /// <para>
    /// OutlookAI writes the user's own settings only, under <c>HKCU\Software\Microsoft\Office\16.0\Outlook\Cached Mode</c>,
    /// which needs no administrator. The two policy keys that outrank them (<see cref="OfficeSettingKeys"/>) are read, to say who
    /// sets a value, and never written. A policy value is shown as "Set by your organization" and left alone.
    /// </para>
    ///
    /// <para>
    /// Except one that OutlookAI 3.0.0.319 to 3.1.0.325 wrote as Group Policy. It is known by the same number in
    /// <c>Tuning\Applied\caching.policy.&lt;name&gt;</c>, and shown as "Set by an earlier OutlookAI" until
    /// <see cref="EarlierPolicyRemoval"/> takes it away. The number is no proof of who wrote it: an organization's policy with the
    /// same number reads the same.
    /// </para>
    ///
    /// <para>What each setting reaches, which the window says beside it:</para>
    /// <list type="bullet">
    ///   <item>the offline period (<see cref="SyncWindowSetting"/> with <see cref="SyncWindowSettingDays"/>): accounts added from
    ///   now on (KB 3115009). An account that exists has its own, which <see cref="ExistingAccounts"/> sets;</item>
    ///   <item><see cref="DownloadSharedFolders"/>: new profiles, as far as known. An account that exists has its own box, which
    ///   <see cref="ExistingAccounts"/> sets too;</item>
    ///   <item><see cref="CacheOthersMail"/>: new profiles (KB 982697);</item>
    ///   <item><see cref="DisableSyncSliderForSharedMailbox"/>: every shared mailbox, those that exist included (KB 3140747, Method
    ///   2). The administrative template does not have it.</item>
    /// </list>
    /// </summary>
    public static class CachedModeSettings
    {
        /// <summary>The subkey under Outlook's key: the user's own and both policy keys have it.</summary>
        public const string SubKeyName = "Cached Mode";

        public const string SyncWindowSetting = "SyncWindowSetting";
        public const string SyncWindowSettingDays = "SyncWindowSettingDays";
        public const string DownloadSharedFolders = "DownloadSharedFolders";
        public const string CacheOthersMail = "CacheOthersMail";
        public const string DisableSyncSliderForSharedMailbox = "DisableSyncSliderForSharedMailbox";

        /// <summary>The id prefix of the catalog's five entries; the rest of each id is the value name.</summary>
        public const string EntryIdPrefix = "caching.user.";

        /// <summary>
        /// The id prefix under which OutlookAI 3.0.0.319 to 3.1.0.325 kept the policy values they wrote, in
        /// <c>Tuning\Desired</c> and <c>Tuning\Applied</c>. Nothing writes these; the Applied ones tell a policy value of theirs
        /// from an organization's.
        /// </summary>
        public const string EarlierPolicyEntryIdPrefix = "caching.policy.";

        /// <summary>The setting key of the offline period, the one setting written as two values.</summary>
        public const string OfflinePeriodKey = "OfflinePeriod";

        // ===== The states the window shows, one for each setting =====

        public const string StateSetByOrganization = "Set by your organization";
        public const string StateSetByEarlierOutlookAI = "Set by an earlier OutlookAI";
        public const string StateNotManaged = "Not managed";
        public const string StateNotOffered = "Not a value OutlookAI writes";
        public const string StateInEffect = "In effect";
        public const string StateRefused = "Windows refused the change";
        public const string StateNotApplied = "Not applied yet";

        /// <summary>
        /// How the offline period of an account that exists is changed in Outlook, by KB 2733062, with the newer name of the
        /// setting first. The window says it only where it cannot read the accounts (<see cref="ExistingAccountAdvice"/>).
        /// </summary>
        public const string ExistingAccountPeriodSteps =
            "An account you already have keeps its own offline period: the one above applies to accounts "
            + "you add later. To keep all of an existing account's mail offline, where OutlookAI can search "
            + "it: " + KeepAllMailSteps;

        /// <summary>The steps themselves, which a refused search gives too.</summary>
        public const string KeepAllMailSteps =
            "in Outlook, choose File > Account Settings > Account Settings, double-click the account on "
            + "the Email tab, drag \"Download email for the past\" (\"Mail to keep offline\" in older "
            + "versions) to All, choose Next, and restart Outlook.";

        public const string ExistingAccountPeriodSetByOrganization =
            "Your organization sets how much mail Outlook keeps offline, for every account, so Outlook's "
            + "Account Settings shows that setting greyed out.";

        private static readonly SwitchChoice[] OnOff = { new SwitchChoice(1, "On"), new SwitchChoice(0, "Off") };

        private static readonly CachedModeSetting[] Settings =
        {
            new CachedModeSetting(OfflinePeriodKey, "Offline period for new accounts",
                "How much of its mail Outlook keeps on this PC, for an account added from now on; your choice also goes "
                + "to the Exchange accounts you already have. Older mail stays on the server only, and OutlookAI searches "
                + "only mailboxes that are on this PC in full.",
                new[] { SyncWindowSetting, SyncWindowSettingDays }),
            new CachedModeSetting(DownloadSharedFolders, "Cache shared folders in new profiles",
                "Outlook keeps the folders others share with you on this PC, where they can be searched. An account you "
                + "already have has its own box for it, \"Download shared folders\", and your choice sets that too.",
                new[] { DownloadSharedFolders }),
            new CachedModeSetting(CacheOthersMail, "Cache other people's mail in new profiles",
                "Of the shared folders Outlook keeps on this PC, the mail folders too, and not only calendars, contacts "
                + "and tasks.",
                new[] { CacheOthersMail }),
            new CachedModeSetting(DisableSyncSliderForSharedMailbox, "Keep shared mailboxes fully cached",
                "Shared mailboxes and public folder favourites keep all their mail on this PC, whatever the offline period.",
                new[] { DisableSyncSliderForSharedMailbox }),
        };

        /// <summary>The names of the five values, in the catalog's order.</summary>
        public static IReadOnlyList<string> ValueNames
        {
            get
            {
                return new[] { SyncWindowSetting, SyncWindowSettingDays, DownloadSharedFolders, CacheOthersMail, DisableSyncSliderForSharedMailbox };
            }
        }

        /// <summary>The settings the window lists, one row each, in this order.</summary>
        public static IReadOnlyList<CachedModeSetting> AllSettings
        {
            get { return Array.AsReadOnly(Settings); }
        }

        /// <summary>The eleven periods, shortest first, All last.</summary>
        public static IReadOnlyList<OfflinePeriod> AllPeriods
        {
            get
            {
                var periods = new List<OfflinePeriod>(OfflinePeriods.Count);
                for (int i = 0; i < OfflinePeriods.Count; i++)
                    periods.Add(OfflinePeriods.At(i));
                return periods;
            }
        }

        /// <summary>On, then Off.</summary>
        public static IReadOnlyList<SwitchChoice> SwitchChoices
        {
            get { return Array.AsReadOnly(OnOff); }
        }

        /// <summary>The position of this pair among the eleven periods, or -1 when it is not one of them.</summary>
        public static int IndexOfPeriod(int months, int days)
        {
            return OfflinePeriods.IndexOf(months, days);
        }

        /// <summary>Whether this pair is one of the eleven periods.</summary>
        public static bool IsOfferedPeriod(int months, int days)
        {
            return OfflinePeriods.IsOffered(months, days);
        }

        /// <summary>Whether this is a value of a switch: 1 or 0.</summary>
        public static bool IsOfferedSwitch(int value)
        {
            return value == 1 || value == 0;
        }

        /// <summary>The setting with this key, spelled exactly; throws for any other key.</summary>
        public static CachedModeSetting Setting(string key)
        {
            foreach (CachedModeSetting s in Settings)
            {
                if (string.Equals(s.Key, key, StringComparison.Ordinal))
                    return s;
            }
            throw new ArgumentException("'" + key + "' is not one of the Cached Mode settings.", nameof(key));
        }

        /// <summary>The labels in a setting's list, in order: the eleven periods, or On and Off.</summary>
        public static List<string> ChoiceLabels(CachedModeSetting setting)
        {
            var labels = new List<string>();
            if (setting.IsPeriod)
            {
                for (int i = 0; i < OfflinePeriods.Count; i++)
                    labels.Add(OfflinePeriods.At(i).Label);
            }
            else
            {
                foreach (SwitchChoice c in OnOff)
                    labels.Add(c.Label);
            }
            return labels;
        }

        /// <summary>
        /// The desired values one choice stands for, by catalog entry id: the two halves of the period, or the one switch. Empty
        /// for an index the setting does not have.
        /// </summary>
        public static List<KeyValuePair<string, int>> DesiredFor(CachedModeSetting setting, int choiceIndex)
        {
            var values = new List<KeyValuePair<string, int>>();
            if (setting.IsPeriod)
            {
                if (choiceIndex < 0 || choiceIndex >= OfflinePeriods.Count)
                    return values;
                values.Add(new KeyValuePair<string, int>(EntryIdPrefix + SyncWindowSetting, OfflinePeriods.At(choiceIndex).Months));
                values.Add(new KeyValuePair<string, int>(EntryIdPrefix + SyncWindowSettingDays, OfflinePeriods.At(choiceIndex).Days));
                return values;
            }
            if (choiceIndex < 0 || choiceIndex >= OnOff.Length)
                return values;
            values.Add(new KeyValuePair<string, int>(EntryIdPrefix + setting.Key, OnOff[choiceIndex].Value));
            return values;
        }

        /// <summary>The three Cached Mode keys: the user's own, which OutlookAI writes, and the two policy keys, which it only reads.</summary>
        public static OfficeSettingKeys Keys()
        {
            return new OfficeSettingKeys(@"Outlook\" + SubKeyName);
        }

        /// <summary>
        /// The caching group of the tuning catalog: All, and the three switches On. Each value is left alone while a policy sets
        /// it - both halves of the period when a policy sets either - and while its desired number is not one offered here.
        /// </summary>
        public static List<TuningEntry> CatalogEntries()
        {
            OfficeSettingKeys keys = Keys();
            string[] period = { SyncWindowSetting, SyncWindowSettingDays };
            var entries = new List<TuningEntry>
            {
                new TuningEntry(EntryIdPrefix + SyncWindowSetting, TuningReconciler.GroupCaching, keys,
                                SyncWindowSetting, OfflinePeriods.All.Months, period, IsDesiredPeriodOffered),
                new TuningEntry(EntryIdPrefix + SyncWindowSettingDays, TuningReconciler.GroupCaching, keys,
                                SyncWindowSettingDays, OfflinePeriods.All.Days, period, IsDesiredPeriodOffered),
            };
            foreach (string name in new[] { DownloadSharedFolders, CacheOthersMail, DisableSyncSliderForSharedMailbox })
            {
                string id = EntryIdPrefix + name;
                entries.Add(new TuningEntry(id, TuningReconciler.GroupCaching, keys, name, 1,
                                            desiredIsOffered: store => IsOfferedSwitch(DesiredOf(store, id, 1))));
            }
            return entries;
        }

        /// <summary>Whether the two desired halves of the period are one of the eleven together.</summary>
        public static bool IsDesiredPeriodOffered(ITuningStore store)
        {
            return IsOfferedPeriod(DesiredOf(store, EntryIdPrefix + SyncWindowSetting, OfflinePeriods.All.Months),
                                   DesiredOf(store, EntryIdPrefix + SyncWindowSettingDays, OfflinePeriods.All.Days));
        }

        // The same rule as TuningReconciler.ReadDesired.
        private static int DesiredOf(ITuningStore store, string id, int shippedDefault)
        {
            int? stored = store.ReadDword(TuningReconciler.DesiredKeyPath, id);
            return stored.HasValue ? stored.Value : shippedDefault;
        }

        /// <summary>One value as the three keys hold it, and what an earlier OutlookAI noted that it wrote.</summary>
        public static CachedModeValueReading Read(ITuningStore store, string valueName)
        {
            OfficeSettingKeys keys = Keys();
            return new CachedModeValueReading(
                valueName,
                store.ReadDword(keys.CloudPolicy, valueName),
                store.ReadDword(keys.GroupPolicy, valueName),
                store.ReadDword(keys.User, valueName),
                store.ReadDword(TuningReconciler.AppliedKeyPath, EarlierPolicyEntryIdPrefix + valueName));
        }

        /// <summary>
        /// Every setting as the window shows it. <paramref name="managed"/>: the master switch and the caching group are on.
        /// <paramref name="refusedIds"/>: the entries Windows did not let the last reconcile write (Tuning\NeedsAdministrator).
        /// </summary>
        public static List<CachedModeSettingState> ReadStates(ITuningStore store, bool managed, ICollection<string> refusedIds)
        {
            var states = new List<CachedModeSettingState>();
            foreach (CachedModeSetting setting in Settings)
            {
                var readings = new List<CachedModeValueReading>();
                foreach (string name in setting.ValueNames)
                    readings.Add(Read(store, name));
                states.Add(StateOf(store, setting, readings, managed, refusedIds));
            }
            return states;
        }

        private static CachedModeSettingState StateOf(ITuningStore store, CachedModeSetting setting, List<CachedModeValueReading> readings,
                                                      bool managed, ICollection<string> refusedIds)
        {
            // Whoever sets one half sets the pair; of two, the stronger.
            CachedModeSource source = CachedModeSource.NotSet;
            foreach (CachedModeValueReading r in readings)
            {
                if (r.Source > source)
                    source = r.Source;
            }

            string inEffect;
            int desiredIndex;
            bool userMatchesDesired;
            bool refused = false;
            if (setting.IsPeriod)
            {
                inEffect = DescribePeriod(readings[0].Effective, readings[1].Effective);
                int months = DesiredOf(store, EntryIdPrefix + SyncWindowSetting, OfflinePeriods.All.Months);
                int days = DesiredOf(store, EntryIdPrefix + SyncWindowSettingDays, OfflinePeriods.All.Days);
                desiredIndex = IndexOfPeriod(months, days);
                userMatchesDesired = readings[0].User == months && readings[1].User == days;
                refused = refusedIds.Contains(EntryIdPrefix + SyncWindowSetting) || refusedIds.Contains(EntryIdPrefix + SyncWindowSettingDays);
            }
            else
            {
                inEffect = DescribeSwitch(readings[0].Effective);
                int desired = DesiredOf(store, EntryIdPrefix + setting.Key, 1);
                desiredIndex = -1;
                for (int i = 0; i < OnOff.Length; i++)
                {
                    if (OnOff[i].Value == desired)
                        desiredIndex = i;
                }
                userMatchesDesired = readings[0].User == desired;
                refused = refusedIds.Contains(EntryIdPrefix + setting.Key);
            }

            return new CachedModeSettingState(setting, source, inEffect, desiredIndex, managed,
                                              DescribeState(source, managed, desiredIndex >= 0, userMatchesDesired, refused));
        }

        /// <summary>
        /// The State column. Who sets it comes first, because a policy holds whether OutlookAI manages the value or not; then
        /// whether the desired value is one OutlookAI writes; then whether it is in effect.
        /// </summary>
        public static string DescribeState(CachedModeSource source, bool managed, bool desiredOffered, bool userMatchesDesired, bool refused)
        {
            if (source == CachedModeSource.CloudPolicy || source == CachedModeSource.GroupPolicy)
                return StateSetByOrganization;
            if (source == CachedModeSource.EarlierOutlookAI)
                return StateSetByEarlierOutlookAI;
            if (!managed)
                return StateNotManaged;
            if (!desiredOffered)
                return StateNotOffered;
            if (userMatchesDesired)
                return StateInEffect;
            if (refused)
                return StateRefused;
            return StateNotApplied;
        }

        /// <summary>
        /// What one choice means for the accounts that exist (<see cref="ExistingAccounts.Set"/>): the offline period, or the box
        /// "Download shared folders". Two nulls for a setting that an account does not have, and for an index that is not offered.
        /// </summary>
        public static (OfflinePeriod? Period, bool? SharedFolders) ForExistingAccounts(CachedModeSetting setting, int choiceIndex)
        {
            List<KeyValuePair<string, int>> desired = DesiredFor(setting, choiceIndex);
            return desired.Count == 0 ? (null, null)
                : setting.IsPeriod ? (OfflinePeriods.At(choiceIndex), null)
                : (null, setting.Key == DownloadSharedFolders ? desired[0].Value == 1 : (bool?)null);
        }

        /// <summary>
        /// What the window says about the accounts that exist: what each is set to, or that a policy decides it. Outlook's own
        /// way to set them when they could not be read (null). Empty when there are none, and while an earlier OutlookAI's policy
        /// decides, which the window says above it (<see cref="EarlierPolicyRemoval.WhyStillLocked"/>).
        /// </summary>
        public static string ExistingAccountAdvice(CachedModeSource periodSource, IReadOnlyList<ExistingAccount>? accounts)
        {
            switch (periodSource)
            {
                case CachedModeSource.CloudPolicy:
                case CachedModeSource.GroupPolicy:
                    return ExistingAccountPeriodSetByOrganization;
                case CachedModeSource.EarlierOutlookAI:
                    return string.Empty;
                default:
                    return accounts == null ? ExistingAccountPeriodSteps
                        : accounts.Count == 0 ? string.Empty
                        : "The Exchange accounts you already have are set to keep on this PC:\r\n" + string.Join("\r\n", accounts.Select(a => a.Describe()));
            }
        }

        /// <summary>
        /// A period in words: its name, "(not set)", or the bare numbers for a pair that is none of the eleven, which a policy can
        /// hold. Months without a days value are months alone, as Outlook reads them (KB 3115009).
        /// </summary>
        public static string DescribePeriod(int? months, int? days)
        {
            if (!months.HasValue && !days.HasValue)
                return "(not set)";
            if (months.HasValue)
            {
                int i = IndexOfPeriod(months.Value, days.HasValue ? days.Value : 0);
                if (i >= 0)
                    return OfflinePeriods.At(i).Label;
            }
            return "months " + Number(months) + ", days " + Number(days) + " (not one of Outlook's periods)";
        }

        /// <summary>A switch in words: On, Off, "(not set)", or the bare number.</summary>
        public static string DescribeSwitch(int? value)
        {
            if (!value.HasValue)
                return "(not set)";
            foreach (SwitchChoice c in OnOff)
            {
                if (c.Value == value.Value)
                    return c.Label;
            }
            return Number(value) + " (neither On nor Off)";
        }

        private static string Number(int? value)
        {
            return value.HasValue ? value.Value.ToString(CultureInfo.InvariantCulture) : "not set";
        }
    }

    public sealed class SwitchChoice
    {
        public SwitchChoice(int value, string label)
        {
            Value = value;
            Label = label;
        }

        public int Value { get; }

        public string Label { get; }

        public override string ToString()
        {
            return Label;
        }
    }

    /// <summary>One row of the window: a switch, or the offline period's pair.</summary>
    public sealed class CachedModeSetting
    {
        public CachedModeSetting(string key, string caption, string detail, string[] valueNames)
        {
            Key = key;
            Caption = caption;
            Detail = detail;
            ValueNames = Array.AsReadOnly(valueNames);
        }

        /// <summary><see cref="CachedModeSettings.OfflinePeriodKey"/>, or the switch's value name.</summary>
        public string Key { get; }

        public string Caption { get; }

        /// <summary>What it does: the row's tooltip, and what a screen reader says of its list.</summary>
        public string Detail { get; }

        /// <summary>The Outlook value or values it is written as.</summary>
        public IReadOnlyList<string> ValueNames { get; }

        public bool IsPeriod
        {
            get { return ValueNames.Count == 2; }
        }
    }

    /// <summary>
    /// Who sets a value, weakest first: the order counts, because a pair takes the stronger source of its halves.
    /// </summary>
    public enum CachedModeSource
    {
        /// <summary>Nothing sets it: Outlook's own default applies.</summary>
        NotSet = 0,

        /// <summary>The user's own setting, which OutlookAI writes.</summary>
        UserSetting = 1,

        /// <summary>A Group Policy value that, by Tuning\Applied, an earlier OutlookAI wrote.</summary>
        EarlierOutlookAI = 2,

        /// <summary>Any other Group Policy value: the organization's.</summary>
        GroupPolicy = 3,

        /// <summary>Microsoft 365 Cloud Policy: the organization's, and above Group Policy.</summary>
        CloudPolicy = 4,
    }

    /// <summary>One value in the three keys Outlook reads it from, and what an earlier OutlookAI noted of it.</summary>
    public sealed class CachedModeValueReading
    {
        public CachedModeValueReading(string valueName, int? cloudPolicy, int? groupPolicy, int? user, int? earlierOutlookAIApplied)
        {
            ValueName = valueName;
            CloudPolicy = cloudPolicy;
            GroupPolicy = groupPolicy;
            User = user;
            EarlierOutlookAIApplied = earlierOutlookAIApplied;
        }

        public string ValueName { get; }

        public int? CloudPolicy { get; }

        public int? GroupPolicy { get; }

        public int? User { get; }

        /// <summary>What an earlier OutlookAI noted that it wrote (Tuning\Applied\caching.policy.&lt;name&gt;); null when it noted nothing.</summary>
        public int? EarlierOutlookAIApplied { get; }

        public int? Effective
        {
            get { return CloudPolicy.HasValue ? CloudPolicy : (GroupPolicy.HasValue ? GroupPolicy : User); }
        }

        /// <summary>Whether the Group Policy value is the one an earlier OutlookAI noted, also while Cloud Policy outranks it.</summary>
        public bool GroupPolicyIsEarlierOutlookAI
        {
            get { return GroupPolicy.HasValue && EarlierOutlookAIApplied.HasValue && GroupPolicy.Value == EarlierOutlookAIApplied.Value; }
        }

        /// <summary>Who sets what Outlook uses.</summary>
        public CachedModeSource Source
        {
            get
            {
                if (CloudPolicy.HasValue)
                    return CachedModeSource.CloudPolicy;
                if (GroupPolicy.HasValue)
                    return GroupPolicyIsEarlierOutlookAI ? CachedModeSource.EarlierOutlookAI : CachedModeSource.GroupPolicy;
                if (User.HasValue)
                    return CachedModeSource.UserSetting;
                return CachedModeSource.NotSet;
            }
        }
    }

    /// <summary>One row of the window, read.</summary>
    public sealed class CachedModeSettingState
    {
        public CachedModeSettingState(CachedModeSetting setting, CachedModeSource source, string inEffect, int desiredIndex, bool managed, string state)
        {
            Setting = setting;
            Source = source;
            InEffect = inEffect;
            DesiredIndex = desiredIndex;
            Managed = managed;
            State = state;
        }

        public CachedModeSetting Setting { get; }

        /// <summary>Who sets what Outlook uses.</summary>
        public CachedModeSource Source { get; }

        /// <summary>What Outlook uses, in words.</summary>
        public string InEffect { get; }

        /// <summary>The position of OutlookAI's desired value in the setting's list; -1 when the list does not have it.</summary>
        public int DesiredIndex { get; }

        /// <summary>The master switch and the caching group are on.</summary>
        public bool Managed { get; }

        public string State { get; }

        /// <summary>A policy sets it, the organization's or an earlier OutlookAI's: shown, and not changed here.</summary>
        public bool SetByPolicy
        {
            get { return Source >= CachedModeSource.EarlierOutlookAI; }
        }

        /// <summary>The user may choose another value: OutlookAI manages it and no policy sets it.</summary>
        public bool Editable
        {
            get { return Managed && !SetByPolicy; }
        }
    }
}
