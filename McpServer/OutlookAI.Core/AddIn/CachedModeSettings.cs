using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// OUTLOOK'S CACHED MODE SETTINGS THAT OUTLOOKAI KEEPS APPLIED (D25): WHERE EACH ONE IS READ FROM,
    /// WHO SETS IT, AND THE VALUES OUTLOOKAI WRITES - the one list the add-in's tuning catalog, its
    /// settings dialog and the test suite take them from.
    ///
    /// <para>
    /// THE USER'S OWN SETTINGS, AND NOTHING ELSE - Q145 (a), decided by the maintainer: OutlookAI writes
    /// them under <c>HKCU\Software\Microsoft\Office\&lt;major&gt;\Outlook\Cached Mode</c>, which the user
    /// may write, so nothing ever needs an administrator. Until then - 3.0.0.319 to 3.1.0.325, and the
    /// unreleased Q128 builds after them - five of them were written as Outlook POLICY, under
    /// <c>HKCU\Software\Policies</c>, which Windows lets a user read and not change: Q128 added a
    /// UAC-elevated helper to write them, and Q145 took both out again. The policy key is the
    /// organization's; a value there locks Outlook's own slider; and Microsoft 365 Cloud Policy
    /// outranks it, so a value written there could be in the registry and still not in effect.
    /// </para>
    ///
    /// <para>
    /// TWO POLICY KEYS ARE READ, AND NEVER WRITTEN, to say who sets a value: Outlook takes each value from the
    /// first that holds it of Cloud Policy, Group Policy and the user's own setting (<see cref="OfficeSettingKeys"/>).
    /// A value under either policy key is shown as "Set by your organization" and left alone - except
    /// a Group Policy value an earlier OutlookAI wrote, recognised by the same number in
    /// <c>Tuning\Applied\caching.policy.&lt;name&gt;</c>, which is shown as "Set by an earlier
    /// OutlookAI" and also left alone (Q151 (a): those values stay until the maintainer asks for them
    /// to go; <see cref="EarlierPolicyRemoval"/> is the way they go, and nothing runs it yet). The
    /// number cannot prove who wrote it: an organization's policy holding the very number the earlier
    /// OutlookAI applied reads the same, and on a machine where any process of the user can write the
    /// policy key - the maintainer's own, measured 2026-10-11 - "under Policies" does not prove an
    /// administrator either.
    /// </para>
    ///
    /// <para>
    /// WHAT THE USER'S OWN SETTINGS REACH, which the dialog says beside each one:
    /// </para>
    /// <list type="bullet">
    ///   <item>the offline period (<see cref="SyncWindowSetting"/> with <see cref="SyncWindowSettingDays"/>):
    ///   accounts added from now on (KB 3115009). An account that already exists keeps its own period
    ///   in the Outlook profile, which Outlook's Account Settings and <see cref="ExistingAccounts"/> change;</item>
    ///   <item><see cref="DownloadSharedFolders"/>: new profiles (inferred - an existing account has its
    ///   own "Download shared folders" box, which <see cref="ExistingAccounts"/> sets too);</item>
    ///   <item><see cref="CacheOthersMail"/>: new profiles (KB 982697: "If the registry value exists in
    ///   the non-Policies key, it only applies to new Outlook profiles");</item>
    ///   <item><see cref="DisableSyncSliderForSharedMailbox"/>: every shared mailbox, existing ones
    ///   included (KB 3140747, Method 2). It is registry-only - not in the administrative template.</item>
    /// </list>
    ///
    /// <para>
    /// THE OFFLINE PERIOD IS ONE SETTING WITH ELEVEN VALUES - Q143, decided by the maintainer: exactly
    /// the eleven windows Microsoft documents (KB 3115009's table, KB 2733062's policy values, and the
    /// eleven items of the administrative template's "Cached Exchange Mode Sync Settings"), each one
    /// written as its (months, days) pair, and nothing else. KB 3115009: a value that is missing or
    /// invalid makes Outlook use its default of 12 months - so a stray 18 would silently be a year.
    /// No source documents a period that combines months with days, or any other number of months.
    /// </para>
    ///
    /// <para>
    /// Logic only the add-in runs, in OutlookAI.Core's add-in namespace so that the T1 suite pins the
    /// one compiled copy the add-in loads (Q163 (a)). It reads and writes through
    /// <see cref="ITuningStore"/>, never the registry; the add-in compiles as C# 15 on .NET Framework
    /// 4.8 (C# 7.3 until Q172, 2026-11-18), so nothing here may need the modern runtime to call.
    /// </para>
    /// </summary>
    public static class CachedModeSettings
    {
        /// <summary>The subkey under Outlook's key, in all three roots.</summary>
        public const string SubKeyName = "Cached Mode";

        public const string SyncWindowSetting = "SyncWindowSetting";
        public const string SyncWindowSettingDays = "SyncWindowSettingDays";
        public const string DownloadSharedFolders = "DownloadSharedFolders";
        public const string CacheOthersMail = "CacheOthersMail";
        public const string DisableSyncSliderForSharedMailbox = "DisableSyncSliderForSharedMailbox";

        /// <summary>The id prefix of the catalog's five entries; the rest of each id is the value name.</summary>
        public const string EntryIdPrefix = "caching.user.";

        /// <summary>
        /// The id prefix under which 3.0.0.319 to 3.1.0.325, and the Q128 builds after them, kept the
        /// five POLICY values they wrote: <c>Tuning\Desired\caching.policy.&lt;name&gt;</c> and
        /// <c>Tuning\Applied\caching.policy.&lt;name&gt;</c>. Nothing writes these any more; the Applied
        /// ones are how a policy value an earlier OutlookAI wrote is told from an organization's.
        /// </summary>
        public const string EarlierPolicyEntryIdPrefix = "caching.policy.";

        /// <summary>The setting key of the offline period, the one setting written as two values.</summary>
        public const string OfflinePeriodKey = "OfflinePeriod";

        // ===== The states the dialog shows, one per setting =====

        public const string StateSetByOrganization = "Set by your organization";
        public const string StateSetByEarlierOutlookAI = "Set by an earlier OutlookAI";
        public const string StateNotManaged = "Not managed";
        public const string StateNotOffered = "Not a value OutlookAI writes";
        public const string StateInEffect = "In effect";
        public const string StateRefused = "Windows refused the change";
        public const string StateNotApplied = "Not applied yet";

        /// <summary>
        /// How an EXISTING account's offline period is changed, in Outlook's own words - KB 2733062's
        /// steps, with the setting's newer name first: "later versions of Outlook renamed the Mail to
        /// keep offline setting to Download email for the past". The window says it only where it cannot read the accounts
        /// (<see cref="ExistingAccountAdvice"/>); it sets them itself where it can.
        /// </summary>
        public const string ExistingAccountPeriodSteps =
            "An account you already have keeps its own offline period: the one above applies to accounts "
            + "you add later. To keep all of an existing account's mail offline, where OutlookAI can search "
            + "it: " + KeepAllMailSteps;

        /// <summary>The steps themselves, for a refused search as well.</summary>
        public const string KeepAllMailSteps =
            "in Outlook, choose File > Account Settings > Account Settings, double-click the account on "
            + "the Email tab, drag \"Download email for the past\" (\"Mail to keep offline\" in older "
            + "versions) to All, choose Next, and restart Outlook.";

        public const string ExistingAccountPeriodSetByOrganization =
            "Your organization sets how much mail Outlook keeps offline, for every account, so Outlook's "
            + "Account Settings shows that setting greyed out.";

        public const string ExistingAccountPeriodSetByEarlierOutlookAI =
            "An earlier OutlookAI set how much mail Outlook keeps offline as a policy, for every account, "
            + "so Outlook's Account Settings shows that setting greyed out. OutlookAI leaves it in place.";

        // ===== The eleven offline periods (Q143) live in OfflinePeriods.cs beside this file. =====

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

        /// <summary>The five value names, in catalog order.</summary>
        public static IReadOnlyList<string> ValueNames
        {
            get
            {
                return new[] { SyncWindowSetting, SyncWindowSettingDays, DownloadSharedFolders, CacheOthersMail, DisableSyncSliderForSharedMailbox };
            }
        }

        /// <summary>The settings the dialog lists, one row each, in this order.</summary>
        public static IReadOnlyList<CachedModeSetting> AllSettings
        {
            get { return Array.AsReadOnly(Settings); }
        }

        /// <summary>The eleven periods, shortest first, All last (<see cref="OfflinePeriods"/>).</summary>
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

        /// <summary>On, then Off: the values a switch offers.</summary>
        public static IReadOnlyList<SwitchChoice> SwitchChoices
        {
            get { return Array.AsReadOnly(OnOff); }
        }

        /// <summary>The position of (months, days) among the eleven periods, or -1 for a pair Outlook does not document.</summary>
        public static int IndexOfPeriod(int months, int days)
        {
            return OfflinePeriods.IndexOf(months, days);
        }

        /// <summary>True for exactly the eleven (months, days) pairs Microsoft documents (Q143).</summary>
        public static bool IsOfferedPeriod(int months, int days)
        {
            return OfflinePeriods.IsOffered(months, days);
        }

        /// <summary>True for 1 and 0, the two values a switch offers.</summary>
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

        /// <summary>The labels a setting's list shows, in order: the eleven periods, or On and Off.</summary>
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
        /// The desired values one choice stands for, by catalog entry id: the period's two halves, or
        /// the one switch. Empty for an index the setting does not offer - the one way a caller can
        /// ask for anything else, and refused.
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

        // ===== Where they live =====

        /// <summary>The three Cached Mode keys: the user's own, which OutlookAI writes, and the two policy keys, which it reads.</summary>
        public static OfficeSettingKeys Keys(string officeVersion)
        {
            return new OfficeSettingKeys(officeVersion, @"Outlook\" + SubKeyName);
        }

        // ===== The tuning catalog's five entries =====

        /// <summary>
        /// The caching group of the add-in's tuning catalog: the five values, each written under the
        /// user's own key and left alone while either policy key sets it - the period as a whole, when
        /// a policy sets either half - and written only while its desired number is one offered.
        /// Shipped defaults: All, and the three switches On.
        /// </summary>
        public static List<TuningEntry> CatalogEntries(string officeVersion)
        {
            OfficeSettingKeys keys = Keys(officeVersion);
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

        /// <summary>True when the two desired halves of the period, read together, are one of the eleven.</summary>
        public static bool IsDesiredPeriodOffered(ITuningStore store)
        {
            return IsOfferedPeriod(DesiredOf(store, EntryIdPrefix + SyncWindowSetting, OfflinePeriods.All.Months),
                                   DesiredOf(store, EntryIdPrefix + SyncWindowSettingDays, OfflinePeriods.All.Days));
        }

        // As TuningReconciler.ReadDesired reads it: the stored desired number, else the shipped default.
        private static int DesiredOf(ITuningStore store, string id, int shippedDefault)
        {
            int? stored = store.ReadDword(TuningReconciler.DesiredKeyPath, id);
            return stored.HasValue ? stored.Value : shippedDefault;
        }

        // ===== Who sets each value =====

        /// <summary>One value as the three keys hold it, and what an earlier OutlookAI recorded applying.</summary>
        public static CachedModeValueReading Read(ITuningStore store, string officeVersion, string valueName)
        {
            OfficeSettingKeys keys = Keys(officeVersion);
            return new CachedModeValueReading(
                valueName,
                store.ReadDword(keys.CloudPolicy, valueName),
                store.ReadDword(keys.GroupPolicy, valueName),
                store.ReadDword(keys.User, valueName),
                store.ReadDword(TuningReconciler.AppliedKeyPath, EarlierPolicyEntryIdPrefix + valueName));
        }

        /// <summary>
        /// Every setting as the dialog shows it. <paramref name="managed"/> is whether the caching
        /// group (and the master switch) is on; <paramref name="refusedIds"/> the entry ids Windows
        /// refused the last reconcile (Tuning\NeedsAdministrator).
        /// </summary>
        public static List<CachedModeSettingState> ReadStates(ITuningStore store, string officeVersion, bool managed, ICollection<string> refusedIds)
        {
            var states = new List<CachedModeSettingState>();
            foreach (CachedModeSetting setting in Settings)
            {
                var readings = new List<CachedModeValueReading>();
                foreach (string name in setting.ValueNames)
                    readings.Add(Read(store, officeVersion, name));
                states.Add(StateOf(store, setting, readings, managed, refusedIds));
            }
            return states;
        }

        private static CachedModeSettingState StateOf(ITuningStore store, CachedModeSetting setting, List<CachedModeValueReading> readings,
                                                      bool managed, ICollection<string> refusedIds)
        {
            // A pair is set by whoever sets either half, the stronger of the two winning.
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
        /// The State column, decided in this order: who sets it outranks whether OutlookAI manages it,
        /// because a policy holds whether OutlookAI manages the value or not; then whether OutlookAI's
        /// desired value is one it writes; then whether it is in effect.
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
        /// "Download shared folders". Two nulls for a setting an account has none of its own for, and for an index that is not offered.
        /// </summary>
        public static (OfflinePeriod? Period, bool? SharedFolders) ForExistingAccounts(CachedModeSetting setting, int choiceIndex)
        {
            List<KeyValuePair<string, int>> desired = DesiredFor(setting, choiceIndex);
            return desired.Count == 0 ? (null, null)
                : setting.IsPeriod ? (OfflinePeriods.At(choiceIndex), null)
                : (null, setting.Key == DownloadSharedFolders ? desired[0].Value == 1 : (bool?)null);
        }

        /// <summary>
        /// What the window says under the settings about the accounts that exist: what each is set to, or that a policy decides it.
        /// Outlook's own way to set them when they could not be read (null), and nothing when there is none.
        /// </summary>
        public static string ExistingAccountAdvice(CachedModeSource periodSource, IReadOnlyList<ExistingAccount>? accounts)
        {
            switch (periodSource)
            {
                case CachedModeSource.CloudPolicy:
                case CachedModeSource.GroupPolicy:
                    return ExistingAccountPeriodSetByOrganization;
                case CachedModeSource.EarlierOutlookAI:
                    return ExistingAccountPeriodSetByEarlierOutlookAI;
                default:
                    return accounts == null ? ExistingAccountPeriodSteps
                        : accounts.Count == 0 ? string.Empty
                        : "The Exchange accounts you already have are set to keep on this PC:\r\n" + string.Join("\r\n", accounts.Select(a => a.Describe()));
            }
        }

        /// <summary>
        /// A period in words: the name of one of the eleven, "(not set)" when neither half is, and
        /// the bare numbers, flagged, for anything else - a policy may hold anything. A months value
        /// with no days value beside it reads as months alone, as Outlook reads it (KB 3115009: a
        /// missing days value is 0) and as Outlook 2013's template writes it.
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

        /// <summary>A switch in words: On, Off, "(not set)", or the bare number, flagged.</summary>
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

    /// <summary>One value a switch offers: 1 or 0, and its name.</summary>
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

    /// <summary>One row of the dialog: a switch, or the offline period's pair.</summary>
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
    /// Who sets a value, weakest first: a pair's source is the stronger of its halves', and the
    /// numbers order them. Outlook reads the strongest one present.
    /// </summary>
    public enum CachedModeSource
    {
        /// <summary>Nothing sets it: Outlook's own default applies.</summary>
        NotSet = 0,

        /// <summary>The user's own setting - the one OutlookAI writes.</summary>
        UserSetting = 1,

        /// <summary>A Group Policy value that Tuning\Applied says an earlier OutlookAI wrote (Q151 (a)).</summary>
        EarlierOutlookAI = 2,

        /// <summary>A Group Policy value OutlookAI did not write: the organization's.</summary>
        GroupPolicy = 3,

        /// <summary>Microsoft 365 Cloud Policy: the organization's, and above Group Policy.</summary>
        CloudPolicy = 4,
    }

    /// <summary>One value in the three keys Outlook reads it from, and the earlier OutlookAI's record of it.</summary>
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

        /// <summary>Tuning\Applied\caching.policy.&lt;name&gt;: what an earlier OutlookAI applied, if it recorded one.</summary>
        public int? EarlierOutlookAIApplied { get; }

        /// <summary>What Outlook uses: Cloud Policy, else Group Policy, else the user's own setting.</summary>
        public int? Effective
        {
            get { return CloudPolicy.HasValue ? CloudPolicy : (GroupPolicy.HasValue ? GroupPolicy : User); }
        }

        /// <summary>The Group Policy value is the one an earlier OutlookAI recorded applying - whether or not Cloud Policy outranks it.</summary>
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

    /// <summary>One row of the dialog, read.</summary>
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

        /// <summary>OutlookAI's desired value, as a position in the setting's list; -1 when it is not one the list offers.</summary>
        public int DesiredIndex { get; }

        /// <summary>The caching group and the master switch are on.</summary>
        public bool Managed { get; }

        public string State { get; }

        /// <summary>A policy - the organization's, or an earlier OutlookAI's - sets it: shown, never changed here.</summary>
        public bool SetByPolicy
        {
            get { return Source >= CachedModeSource.EarlierOutlookAI; }
        }

        /// <summary>The user may pick another value: OutlookAI manages it and no policy sets it.</summary>
        public bool Editable
        {
            get { return Managed && !SetByPolicy; }
        }
    }
}
