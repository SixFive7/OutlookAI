// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One Outlook value that is kept applied: where it is, which group it is in, and its default.</summary>
    public sealed class TuningEntry
    {
        /// <summary>
        /// A value under the user's own key of <paramref name="keys"/>. <paramref name="setTogether"/> names the values Outlook
        /// reads as one setting with it, itself included. <paramref name="desiredIsOffered"/> says whether its desired number, with
        /// whatever else belongs to it in the store, is one OutlookAI writes.
        /// </summary>
        public TuningEntry(string id, string groupId, OfficeSettingKeys keys, string valueName, int defaultDesired,
                           IReadOnlyList<string>? setTogether = null, Func<ITuningStore, bool>? desiredIsOffered = null)
        {
            Id = id;
            GroupId = groupId;
            Keys = keys ?? throw new ArgumentNullException(nameof(keys));
            ValueName = valueName;
            DefaultDesired = defaultDesired;
            SetTogether = setTogether ?? new[] { valueName };
            DesiredIsOffered = desiredIsOffered ?? (store => true);
        }

        public string Id { get; }

        public string GroupId { get; }

        /// <summary>The user's own key, and the two policy keys that outrank it.</summary>
        public OfficeSettingKeys Keys { get; }

        /// <summary>The key the value is written in: the user's own, relative to HKEY_CURRENT_USER.</summary>
        public string KeyPath => Keys.User;

        public string ValueName { get; }

        public int DefaultDesired { get; }

        /// <summary>
        /// The value names a policy can set this value by. The offline period has two: a policy that sets one half takes the whole
        /// period out of the user's hands.
        /// </summary>
        public IReadOnlyList<string> SetTogether { get; }

        /// <summary>
        /// Whether the desired number is one OutlookAI writes, asked before every write. One that somebody typed into the registry
        /// and that is not, is skipped and listed in <see cref="TuningReconcileResult.NotOffered"/>.
        /// </summary>
        public Func<ITuningStore, bool> DesiredIsOffered { get; }
    }

    /// <summary>One value as the settings window shows it: what is desired and what is there, and why they differ.</summary>
    public sealed class TuningValueState
    {
        public TuningValueState(TuningEntry entry, int desired, int? live, bool groupEnabled, bool setByPolicy, bool needsAdministrator)
        {
            Entry = entry;
            Desired = desired;
            Live = live;
            GroupEnabled = groupEnabled;
            SetByPolicy = setByPolicy;
            NeedsAdministrator = needsAdministrator;
        }

        public TuningEntry Entry { get; }

        public int Desired { get; }

        public int? Live { get; }

        public bool InSync
        {
            get { return Live.HasValue && Live.Value == Desired; }
        }

        /// <summary>A policy sets this value now, so it is left alone.</summary>
        public bool SetByPolicy { get; }

        /// <summary>Windows refused the last write for lack of rights, and the value is still not in effect.</summary>
        public bool NeedsAdministrator { get; }

        public bool GroupEnabled { get; }
    }

    /// <summary>What the settings window shows of the tuning.</summary>
    public sealed class TuningSnapshot
    {
        public bool MasterEnabled { get; internal set; }

        public bool SearchEnabled { get; internal set; }

        public bool CachingEnabled { get; internal set; }

        public bool OstEnabled { get; internal set; }

        public bool RestartNeeded { get; internal set; }

        public List<TuningValueState> Values { get; } = new List<TuningValueState>();

        /// <summary>The entries the last reconcile left alone because a policy sets them.</summary>
        public List<string> PolicyConflicts { get; } = new List<string>();

        /// <summary>The entries whose write Windows refused the last reconcile, for lack of rights.</summary>
        public List<string> NeedsAdministrator { get; } = new List<string>();
    }

    /// <summary>What one reconcile did.</summary>
    public sealed class TuningReconcileResult
    {
        public bool WroteAny { get; internal set; }

        public bool RestartNeeded { get; internal set; }

        /// <summary>The values a policy sets, an organization's or one an earlier OutlookAI wrote: left alone.</summary>
        public List<string> PolicyConflicts { get; } = new List<string>();

        /// <summary>The values Windows refused to write for lack of rights: skipped.</summary>
        public List<string> NeedsAdministrator { get; } = new List<string>();

        /// <summary>The values whose desired number is not one OutlookAI writes, typed into the registry by hand: skipped.</summary>
        public List<string> NotOffered { get; } = new List<string>();

        /// <summary>The values whose write failed for another reason: skipped.</summary>
        public List<string> Failed { get; } = new List<string>();

        /// <summary>The moment written as LastReconcileUtc; empty only if that write failed too.</summary>
        public string LastReconcileUtc { get; internal set; } = string.Empty;

        /// <summary>The first thing that went wrong, for the debugger; empty when nothing did.</summary>
        public string Problem { get; internal set; } = string.Empty;
    }

    /// <summary>
    /// The registry the reconcile works on: HKEY_CURRENT_USER in the add-in (<c>OutlookTuningService</c>), a dictionary in the
    /// tests. Key paths are relative to it.
    /// </summary>
    public interface ITuningStore
    {
        /// <summary>The value when it is a REG_DWORD; null when it is absent, something else, or unreadable. Never throws.</summary>
        int? ReadDword(string keyPath, string valueName);

        /// <summary>The value when it is a string; empty when absent or unreadable. Never throws.</summary>
        string ReadString(string keyPath, string valueName);

        /// <summary>
        /// Writes a REG_DWORD, and makes the key. Throws when Windows refuses: <see cref="UnauthorizedAccessException"/> or
        /// <see cref="SecurityException"/> for lack of rights.
        /// </summary>
        void WriteDword(string keyPath, string valueName, int value);

        /// <summary>Writes a REG_SZ, creating the key. Throws like <see cref="WriteDword"/>.</summary>
        void WriteString(string keyPath, string valueName, string value);

        /// <summary>
        /// Deletes a value; nothing when the key or the value is absent. Throws as <see cref="WriteDword"/> does. For the removal
        /// of an earlier OutlookAI's policy values (<see cref="EarlierPolicyRemoval"/>).
        /// </summary>
        void DeleteValue(string keyPath, string valueName);
    }

    /// <summary>
    /// Keeps Outlook's settings as OutlookAI Settings wants them: compares every value of the catalog with the registry and writes
    /// what differs, under the user's own keys only.
    ///
    /// <para>
    /// One value never stops the rest. A value Windows refuses for lack of rights is skipped and listed in
    /// <c>NeedsAdministrator</c>, which the settings window and <c>outlook_health</c> report; one that fails for another reason is
    /// skipped too. What the reconcile did is written in a <c>finally</c>, LastReconcileUtc last, so it always says when it ran.
    /// </para>
    ///
    /// <para>
    /// A value that a policy sets is left alone and listed in PolicyConflicts: the policy outranks the user's setting, and Outlook
    /// keeps the user's setting for when the policy goes.
    /// </para>
    ///
    /// <para>
    /// Outlook reads these values when it starts, so a write sets RestartNeeded, and the first reconcile at a start that writes
    /// nothing clears it. The names of OutlookAI's own values come from <see cref="AddInServerContract"/>, by which the mail
    /// server's <c>HealthReporting</c> reads them.
    /// </para>
    /// </summary>
    public static class TuningReconciler
    {
        public const string GroupSearch = "search";
        public const string GroupCaching = "caching";
        public const string GroupOst = "ost";

        public const string TuningKeyPath = AddInServerContract.TuningKeyPath;
        public const string DesiredKeyPath = TuningKeyPath + @"\Desired";
        public const string AppliedKeyPath = TuningKeyPath + @"\Applied";

        /// <summary>Writes what differs, skips what cannot be written, and then always writes what it did.</summary>
        public static TuningReconcileResult Reconcile(ITuningStore store, IReadOnlyList<TuningEntry> catalog, bool isStartup, DateTime utcNow)
        {
            var result = new TuningReconcileResult();
            try
            {
                EnsureInitialized(store, catalog);

                bool masterOn = IsToggleOn(store, AddInServerContract.TuningEnabledValueName);
                foreach (TuningEntry entry in catalog)
                {
                    if (!masterOn || !IsToggleOn(store, ToggleName(entry.GroupId)))
                        continue;
                    ReconcileEntry(store, entry, result);
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                // Only the first values of the add-in's own key can fail here: each setting's write is guarded below.
                Note(result, ex);
            }
            finally
            {
                WriteBookkeeping(store, result, isStartup, utcNow);
            }
            return result;
        }

        private static void ReconcileEntry(ITuningStore store, TuningEntry entry, TuningReconcileResult result)
        {
            if (IsSetByPolicy(store, entry))
            {
                result.PolicyConflicts.Add(entry.Id);
                return;
            }

            if (!entry.DesiredIsOffered(store))
            {
                result.NotOffered.Add(entry.Id);
                return;
            }

            int desired = ReadDesired(store, entry);
            int? live = store.ReadDword(entry.KeyPath, entry.ValueName);

            if (live.HasValue && live.Value == desired)
            {
                TryRecordApplied(store, entry, desired, result);
                return;
            }

            try
            {
                store.WriteDword(entry.KeyPath, entry.ValueName, desired);
            }
            catch (Exception ex) when (IsAccessDenied(ex))
            {
                result.NeedsAdministrator.Add(entry.Id);
                return;
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                result.Failed.Add(entry.Id);
                Note(result, ex);
                return;
            }

            result.WroteAny = true;
            TryRecordApplied(store, entry, desired, result);
        }

        // Each write on its own: one that fails does not stop the next.
        private static void WriteBookkeeping(ITuningStore store, TuningReconcileResult result, bool isStartup, DateTime utcNow)
        {
            bool restart = store.ReadDword(TuningKeyPath, AddInServerContract.TuningRestartNeededValueName) == 1;
            if (result.WroteAny)
                restart = true;
            else if (isStartup)
                restart = false; // Outlook has started after every write it had been given.
            result.RestartNeeded = restart;

            TryWrite(result, () => store.WriteDword(TuningKeyPath, AddInServerContract.TuningRestartNeededValueName, restart ? 1 : 0));
            TryWrite(result, () => store.WriteString(TuningKeyPath, AddInServerContract.TuningPolicyConflictsValueName, JoinIdList(result.PolicyConflicts)));
            TryWrite(result, () => store.WriteString(TuningKeyPath, AddInServerContract.TuningNeedsAdministratorValueName, JoinIdList(result.NeedsAdministrator)));

            // Last, because this value says that a reconcile ran to the end.
            string stamp = DateTime.SpecifyKind(utcNow, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture);
            if (TryWrite(result, () => store.WriteString(TuningKeyPath, AddInServerContract.TuningLastReconcileUtcValueName, stamp)))
                result.LastReconcileUtc = stamp;
        }

        /// <summary>Writes the switches once, and every desired value that is missing. Writes only OutlookAI's own key.</summary>
        public static void EnsureInitialized(ITuningStore store, IReadOnlyList<TuningEntry> catalog)
        {
            bool initialized = store.ReadDword(TuningKeyPath, AddInServerContract.TuningInitializedValueName) == 1;
            if (!initialized)
            {
                store.WriteDword(TuningKeyPath, AddInServerContract.TuningEnabledValueName, 1);
                store.WriteDword(TuningKeyPath, AddInServerContract.TuningSearchEnabledValueName, 1);
                store.WriteDword(TuningKeyPath, AddInServerContract.TuningCachingEnabledValueName, 1);
                store.WriteDword(TuningKeyPath, AddInServerContract.TuningOstEnabledValueName, 1);
                store.WriteDword(TuningKeyPath, AddInServerContract.TuningRestartNeededValueName, 0);
                store.WriteDword(TuningKeyPath, AddInServerContract.TuningInitializedValueName, 1);
            }

            foreach (TuningEntry entry in catalog)
            {
                if (!store.ReadDword(DesiredKeyPath, entry.Id).HasValue)
                    store.WriteDword(DesiredKeyPath, entry.Id, entry.DefaultDesired);
            }
        }

        /// <summary>What is desired and what is there for every value, with the switches and the last reconcile's lists.</summary>
        public static TuningSnapshot ReadSnapshot(ITuningStore store, IReadOnlyList<TuningEntry> catalog)
        {
            EnsureInitialized(store, catalog);
            List<string> conflicts = ParseIdList(store.ReadString(TuningKeyPath, AddInServerContract.TuningPolicyConflictsValueName));
            List<string> needsAdministrator = ParseIdList(store.ReadString(TuningKeyPath, AddInServerContract.TuningNeedsAdministratorValueName));

            var snapshot = new TuningSnapshot
            {
                MasterEnabled = IsToggleOn(store, AddInServerContract.TuningEnabledValueName),
                SearchEnabled = IsToggleOn(store, AddInServerContract.TuningSearchEnabledValueName),
                CachingEnabled = IsToggleOn(store, AddInServerContract.TuningCachingEnabledValueName),
                OstEnabled = IsToggleOn(store, AddInServerContract.TuningOstEnabledValueName),
                RestartNeeded = store.ReadDword(TuningKeyPath, AddInServerContract.TuningRestartNeededValueName) == 1,
            };
            snapshot.PolicyConflicts.AddRange(conflicts);
            snapshot.NeedsAdministrator.AddRange(needsAdministrator);

            foreach (TuningEntry entry in catalog)
            {
                int desired = ReadDesired(store, entry);
                int? live = store.ReadDword(entry.KeyPath, entry.ValueName);
                bool inSync = live.HasValue && live.Value == desired;
                snapshot.Values.Add(new TuningValueState(
                    entry,
                    desired,
                    live,
                    snapshot.MasterEnabled && IsToggleOn(store, ToggleName(entry.GroupId)),
                    // Read now: a policy can have come or gone since the last reconcile.
                    IsSetByPolicy(store, entry),
                    // Somebody can have set it since the last reconcile.
                    needsAdministrator.Contains(entry.Id) && !inSync));
            }
            return snapshot;
        }

        /// <summary>A group in one line of the window.</summary>
        public static string DescribeGroup(TuningSnapshot snapshot, string groupId)
        {
            List<TuningValueState> all = snapshot.Values.Where(v => v.Entry.GroupId == groupId).ToList();
            List<TuningValueState> own = all.Where(v => !v.SetByPolicy).ToList();
            if (own.Count == 0)
            {
                return "Your organization sets this, and OutlookAI leaves it alone.";
            }

            return (own.Any(v => !v.GroupEnabled) ? "OutlookAI does not look after this."
                    : own.All(v => v.InSync) ? "In place."
                    : own.Any(v => v.NeedsAdministrator) ? "Windows refused the change."
                    : "Not in place yet. Apply now sets it.")
                + (own.Count < all.Count ? " Your organization sets a part of it, and OutlookAI leaves that alone." : string.Empty);
        }

        /// <summary>Whether a policy sets the entry's value, or one it is set together with, whoever wrote it.</summary>
        public static bool IsSetByPolicy(ITuningStore store, TuningEntry entry)
        {
            return entry.SetTogether.Any(name => entry.Keys.ByPolicy(store.ReadDword, name).HasValue);
        }

        /// <summary>
        /// Whether the registry refused for lack of rights, which .NET reports in two ways: <see cref="UnauthorizedAccessException"/>
        /// (CreateSubKey, SetValue) and <see cref="SecurityException"/> (opening a key for writing).
        /// </summary>
        public static bool IsAccessDenied(Exception ex)
        {
            return ex is UnauthorizedAccessException || ex is SecurityException;
        }

        public static int ReadDesired(ITuningStore store, TuningEntry entry)
        {
            int? stored = store.ReadDword(DesiredKeyPath, entry.Id);
            return stored.HasValue ? stored.Value : entry.DefaultDesired;
        }

        public static string ToggleName(string groupId)
        {
            switch (groupId)
            {
                case GroupSearch: return AddInServerContract.TuningSearchEnabledValueName;
                case GroupCaching: return AddInServerContract.TuningCachingEnabledValueName;
                case GroupOst: return AddInServerContract.TuningOstEnabledValueName;
                default: return AddInServerContract.TuningEnabledValueName;
            }
        }

        /// <summary>A switch that is missing is on.</summary>
        public static bool IsToggleOn(ITuningStore store, string name)
        {
            int? value = store.ReadDword(TuningKeyPath, name);
            return !value.HasValue || value.Value != 0;
        }

        /// <summary>The entry ids of a list that <see cref="JoinIdList"/> wrote: empty ones dropped, duplicates once.</summary>
        public static List<string> ParseIdList(string raw)
        {
            var list = new List<string>();
            if (string.IsNullOrEmpty(raw))
                return list;
            foreach (string part in raw.Split(';'))
            {
                if (part.Length > 0 && !list.Contains(part))
                    list.Add(part);
            }
            return list;
        }

        public static string JoinIdList(IEnumerable<string> ids)
        {
            return string.Join(";", ids);
        }

        private static void TryRecordApplied(ITuningStore store, TuningEntry entry, int value, TuningReconcileResult result)
        {
            int? existing = store.ReadDword(AppliedKeyPath, entry.Id);
            if (existing.HasValue && existing.Value == value)
                return;
            TryWrite(result, () => store.WriteDword(AppliedKeyPath, entry.Id, value));
        }

        private static bool TryWrite(TuningReconcileResult result, Action write)
        {
            try
            {
                write();
                return true;
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                Note(result, ex);
                return false;
            }
        }

        private static void Note(TuningReconcileResult result, Exception ex)
        {
            if (result.Problem.Length == 0)
                result.Problem = ex.GetType().Name + ": " + ex.Message;
        }
    }
}
