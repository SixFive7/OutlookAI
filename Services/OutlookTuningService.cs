// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    /// <summary>
    /// Keeps Outlook's settings for search, for how much mail stays on this PC and for the size of its data files as OutlookAI
    /// Settings say, from HKCU\Software\OutlookAI\Tuning. <see cref="TuningReconciler"/> does the work; this is the add-in's half:
    /// the lock, and what the settings window calls. None of it throws.
    /// <para>
    /// It writes the user's own settings alone, and only reads what a policy sets (<see cref="CachedModeSettings"/>). Switching a
    /// group off leaves in place what was written.
    /// </para>
    /// </summary>
    internal static class OutlookTuningService
    {
        internal const string TuningKeyPath = AddInServerContract.TuningKeyPath;

        internal const string GroupSearch = TuningReconciler.GroupSearch;
        internal const string GroupCaching = TuningReconciler.GroupCaching;
        internal const string GroupOst = TuningReconciler.GroupOst;

        private const int MegabytesPerGigabyte = 1024;

        private static readonly object _gate = new object();

        private static readonly IWindowsRegistry Store = WindowsRegistry.Live;

        /// <summary>Every value, its key and its default: OutlookAI.Core.AddIn's, where the test suite reaches it.</summary>
        private static readonly IReadOnlyList<TuningEntry> Catalog = TuningCatalog.Entries();

        // ===== Public operations =====

        /// <summary>At a start of Outlook: with nothing left to write, the sign that Outlook has to restart goes.</summary>
        public static TuningReconcileResult ReconcileOnStartup()
        {
            return Reconcile(true);
        }

        /// <summary>
        /// While Outlook runs: the sign that it has to restart is only ever set, because this Outlook may still use the values from
        /// before a change.
        /// </summary>
        public static TuningReconcileResult ReconcileFromUi()
        {
            return Reconcile(false);
        }

        private static TuningReconcileResult Reconcile(bool isStartup)
        {
            lock (_gate)
            {
                try
                {
                    TuningReconcileResult result = TuningReconciler.Reconcile(Store, Catalog, isStartup, DateTime.UtcNow);
                    if (result.Problem.Length > 0)
                        System.Diagnostics.Debug.WriteLine("Tuning reconcile: " + result.Problem);
                    if (result.NeedsAdministrator.Count > 0)
                        System.Diagnostics.Debug.WriteLine("Tuning reconcile: Windows refused " + string.Join(", ", result.NeedsAdministrator));
                    if (result.NotOffered.Count > 0)
                        System.Diagnostics.Debug.WriteLine("Tuning reconcile: desired value not offered, left unwritten: " + string.Join(", ", result.NotOffered));
                    return result;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("Tuning reconcile failed: " + ex.Message);
                    return new TuningReconcileResult();
                }
            }
        }

        /// <summary>The desired values beside Outlook's own, for the settings window.</summary>
        public static TuningSnapshot GetSnapshot()
        {
            lock (_gate)
            {
                try
                {
                    return TuningReconciler.ReadSnapshot(Store, Catalog);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("Tuning snapshot failed: " + ex.Message);
                    return new TuningSnapshot();
                }
            }
        }

        public static void SetMasterEnabled(bool enabled)
        {
            lock (_gate) { try { TuningReconciler.EnsureInitialized(Store, Catalog); Store.Write(TuningKeyPath, AddInServerContract.TuningEnabledValueName, enabled ? 1 : 0); } catch (Exception ex) { System.Diagnostics.Debug.WriteLine("SetMasterEnabled: " + ex.Message); } }
        }

        public static void SetGroupEnabled(string groupId, bool enabled)
        {
            lock (_gate) { try { TuningReconciler.EnsureInitialized(Store, Catalog); Store.Write(TuningKeyPath, TuningReconciler.ToggleName(groupId), enabled ? 1 : 0); } catch (Exception ex) { System.Diagnostics.Debug.WriteLine("SetGroupEnabled: " + ex.Message); } }
        }

        public static bool GetRestartNeeded()
        {
            lock (_gate) { try { return Store.TryReadNumber(TuningKeyPath, AddInServerContract.TuningRestartNeededValueName) == 1; } catch { return false; } }
        }

        // ===== How much mail Outlook keeps on this PC (Cached Mode) =====

        /// <summary>The Cached Mode settings as the window lists them, read now; empty when that fails.</summary>
        public static List<CachedModeSettingState> GetCachedModeStates(TuningSnapshot snapshot)
        {
            lock (_gate)
            {
                try
                {
                    bool managed = snapshot.MasterEnabled && snapshot.CachingEnabled;
                    return CachedModeSettings.ReadStates(Store, managed, snapshot.NeedsAdministrator);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("Cached Mode states: " + ex.Message);
                    return new List<CachedModeSettingState>();
                }
            }
        }

        /// <summary>
        /// Stores the window's choice for one Cached Mode setting as its desired value, which a reconcile then writes to Outlook.
        /// False when the setting does not offer that choice, or it could not be stored.
        /// </summary>
        public static bool SetCachedModeChoice(string settingKey, int choiceIndex)
        {
            lock (_gate)
            {
                try
                {
                    List<KeyValuePair<string, int>> desired = CachedModeSettings.DesiredFor(CachedModeSettings.Setting(settingKey), choiceIndex);
                    if (desired.Count == 0)
                        return false;
                    TuningReconciler.EnsureInitialized(Store, Catalog);
                    foreach (KeyValuePair<string, int> value in desired)
                        Store.Write(TuningReconciler.DesiredKeyPath, value.Key, value.Value);
                    return true;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("SetCachedModeChoice: " + ex.Message);
                    return false;
                }
            }
        }

        /// <summary>
        /// Sets the offline period, the box "Download shared folders", or both, of the Exchange accounts in
        /// <paramref name="profile"/>, the one this Outlook runs with; null leaves one as it is. Outlook takes it over at its next
        /// start. Mail can leave the PC by it, so the person is asked before (<see cref="ExistingAccounts.QuestionBefore"/>) about the
        /// accounts in <paramref name="asked"/>; null, when those could not be read, sets nothing.
        /// </summary>
        public static ExistingAccountsChange SetExistingAccounts(string profile, IReadOnlyList<ExistingAccount> asked, OfflinePeriod period, bool? sharedFolders)
        {
            lock (_gate)
            {
                ExistingAccountsChange change = ExistingAccounts.Of(profile).Set(asked, period, sharedFolders);
                if (change.Changed)
                {
                    try { Store.Write(TuningKeyPath, AddInServerContract.TuningRestartNeededValueName, 1); }
                    catch (Exception ex) { System.Diagnostics.Debug.WriteLine("SetExistingAccounts: " + ex.Message); }
                }
                return change;
            }
        }

        /// <summary>
        /// Takes away the Cached Mode policy values an earlier OutlookAI wrote (<see cref="EarlierPolicyRemoval"/>), at every start of
        /// Outlook after <see cref="ReconcileOnStartup"/>. It reconciles afterwards, so that the user's own settings that the policy
        /// values stood over are written at once. Never throws; what did not go is tried again at the next start.
        /// </summary>
        public static void UnlockEarlierPolicy()
        {
            lock (_gate)
            {
                _earlierPolicy = EarlierPolicyRemoval.Remove(Store, ExistingAccounts.OfEveryProfile);
                if (_earlierPolicy.Removed.Count > 0)
                    ReconcileFromUi();
            }
        }

        /// <summary>What <see cref="UnlockEarlierPolicy"/> did at this start of Outlook; null until it ran.</summary>
        private static EarlierPolicyRemovalResult _earlierPolicy;

        /// <summary>Why an earlier OutlookAI still locks one of these settings, and what helps; empty when it locks none.</summary>
        public static string WhyStillLocked(List<CachedModeSettingState> states)
        {
            lock (_gate) { return EarlierPolicyRemoval.WhyStillLocked(states, _earlierPolicy); }
        }

        /// <summary>The size limit of Outlook's data files that is asked for, such as "100 GB". It can be changed in the registry.</summary>
        public static string DescribeOstMaxSize()
        {
            int megabytes = TuningCatalog.OstMaxDefaultMb;
            lock (_gate)
            {
                try
                {
                    foreach (var entry in Catalog)
                    {
                        if (entry.Id == TuningCatalog.OstMaxEntryId)
                        {
                            megabytes = TuningReconciler.ReadDesired(Store, entry);
                            break;
                        }
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("DescribeOstMaxSize: " + ex.Message);
                }
            }

            double gigabytes = (double)megabytes / MegabytesPerGigabyte;
            return gigabytes >= 1 && gigabytes == Math.Floor(gigabytes)
                ? ((int)gigabytes).ToString(System.Globalization.CultureInfo.CurrentCulture) + " GB"
                : megabytes.ToString(System.Globalization.CultureInfo.CurrentCulture) + " MB";
        }
    }
}
