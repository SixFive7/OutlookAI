// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Takes away the Cached Mode policy values an earlier OutlookAI wrote, by itself at the add-in's start (question 293 (b), decided
    /// by the maintainer 2026-12-31).
    ///
    /// <para>
    /// OutlookAI 3.0.0.319 to 3.1.0.325 wrote them under <c>HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Cached Mode</c>,
    /// where the user's token could. They lock the settings in Outlook, and in OutlookAI Settings, labelled "Set by an earlier
    /// OutlookAI" (Q151 (a)). Once none is left there is nothing to do; what does not succeed is tried again at the next start, and
    /// the settings window says meanwhile why it is still locked and what helps (<see cref="WhyStillLocked"/>).
    /// </para>
    ///
    /// <para>
    /// WHAT IT REMOVES: a Group Policy value only where <c>Tuning\Applied\caching.policy.&lt;name&gt;</c>
    /// holds the same number (<see cref="CachedModeValueReading.GroupPolicyIsEarlierOutlookAI"/>) - the
    /// test the dialog labels by - and that record with it, and the earlier OutlookAI's
    /// <c>Tuning\Desired\caching.policy.&lt;name&gt;</c> beside it. Never a Cloud Policy value, never
    /// a Group Policy value with any other number, never the user's own settings.
    /// </para>
    ///
    /// <para>
    /// EVERY ACCOUNT, IN EVERY PROFILE, FIRST GETS AS ITS OWN WHAT THE POLICY GAVE IT, or nothing is removed: the offline period
    /// All, and its "Download shared folders" box on. A policy holds every account at its value whatever the account's own says,
    /// and leaves the account's own unchanged (measured on the maintainer's workstation: a policy of All over an account set to 12
    /// months). Removing the policy hands each account back its own - and a shorter period makes Outlook delete the older mail from
    /// the offline file (KB 2733062, "a local-only deletion"), out of OutlookAI's search. When one account cannot be set
    /// (<see cref="ExistingAccounts.Set"/>), the removal is REFUSED, whole. So it is where the user's own setting for other people's
    /// folders is off and OutlookAI is not to look after it: that setting reaches a profile that exists too.
    /// </para>
    ///
    /// <para>
    /// A value Windows will not let the user delete - one an ELEVATED Outlook wrote, so the key is
    /// the administrators' - is reported, not retried with more rights: Q145 (a), no administrator.
    /// Outlook reads policy values when it starts, so a removal raises RestartNeeded.
    /// </para>
    ///
    /// <para>
    /// In OutlookAI.Core's add-in namespace, like <see cref="CachedModeSettings"/> beside it (Q163 (a)).
    /// </para>
    /// </summary>
    public static class EarlierPolicyRemoval
    {
        /// <summary>
        /// What the settings window says while an earlier OutlookAI locks one of these settings: why it still does and what helps, by
        /// what <paramref name="atThisStart"/> says became of it, or that it goes by itself while that is not known (null). Empty when
        /// it locks none.
        /// </summary>
        public static string WhyStillLocked(IEnumerable<CachedModeSettingState> states, EarlierPolicyRemovalResult? atThisStart)
        {
            if (states.All(state => state.Source != CachedModeSource.EarlierOutlookAI))
                return string.Empty;

            string? why = atThisStart?.WhyStillLocked;
            return "The settings marked \"" + CachedModeSettings.StateSetByEarlierOutlookAI + "\" are locked, here and in Outlook. "
                + (string.IsNullOrEmpty(why) ? "They unlock by themselves when Outlook starts." : why);
        }

        /// <summary>The values an earlier OutlookAI wrote as Group Policy and that still hold its number, in catalog order.</summary>
        public static List<string> Plan(ITuningStore store)
        {
            var names = new List<string>();
            foreach (string name in CachedModeSettings.ValueNames)
            {
                if (CachedModeSettings.Read(store, name).GroupPolicyIsEarlierOutlookAI)
                    names.Add(name);
            }
            return names;
        }

        /// <summary>
        /// Removes what <see cref="Plan"/> names, after every account has it as its own; <paramref name="everyProfile"/> gives the
        /// accounts of each Outlook profile (<see cref="ExistingAccounts.OfEveryProfile"/>), asked only when there is something to
        /// remove. Never throws.
        /// </summary>
        public static EarlierPolicyRemovalResult Remove(ITuningStore store, Func<IEnumerable<ExistingAccounts>> everyProfile)
        {
            var result = new EarlierPolicyRemovalResult();
            try
            {
                List<string> plan = Plan(store);
                if (plan.Count == 0)
                    return result;

                // The user's own values hold afterwards. OutlookAI sets them to keep all this, but not where it was told to leave them alone.
                bool isKept = TuningReconciler.IsToggleOn(store, AddInServerContract.TuningEnabledValueName)
                    && TuningReconciler.IsToggleOn(store, TuningReconciler.ToggleName(TuningReconciler.GroupCaching));
                if (!isKept && new[] { CachedModeSettings.DownloadSharedFolders, CachedModeSettings.CacheOthersMail }
                    .Any(name => plan.Contains(name) && CachedModeSettings.Read(store, name).User == 0))
                {
                    result.Refusal = "They stay locked, because mail would otherwise leave your PC: your own Outlook settings do not keep other people's folders on it. "
                                     + "Tick \"Let OutlookAI keep these Outlook settings\" and \"Keep the settings below in place\", and restart Outlook.";
                    return result;
                }

                OfflinePeriod? period = plan.Contains(CachedModeSettings.SyncWindowSetting) || plan.Contains(CachedModeSettings.SyncWindowSettingDays)
                    ? OfflinePeriods.All : null;
                bool? sharedFolders = plan.Contains(CachedModeSettings.DownloadSharedFolders) || plan.Contains(CachedModeSettings.CacheOthersMail)
                    ? true : (bool?)null;
                if (period != null || sharedFolders != null)
                {
                    bool isHereAlready = CachedModeSettings.CatalogEntries()
                        .Where(entry => plan.Contains(entry.ValueName))
                        .All(entry => CachedModeSettings.Read(store, entry.ValueName).Effective == entry.DefaultDesired);
                    List<string> notDone = everyProfile().SelectMany(accounts => accounts.Set(period, sharedFolders, isHereAlready).NotDone).ToList();
                    if (notDone.Count > 0)
                    {
                        result.Refusal = "They stay locked, because mail could otherwise leave your PC: OutlookAI could not set every account to keep it. "
                                         + string.Join(" ", notDone) + " Restart Outlook, and OutlookAI tries again.";
                        return result;
                    }
                }

                string policyKey = CachedModeSettings.Keys().GroupPolicy;
                foreach (string name in plan)
                {
                    try
                    {
                        store.DeleteValue(policyKey, name);
                    }
                    catch (Exception ex) when (TuningReconciler.IsAccessDenied(ex))
                    {
                        result.Denied.Add(name);
                        continue;
                    }
                    catch (Exception ex) when (!(ex is OutOfMemoryException))
                    {
                        result.Failed.Add(name);
                        Note(result, ex);
                        continue;
                    }

                    result.Removed.Add(name);
                    // Its record goes with it, so nothing reads the value as the earlier OutlookAI's again.
                    TryDelete(store, TuningReconciler.AppliedKeyPath, CachedModeSettings.EarlierPolicyEntryIdPrefix + name, result);
                    TryDelete(store, TuningReconciler.DesiredKeyPath, CachedModeSettings.EarlierPolicyEntryIdPrefix + name, result);
                }

                if (result.Removed.Count > 0)
                {
                    try
                    {
                        store.WriteDword(TuningReconciler.TuningKeyPath, AddInServerContract.TuningRestartNeededValueName, 1);
                    }
                    catch (Exception ex) when (!(ex is OutOfMemoryException))
                    {
                        Note(result, ex);
                    }
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                Note(result, ex);
            }
            return result;
        }

        private static void TryDelete(ITuningStore store, string keyPath, string valueName, EarlierPolicyRemovalResult result)
        {
            try
            {
                store.DeleteValue(keyPath, valueName);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                Note(result, ex);
            }
        }

        private static void Note(EarlierPolicyRemovalResult result, Exception ex)
        {
            if (result.Problem.Length == 0)
                result.Problem = ex.GetType().Name + ": " + ex.Message;
        }
    }

    /// <summary>What one <see cref="EarlierPolicyRemoval.Remove"/> did.</summary>
    public sealed class EarlierPolicyRemovalResult
    {
        /// <summary>Why nothing was removed though something stands there; empty when the removal ran, and when there was nothing to remove.</summary>
        public string Refusal { get; internal set; } = string.Empty;

        /// <summary>The values removed, by name.</summary>
        public List<string> Removed { get; } = new List<string>();

        /// <summary>The values Windows would not let the user delete - written by an elevated Outlook.</summary>
        public List<string> Denied { get; } = new List<string>();

        /// <summary>The values whose deletion failed for any other reason.</summary>
        public List<string> Failed { get; } = new List<string>();

        /// <summary>The first thing that went wrong; empty when nothing did.</summary>
        public string Problem { get; internal set; } = string.Empty;

        /// <summary>Why something is still locked, and what helps; empty when nothing is.</summary>
        public string WhyStillLocked =>
            Refusal.Length > 0 ? Refusal
            : Denied.Count > 0
                ? "Windows lets only an administrator unlock them. Close Outlook, start it once with \"Run as administrator\", and then start it as you "
                    + "always do. If somebody else manages this PC, ask them to delete " + string.Join(", ", Denied) + " from the registry key HKEY_CURRENT_USER\\"
                    + CachedModeSettings.Keys().GroupPolicy + "."
            : Problem.Length > 0 ? "OutlookAI could not unlock them (" + Problem.TrimEnd('.', ' ') + "). Restart Outlook, and it tries again."
            : string.Empty;
    }
}
