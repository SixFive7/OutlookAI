// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The removal of the Cached Mode policy values an earlier OutlookAI wrote,
/// Core's <c>AddIn\EarlierPolicyRemoval.cs</c>, the copy the add-in loads, against a fabricated registry.
///
/// <para>
/// The values OutlookAI 3.0.0.319 to 3.1.0.325 wrote as Group Policy go by themselves when Outlook starts (question 293 (b)). Every
/// account's own offline period is set to All first and its box for shared folders goes on, so no mail drops out of the offline copy.
/// So this pins what counts as the earlier OutlookAI's (and nothing else is ever removed), that the removal REFUSES, whole, when one
/// account in any profile cannot be set first, that the next start does what one could not and nothing once it is done, that only the
/// add-in's start calls it, and what the settings window says while something is still locked. The add-in's own step and the real
/// window are <see cref="SettingsWindowOpensTests"/>'s.
/// </para>
/// </summary>
public sealed class EarlierPolicyRemovalTests
{
    private const string UserKey = @"Software\Microsoft\Office\16.0\Outlook\Cached Mode";
    private const string GroupPolicyKey = @"Software\Policies\Microsoft\Office\16.0\Outlook\Cached Mode";
    private const string CloudPolicyKey = @"Software\Policies\Microsoft\Cloud\Office\16.0\Outlook\Cached Mode";

    private static readonly string[] Names = CachedModeSettings.ValueNames.ToArray();
    private static readonly int[] EarlierValues = { 0, 0, 1, 1, 1 };

    /// <summary>Two profiles: at work an account that keeps a year and no shared folders, at home one that keeps everything.</summary>
    private sealed class Profiles
    {
        public FakeProfile Work { get; } = new();

        public FakeProfile Home { get; } = new();

        public OfflinePeriodNotesInMemory Notes { get; } = new();

        public string Ann { get; }

        public string Bob { get; }

        public Profiles()
        {
            Ann = Work.AddAccount("ann@example.com", 12, flags: 0x184);
            Bob = Home.AddAccount("bob@example.com", 3);
        }

        public IReadOnlyList<ExistingAccounts> All()
        {
            FakeProfileAccountRegistry accounts = new FakeProfileAccountRegistry()
                .Add("Work", 1, FakeProfileAccountRegistry.Exchange("ann@example.com"))
                .Add("Home", 1, FakeProfileAccountRegistry.Exchange("bob@example.com"));
            var history = new OfflinePeriodHistory(Notes, () => new[] { new ProcessStamp(10, 77) }, DateTime.UnixEpoch);
            return new[] { "Work", "Home" }.Select(name => new ExistingAccounts(name, accounts, profile => profile == "Work" ? Work : Home, history)).ToList();
        }

        public (int? Months, int? Days, bool Shared) Of(FakeProfile profile, string section)
        {
            (int? months, int? days) = profile.PeriodOf(section);
            return (months, days, (AccountCachedMode.DecodeLong(profile.GetBytes(section, "00036601")) & 0x800) != 0);
        }
    }

    /// <summary>What 3.1.0.325 left where the user's token could write the policy key: all five, and their records.</summary>
    private static FakeTuningStore WithEarlierValues()
    {
        var store = new FakeTuningStore();
        for (int i = 0; i < Names.Length; i++)
        {
            store.Set(GroupPolicyKey, Names[i], EarlierValues[i]);
            store.Set(TuningReconciler.AppliedKeyPath, "caching.policy." + Names[i], EarlierValues[i]);
            store.Set(TuningReconciler.DesiredKeyPath, "caching.policy." + Names[i], EarlierValues[i]);
        }
        return store;
    }

    [Fact]
    public void ThePlan_IsEveryGroupPolicyValueStillHoldingWhatAnEarlierOutlookAIApplied()
    {
        FakeTuningStore store = WithEarlierValues();

        Assert.Equal(Names, EarlierPolicyRemoval.Plan(store));
    }

    [Fact]
    public void ThePlan_LeavesOutAnythingTheOrganizationSetOrChanged()
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12);       // changed since: the organization's now
        store.Unset(TuningReconciler.AppliedKeyPath, "caching.policy.CacheOthersMail"); // never recorded: not ours
        store.Set(CloudPolicyKey, "DownloadSharedFolders", 1);     // a Cloud Policy is never ours - but the GP value beneath it still is

        Assert.Equal(new[] { "SyncWindowSettingDays", "DownloadSharedFolders", "DisableSyncSliderForSharedMailbox" },
                     EarlierPolicyRemoval.Plan(store));
    }

    [Fact]
    public void EveryAccountInEveryProfile_GetsItAsItsOwn_ThenTheValuesAndTheirRecordsGo()
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(UserKey, "SyncWindowSetting", 0);
        var profiles = new Profiles();

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All);

        Assert.Equal(string.Empty, result.Refusal);
        Assert.Equal((0, 0, true), profiles.Of(profiles.Work, profiles.Ann));
        Assert.Equal((0, 0, true), profiles.Of(profiles.Home, profiles.Bob));
        Assert.Equal(Names, result.Removed);
        Assert.Empty(result.Denied);
        Assert.Empty(result.Failed);
        Assert.Empty(store.AddressesUnder(GroupPolicyKey));
        Assert.All(Names, n =>
        {
            Assert.False(store.Has(TuningReconciler.AppliedKeyPath, "caching.policy." + n));
            Assert.False(store.Has(TuningReconciler.DesiredKeyPath, "caching.policy." + n));
        });
        Assert.Equal(1, store.ReadDword(TuningReconciler.TuningKeyPath, "RestartNeeded"));
        Assert.Equal(0, store.ReadDword(UserKey, "SyncWindowSetting")); // the user's own settings are never touched
    }

    /// <summary>
    /// Under a policy of All the mail is on the PC, so nothing is still to come and searches go on; where a cloud policy
    /// stands over it and keeps a year, the rest has to come first.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OnlyMailThatIsNotHereYet_IsNotedAsStillToCome(bool cloudKeepsAYear)
    {
        FakeTuningStore store = WithEarlierValues();
        if (cloudKeepsAYear)
        {
            store.Set(CloudPolicyKey, "SyncWindowSetting", 12);
        }

        var profiles = new Profiles();

        Assert.Equal(Names, EarlierPolicyRemoval.Remove(store, profiles.All).Removed);

        Assert.Equal(cloudKeepsAYear, profiles.Notes.Notes.ContainsKey("ann@example.com"));
    }

    [Fact]
    public void WhenOneAccountCannotBeSet_NothingIsRemoved()
    {
        FakeTuningStore store = WithEarlierValues();
        var profiles = new Profiles();
        profiles.Home.Refused.Add("00036649");

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All);

        string said = Window(store, result);
        Assert.StartsWith("The settings marked \"Set by an earlier OutlookAI\" are locked, here and in Outlook. They stay locked, because mail could otherwise leave your PC", said, StringComparison.Ordinal);
        Assert.Contains("bob@example.com", said, StringComparison.Ordinal);
        Assert.EndsWith(" Restart Outlook, and OutlookAI tries again.", said, StringComparison.Ordinal);
        Assert.Empty(store.DeleteAttempts);
        Assert.Empty(result.Removed);
        Assert.All(Names, n => Assert.True(store.Has(GroupPolicyKey, n)));

        // The next start, with that account's settings writable again.
        profiles.Home.Refused.Clear();
        Assert.Equal(Names, EarlierPolicyRemoval.Remove(store, profiles.All).Removed);
        Assert.Equal((0, 0, true), profiles.Of(profiles.Home, profiles.Bob));
    }

    [Fact]
    public void WhenTheProfilesCannotBeRead_NothingIsRemoved()
    {
        FakeTuningStore store = WithEarlierValues();

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, () => throw new IOException("The profiles do not read."));

        Assert.Empty(store.DeleteAttempts);
        Assert.EndsWith("OutlookAI could not unlock them (IOException: The profiles do not read). Restart Outlook, and it tries again.", Window(store, result), StringComparison.Ordinal);
    }

    /// <summary>What the person has set by himself holds once the policy is gone, unless OutlookAI looks after it: then it writes On there.</summary>
    [Theory]
    [InlineData("CacheOthersMail", "CachingEnabled", true)]
    [InlineData("CacheOthersMail", "Enabled", true)]
    [InlineData("DownloadSharedFolders", "CachingEnabled", true)]
    [InlineData("CacheOthersMail", null, false)]
    [InlineData("SyncWindowSetting", "CachingEnabled", false)] // reaches only accounts that are added later
    public void WhereThePersonsOwnSettingWouldTakeOtherPeoplesMailOffThePc_NothingIsRemoved(string offByHand, string? switchedOff, bool refused)
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(UserKey, offByHand, 0);
        if (switchedOff != null)
        {
            store.Set(TuningReconciler.TuningKeyPath, switchedOff, 0);
        }

        var profiles = new Profiles();

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All);

        Assert.Equal(refused ? 0 : Names.Length, result.Removed.Count);
        if (!refused)
        {
            return;
        }

        Assert.Empty(store.DeleteAttempts);
        Assert.Equal((12, 0, false), profiles.Of(profiles.Work, profiles.Ann));
        Assert.StartsWith("They stay locked, because mail would otherwise leave your PC", result.WhyStillLocked, StringComparison.Ordinal);

        // What it says to tick is there under that name.
        string window = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "SettingsDialog.cs"));
        Assert.EndsWith("Tick \"Let OutlookAI keep these Outlook settings\" and \"Keep the settings below in place\", and restart Outlook.", result.WhyStillLocked, StringComparison.Ordinal);
        Assert.Contains("NewCheck(\"chkMaster\", \"Let OutlookAI keep these Outlook settings\")", window, StringComparison.Ordinal);
        Assert.Contains("NewCheck(\"chkCaching\", \"Keep the settings below in place\")", window, StringComparison.Ordinal);
    }

    [Fact]
    public void WithoutThePeriodAmongThem_ThePeriodsAreNotTouched_AndTheRestGoes()
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12);     // the organization's
        store.Set(GroupPolicyKey, "SyncWindowSettingDays", 0);
        store.Set(TuningReconciler.AppliedKeyPath, "caching.policy.SyncWindowSettingDays", 7);

        var profiles = new Profiles();

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All);

        Assert.Equal(string.Empty, result.Refusal);
        Assert.Equal((12, 0, true), profiles.Of(profiles.Work, profiles.Ann));
        Assert.Equal((3, 0, true), profiles.Of(profiles.Home, profiles.Bob));
        Assert.Equal(new[] { "DownloadSharedFolders", "CacheOthersMail", "DisableSyncSliderForSharedMailbox" }, result.Removed);
        Assert.Equal(12, store.ReadDword(GroupPolicyKey, "SyncWindowSetting"));
        Assert.Equal(0, store.ReadDword(GroupPolicyKey, "SyncWindowSettingDays"));
    }

    [Fact]
    public void AValueTheUserMayNotDelete_IsReported_NeverRetriedWithMoreRights()
    {
        // What an ELEVATED Outlook left: the key is the administrators', and Q145 (a) asks for none.
        FakeTuningStore store = WithEarlierValues();
        store.DeniedPrefixes.Add(@"Software\Policies");

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, new Profiles().All);

        Assert.Equal(Names, result.Denied);
        Assert.Empty(result.Removed);
        Assert.All(Names, n => Assert.True(store.Has(TuningReconciler.AppliedKeyPath, "caching.policy." + n), "a value still there keeps its record"));
        Assert.Null(store.ReadDword(TuningReconciler.TuningKeyPath, "RestartNeeded"));

        string said = Window(store, result);
        Assert.Contains("Windows lets only an administrator unlock them. Close Outlook, start it once with \"Run as administrator\", and then start it as you always do.", said, StringComparison.Ordinal);
        Assert.EndsWith("delete " + string.Join(", ", Names) + " from the registry key HKEY_CURRENT_USER\\" + GroupPolicyKey + ".", said, StringComparison.Ordinal);
    }

    [Fact]
    public void WhereAnEarlierOutlookAILocksNothing_NoAccountIsRead_AndNothingIsWritten()
    {
        var store = new FakeTuningStore();
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12); // the organization's

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, () => throw new InvalidOperationException("the accounts are read for nothing"));

        Assert.Equal((string.Empty, string.Empty), (result.Problem, result.WhyStillLocked));
        Assert.Empty(store.DeleteAttempts);
        Assert.Empty(store.WriteAttempts);
        Assert.Equal(string.Empty, Window(store, result));
    }

    /// <summary>Two starts of Outlook: the first unlocks and asks for a restart, which is the second, and that has nothing left to do.</summary>
    [Fact]
    public void AtTheNextStart_NothingIsLeftToDo_AndTheSignToRestartGoes()
    {
        FakeTuningStore store = WithEarlierValues();
        TuningReconciler.Reconcile(store, TuningCatalog.Entries(), isStartup: true, DateTime.UnixEpoch);
        Assert.Equal(Names, EarlierPolicyRemoval.Remove(store, new Profiles().All).Removed);
        TuningReconciler.Reconcile(store, TuningCatalog.Entries(), isStartup: false, DateTime.UnixEpoch);
        Assert.Equal(1, store.ReadDword(TuningReconciler.TuningKeyPath, "RestartNeeded"));
        Assert.All(CachedModeSettings.CatalogEntries(), entry => Assert.Equal(entry.DefaultDesired, store.ReadDword(UserKey, entry.ValueName)));
        int deletes = store.DeleteAttempts.Count;

        TuningReconciler.Reconcile(store, TuningCatalog.Entries(), isStartup: true, DateTime.UnixEpoch);
        EarlierPolicyRemovalResult again = EarlierPolicyRemoval.Remove(store, () => throw new InvalidOperationException("the accounts are read for nothing"));

        Assert.Empty(again.Removed);
        Assert.Equal(string.Empty, again.WhyStillLocked);
        Assert.Equal(deletes, store.DeleteAttempts.Count);
        Assert.Equal(0, store.ReadDword(TuningReconciler.TuningKeyPath, "RestartNeeded"));
    }

    [Fact]
    public void WhatFailedOtherwise_StaysLockedWithItsReason_AndTheRestIsUnlocked()
    {
        FakeTuningStore store = WithEarlierValues();
        store.BrokenValueNames.Add("CacheOthersMail");

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, new Profiles().All);

        Assert.Equal(new[] { "CacheOthersMail" }, result.Failed);
        Assert.Equal(4, result.Removed.Count);
        Assert.Contains("OutlookAI could not unlock them (", Window(store, result), StringComparison.Ordinal);
        Assert.EndsWith("). Restart Outlook, and it tries again.", Window(store, result), StringComparison.Ordinal);
    }

    // ===== What the settings window says =====

    private static string Window(FakeTuningStore store, EarlierPolicyRemovalResult? atThisStart) =>
        EarlierPolicyRemoval.WhyStillLocked(CachedModeSettings.ReadStates(store, managed: true, refusedIds: Array.Empty<string>()), atThisStart);

    [Fact]
    public void TheWindow_SaysThatItUnlocksByItself_UntilTheStartHasTried_AndNothingOnceItIsDone()
    {
        FakeTuningStore store = WithEarlierValues();
        Assert.Equal("The settings marked \"Set by an earlier OutlookAI\" are locked, here and in Outlook. They unlock by themselves when Outlook starts.", Window(store, null));

        Assert.Equal(string.Empty, Window(store, EarlierPolicyRemoval.Remove(store, new Profiles().All)));
    }

    /// <summary>An organization's own value is not ours to speak of, also where the earlier one still stands under it.</summary>
    [Fact]
    public void WhereAnOrganizationLocks_TheWindowSaysNothingOfAnEarlierOutlookAI()
    {
        var store = new FakeTuningStore();
        store.Set(GroupPolicyKey, "DownloadSharedFolders", 1);
        store.Set(CloudPolicyKey, "CacheOthersMail", 1);
        Assert.Equal(string.Empty, Window(store, null));

        store = WithEarlierValues();
        Assert.All(Names, name => store.Set(CloudPolicyKey, name, 1));
        Assert.Equal(string.Empty, Window(store, null));
    }

    /// <summary>After the reconcile of the start, which would take the sign to restart away, and not on Outlook's window thread.</summary>
    [Fact]
    public void OnlyTheAddInsStartCallsIt_AfterItsReconcile_AndNotOnTheWindowThread()
    {
        string root = RepoPaths.RepoRoot();
        string code = string.Concat(Directory.GetFiles(root, "*.cs", SearchOption.TopDirectoryOnly)
            .Concat(Directory.GetFiles(Path.Combine(root, "Services"), "*.cs", SearchOption.AllDirectories))
            .Concat(Directory.GetFiles(Path.Combine(root, "TaskPane"), "*.cs", SearchOption.AllDirectories))
            .Select(file => SourceText.CodeOnly(File.ReadAllText(file))));
        Assert.Single(Regex.Matches(code, @"EarlierPolicyRemoval\.Remove\("));
        Assert.Single(Regex.Matches(code, @"OutlookTuningService\.UnlockEarlierPolicy\("));

        string start = SourceText.CodeOnly(SourceText.MemberBody(SourceText.Lines(File.ReadAllText(Path.Combine(root, "ThisAddIn.cs"))), "private void StartUp()", "        ", "ThisAddIn.cs"));
        Assert.Matches(@"(?s)OutlookTuningService\.ReconcileOnStartup\(\);.*Task\.Run\(\(\) => OutlookTuningService\.UnlockEarlierPolicy\(\)\);", start);
    }
}
