using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The removal of the Cached Mode policy values an earlier OutlookAI wrote,
/// Core's <c>AddIn\EarlierPolicyRemoval.cs</c>, the copy the add-in loads, against a fabricated registry.
///
/// <para>
/// The values OutlookAI 3.0.0.319 to 3.1.0.325 wrote as Group Policy stay, labelled "Set by an earlier OutlookAI"
/// (Q151 (a)), until a person unlocks them in OutlookAI Settings. Every account's own offline period is set to All first and
/// its box for shared folders goes on, so no mail drops out of the offline copy. So this pins what counts as the earlier
/// OutlookAI's (and nothing else is ever removed), that the removal REFUSES, whole, when one account in any profile cannot be
/// set first, that only the one button calls it, after its question, and what the person reads before and after. The button in
/// the real window is <see cref="SettingsWindowOpensTests"/>'s.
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

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All());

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

        Assert.Equal(Names, EarlierPolicyRemoval.Remove(store, profiles.All()).Removed);

        Assert.Equal(cloudKeepsAYear, profiles.Notes.Notes.ContainsKey("ann@example.com"));
    }

    [Fact]
    public void WhenOneAccountCannotBeSet_NothingIsRemoved()
    {
        FakeTuningStore store = WithEarlierValues();
        var profiles = new Profiles();
        profiles.Home.Refused.Add("00036649");

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All());

        Assert.StartsWith("Nothing was unlocked, because mail could then leave your PC", result.Refusal, StringComparison.Ordinal);
        Assert.Contains("bob@example.com", result.Refusal, StringComparison.Ordinal);
        Assert.EndsWith("Restart Outlook and try again.", result.Refusal, StringComparison.Ordinal);
        Assert.Equal(result.Refusal, result.Describe());
        Assert.False(result.AllUnlocked);
        Assert.Empty(store.DeleteAttempts);
        Assert.Empty(result.Removed);
        Assert.All(Names, n => Assert.True(store.Has(GroupPolicyKey, n)));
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

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All());

        Assert.Equal(refused ? 0 : Names.Length, result.Removed.Count);
        if (!refused)
        {
            return;
        }

        Assert.Empty(store.DeleteAttempts);
        Assert.Equal((12, 0, false), profiles.Of(profiles.Work, profiles.Ann));
        Assert.StartsWith("Nothing was unlocked, because mail would then leave your PC", result.Describe(), StringComparison.Ordinal);

        // What it says to tick is there under that name.
        string window = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "SettingsDialog.cs"));
        Assert.Contains("Tick \"Let OutlookAI keep these Outlook settings\" and \"Keep the settings below in place\"", result.Describe(), StringComparison.Ordinal);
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

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, profiles.All());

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

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, new Profiles().All());

        Assert.Equal(Names, result.Denied);
        Assert.Empty(result.Removed);
        Assert.All(Names, n => Assert.True(store.Has(TuningReconciler.AppliedKeyPath, "caching.policy." + n), "a value still there keeps its record"));
        Assert.Null(store.ReadDword(TuningReconciler.TuningKeyPath, "RestartNeeded"));
    }

    [Fact]
    public void NothingToRemove_SaysSo()
    {
        var store = new FakeTuningStore();
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12);

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, new Profiles().All());

        Assert.Contains("nothing to unlock", result.Refusal, StringComparison.Ordinal);
        Assert.Empty(store.DeleteAttempts);
    }

    // ===== What the person sees: the button, its question and the outcome =====

    private static string? Question(FakeTuningStore store) =>
        EarlierPolicyRemoval.QuestionBefore(CachedModeSettings.ReadStates(store, managed: true, refusedIds: Array.Empty<string>()));

    [Fact]
    public void WithoutAnEarlierOutlookAIsValue_ThereIsNoButton()
    {
        var store = new FakeTuningStore();
        Assert.Null(Question(store));

        store.Set(UserKey, "SyncWindowSetting", 12);
        store.Set(GroupPolicyKey, "DownloadSharedFolders", 1);
        store.Set(CloudPolicyKey, "CacheOthersMail", 1);
        Assert.Null(Question(store));

        // Under an organization's own value there is nothing to unlock, though the earlier one still stands there.
        store = WithEarlierValues();
        Assert.All(Names, name => store.Set(CloudPolicyKey, name, 1));
        Assert.Null(Question(store));
    }

    [Fact]
    public void TheQuestion_NamesWhatUnlocks_AndWhatBecomesOfTheMail_InPlainWords()
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(GroupPolicyKey, "CacheOthersMail", 0); // the organization's now, which stays locked

        string question = Question(store)!;

        Assert.Contains("\r\nOffline period for new accounts\r\nCache shared folders in new profiles\r\nKeep shared mailboxes fully cached\r\n", question, StringComparison.Ordinal);
        Assert.Contains("No mail leaves your PC", question, StringComparison.Ordinal);
        Assert.Contains("Restart Outlook afterwards; OutlookAI does not restart it for you.", question, StringComparison.Ordinal);
        Assert.DoesNotContain("policy", question, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Unlocked_SaysToRestartOutlook_AndTheButtonIsGone()
    {
        FakeTuningStore store = WithEarlierValues();

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, new Profiles().All());

        Assert.True(result.AllUnlocked);
        Assert.Equal("These settings are unlocked. Restart Outlook, so that it goes by them too.", result.Describe());
        Assert.Null(Question(store));
    }

    [Fact]
    public void WhatWindowsKeepsLocked_IsNamed_WithBothWaysOut()
    {
        FakeTuningStore store = WithEarlierValues();
        store.DeniedPrefixes.Add(@"Software\Policies");

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, new Profiles().All());

        Assert.False(result.AllUnlocked);
        string said = result.Describe();
        Assert.StartsWith("Windows lets only an administrator unlock \"Offline period for new accounts\", \"Cache shared folders in new profiles\", "
            + "\"Cache other people's mail in new profiles\", \"Keep shared mailboxes fully cached\". ", said, StringComparison.Ordinal);
        Assert.Contains("start it once with \"Run as administrator\", choose \"Unlock these settings\" again", said, StringComparison.Ordinal);
        Assert.EndsWith("delete " + string.Join(", ", Names) + " from the registry key HKEY_CURRENT_USER\\" + GroupPolicyKey + ".", said, StringComparison.Ordinal);
        Assert.DoesNotContain("are unlocked", said, StringComparison.Ordinal);
        Assert.NotNull(Question(store));
    }

    [Fact]
    public void WhatFailedOtherwise_IsNamed_AndTheRestIsUnlocked()
    {
        FakeTuningStore store = WithEarlierValues();
        store.BrokenValueNames.Add("CacheOthersMail");

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, new Profiles().All());

        Assert.False(result.AllUnlocked);
        Assert.StartsWith("OutlookAI could not unlock \"Cache other people's mail in new profiles\" (", result.Describe(), StringComparison.Ordinal);
        Assert.EndsWith("). Restart Outlook and try again.\r\n\r\nThe others are unlocked. Restart Outlook, so that it goes by them too.", result.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void OnlyTheButtonCallsTheRemoval_AfterAYes()
    {
        string root = RepoPaths.RepoRoot();
        var sources = Directory.GetFiles(root, "*.cs", SearchOption.TopDirectoryOnly)
            .Concat(Directory.GetFiles(Path.Combine(root, "Services"), "*.cs", SearchOption.AllDirectories))
            .Concat(Directory.GetFiles(Path.Combine(root, "TaskPane"), "*.cs", SearchOption.AllDirectories))
            .ToList();

        var callsOfRemove = sources.Where(f => File.ReadAllText(f).Contains("EarlierPolicyRemoval.Remove(", StringComparison.Ordinal)).Select(Path.GetFileName).ToList();
        Assert.Equal(new[] { "OutlookTuningService.cs" }, callsOfRemove);

        int mentions = sources.Sum(f => CountOf(File.ReadAllText(f), "RemoveEarlierPolicyValues("));
        Assert.Equal(2, mentions); // its own declaration, and the button

        string button = SourceText.CodeOnly(SourceText.MemberBody(
            SourceText.Lines(File.ReadAllText(Path.Combine(root, "TaskPane", "SettingsDialog.cs"))), "private void OnUnlockEarlier(", "        ", "TaskPane/SettingsDialog.cs"));
        Assert.Matches(@"if \(question != null && SaysYes\(question, MessageBoxIcon\.Question\)\)\s*result = OutlookTuningService\.RemoveEarlierPolicyValues\(\);", button);
    }

    private static int CountOf(string text, string needle)
    {
        int count = 0;
        for (int at = text.IndexOf(needle, StringComparison.Ordinal); at >= 0; at = text.IndexOf(needle, at + needle.Length, StringComparison.Ordinal))
            count++;
        return count;
    }
}
