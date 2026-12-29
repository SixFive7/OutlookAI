using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The removal of the Cached Mode policy values an earlier OutlookAI wrote,
/// Core's <c>AddIn\EarlierPolicyRemoval.cs</c>, the copy the add-in loads, against a fabricated registry.
///
/// <para>
/// Q151 (a), decided by the maintainer: the values OutlookAI 3.0.0.319 to 3.1.0.325 wrote as Group
/// Policy stay, labelled "Set by an earlier OutlookAI", until he asks for their removal - and when
/// that comes, every account's own offline period is set to All first and its box for shared folders
/// goes on, so no mail drops out of the offline copy. So this pins three things: what counts as the
/// earlier OutlookAI's (and nothing else is ever removed), that the removal REFUSES, whole, when one
/// account in any profile cannot be set first, and that nothing in the add-in calls it.
/// </para>
/// </summary>
public sealed class EarlierPolicyRemovalTests
{
    private const string Office = "16.0";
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

        Assert.Equal(Names, EarlierPolicyRemoval.Plan(store, Office));
    }

    [Fact]
    public void ThePlan_LeavesOutAnythingTheOrganizationSetOrChanged()
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12);       // changed since: the organization's now
        store.Unset(TuningReconciler.AppliedKeyPath, "caching.policy.CacheOthersMail"); // never recorded: not ours
        store.Set(CloudPolicyKey, "DownloadSharedFolders", 1);     // a Cloud Policy is never ours - but the GP value beneath it still is

        Assert.Equal(new[] { "SyncWindowSettingDays", "DownloadSharedFolders", "DisableSyncSliderForSharedMailbox" },
                     EarlierPolicyRemoval.Plan(store, Office));
    }

    [Fact]
    public void EveryAccountInEveryProfile_GetsItAsItsOwn_ThenTheValuesAndTheirRecordsGo()
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(UserKey, "SyncWindowSetting", 0);
        var profiles = new Profiles();

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, Office, profiles.All());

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

        Assert.Equal(Names, EarlierPolicyRemoval.Remove(store, Office, profiles.All()).Removed);

        Assert.Equal(cloudKeepsAYear, profiles.Notes.Notes.ContainsKey("ann@example.com"));
    }

    [Fact]
    public void WhenOneAccountCannotBeSet_NothingIsRemoved()
    {
        FakeTuningStore store = WithEarlierValues();
        var profiles = new Profiles();
        profiles.Home.Refused.Add("00036649");

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, Office, profiles.All());

        Assert.Contains("No policy value was removed", result.Refusal, StringComparison.Ordinal);
        Assert.Contains("bob@example.com", result.Refusal, StringComparison.Ordinal);
        Assert.Empty(store.DeleteAttempts);
        Assert.Empty(result.Removed);
        Assert.All(Names, n => Assert.True(store.Has(GroupPolicyKey, n)));
    }

    [Fact]
    public void WithoutThePeriodAmongThem_ThePeriodsAreNotTouched_AndTheRestGoes()
    {
        FakeTuningStore store = WithEarlierValues();
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12);     // the organization's
        store.Set(GroupPolicyKey, "SyncWindowSettingDays", 0);
        store.Set(TuningReconciler.AppliedKeyPath, "caching.policy.SyncWindowSettingDays", 7);

        var profiles = new Profiles();

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, Office, profiles.All());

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

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, Office, new Profiles().All());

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

        EarlierPolicyRemovalResult result = EarlierPolicyRemoval.Remove(store, Office, new Profiles().All());

        Assert.Contains("nothing to remove", result.Refusal, StringComparison.Ordinal);
        Assert.Empty(store.DeleteAttempts);
    }

    [Fact]
    public void NothingInTheAddInCallsTheRemoval()
    {
        // Q151 (a): built, and run nowhere. The one way in is OutlookTuningService's
        // RemoveEarlierPolicyValues, and nothing calls that - wiring it to a button or a startup is
        // the maintainer's request, and this test changes with it.
        string root = RepoPaths.RepoRoot();
        var sources = Directory.GetFiles(root, "*.cs", SearchOption.TopDirectoryOnly)
            .Concat(Directory.GetFiles(Path.Combine(root, "Services"), "*.cs", SearchOption.AllDirectories))
            .Concat(Directory.GetFiles(Path.Combine(root, "TaskPane"), "*.cs", SearchOption.AllDirectories))
            .ToList();

        var callsOfRemove = sources.Where(f => File.ReadAllText(f).Contains("EarlierPolicyRemoval.Remove(", StringComparison.Ordinal)).Select(Path.GetFileName).ToList();
        Assert.Equal(new[] { "OutlookTuningService.cs" }, callsOfRemove);

        int mentions = sources.Sum(f => CountOf(File.ReadAllText(f), "RemoveEarlierPolicyValues("));
        Assert.Equal(1, mentions); // its own declaration
    }

    private static int CountOf(string text, string needle)
    {
        int count = 0;
        for (int at = text.IndexOf(needle, StringComparison.Ordinal); at >= 0; at = text.IndexOf(needle, at + needle.Length, StringComparison.Ordinal))
            count++;
        return count;
    }
}
