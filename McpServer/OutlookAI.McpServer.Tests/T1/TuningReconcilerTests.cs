// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security;

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the add-in puts its Outlook settings in place (<c>TuningReconciler</c>), over a made-up registry
/// and with the add-in's own <see cref="TuningCatalog"/>.
/// <para>
/// A value that Windows refuses to write is passed over and listed in NeedsAdministrator, and every other value is
/// still written. What the run did is always written down, with LastReconcileUtc last. OutlookAI never asks for an
/// administrator: it writes only the person's own settings and nothing under <c>HKCU\Software\Policies</c>. A value
/// that Cloud Policy or Group Policy sets is left alone and listed in PolicyConflicts, which is found by reading both
/// policy keys. A number that OutlookAI does not offer is never written.
/// </para>
/// </summary>
public sealed class TuningReconcilerTests
{
    private const string SearchKey = @"Software\Microsoft\Office\16.0\Outlook\Search";
    private const string UserCachedModeKey = @"Software\Microsoft\Office\16.0\Outlook\Cached Mode";
    private const string GroupPolicyKey = @"Software\Policies\Microsoft\Office\16.0\Outlook\Cached Mode";
    private const string CloudPolicyKey = @"Software\Policies\Microsoft\Cloud\Office\16.0\Outlook\Cached Mode";
    private const string PstKey = @"Software\Microsoft\Office\16.0\Outlook\PST";
    private const string PoliciesRoot = @"Software\Policies";
    private static readonly DateTime Now = new DateTime(2026, 10, 3, 18, 30, 0, DateTimeKind.Utc);
    private const string NowText = "2026-10-03T18:30:00.0000000Z";

    private static readonly string[] CachingIds = CachedModeSettings.ValueNames.Select(n => "caching.user." + n).ToArray();
    private static readonly string[] PeriodIds = { "caching.user.SyncWindowSetting", "caching.user.SyncWindowSettingDays" };

    private static List<TuningEntry> Catalog() => TuningCatalog.Entries();

    /// <summary>A person without administrator rights, who can only read HKCU\Software\Policies.</summary>
    private static FakeRegistry NotElevated()
    {
        var store = new FakeRegistry();
        store.DeniedPrefixes.Add(PoliciesRoot);
        return store;
    }

    private static void AssertNothingWrittenUnderPolicies(FakeRegistry store) =>
        Assert.DoesNotContain(store.WriteAttempts, a => a.StartsWith(PoliciesRoot + "\\", StringComparison.OrdinalIgnoreCase));

    [Fact]
    public void NotElevated_EveryValueIsWritten_NoneUnderPolicies_AndNothingNeedsAnAdministrator()
    {
        FakeRegistry store = NotElevated();

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Empty(result.NeedsAdministrator);
        Assert.Empty(result.PolicyConflicts);
        Assert.Empty(result.NotOffered);
        Assert.Empty(result.Failed);
        Assert.All(Catalog(), e => Assert.True(store.Has(e.KeyPath, e.ValueName), e.Id + " must be written"));
        Assert.Equal(0, store.TryReadNumber(UserCachedModeKey, "SyncWindowSetting"));
        Assert.Equal(0, store.TryReadNumber(UserCachedModeKey, "SyncWindowSettingDays"));
        Assert.Equal(1, store.TryReadNumber(UserCachedModeKey, "DownloadSharedFolders"));
        Assert.Equal(1, store.TryReadNumber(UserCachedModeKey, "CacheOthersMail"));
        Assert.Equal(1, store.TryReadNumber(UserCachedModeKey, "DisableSyncSliderForSharedMailbox"));
        Assert.Equal(102400, store.TryReadNumber(PstKey, "MaxLargeFileSize"));
        AssertNothingWrittenUnderPolicies(store);
    }

    [Fact]
    public void TheBookkeepingIsAlwaysWritten_LastReconcileUtcLast()
    {
        FakeRegistry store = NotElevated();

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));
        Assert.Equal(NowText, result.LastReconcileUtc);
        Assert.Equal(1, store.TryReadNumber(TuningReconciler.TuningKeyPath, "RestartNeeded"));
        Assert.True(result.RestartNeeded, "eleven values were written under a running Outlook");
        Assert.True(store.Has(TuningReconciler.TuningKeyPath, "NeedsAdministrator"), "NeedsAdministrator is written every time, empty when there are none");
        Assert.Equal(string.Empty, store.TryReadText(TuningReconciler.TuningKeyPath, "NeedsAdministrator"));
        Assert.True(store.Has(TuningReconciler.TuningKeyPath, "PolicyConflicts"), "PolicyConflicts is written every time, empty when there are none");
        Assert.Equal(string.Empty, store.TryReadText(TuningReconciler.TuningKeyPath, "PolicyConflicts"));

        // The last write, so that whoever reads it can trust the rest.
        Assert.Equal(TuningReconciler.TuningKeyPath + "\\LastReconcileUtc", store.WriteAttempts.Last());
    }

    [Fact]
    public void ARefusedWrite_IsSkippedAndListed_AndEverythingAfterItIsStillApplied()
    {
        // Windows can refuse the person's own key too, by its permissions.
        var store = new FakeRegistry();
        store.DeniedPrefixes.Add(UserCachedModeKey);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(CachingIds, result.NeedsAdministrator);
        Assert.Empty(result.Failed);
        Assert.Equal(102400, store.TryReadNumber(PstKey, "MaxLargeFileSize"));
        Assert.Equal(96256, store.TryReadNumber(PstKey, "WarnLargeFileSize"));
        Assert.Equal(string.Join(";", CachingIds), store.TryReadText(TuningReconciler.TuningKeyPath, "NeedsAdministrator"));
        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));

        var applied = Catalog().Where(e => store.Has(TuningReconciler.AppliedKeyPath, e.Id)).Select(e => e.Id).ToList();
        Assert.Equal(6, applied.Count);
        Assert.Empty(applied.Intersect(CachingIds));
    }

    [Fact]
    public void ASecurityException_IsTheOtherFaceOfAccessDenied()
    {
        var store = new FakeRegistry();
        store.SecurityDeniedPrefixes.Add(UserCachedModeKey);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: false, Now);

        Assert.Equal(CachingIds, result.NeedsAdministrator);
        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));
    }

    [Fact]
    public void AnyOtherWriteFailure_SkipsThatValue_IsNotCalledNeedsAdministrator_AndTheWalkGoesOn()
    {
        var store = new FakeRegistry();
        store.BrokenPrefixes.Add(PstKey);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(new[] { "ost.MaxLargeFileSize", "ost.WarnLargeFileSize" }, result.Failed);
        Assert.Empty(result.NeedsAdministrator);
        Assert.Contains("IOException", result.Problem);
        Assert.Equal(0, store.TryReadNumber(UserCachedModeKey, "SyncWindowSetting"));
        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));
    }

    [Fact]
    public void TheFirstValuesOfTheCatalogRefused_StillLeaveTheOtherSevenWritten()
    {
        // The refusal stands at the start of the list here.
        var store = new FakeRegistry();
        store.DeniedPrefixes.Add(SearchKey);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(4, result.NeedsAdministrator.Count);
        Assert.Equal(7, Catalog().Count(e => store.Has(e.KeyPath, e.ValueName)));
        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));
    }

    [Fact]
    public void ABookkeepingWriteThatFails_DoesNotStopLastReconcileUtc()
    {
        var store = new FakeRegistry();
        store.BrokenValueNames.Add("PolicyConflicts");
        store.BrokenValueNames.Add("NeedsAdministrator");

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));
        Assert.Contains("IOException", result.Problem);
    }

    [Fact]
    public void SeedingTheAddInsOwnKeyFails_TheReconcileStillSaysWhenItRan()
    {
        var store = new FakeRegistry();
        store.DeniedPrefixes.Add(TuningReconciler.DesiredKeyPath);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Contains("UnauthorizedAccessException", result.Problem);
        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));
    }

    /// <summary>
    /// What a person chose did not come, which is not "nothing chosen": the default does not take its place, neither in the
    /// store nor in Outlook's settings, and the next run does what they chose.
    /// </summary>
    [Theory]
    [InlineData("caching.user.SyncWindowSetting", 12)]
    [InlineData("caching.user.CacheOthersMail", 0)]
    public void AChoiceThatCannotBeRead_IsNotReplacedByTheDefault(string id, int chosen)
    {
        var store = new FakeRegistry();
        store.Set(TuningReconciler.DesiredKeyPath, id, chosen);
        string name = id.Substring("caching.user.".Length);
        store.RefusesRead = (key, value) => key == TuningReconciler.DesiredKeyPath && value == id ? new UnauthorizedAccessException("denied") : null;

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Contains("UnauthorizedAccessException", result.Problem);
        store.RefusesRead = (_, _) => null;
        Assert.Equal(chosen, store.TryReadNumber(TuningReconciler.DesiredKeyPath, id));
        Assert.Null(store.TryReadNumber(UserCachedModeKey, name));
        Assert.Equal(NowText, store.TryReadText(TuningReconciler.TuningKeyPath, "LastReconcileUtc"));

        Assert.Empty(TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now).Problem);
        Assert.Equal(chosen, store.TryReadNumber(UserCachedModeKey, name));
    }

    // ===== a value that a policy sets is left alone =====

    [Theory]
    [InlineData(GroupPolicyKey)]
    [InlineData(CloudPolicyKey)]
    public void AValueAPolicySets_IsNotWritten_AndIsListedAsAPolicyConflict(string policyKey)
    {
        FakeRegistry store = NotElevated();
        store.Set(policyKey, "CacheOthersMail", 0); // the organization says: no shared mail offline

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(new[] { "caching.user.CacheOthersMail" }, result.PolicyConflicts);
        Assert.False(store.Has(UserCachedModeKey, "CacheOthersMail"), "the user's own value under a policy is left as it was");
        Assert.False(store.Has(TuningReconciler.AppliedKeyPath, "caching.user.CacheOthersMail"));
        Assert.Equal(0, store.TryReadNumber(policyKey, "CacheOthersMail"));
        Assert.Equal("caching.user.CacheOthersMail", store.TryReadText(TuningReconciler.TuningKeyPath, "PolicyConflicts"));
        // Everything else is still written, and nothing under Policies.
        Assert.Equal(1, store.TryReadNumber(UserCachedModeKey, "DownloadSharedFolders"));
        Assert.Equal(0, store.TryReadNumber(UserCachedModeKey, "SyncWindowSetting"));
        Assert.Empty(result.NeedsAdministrator);
        AssertNothingWrittenUnderPolicies(store);
    }

    [Theory]
    [InlineData(GroupPolicyKey, "SyncWindowSetting", 12)]
    [InlineData(GroupPolicyKey, "SyncWindowSettingDays", 7)]
    [InlineData(CloudPolicyKey, "SyncWindowSetting", 3)]
    [InlineData(CloudPolicyKey, "SyncWindowSettingDays", 14)]
    public void EitherHalfOfTheOfflinePeriodSetByAPolicy_LeavesTheWholePeriodAlone(string policyKey, string valueName, int value)
    {
        FakeRegistry store = NotElevated();
        store.Set(policyKey, valueName, value);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(PeriodIds, result.PolicyConflicts);
        Assert.False(store.Has(UserCachedModeKey, "SyncWindowSetting"));
        Assert.False(store.Has(UserCachedModeKey, "SyncWindowSettingDays"));
        Assert.Equal(1, store.TryReadNumber(UserCachedModeKey, "DisableSyncSliderForSharedMailbox"));
        AssertNothingWrittenUnderPolicies(store);
    }

    [Fact]
    public void AnOrganizationsPolicySetBeforeOutlookAIEverRan_IsRecognisedAtOnce_NotOverwritten()
    {
        // The policy was there before OutlookAI ever wrote a value. This person may write under Policies, and still
        // nothing is written there.
        var store = new FakeRegistry();
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12);
        store.Set(GroupPolicyKey, "SyncWindowSettingDays", 0);

        TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(12, store.TryReadNumber(GroupPolicyKey, "SyncWindowSetting"));
        AssertNothingWrittenUnderPolicies(store);
    }

    [Fact]
    public void AnEarlierOutlookAIsPolicyValues_AreLeftAlone_AndTheirRecordsKept()
    {
        // OutlookAI 3.0.0.319 to 3.1.0.325 wrote these five as Group Policy, and noted them in
        // Tuning\Applied\caching.policy.*. They stay as they are.
        FakeRegistry store = NotElevated();
        int[] values = { 0, 0, 1, 1, 1 };
        string[] names = CachedModeSettings.ValueNames.ToArray();
        for (int i = 0; i < names.Length; i++)
        {
            store.Set(GroupPolicyKey, names[i], values[i]);
            store.Set(TuningReconciler.AppliedKeyPath, "caching.policy." + names[i], values[i]);
        }

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(CachingIds, result.PolicyConflicts);
        Assert.All(names, n => Assert.False(store.Has(UserCachedModeKey, n)));
        for (int i = 0; i < names.Length; i++)
        {
            Assert.Equal(values[i], store.TryReadNumber(GroupPolicyKey, names[i]));
            Assert.Equal(values[i], store.TryReadNumber(TuningReconciler.AppliedKeyPath, "caching.policy." + names[i]));
        }
        AssertNothingWrittenUnderPolicies(store);
        Assert.Empty(store.DeleteAttempts);
    }

    [Fact]
    public void OnceThePolicyGoes_TheNextReconcileWritesTheUsersOwnValue()
    {
        FakeRegistry store = NotElevated();
        store.Set(GroupPolicyKey, "DisableSyncSliderForSharedMailbox", 0);
        TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);
        Assert.False(store.Has(UserCachedModeKey, "DisableSyncSliderForSharedMailbox"));

        store.Unset(GroupPolicyKey, "DisableSyncSliderForSharedMailbox"); // the organization withdrew it
        TuningReconcileResult second = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now.AddMinutes(5));

        Assert.Empty(second.PolicyConflicts);
        Assert.Equal(1, store.TryReadNumber(UserCachedModeKey, "DisableSyncSliderForSharedMailbox"));
        Assert.True(second.WroteAny);
    }

    [Fact]
    public void TheSnapshot_ReadsSetByPolicyNow_NotFromTheLastReconcile()
    {
        FakeRegistry store = NotElevated();
        TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);
        store.Set(CloudPolicyKey, "DownloadSharedFolders", 0); // a Cloud Policy arrived since

        TuningSnapshot snap = TuningReconciler.ReadSnapshot(store, Catalog());

        Assert.Equal(new[] { "DownloadSharedFolders" }, snap.Values.Where(v => v.SetByPolicy).Select(v => v.Entry.ValueName));
    }

    /// <summary>The window's one line for a group: plain words, and no registry names.</summary>
    [Fact]
    public void AGroupInOneLine()
    {
        const string GroupPolicySearchKey = @"Software\Policies\Microsoft\Office\16.0\Outlook\Search";
        var store = new FakeRegistry();
        string Line() => TuningReconciler.DescribeGroup(TuningReconciler.ReadSnapshot(store, Catalog()), TuningReconciler.GroupSearch);
        string[] names = Catalog().Where(e => e.GroupId == TuningReconciler.GroupSearch).Select(e => e.ValueName).ToArray();

        Assert.Equal("Not in place yet. Apply now sets it.", Line());
        TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);
        Assert.Equal("In place.", Line());
        store.Set(GroupPolicySearchKey, names[0], 0);
        Assert.Equal("In place. Your organization sets a part of it, and OutlookAI leaves that alone.", Line());
        Assert.All(names, name => store.Set(GroupPolicySearchKey, name, 0));
        Assert.Equal("Your organization sets this, and OutlookAI leaves it alone.", Line());

        Assert.All(names, name => store.Unset(GroupPolicySearchKey, name));
        store.Set(TuningReconciler.TuningKeyPath, TuningReconciler.ToggleName(TuningReconciler.GroupSearch), 0);
        Assert.Equal("OutlookAI does not look after this.", Line());
    }

    [Fact]
    public void AGroupWindowsRefused_SaysSo()
    {
        var store = new FakeRegistry();
        store.DeniedPrefixes.Add(SearchKey);
        TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal("Windows refused the change.", TuningReconciler.DescribeGroup(TuningReconciler.ReadSnapshot(store, Catalog()), TuningReconciler.GroupSearch));
    }

    // ===== only values that OutlookAI offers are written =====

    [Theory]
    [InlineData(18, 0)]
    [InlineData(12, 7)]
    [InlineData(0, 1)]
    [InlineData(120, 0)]
    public void AnOfflinePeriodThatIsNotOneOfTheEleven_IsNeverWritten(int months, int days)
    {
        var store = new FakeRegistry();
        store.Set(TuningReconciler.DesiredKeyPath, "caching.user.SyncWindowSetting", months);
        store.Set(TuningReconciler.DesiredKeyPath, "caching.user.SyncWindowSettingDays", days);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(PeriodIds, result.NotOffered);
        Assert.False(store.Has(UserCachedModeKey, "SyncWindowSetting"));
        Assert.False(store.Has(UserCachedModeKey, "SyncWindowSettingDays"));
        Assert.Equal(1, store.TryReadNumber(UserCachedModeKey, "CacheOthersMail"));
    }

    [Theory]
    [InlineData(36, 0)]
    [InlineData(60, 0)]
    [InlineData(0, 14)]
    public void EveryOneOfTheElevenIsWrittenAsItsPair(int months, int days)
    {
        var store = new FakeRegistry();
        store.Set(TuningReconciler.DesiredKeyPath, "caching.user.SyncWindowSetting", months);
        store.Set(TuningReconciler.DesiredKeyPath, "caching.user.SyncWindowSettingDays", days);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Empty(result.NotOffered);
        Assert.Equal(months, store.TryReadNumber(UserCachedModeKey, "SyncWindowSetting"));
        Assert.Equal(days, store.TryReadNumber(UserCachedModeKey, "SyncWindowSettingDays"));
    }

    [Fact]
    public void ASwitchDesiredAsAnythingButOneOrZero_IsNeverWritten()
    {
        var store = new FakeRegistry();
        store.Set(TuningReconciler.DesiredKeyPath, "caching.user.DownloadSharedFolders", 2);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Equal(new[] { "caching.user.DownloadSharedFolders" }, result.NotOffered);
        Assert.False(store.Has(UserCachedModeKey, "DownloadSharedFolders"));
    }

    // ===== groups, restarts and a second run =====

    [Fact]
    public void AGroupThatIsOff_IsNeitherWrittenNorFlagged()
    {
        FakeRegistry store = NotElevated();
        store.Set(TuningReconciler.TuningKeyPath, "Initialized", 1);
        store.Set(TuningReconciler.TuningKeyPath, "CachingEnabled", 0);
        store.Set(GroupPolicyKey, "SyncWindowSetting", 12);

        TuningReconcileResult result = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);

        Assert.Empty(result.NeedsAdministrator);
        Assert.Empty(result.PolicyConflicts);
        Assert.False(store.Has(UserCachedModeKey, "SyncWindowSetting"));
        Assert.Equal(102400, store.TryReadNumber(PstKey, "MaxLargeFileSize"));
    }

    [Fact]
    public void AMidSessionReconcileNeverClearsRestartNeeded_AStartupThatWritesNothingDoes()
    {
        var store = new FakeRegistry();
        TuningReconciler.Reconcile(store, Catalog(), isStartup: false, Now);
        Assert.Equal(1, store.TryReadNumber(TuningReconciler.TuningKeyPath, "RestartNeeded"));

        TuningReconciler.Reconcile(store, Catalog(), isStartup: false, Now);
        Assert.Equal(1, store.TryReadNumber(TuningReconciler.TuningKeyPath, "RestartNeeded"));

        TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);
        Assert.Equal(0, store.TryReadNumber(TuningReconciler.TuningKeyPath, "RestartNeeded"));
    }

    [Fact]
    public void AValueInEffect_IsRecordedAsApplied_AndNotWrittenAgain()
    {
        var store = new FakeRegistry();
        TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now);
        store.Writes.Clear();

        TuningReconcileResult second = TuningReconciler.Reconcile(store, Catalog(), isStartup: true, Now.AddMinutes(5));

        Assert.False(second.WroteAny);
        Assert.False(second.RestartNeeded, "a startup that writes nothing clears the flag");
        Assert.Equal(11, Catalog().Count(e => store.Has(TuningReconciler.AppliedKeyPath, e.Id)));
        Assert.DoesNotContain(store.WriteAttempts, a => Catalog().Any(e => a == e.KeyPath + "\\" + e.ValueName));
    }

    [Fact]
    public void AccessDenied_IsExactlyUnauthorizedAccessOrSecurity()
    {
        Assert.True(TuningReconciler.IsAccessDenied(new UnauthorizedAccessException()));
        Assert.True(TuningReconciler.IsAccessDenied(new SecurityException()));
        Assert.False(TuningReconciler.IsAccessDenied(new IOException()));
        Assert.False(TuningReconciler.IsAccessDenied(new InvalidOperationException()));
    }

    [Theory]
    [InlineData("", new string[0])]
    [InlineData("a", new[] { "a" })]
    [InlineData("a;b", new[] { "a", "b" })]
    [InlineData(";a;;b;", new[] { "a", "b" })]
    [InlineData("a;a;b", new[] { "a", "b" })]
    public void IdLists_DropEmptiesAndDuplicates(string raw, string[] expected)
    {
        Assert.Equal(expected, TuningReconciler.ParseIdList(raw));
        Assert.Equal(raw.Length == 0 ? string.Empty : string.Join(";", expected), TuningReconciler.JoinIdList(TuningReconciler.ParseIdList(raw)));
    }
}
