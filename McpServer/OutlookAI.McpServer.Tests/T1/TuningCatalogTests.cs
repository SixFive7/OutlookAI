using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which value lives in which key: the three keys of a group of Office settings (<see cref="OfficeSettingKeys"/>), and what
/// the add-in writes in them (<see cref="TuningCatalog"/>). A mistyped path is silent - the value lands in a key Outlook never
/// reads, and everything still compiles and answers - so the paths are spelled out here once more.
/// </summary>
public sealed class TuningCatalogTests
{
    private const string Office = "16.0";

    [Theory]
    [InlineData("16.0", @"Outlook\Cached Mode")]
    [InlineData("15.0", @"Outlook\Search")]
    [InlineData("17.0", @"Common\MailSettings")]
    public void AGroupsThreeKeys_CloudPolicyFirst_ThenGroupPolicy_ThenTheUsersOwn(string version, string group)
    {
        var keys = new OfficeSettingKeys(version, group);

        Assert.Equal(@"Software\Policies\Microsoft\Cloud\Office\" + version + @"\" + group, keys.CloudPolicy);
        Assert.Equal(@"Software\Policies\Microsoft\Office\" + version + @"\" + group, keys.GroupPolicy);
        Assert.Equal(@"Software\Microsoft\Office\" + version + @"\" + group, keys.User);
        Assert.Equal(new[] { keys.CloudPolicy, keys.GroupPolicy }, keys.Policies);
        Assert.Equal(new[] { keys.CloudPolicy, keys.GroupPolicy, keys.User }, keys.InOrder);
    }

    [Theory]
    [InlineData(null, null, null, null, null)]
    [InlineData(null, null, 3, 3, null)]
    [InlineData(null, 2, 3, 2, 2)]
    [InlineData(1, 2, 3, 1, 1)]
    [InlineData(0, 2, 3, 0, 0)]
    public void TheFirstKeyThatHoldsAValueDecides_AZeroToo(int? cloud, int? group, int? user, int? effective, int? byPolicy)
    {
        var keys = new OfficeSettingKeys(Office, @"Outlook\Cached Mode");
        var store = new FakeTuningStore();
        foreach ((string key, int? value) in new[] { (keys.CloudPolicy, cloud), (keys.GroupPolicy, group), (keys.User, user) })
        {
            if (value.HasValue)
            {
                store.Set(key, "Any", value.Value);
            }
        }

        Assert.Equal(effective, keys.Effective(store.ReadDword, "Any"));
        Assert.Equal(byPolicy, keys.ByPolicy(store.ReadDword, "Any"));
    }

    [Fact]
    public void TheWholeCatalog_EveryValueInTheUsersOwnKey()
    {
        const string outlook = @"Software\Microsoft\Office\16.0\Outlook\";
        string[] written = TuningCatalog.Entries(Office).Select(e => e.Id + " = " + e.KeyPath + "\\" + e.ValueName + " " + e.DefaultDesired).ToArray();

        Assert.Equal(new[]
        {
            "search.DisableServerAssistedSearch = " + outlook + @"Search\DisableServerAssistedSearch 1",
            "search.SearchResultsCap = " + outlook + @"Search\SearchResultsCap 0",
            "search.IncludeDeletedItems = " + outlook + @"Search\IncludeDeletedItems 1",
            "search.DefaultSearchScope = " + outlook + @"Search\DefaultSearchScope 2",
            "caching.user.SyncWindowSetting = " + outlook + @"Cached Mode\SyncWindowSetting 0",
            "caching.user.SyncWindowSettingDays = " + outlook + @"Cached Mode\SyncWindowSettingDays 0",
            "caching.user.DownloadSharedFolders = " + outlook + @"Cached Mode\DownloadSharedFolders 1",
            "caching.user.CacheOthersMail = " + outlook + @"Cached Mode\CacheOthersMail 1",
            "caching.user.DisableSyncSliderForSharedMailbox = " + outlook + @"Cached Mode\DisableSyncSliderForSharedMailbox 1",
            "ost.MaxLargeFileSize = " + outlook + @"PST\MaxLargeFileSize 102400",
            "ost.WarnLargeFileSize = " + outlook + @"PST\WarnLargeFileSize 96256",
        }, written);
    }

    /// <summary>The add-in writes the search setting and the server reports it, so both have to mean one value.</summary>
    [Fact]
    public void TheSearchSettingTheAddInWrites_IsTheOneTheServerReports()
    {
        TuningEntry written = TuningCatalog.Entries(OutlookProfileRegistry.OfficeVersion)[0];

        Assert.Equal(HealthReporting.DisableServerAssistedSearchValueName, written.ValueName);
        Assert.Equal(HealthReporting.OutlookSearchKeys.InOrder, written.Keys.InOrder);
    }

    [Theory]
    [InlineData(@"Outlook\Search", AddInServerContract.DisableServerAssistedSearchValueName, "search.DisableServerAssistedSearch")]
    [InlineData(@"Outlook\Search", "DefaultSearchScope", "search.DefaultSearchScope")]
    [InlineData(@"Outlook\Cached Mode", "DownloadSharedFolders", "caching.user.DownloadSharedFolders")]
    [InlineData(@"Outlook\PST", "MaxLargeFileSize", "ost.MaxLargeFileSize")]
    public void AValueAnOrganizationSets_IsLeftAlone_WhicheverGroupItIsIn(string group, string valueName, string entryId)
    {
        foreach (string policy in new OfficeSettingKeys(Office, group).Policies)
        {
            var store = new FakeTuningStore();
            store.Set(policy, valueName, 7);

            TuningReconcileResult result = TuningReconciler.Reconcile(store, TuningCatalog.Entries(Office), isStartup: true, new DateTime(2026, 12, 28, 12, 0, 0, DateTimeKind.Utc));

            Assert.Equal(new[] { entryId }, result.PolicyConflicts);
            Assert.False(store.Has(new OfficeSettingKeys(Office, group).User, valueName));
        }
    }
}
