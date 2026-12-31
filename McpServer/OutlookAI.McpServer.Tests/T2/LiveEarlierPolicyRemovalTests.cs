using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The settings an earlier OutlookAI locked unlock by themselves when Outlook starts (question 293), in a real Outlook with the add-in
/// on, on the Exchange VM. The test account's own settings say three days and no shared folders, so that unlocking alone would take
/// older mail off the PC; twelve such mails, made by the test, are still there after the unlock, a restart and five minutes.
/// <para>
/// <b>The real mailbox is never open in Outlook here, and its settings are not there to be changed.</b> The runner
/// (<c>Invoke-LiveTierOnGuest.ps1 -EarlierPolicy</c>, runbook section 4.24) makes an Outlook profile with the test account alone,
/// takes the VM's own profile away, copies the new one, so that the add-in has two profiles to go through, writes the policy, and turns
/// the add-in off, which this test turns on. It goes back to its checkpoint on every path, so nothing is put back here.
/// </para>
/// </summary>
[Collection(LiveCollections.SearchRepairs)]
[Trait("Category", "Live")]
public sealed class LiveEarlierPolicyRemovalTests
{
    /// <summary>The line the test writes when the gate of its collection holds it back.</summary>
    internal const string NotRunLine =
        "NOT RUN: that an earlier OutlookAI's policy unlocks at Outlook's start is shown only in a run that prepares it and selects this test alone, with "
        + "Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange -EarlierPolicy -Checkpoint <the machine's newest>.";

    private const string Scenario = "the unlock of an earlier OutlookAI's policy, which ends and restarts Outlook";
    private const string Profile = "OutlookAI-Policy";
    private static readonly string[] Profiles = { Profile, Profile + "-Copy" };
    private static readonly string Policy = CachedModeSettings.Keys().GroupPolicy;

    /// <summary>
    /// How long Outlook gets to take mail off the PC, with room to spare: an account set to three days had lost its older mail here
    /// within a minute, the restart included (T2/LiveOlderMailTests, 2026-12-29).
    /// </summary>
    private static readonly TimeSpan ToDropMail = TimeSpan.FromMinutes(5);

    private readonly LiveSearchRepairFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveEarlierPolicyRemovalTests(LiveSearchRepairFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task WhatAnEarlierOutlookAILocked_UnlocksWhenOutlookStarts_AndNoMailLeavesThePc()
    {
        if (!_fixture.Begin(_output, NotRunLine))
        {
            return;
        }

        Assert.True(_fixture.Settings.MachineProfile == LiveMachineProfile.ExchangeTestAccount && LiveOutlookRestart.DefaultProfileName() == Profile
            && new LiveProfileAccountRegistry().ReadProfiles().Names.Order(StringComparer.Ordinal).SequenceEqual(Profiles)
            && Equals(LoadBehavior(), 0), "this runs only as Invoke-LiveTierOnGuest.ps1 -EarlierPolicy prepares it");
        Assert.All(CachedModeSettings.CatalogEntries(), entry => Assert.Equal(entry.DefaultDesired, RawRegistryValues.Read(Policy, entry.ValueName)));

        LiveOlderMails older = new(Hub, _fixture.RunMarker, _output.WriteLine);
        older.Make();
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Folder, Scenario);
        foreach (string profile in Profiles)
        {
            AccountCachedModeResult written = AccountCachedMode.Write(new LiveProfileSectionRegistry(profile), Hub, OfflinePeriods.At(0), sharedFolders: false);
            Assert.True(written.Succeeded, written.Message);
        }

        string own = LiveAccountSettings.Describe(OfflinePeriods.At(0), false);
        Assert.Equal(new[] { own, own }, OwnSettings());
        RestartOutlook();
        _output.WriteLine("locked, the add-in off, every account's own setting at " + own + ": Outlook's Account Settings show "
            + LiveAccountSettings.WhatOutlookShows(Hub, _output.WriteLine));
        LiveOutlookRestart.WaitUntilNobodyIsAtTheKeyboard();
        IReadOnlyDictionary<string, int> mails = SettledCounts();
        Assert.Equal(LiveOlderMails.Count, older.Here());

        // The add-in on, as a person has it: the next start unlocks. What the accounts say is read at the first value that is gone.
        RawRegistryValues.Write(AddInServerContract.OutlookAddInRegistrationKeyPath, AddInServerContract.OutlookAddInLoadBehaviorValueName,
            AddInServerContract.OutlookAddInLoadAtStartup, RegistryValueKind.DWord);
        Task<string[]> atTheUnlock = Task.Run(() =>
        {
            SpinWait.SpinUntil(() => CachedModeSettings.ValueNames.Any(name => RawRegistryValues.Read(Policy, name) == null), TimeSpan.FromMinutes(10));
            return OwnSettings();
        });
        RestartOutlook();
        Assert.True(
            LiveOlderMails.Until(TimeSpan.FromMinutes(2), () => CachedModeSettings.ValueNames.All(name => RawRegistryValues.Read(Policy, name) == null) && Equals(RestartNeeded(), 1)),
            "Outlook started with the add-in on, and the policy still stands or no restart is asked for");
        string wanted = LiveAccountSettings.Describe(OfflinePeriods.All, true);
        Assert.Equal(new[] { wanted, wanted }, await atTheUnlock);
        _output.WriteLine("Outlook started with the add-in on: unlocked, both profiles' accounts at " + wanted + " by then, and a restart asked for");

        RestartOutlook();
        Assert.True(LiveOlderMails.Until(TimeSpan.FromMinutes(2), () => !Equals(RestartNeeded(), 1)), "the restart is still asked for after it");
        Assert.Equal(wanted, LiveAccountSettings.WhatOutlookShows(Hub, _output.WriteLine));
        LiveOutlookRestart.WaitUntilNobodyIsAtTheKeyboard();
        Thread.Sleep(ToDropMail);
        IReadOnlyDictionary<string, int> after = OutlookAsks.FolderCounts(Hub);
        string[] fewer = mails.Where(folder => !after.TryGetValue(folder.Key, out int now) || now < folder.Value)
            .Select(folder => folder.Key + ": " + folder.Value + ", now " + (after.TryGetValue(folder.Key, out int now) ? now : "gone")).ToArray();
        Assert.True(fewer.Length == 0, "folders that hold fewer mails than before: " + string.Join("; ", fewer));
        Assert.Equal(LiveOlderMails.Count, older.Here());
        _output.WriteLine("restarted: Outlook's Account Settings show " + wanted + "; " + ToDropMail.TotalMinutes + " minutes later the " + LiveOlderMails.Count
            + " mails of ten to three hundred days ago are all here, and no folder holds fewer of the " + mails.Values.Sum() + " items");
    }

    /// <summary>What each account that Outlook keeps on this PC says itself, in every profile: one in each.</summary>
    private static string[] OwnSettings() => Profiles
        .SelectMany(profile => ExistingAccounts.Of(profile).Read() ?? throw new InvalidOperationException("the accounts of a profile could not be read"))
        .Where(account => account.Caching?.IsCached == true)
        .Select(account => LiveAccountSettings.Describe(account.Caching!.Period, account.Caching.SharedFolders)).ToArray();

    private static object? LoadBehavior() =>
        RawRegistryValues.Read(AddInServerContract.OutlookAddInRegistrationKeyPath, AddInServerContract.OutlookAddInLoadBehaviorValueName);

    private static object? RestartNeeded() => RawRegistryValues.Read(TuningReconciler.TuningKeyPath, AddInServerContract.TuningRestartNeededValueName);

    private void RestartOutlook() =>
        Assert.True(LiveOutlookRestart.Restart(_fixture.Settings, Scenario, _output.WriteLine) != null, "somebody is at the keyboard");

    /// <summary>The folders' own counts once they stand still: a new profile's data file is still being filled at first.</summary>
    private IReadOnlyDictionary<string, int> SettledCounts()
    {
        IReadOnlyDictionary<string, int> last = OutlookAsks.FolderCounts(Hub);
        Assert.True(LiveOlderMails.Until(TimeSpan.FromMinutes(10), () =>
        {
            Thread.Sleep(30_000);
            IReadOnlyDictionary<string, int> before = last;
            last = OutlookAsks.FolderCounts(Hub);
            return last.Count == before.Count && last.All(folder => before.TryGetValue(folder.Key, out int count) && count == folder.Value);
        }), "the test account's folders were still being filled after ten minutes");
        return last;
    }
}
