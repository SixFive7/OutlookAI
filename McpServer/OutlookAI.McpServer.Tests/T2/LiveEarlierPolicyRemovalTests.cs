// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The settings an earlier OutlookAI locked unlock by themselves when Outlook starts (question 293), in a real Outlook with the add-in
/// on, on the Exchange VM. The test account's own settings say three days and no shared folders, so that unlocking alone would take
/// older mail off the PC; it is all still there after the unlock, a restart and five minutes.
/// <para>
/// <b>The real mailbox is never open in Outlook here, and its settings are not there to be changed.</b> The runner
/// (<c>Invoke-LiveTierOnGuest.ps1 -EarlierPolicy</c>, runbook section 4.24) makes an Outlook profile with the test account alone,
/// takes the VM's own profile away, copies the new one, so that the add-in has two profiles to go through, writes the policy, and turns
/// the add-in off, which this test turns on. It goes back to its checkpoint on every path, so nothing is put back here. Nothing in a
/// mailbox is written, so the older mail is what the test account holds already: with nobody else's mailbox in the profile, the count
/// tripwire has only the test account to watch, and it refuses a run that may write there.
/// </para>
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LiveEarlierPolicyRemovalTests
{
    private const string Scenario = "the unlock of an earlier OutlookAI's policy, which ends and restarts Outlook";
    private const string Profile = "OutlookAI-Policy";
    private static readonly string[] Profiles = { Profile, Profile + "-Copy" };
    private static readonly string Policy = CachedModeSettings.Keys().GroupPolicy;

    /// <summary>
    /// How long Outlook gets to take mail off the PC, with room to spare: an account set to three days had lost its older mail here
    /// within a minute, the restart included (T2/LiveOlderMailTests, 2026-12-29).
    /// </summary>
    private static readonly TimeSpan ToDropMail = TimeSpan.FromMinutes(5);

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveEarlierPolicyRemovalTests(LiveQ149Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Run.Hub;

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task WhatAnEarlierOutlookAILocked_UnlocksWhenOutlookStarts_AndNoMailLeavesThePc()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        Assert.True(_fixture.Settings.MachineProfile == LiveMachineProfile.ExchangeGuest && LiveOutlookRestart.DefaultProfileName() == Profile
            && new LiveProfileAccountRegistry().ReadProfiles().Names.Order(StringComparer.Ordinal).SequenceEqual(Profiles)
            && Equals(LoadBehavior(), 0), "this runs only as Invoke-LiveTierOnGuest.ps1 -EarlierPolicy prepares it");
        Assert.All(CachedModeSettings.CatalogEntries(), entry => Assert.Equal(entry.DefaultDesired, RawRegistryValues.Read(Policy, entry.ValueName)));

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
        int old = OldMails();
        _output.WriteLine("the test account holds " + mails.Values.Sum() + " items, and " + old + " of its mails are older than three days");
        Assert.True(old > 0, "no mail there is older than three days, so this could not show that Outlook takes mail off the PC");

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
            SpinWait.SpinUntil(() => CachedModeSettings.ValueNames.All(name => RawRegistryValues.Read(Policy, name) == null) && Equals(RestartNeeded(), 1), TimeSpan.FromMinutes(2)),
            "Outlook started with the add-in on, and the policy still stands or no restart is asked for");
        string wanted = LiveAccountSettings.Describe(OfflinePeriods.All, true);
        Assert.Equal(new[] { wanted, wanted }, await atTheUnlock);
        _output.WriteLine("Outlook started with the add-in on: unlocked, both profiles' accounts at " + wanted + " by then, and a restart asked for");

        RestartOutlook();
        Assert.True(SpinWait.SpinUntil(() => !Equals(RestartNeeded(), 1), TimeSpan.FromMinutes(2)), "the restart is still asked for after it");
        Assert.Equal(wanted, LiveAccountSettings.WhatOutlookShows(Hub, _output.WriteLine));
        LiveOutlookRestart.WaitUntilNobodyIsAtTheKeyboard();
        Thread.Sleep(ToDropMail);
        IReadOnlyDictionary<string, int> after = OutlookAsks.FolderCounts(Hub);
        string[] fewer = mails.Where(folder => !after.TryGetValue(folder.Key, out int now) || now < folder.Value)
            .Select(folder => folder.Key + ": " + folder.Value + ", now " + (after.TryGetValue(folder.Key, out int now) ? now : "gone")).ToArray();
        Assert.True(fewer.Length == 0, "folders that hold fewer mails than before: " + string.Join("; ", fewer));
        Assert.True(OldMails() >= old, "of the " + old + " older mails, " + OldMails() + " are still here");
        _output.WriteLine("restarted: Outlook's Account Settings show " + wanted + ", and " + ToDropMail.TotalMinutes + " minutes later no folder holds fewer items and the "
            + old + " older mails are still here");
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
        for (int tries = 0; tries < 20; tries++)
        {
            Thread.Sleep(30_000);
            IReadOnlyDictionary<string, int> before = last;
            last = OutlookAsks.FolderCounts(Hub);
            if (last.Count == before.Count && last.All(folder => before.TryGetValue(folder.Key, out int count) && count == folder.Value))
            {
                return last;
            }
        }

        throw new InvalidOperationException("the test account's folders were still being filled after ten minutes");
    }

    /// <summary>The mails of its Inbox, Sent Items and Deleted Items that an account set to three days would lose.</summary>
    private int OldMails() => new[] { 6, 5, 3 }.Sum(folder => OutlookAsks.ReceivedBefore(Hub, folder, DateTime.UtcNow.AddDays(-3)));
}
