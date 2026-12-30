using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What "Unlock these settings" does in a real Outlook, on the Exchange VM (question 293): an earlier OutlookAI's Cached Mode policy
/// holds every account at all mail, the test account's own settings say three days and no shared folders, and after the button and
/// a restart Outlook's own Account Settings show all mail and the box on, and no folder holds fewer mails than before.
/// <para>
/// <b>The real mailbox is never open in Outlook here.</b> The runner makes a second profile that holds the test account alone, and
/// writes the policy (<c>Invoke-LiveTierOnGuest.ps1 -EarlierPolicy</c>, runbook section 4.23). The button sets every account of
/// every profile, the real one in the first profile too: three numbers in this PC's registry, which no Outlook reads before they are
/// back. They are put back on every path and compared with what stood there; when they are not the same, no Outlook is started on that
/// profile, the run says so, and the next run there has to name -Checkpoint. Nothing in a mailbox is written.
/// </para>
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LiveEarlierPolicyRemovalTests
{
    private const string Scenario = "the removal of an earlier OutlookAI's policy, which ends and restarts Outlook";
    private const string Profile = "OutlookAI-Policy";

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

    private string Account => _fixture.Run.HubAddress;

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task UnlockedAndRestarted_OutlookKeepsAllMail_ThoughTheAccountsOwnSettingSaidThreeDays()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        string[] profiles = new LiveProfileAccountRegistry().ReadProfiles().Names.ToArray();
        Assert.True(_fixture.Settings.MachineProfile == LiveMachineProfile.ExchangeGuest && LiveOutlookRestart.DefaultProfileName() == Profile
            && profiles.Length == 2 && profiles.Contains(Profile), "this runs only as Invoke-LiveTierOnGuest.ps1 -EarlierPolicy prepares it");
        string policy = CachedModeSettings.Keys().GroupPolicy;
        Assert.All(CachedModeSettings.CatalogEntries(), entry => Assert.Equal(entry.DefaultDesired, RawRegistryValues.Read(policy, entry.ValueName)));
        Assert.True(LiveOutlookRestart.EnsureWindowed(_fixture.Settings, Scenario, _output.WriteLine), "somebody is at the keyboard");
        Assert.Equal(Profile, OutlookAsks.ProfileName());

        LiveProfileSectionRegistry own = new(Profile);
        string firstProfile = profiles.Single(name => name != Profile);
        Assert.True(Cached(firstProfile).Any(account => !ProfileAccountEntries.AddressEquals(account.Name, Account)), "the first profile holds no account "
            + "beside the test account, and what the button writes for one is part of this");
        LiveProfileSectionRegistry first = new(firstProfile);
        string firstBefore = LiveAccountSettings.OfAll(first);
        List<RawRegistryValues> before = WhatTheButtonChanges(first, own);
        try
        {
            AccountCachedModeResult written = AccountCachedMode.Write(own, Account, OfflinePeriods.At(0), sharedFolders: false);
            Assert.True(written.Succeeded, written.Message);
            RestartOutlook();
            Assert.Equal(LiveAccountSettings.Describe(OfflinePeriods.At(0), false), OwnSetting(own));
            _output.WriteLine("under the policy, with the account's own at " + OwnSetting(own) + ", Outlook's Account Settings show: "
                + LiveAccountSettings.WhatOutlookShows(Account, _output.WriteLine));
            LiveOutlookRestart.WaitUntilNobodyIsAtTheKeyboard();
            IReadOnlyDictionary<string, int> mails = SettledCounts();
            _output.WriteLine("the test account holds " + mails.Values.Sum() + " items; " + OldMails() + " mails in its Inbox, Sent Items and Deleted Items are "
                + "older than three days, and only those could show that Outlook takes mail off the PC");

            await PressTheButton();
            Assert.All(CachedModeSettings.ValueNames, name => Assert.Null(RawRegistryValues.Read(policy, name)));
            string wanted = LiveAccountSettings.Describe(OfflinePeriods.All, true);
            Assert.All(profiles.SelectMany(Cached).Select(account => LiveAccountSettings.Describe(account.Caching!.Period, account.Caching.SharedFolders)), said => Assert.Equal(wanted, said));

            RestartOutlook();
            Assert.Equal(wanted, OwnSetting(own));
            Assert.Equal(wanted, LiveAccountSettings.WhatOutlookShows(Account, _output.WriteLine));
            LiveOutlookRestart.WaitUntilNobodyIsAtTheKeyboard();
            Thread.Sleep(ToDropMail);
            IReadOnlyDictionary<string, int> after = OutlookAsks.FolderCounts(_fixture.Run.Hub);
            string[] fewer = mails.Where(folder => !after.TryGetValue(folder.Key, out int now) || now < folder.Value)
                .Select(folder => folder.Key + ": " + folder.Value + ", now " + (after.TryGetValue(folder.Key, out int now) ? now : "gone")).ToArray();
            Assert.True(fewer.Length == 0, "folders that hold fewer mails than before: " + string.Join("; ", fewer));
            _output.WriteLine("unlocked and restarted: Outlook's Account Settings show " + wanted + ", and no folder holds fewer mails " + ToDropMail.TotalMinutes + " minutes later");
        }
        finally
        {
            PutBack(before);
            Assert.True(LiveAccountSettings.OfAll(first) == firstBefore, "the settings in the first profile are not what they were, so no Outlook is started on "
                + "it: the next run on this machine has to name -Checkpoint");
            _output.WriteLine("at the end every setting is as it was, those of the accounts in the first profile read back and compared");
        }
    }

    /// <summary>Everything the button and the reconcile after it can change, first of all what the real account goes by.</summary>
    private static List<RawRegistryValues> WhatTheButtonChanges(params LiveProfileSectionRegistry[] profiles)
    {
        List<RawRegistryValues> found = profiles.SelectMany(profile => profile.ReadSections())
            .Where(section => section.Values.ContainsKey(AccountCachedMode.MonthsValueName))
            .Select(section => RawRegistryValues.Capture(section.Key, AccountCachedMode.MonthsValueName, AccountCachedMode.DaysValueName, AccountCachedMode.FlagsValueName))
            .ToList();
        List<TuningEntry> entries = TuningCatalog.Entries();
        string[] records = entries.Select(entry => entry.Id).Concat(CachedModeSettings.ValueNames.Select(name => CachedModeSettings.EarlierPolicyEntryIdPrefix + name)).ToArray();
        found.AddRange(entries.Select(entry => RawRegistryValues.Capture(entry.KeyPath, entry.ValueName)));
        found.Add(RawRegistryValues.Capture(CachedModeSettings.Keys().GroupPolicy, CachedModeSettings.ValueNames.ToArray()));
        found.Add(RawRegistryValues.Capture(TuningReconciler.DesiredKeyPath, records));
        found.Add(RawRegistryValues.Capture(TuningReconciler.AppliedKeyPath, records));
        found.Add(RawRegistryValues.Capture(TuningReconciler.TuningKeyPath, AddInServerContract.TuningRestartNeededValueName));
        return found;
    }

    /// <summary>The accounts of one profile that Outlook keeps on this PC.</summary>
    private static IEnumerable<ExistingAccount> Cached(string profile) =>
        (ExistingAccounts.Of(profile).Read() ?? throw new InvalidOperationException("the accounts of a profile could not be read")).Where(account => account.Caching?.IsCached == true);

    /// <summary>All of it, also when one of them does not go back.</summary>
    private void PutBack(List<RawRegistryValues> before)
    {
        foreach (RawRegistryValues values in before)
        {
            try
            {
                values.Restore();
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.SecurityException)
            {
                _output.WriteLine("a setting could not be put back (" + ex.GetType().Name + "); the checkpoint the run ends on has it as it was");
            }
        }
    }

    private void RestartOutlook()
    {
        Assert.True(LiveOutlookRestart.Restart(_fixture.Settings, Scenario, _output.WriteLine) != null, "somebody is at the keyboard");
        Assert.Equal(Profile, OutlookAsks.ProfileName());
    }

    private string OwnSetting(IProfileSectionRegistry profile)
    {
        AccountCaching? now = AccountCachedMode.Read(profile.ReadSections(), Account);
        return LiveAccountSettings.Describe(now?.Period, now?.SharedFolders);
    }

    /// <summary>OutlookAI Settings itself, opened beside Outlook, its button pressed and its question answered with Yes.</summary>
    private async Task PressTheButton()
    {
        (int exitCode, string said) = await StressProgram.Run(StressProgram.Net48, TimeSpan.FromMinutes(2), "settings-window", "unlock");
        _output.WriteLine(said);
        Assert.True(exitCode == 0, said);
        string[] boxes = said.Split("\r\n").Where(line => line.StartsWith("message: ", StringComparison.Ordinal)).ToArray();
        Assert.Collection(boxes,
            box => Assert.StartsWith("message: An earlier OutlookAI locked these settings", box, StringComparison.Ordinal),
            box => Assert.Equal("message: These settings are unlocked. Restart Outlook, so that it goes by them too.", box));
    }

    /// <summary>The folders' own counts once they stand still: a new profile's data file is still being filled at first.</summary>
    private IReadOnlyDictionary<string, int> SettledCounts()
    {
        LiveWaitBudget filling = LiveWaitBudget.OfSeconds(600);
        IReadOnlyDictionary<string, int> last = OutlookAsks.FolderCounts(_fixture.Run.Hub);
        while (true)
        {
            Thread.Sleep(30_000);
            IReadOnlyDictionary<string, int> now = OutlookAsks.FolderCounts(_fixture.Run.Hub);
            if (now.Count == last.Count && now.All(folder => last.TryGetValue(folder.Key, out int count) && count == folder.Value))
            {
                return now;
            }

            Assert.True(filling.HasTimeLeft, "the test account's folders were still being filled after ten minutes");
            last = now;
        }
    }

    private int OldMails() => new[] { 6, 5, 3 }.Sum(folder => OutlookAsks.ReceivedBefore(_fixture.Run.Hub, folder, DateTime.UtcNow.AddDays(-3)));
}
