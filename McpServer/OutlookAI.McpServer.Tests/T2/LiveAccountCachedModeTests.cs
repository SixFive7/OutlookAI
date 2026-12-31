// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The measurement behind Q145 (a), on the Exchange VM: what <see cref="AccountCachedMode"/> writes into an account's section of the
/// profile while Outlook runs is what Outlook goes by after its next start, and what its own Account Settings then shows. The offline
/// period was measured so on 2026-11-17, and the box "Download shared folders" (bit 0x800 of 0x6601) by this class on 2026-12-29.
/// <para>
/// <b>The test account alone.</b> It writes through <see cref="AccountCachedMode"/> with that account's address, and never through
/// <see cref="ExistingAccounts"/>, which sets every account of the profile and would reach the real mailbox beside it. That every
/// other account's values stayed as they were is checked after each step. No mail is read or written, and no mail leaves the PC that
/// the server does not have: the period goes to five years, or to All when it was that. Both values are put back at the end, through
/// Outlook's own restart again, and in any case in the registry.
/// </para>
/// <para>
/// It restarts Outlook twice and reads Outlook's dialog with <c>Testbed/guest/Measure-OfflineWindow.ps1 -Step Read</c>, so it runs
/// only when it is named: <c>-FilterSuffix '&amp;FullyQualifiedName~LiveAccountCachedModeTests'</c>.
/// </para>
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LiveAccountCachedModeTests
{
    private const string Scenario = "the measurement of an account's own offline settings, which ends and restarts Outlook";

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveAccountCachedModeTests(LiveQ149Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Account => _fixture.Run.HubAddress;

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "InteractiveDesktop")]
    public void WhatIsWrittenWhileOutlookRuns_IsWhatOutlookGoesByAfterItsNextStart()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        Assert.True(LiveOutlookRestart.EnsureWindowed(_fixture.Settings, Scenario, _output.WriteLine), "somebody is at the keyboard");
        var profile = new LiveProfileSectionRegistry(LiveOutlookRestart.DefaultProfileName() ?? throw new InvalidOperationException("no default Outlook profile"));
        AccountCaching before = Read(profile);
        Assert.True(before.IsCached, "the test account is not in Cached Exchange Mode, so there is nothing to measure");
        OfflinePeriod period = before.Period ?? throw new InvalidOperationException("the test account's offline period is not one of Outlook's eleven");
        bool box = before.SharedFolders!.Value;
        string others = LiveAccountSettings.OfTheOthers(profile, Account);
        OfflinePeriod fiveYears = OfflinePeriods.At(OfflinePeriods.IndexOf(60, 0));
        try
        {
            SetAndRestart(profile, period == fiveYears ? OfflinePeriods.All : fiveYears, !box, others);
            SetAndRestart(profile, period, box, others);
        }
        finally
        {
            AccountCachedModeResult back = AccountCachedMode.Write(profile, Account, period, box);
            _output.WriteLine("at the end the test account's settings are as they were: " + back.Outcome + " " + back.Message);
            Assert.True(back.Succeeded, back.Message);
        }
    }

    private void SetAndRestart(IProfileSectionRegistry profile, OfflinePeriod period, bool box, string others)
    {
        string wanted = LiveAccountSettings.Describe(period, box);
        AccountCachedModeResult written = AccountCachedMode.Write(profile, Account, period, box);
        Assert.True(written.Outcome == AccountCachedModeOutcome.Written, written.Outcome + ": " + written.Message);
        _output.WriteLine("written while Outlook runs: " + wanted);

        _fixture.ReleaseService();
        Assert.True(LiveOutlookRestart.Restart(_fixture.Settings, Scenario, _output.WriteLine) != null, "somebody is at the keyboard");
        AccountCaching now = Read(profile);
        Assert.Equal(wanted, LiveAccountSettings.Describe(now.Period, now.SharedFolders));
        Assert.Equal(others, LiveAccountSettings.OfTheOthers(profile, Account));

        Assert.Equal(wanted, LiveAccountSettings.WhatOutlookShows(Account, _output.WriteLine));
        LiveOutlookRestart.WaitUntilNobodyIsAtTheKeyboard();
        _output.WriteLine("after the restart, in the profile and in Outlook's own Account Settings: " + wanted);
    }

    private AccountCaching Read(IProfileSectionRegistry profile) => AccountCachedMode.Read(profile.ReadSections(), Account)
        ?? throw new InvalidOperationException("the profile holds no section of the test account's, or more than one");
}
