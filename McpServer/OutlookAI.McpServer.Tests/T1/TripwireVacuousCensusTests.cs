// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A live run does not start when the count of mails could prove nothing by any mailbox: each one watched is the hub,
/// or one that tests may write to. The count would still run and print <c>0 failure(s)</c>, which could not have been
/// anything else and reads like a proof.
/// <para>
/// No setting turns this refusal off. It would take as much typing as the one that solves it: naming a mailbox as
/// bystander, for which an empty data file will do. The refusal says which of the two steps is needed.
/// </para>
/// <para>
/// All mailbox names are made up. Nothing here touches Outlook, a mailbox or a settings file.
/// </para>
/// </summary>
public sealed class TripwireVacuousCensusTests
{
    private const string Hub = "hub@example.test";
    private const string Identity = "other@example.test";
    private const string Bystander = "OutlookAI Bystander";
    private const string DelegateStore = "Someone Else";
    private const string NoFailableStore = "NO STORE THIS CENSUS WATCHES CAN PRODUCE A FAILURE";

    private static TripwireWatchReport Assess(LiveTestSettings settings)
    {
        return TripwireWatchSoundness.Assess(
            LiveStoreCountTripwire.WatchedStores(settings),
            LiveStoreWriteGuard.Build(settings),
            settings.BystanderStoreDisplayNames);
    }

    private static InvalidOperationException Refused(LiveTestSettings settings)
    {
        return Assert.Throws<InvalidOperationException>(
            () => TripwireWatchSoundness.Require(
                LiveStoreCountTripwire.WatchedStores(settings),
                LiveStoreWriteGuard.Build(settings),
                settings.BystanderStoreDisplayNames));
    }

    // -------------------------------------------------------------- the refusal

    [Fact]
    public void AHubWhoseOnlyCompanyIsTheIdentityGrantIsRefused()
    {
        // What a test machine with two data files has by default: the second one is watched, but the identity tests may
        // write to it, so a change there proves nothing.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
        };

        TripwireWatchReport report = Assess(settings);
        Assert.True(report.Sound, "nothing is declared, so nothing is contradicted");
        Assert.True(report.ProvesNothing);
        Assert.False(report.Usable);
        Assert.Equal(new[] { Identity }, report.Writable);
        Assert.Empty(report.Policed);

        string message = Refused(settings).Message;
        Assert.Contains("REFUSING to run the live tier", message, StringComparison.Ordinal);
        Assert.Contains(NoFailableStore, message, StringComparison.Ordinal);

        // One setting solves it here. Somebody who has a second mailbox is not told to make one.
        Assert.Contains("bystanderStoreDisplayNames", message, StringComparison.Ordinal);
        Assert.Contains(Identity, message, StringComparison.Ordinal);
        Assert.DoesNotContain("add a store to the Outlook profile", message, StringComparison.Ordinal);
    }

    [Fact]
    public void OneStoreThatIsAlsoTheHubIsRefusedAndToldHowToGetASecondStore()
    {
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub },
        };

        string message = Refused(settings).Message;
        Assert.Contains(NoFailableStore, message, StringComparison.Ordinal);

        // Who reads this is setting up a machine and has no source at hand: the steps, both settings by name, and where
        // the rest stands.
        Assert.Contains("add a store to the Outlook profile", message, StringComparison.Ordinal);
        Assert.Contains("expectedStoreDisplayNames", message, StringComparison.Ordinal);
        Assert.Contains("bystanderStoreDisplayNames", message, StringComparison.Ordinal);
        Assert.Contains("Docs/live-tier-on-the-vm.md section 1.3", message, StringComparison.Ordinal);
        Assert.Contains("Testbed/live-test-settings.example.json", message, StringComparison.Ordinal);
        Assert.Contains(Hub, message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheRefusalSaysOutrightThatNothingTurnsItOff()
    {
        // A setting that turned this off would take as much typing as the one that solves it, and leave the check off.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub },
        };

        Assert.Contains(
            "no setting that turns this refusal off", Refused(settings).Message, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ what lifts the refusal

    [Fact]
    public void DeclaringAStoreTheMachineAlreadyHasLiftsTheRefusal()
    {
        // The mailboxes of the refused case above, with one named as bystander.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
            BystanderStoreDisplayNames = new List<string> { Identity },
        };

        TripwireWatchReport report = TripwireWatchSoundness.Require(
            LiveStoreCountTripwire.WatchedStores(settings),
            LiveStoreWriteGuard.Build(settings),
            settings.BystanderStoreDisplayNames);

        Assert.True(report.Usable);
        Assert.False(report.ProvesNothing);
        Assert.Equal(new[] { Identity }, report.Policed);
        Assert.Empty(report.Writable);
        Assert.Null(report.Refusal());
    }

    [Fact]
    public void AnEmptyDeclarationDoesNotLiftIt()
    {
        // A key with nothing in it looks set and protects nothing.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
            BystanderStoreDisplayNames = new List<string> { "  ", string.Empty },
        };

        Assert.Contains(NoFailableStore, Refused(settings).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AProductionProfileWithADelegateMailboxIsNotRefused()
    {
        // No mailbox of a Production profile may be written to and all are watched, the hub included, so it needs no
        // bystander.
        LiveTestSettings settings = new()
        {
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore },
        };

        TripwireWatchReport report = TripwireWatchSoundness.Require(
            LiveStoreCountTripwire.WatchedStores(settings),
            LiveStoreWriteGuard.Build(settings),
            settings.BystanderStoreDisplayNames);

        Assert.True(report.Usable);
        Assert.Equal(new[] { Hub, Identity, DelegateStore }, report.Policed);
        Assert.Empty(report.Writable);
    }

    [Fact]
    public void TheRunbooksThreeStoreLayoutIsNotRefused()
    {
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity, Bystander },
            BystanderStoreDisplayNames = new List<string> { Bystander },
        };

        Assert.True(Assess(settings).Usable);
    }

    // ----------------------------------------------------- the gate cannot be made vacuous

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void RefusalAndUsableAlwaysAgree(bool declareBystander, bool haveSecondStore)
    {
        // Refusal() and Usable are two ways to say one thing. If one of them stops depending on the settings, they
        // differ here.
        List<string> stores = haveSecondStore
            ? new List<string> { Hub, Identity }
            : new List<string> { Hub };
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = stores,
            BystanderStoreDisplayNames = declareBystander && haveSecondStore
                ? new List<string> { Identity }
                : new List<string>(),
        };

        TripwireWatchReport report = Assess(settings);

        Assert.Equal(report.Usable, report.Refusal() == null);
        Assert.Equal(report.Sound && !report.ProvesNothing, report.Usable);
        Assert.Equal(declareBystander && haveSecondStore, report.Usable);
    }

    [Fact]
    public void BothFaultsAtOnceAreReportedInOneMessage()
    {
        // Here the hub is its own bystander: a contradiction, and nothing is left to prove anything by. One message
        // names both, so that the second fault does not take another live run to find.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub },
            BystanderStoreDisplayNames = new List<string> { Hub },
        };

        TripwireWatchReport report = Assess(settings);
        Assert.False(report.Sound);
        Assert.True(report.ProvesNothing);

        string message = Refused(settings).Message;
        Assert.Contains("designated test hub", message, StringComparison.Ordinal);
        Assert.Contains(NoFailableStore, message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheOneLineSummarySaysRefusedRatherThanReadingLikeAWarning()
    {
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub },
        };

        string described = Assess(settings).Describe();

        Assert.Contains("0 store(s) this census can fail on", described, StringComparison.Ordinal);
        Assert.Contains("REFUSED", described, StringComparison.Ordinal);
        Assert.Contains(NoFailableStore, described, StringComparison.Ordinal);
    }

    // --------------------------------------------------- the gate on the live entry point

    [Fact]
    public void TheLiveTripwireRefusesAVacuousConfigurationBeforeItAsksAboutOutlook()
    {
        // The real EnsureBaseline. No Outlook is needed, because the settings are judged before Outlook is asked
        // anything, and this holds that order too. The state of Outlook is forced to Hung, so that with another order
        // the test fails there and never touches Outlook.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
        };

        string? saved = Environment.GetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable);
        try
        {
            Environment.SetEnvironmentVariable(
                LiveOutlookPreflight.LivenessOverrideVariable, OutlookLivenessState.Hung.ToString());

            InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
                () => LiveStoreCountTripwire.EnsureBaseline(settings));

            Assert.Contains(NoFailableStore, ex.Message, StringComparison.Ordinal);
            Assert.False(LiveStoreCountTripwire.HasBaseline);
        }
        finally
        {
            Environment.SetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable, saved);
        }
    }
}
