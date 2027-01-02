// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A bystander is a mailbox that the live tests watch and never write to, so that every change in it is a fault. The
/// count of mails before and after a run proves something only by such a mailbox. It has to stand in the list of
/// expected mailboxes to be watched, and that list also lets the identity tests make and delete drafts. So these tests
/// hold that the word "bystander" wins over every permission, and that a run whose settings contradict themselves does
/// not start.
/// <para>
/// All mailbox names are made up. Nothing here touches Outlook, a mailbox or a settings file.
/// </para>
/// </summary>
public sealed class TripwireBystanderStoreTests
{
    private const string Hub = "hub@example.test";
    private const string Identity = "other@example.test";
    private const string Bystander = "OutlookAI Bystander";
    private const string DelegateStore = "Someone Else";

    /// <summary>
    /// The settings of a test machine with three mailboxes. The bystander stands in the list of expected mailboxes too.
    /// </summary>
    private static LiveTestSettings VmSettings()
    {
        return new LiveTestSettings
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity, Bystander },
            BystanderStoreDisplayNames = new List<string> { Bystander },
        };
    }

    // ------------------------------------------------------- the allowlist's bystander tier

    [Theory]
    [InlineData(StoreWriteKind.Send)]
    [InlineData(StoreWriteKind.Draft)]
    [InlineData(StoreWriteKind.Delete)]
    [InlineData(StoreWriteKind.Move)]
    [InlineData(StoreWriteKind.Folder)]
    public void ABystanderIsDeniedEveryKindOfWrite(StoreWriteKind kind)
    {
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(VmSettings());

        Assert.True(allowlist.IsBystander(Bystander));
        Assert.False(allowlist.IsAllowed(Bystander, kind));
        InvalidOperationException ex =
            Assert.Throws<InvalidOperationException>(() => allowlist.Assert(Bystander, kind, "unit"));
        Assert.Contains("REFUSING", ex.Message, StringComparison.Ordinal);
        Assert.Contains("BYSTANDER", ex.Message, StringComparison.Ordinal);
        Assert.Contains(Bystander, ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheBystanderDeclarationBeatsTheIdentityDraftGrant()
    {
        // It comes with the permission of the identity tests, because it stands in the list of expected mailboxes. The
        // bystander has to be looked at first.
        StoreWriteAllowlist allowlist = new(
            Hub,
            identityDraftStores: new[] { Identity, Bystander },
            knownReadOnlyStores: null,
            bystanderStores: new[] { Bystander });

        Assert.False(allowlist.IsAllowed(Bystander, StoreWriteKind.Draft));
        Assert.False(allowlist.IsAllowed(Bystander, StoreWriteKind.Delete));

        // The permission still holds for the other one.
        Assert.True(allowlist.IsAllowed(Identity, StoreWriteKind.Draft));
        Assert.True(allowlist.IsAllowed(Identity, StoreWriteKind.Delete));
    }

    [Fact]
    public void TheGuardCarriesTheDeclarationFromTheSettingsFileIntoTheAllowlist()
    {
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(VmSettings());

        Assert.Contains(Bystander, allowlist.Bystanders);
        Assert.False(allowlist.IsAllowed(Bystander, StoreWriteKind.Draft));
        Assert.True(allowlist.IsAllowed(Identity, StoreWriteKind.Draft));
        Assert.True(allowlist.IsAllowed(Hub, StoreWriteKind.Folder));
    }

    [Fact]
    public void BystanderNamesMatchCaseInsensitivelyAndBlankEntriesAreIgnored()
    {
        StoreWriteAllowlist allowlist = new(
            Hub, identityDraftStores: new[] { Identity }, knownReadOnlyStores: null,
            bystanderStores: new[] { "OUTLOOKAI BYSTANDER", "  ", string.Empty });

        Assert.False(allowlist.IsAllowed(Bystander, StoreWriteKind.Draft));
        Assert.True(allowlist.IsBystander("outlookai bystander"));
        Assert.Single(allowlist.Bystanders);
    }

    [Fact]
    public void ThePlansForTheIdentityMailbox_OnADataFileGuestAlone_CoverItsContactsAndItsTestFolders()
    {
        LiveTestSettings settings = VmSettings();
        Assert.Equal(new[] { Identity }, LiveStoreCountTripwire.TestContactStores(settings));
        Assert.Equal(
            new[] { Hub, Identity },
            ArtifactSweepPolicy.Assess(settings).Steps.Where(s => s.MayRemoveFolders).Select(s => s.Store));

        settings.MachineProfile = LiveMachineProfile.ExchangeTestAccount;
        Assert.Empty(LiveStoreCountTripwire.TestContactStores(settings));
        Assert.Equal(new[] { Hub }, ArtifactSweepPolicy.Assess(settings).Steps.Where(s => s.MayRemoveFolders).Select(s => s.Store));

        settings.MachineProfile = LiveMachineProfile.Production;
        Assert.Empty(LiveStoreCountTripwire.TestContactStores(settings));
        Assert.DoesNotContain(ArtifactSweepPolicy.Assess(settings).Steps, s => s.MayRemoveFolders);
    }

    // ------------------------------------------- which stores the identity tests may draft in

    [Fact]
    public void TheIdentityAccountsAreTheStoresTheAllowlistWouldActuallyLetADraftInto()
    {
        // LivePhase4Fixture.IdentityAccounts is this call. Taken from the settings alone, the list would hold a mailbox
        // that may not be written to, and the test would end at the write guard in the middle of a run.
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(VmSettings());

        IReadOnlyList<string> accounts = allowlist.IdentityAccountsAmong(
            new[] { Hub, Identity, Bystander, Identity });

        Assert.Equal(new[] { Identity }, accounts);
    }

    [Fact]
    public void WithNoBystanderDeclaredTheIdentityAccountsAreUnchanged()
    {
        // Two live tests make a draft, never shown, in every account but the hub, and delete it again. A test machine
        // without a bystander allows that in each of them. A Production profile allows nothing at all
        // (StoreWriteAllowlistTests).
        LiveTestSettings guest = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity, "third@example.test" },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore },
        };

        IReadOnlyList<string> accounts = LiveStoreWriteGuard.Build(guest)
            .IdentityAccountsAmong(guest.ExpectedStoreDisplayNames);

        Assert.Equal(new[] { Identity, "third@example.test" }, accounts);
    }

    // ---------------------------------------------------------------- the watched set

    [Fact]
    public void TheCensusWatchesEveryDeclaredBystanderEvenOneNoOtherListNames()
    {
        LiveTestSettings settings = new()
        {
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore },
            BystanderStoreDisplayNames = new List<string> { Bystander },
        };

        IReadOnlyList<string> watched = LiveStoreCountTripwire.WatchedStores(settings);

        Assert.Equal(new[] { Hub, Identity, DelegateStore, Bystander }, watched);
    }

    [Fact]
    public void ABystanderAlreadyAmongThePrimariesIsWatchedOnce()
    {
        IReadOnlyList<string> watched = LiveStoreCountTripwire.WatchedStores(VmSettings());

        Assert.Equal(new[] { Hub, Identity, Bystander }, watched);
    }

    // ----------------------------------------------------------------- the soundness gate

    [Fact]
    public void AConsistentThreeStoreLayoutIsSound()
    {
        LiveTestSettings settings = VmSettings();

        TripwireWatchReport report = TripwireWatchSoundness.Require(
            LiveStoreCountTripwire.WatchedStores(settings),
            LiveStoreWriteGuard.Build(settings),
            settings.BystanderStoreDisplayNames);

        Assert.True(report.Sound);
        Assert.Equal(new[] { Bystander }, report.Bystanders);
        Assert.Equal(new[] { Bystander }, report.Policed);
        Assert.Equal(new[] { Identity }, report.Writable);
        Assert.False(report.ProvesNothing);
        Assert.Null(report.Refusal());
    }

    [Fact]
    public void AWatchedStoreTheSuiteMayWriteToIsRefusedWhenItWasDeclaredABystander()
    {
        // An allowlist made without the bystanders: it allows drafts and deletes there, and the check has to refuse.
        LiveTestSettings settings = VmSettings();
        StoreWriteAllowlist unfixed = new(
            settings.TestHubStoreDisplayName,
            settings.ExpectedStoreDisplayNames,
            settings.ExpectedDelegateStoreDisplayNames);

        TripwireWatchReport report = TripwireWatchSoundness.Assess(
            LiveStoreCountTripwire.WatchedStores(settings), unfixed, settings.BystanderStoreDisplayNames);

        Assert.False(report.Sound);
        Assert.Contains(Bystander, report.Writable);
        Assert.DoesNotContain(Bystander, report.Policed);

        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
            () => TripwireWatchSoundness.Require(
                LiveStoreCountTripwire.WatchedStores(settings), unfixed, settings.BystanderStoreDisplayNames));
        Assert.Contains("REFUSING to run the live tier", ex.Message, StringComparison.Ordinal);
        Assert.Contains(Bystander, ex.Message, StringComparison.Ordinal);
        Assert.Contains("draft, delete", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHubDeclaredItsOwnBystanderIsRefusedRatherThanResolved()
    {
        // IsAllowed answers for the hub first, whatever else the settings say of it. So the check asks the allowlist
        // what it allows, and does not go by the lists it was made from.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub },
            BystanderStoreDisplayNames = new List<string> { Hub },
        };
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);

        Assert.True(allowlist.IsAllowed(Hub, StoreWriteKind.Send));
        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
            () => TripwireWatchSoundness.Require(
                LiveStoreCountTripwire.WatchedStores(settings), allowlist, settings.BystanderStoreDisplayNames));
        Assert.Contains("designated test hub", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHubDeclaredItsOwnBystander_IsStillRefused_OnAReadOnlyMachine()
    {
        // Here no write is allowed anywhere, so "a write is allowed on a bystander" cannot show the contradiction. It
        // is still one: the count leaves the hub out, so nothing would check this bystander.
        LiveTestSettings settings = new()
        {
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
            BystanderStoreDisplayNames = new List<string> { Hub },
        };
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);
        Assert.True(allowlist.RefusesEveryWrite);

        TripwireWatchReport report = TripwireWatchSoundness.Assess(
            LiveStoreCountTripwire.WatchedStores(settings), allowlist, settings.BystanderStoreDisplayNames);

        Assert.False(report.Sound);
        Assert.Contains(report.Violations, v => v.Contains("census exempts", StringComparison.Ordinal));
        Assert.Contains("designated test hub", report.Refusal(), StringComparison.Ordinal);
    }

    [Fact]
    public void ABystanderTheCensusDoesNotWatchIsRefused()
    {
        // A bystander that is not counted proves nothing.
        LiveTestSettings settings = VmSettings();
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);

        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
            () => TripwireWatchSoundness.Require(
                new[] { Hub, Identity }, allowlist, settings.BystanderStoreDisplayNames));

        Assert.Contains("the census does not watch it", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ADelegateMailboxIsABystanderInFactWithoutBeingDeclared()
    {
        // A Production profile needs no bystander: no mailbox of it may be written to, the hub included, and all of
        // them are watched.
        LiveTestSettings production = new()
        {
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore },
        };

        TripwireWatchReport report = TripwireWatchSoundness.Require(
            LiveStoreCountTripwire.WatchedStores(production),
            LiveStoreWriteGuard.Build(production),
            production.BystanderStoreDisplayNames);

        Assert.Empty(report.Bystanders);
        Assert.Equal(new[] { Hub, Identity, DelegateStore }, report.Policed);
        Assert.Empty(report.Writable);
        Assert.False(report.ProvesNothing);
    }

    [Fact]
    public void OnePstThatIsAlsoTheHubIsRefusedRatherThanWarnedAbout()
    {
        // A machine with one mailbox, which is also the hub. Its run could only ever print "0 failure(s)", and that
        // would read as a proof. TripwireVacuousCensusTests has the rest. On a machine that may not write, the same
        // settings can prove something, because the hub is counted there (ExchangeGuestProfileTests).
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub },
        };
        TripwireWatchReport report = TripwireWatchSoundness.Assess(
            LiveStoreCountTripwire.WatchedStores(settings),
            LiveStoreWriteGuard.Build(settings),
            settings.BystanderStoreDisplayNames);

        Assert.True(report.Sound);
        Assert.True(report.ProvesNothing);
        Assert.False(report.Usable);
        Assert.Contains("NO STORE THIS CENSUS WATCHES CAN PRODUCE A FAILURE", report.Describe(), StringComparison.Ordinal);

        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
            () => TripwireWatchSoundness.Require(
                LiveStoreCountTripwire.WatchedStores(settings),
                LiveStoreWriteGuard.Build(settings),
                settings.BystanderStoreDisplayNames));
        Assert.Contains("REFUSING to run the live tier", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheSettingsSummaryCountsTheBystanders()
    {
        Assert.Contains("bystanders=1", VmSettings().Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheDeclarationSurvivesTheJsonRoundTrip()
    {
        // Read from text, because a key that nobody reads looks set and does nothing.
        LiveTestSettings settings = LiveTestSettings.Parse(
            """
            {
              "machineProfile": "Portable",
              "testHubStoreDisplayName": "hub@example.test",
              "expectedStoreDisplayNames": [ "hub@example.test", "OutlookAI Bystander" ],
              "bystanderStoreDisplayNames": [ "OutlookAI Bystander" ]
            }
            """);

        Assert.Equal(new[] { Bystander }, settings.BystanderStoreDisplayNames);
        Assert.False(LiveStoreWriteGuard.Build(settings).IsAllowed(Bystander, StoreWriteKind.Draft));
    }

    // --------------------------------------------------- the gate on the live entry point

    [Fact]
    public void TheLiveTripwireRefusesAContradictoryConfigurationBeforeItAsksAboutOutlook()
    {
        // The real EnsureBaseline. No Outlook is needed, because the settings are judged before Outlook is asked
        // anything, and this holds that order too. The state of Outlook is forced to Hung, so that with another order
        // the test fails there and never touches Outlook.
        LiveTestSettings settings = VmSettings();
        settings.BystanderStoreDisplayNames.Add(Hub);

        string? saved = Environment.GetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable);
        try
        {
            Environment.SetEnvironmentVariable(
                LiveOutlookPreflight.LivenessOverrideVariable, OutlookLivenessState.Hung.ToString());

            InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
                () => LiveStoreCountTripwire.EnsureBaseline(settings));

            Assert.Contains("REFUSING to run the live tier", ex.Message, StringComparison.Ordinal);
            Assert.Contains("designated test hub", ex.Message, StringComparison.Ordinal);
            Assert.False(LiveStoreCountTripwire.HasBaseline);
        }
        finally
        {
            Environment.SetEnvironmentVariable(LiveOutlookPreflight.LivenessOverrideVariable, saved);
        }
    }
}
