// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The allowlist that refuses every write of a live test outside the mailboxes meant for it. All store names here are made up.
/// </summary>
public sealed class StoreWriteAllowlistTests
{
    private const string Hub = "hub@example.test";
    private const string Identity = "other@example.test";
    private const string DelegateStore = "Someone Else";

    private static StoreWriteAllowlist Build()
    {
        return new StoreWriteAllowlist(
            Hub,
            identityDraftStores: new[] { Hub, Identity },
            knownReadOnlyStores: new[] { DelegateStore, "Another Person" });
    }

    [Theory]
    [InlineData(StoreWriteKind.Send)]
    [InlineData(StoreWriteKind.Draft)]
    [InlineData(StoreWriteKind.Delete)]
    [InlineData(StoreWriteKind.Move)]
    [InlineData(StoreWriteKind.Folder)]
    [InlineData(StoreWriteKind.Contact)]
    public void Hub_PermitsEveryKindOfWrite(StoreWriteKind kind)
    {
        StoreWriteAllowlist allowlist = Build();

        Assert.True(allowlist.IsAllowed(Hub, kind));
        Assert.Equal(Hub, allowlist.Assert(Hub, kind, "unit"));
    }

    [Theory]
    [InlineData(StoreWriteKind.Send)]
    [InlineData(StoreWriteKind.Draft)]
    [InlineData(StoreWriteKind.Delete)]
    [InlineData(StoreWriteKind.Move)]
    [InlineData(StoreWriteKind.Folder)]
    [InlineData(StoreWriteKind.Contact)]
    public void DelegateStore_ThrowsForEveryKindOfWrite(StoreWriteKind kind)
    {
        StoreWriteAllowlist allowlist = Build();

        Assert.False(allowlist.IsAllowed(DelegateStore, kind));
        InvalidOperationException ex =
            Assert.Throws<InvalidOperationException>(() => allowlist.Assert(DelegateStore, kind, "unit"));
        Assert.Contains("REFUSING", ex.Message, StringComparison.Ordinal);
        Assert.Contains("READ-ONLY", ex.Message, StringComparison.Ordinal);
        Assert.Contains(DelegateStore, ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UnknownStore_Throws()
    {
        StoreWriteAllowlist allowlist = Build();

        Assert.False(allowlist.IsAllowed("stranger@example.test", StoreWriteKind.Draft));
        Assert.False(allowlist.IsAllowed(null, StoreWriteKind.Draft));
        Assert.False(allowlist.IsAllowed("  ", StoreWriteKind.Draft));
        Assert.Throws<InvalidOperationException>(
            () => allowlist.Assert("stranger@example.test", StoreWriteKind.Draft, "unit"));
        Assert.Throws<InvalidOperationException>(() => allowlist.Assert(null, StoreWriteKind.Draft, "unit"));
    }

    [Fact]
    public void IdentityStores_MayDraftAndDelete_ButNeverSendMoveOrCreateFolders()
    {
        // A test may make a tagged draft in an identity mailbox, never shown, and delete it again. Nothing else.
        StoreWriteAllowlist allowlist = Build();

        Assert.True(allowlist.IsAllowed(Identity, StoreWriteKind.Draft));
        Assert.True(allowlist.IsAllowed(Identity, StoreWriteKind.Delete));
        Assert.False(allowlist.IsAllowed(Identity, StoreWriteKind.Send));
        Assert.False(allowlist.IsAllowed(Identity, StoreWriteKind.Move));
        Assert.False(allowlist.IsAllowed(Identity, StoreWriteKind.Folder));
        Assert.False(allowlist.IsAllowed(Identity, StoreWriteKind.Contact));

        InvalidOperationException ex =
            Assert.Throws<InvalidOperationException>(() => allowlist.Assert(Identity, StoreWriteKind.Send, "unit"));
        Assert.Contains("draft+delete only", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void StoreNamesMatchCaseInsensitively()
    {
        StoreWriteAllowlist allowlist = Build();

        Assert.True(allowlist.IsHub("HUB@EXAMPLE.TEST"));
        Assert.True(allowlist.IsAllowed("HUB@EXAMPLE.TEST", StoreWriteKind.Send));
        Assert.False(allowlist.IsAllowed("SOMEONE ELSE", StoreWriteKind.Draft));
    }

    [Fact]
    public void AContradictoryAllowlistIsRefusedAtConstruction()
    {
        // A read-only mailbox in the identity grant is a mistake in the settings. Settled in silence, it is how a delegate's
        // mailbox becomes writable.
        Assert.Throws<ArgumentException>(() => new StoreWriteAllowlist(
            Hub, identityDraftStores: new[] { DelegateStore }, knownReadOnlyStores: new[] { DelegateStore }));

        Assert.Throws<ArgumentException>(() => new StoreWriteAllowlist(" "));
    }

    [Fact]
    public void HubIsNeverDemotedToTheIdentityTier()
    {
        // The identity grant is drawn from ExpectedStoreDisplayNames, which holds the hub too.
        StoreWriteAllowlist allowlist = Build();

        Assert.DoesNotContain(Hub, allowlist.IdentityDraftStores);
        Assert.True(allowlist.IsAllowed(Hub, StoreWriteKind.Folder));
    }

    [Fact]
    public void GuardBuildsTheAllowlistFromTheLiveTestSettings()
    {
        // The hub is the settings' hub, the other primary mailboxes get the identity grant, and delegates' get nothing. On a
        // machine that may write: a test guest, which declares Portable.
        LiveTestSettings settings = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore },
        };

        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);

        Assert.False(allowlist.RefusesEveryWrite);
        Assert.True(allowlist.IsAllowed(Hub, StoreWriteKind.Send));
        Assert.True(allowlist.IsAllowed(Identity, StoreWriteKind.Draft));
        Assert.False(allowlist.IsAllowed(Identity, StoreWriteKind.Send));
        Assert.False(allowlist.IsAllowed(DelegateStore, StoreWriteKind.Delete));
    }

    // ------------------------------------------------------------------ the read-only machine

    /// <summary>A second primary mailbox beside <see cref="Identity"/>.</summary>
    private const string SecondPrimary = "third@example.test";

    /// <summary>
    /// Settings like those of a PC with real mail: a hub, two other primary mailboxes, two delegate mailboxes, no bystander, and no
    /// machineProfile, which the loader reads as Production.
    /// </summary>
    private static LiveTestSettings Workstation()
    {
        return new LiveTestSettings
        {
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity, SecondPrimary },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore, "Another Person" },
            ProbeTerm = "term",
        };
    }

    public static IEnumerable<object[]> EveryKindOfWrite()
    {
        return Enum.GetValues<StoreWriteKind>().Select(kind => new object[] { kind });
    }

    [Theory]
    [MemberData(nameof(EveryKindOfWrite))]
    public void TheWorkstation_RefusesThisKindOfWrite_ToEveryStore_TheHubIncluded(StoreWriteKind kind)
    {
        // On a read-only machine a write to any store throws, the test mailbox included.
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(Workstation());

        Assert.True(allowlist.RefusesEveryWrite);
        foreach (string store in new[] { Hub, Identity, SecondPrimary, DelegateStore, "Another Person", "stranger@example.test" })
        {
            Assert.False(allowlist.IsAllowed(store, kind), store + " still permits " + kind + " on the read-only machine");
            InvalidOperationException refused =
                Assert.Throws<InvalidOperationException>(() => allowlist.Assert(store, kind, "unit"));
            Assert.Contains(LiveWriteAccess.ReadOnlyMachine, refused.Message, StringComparison.Ordinal);
            Assert.Contains("'" + store + "'", refused.Message, StringComparison.Ordinal);

            // The ordinary refusal advises to widen the settings. Here nobody may follow that.
            Assert.Contains("Do NOT change machineProfile", refused.Message, StringComparison.Ordinal);
            Assert.DoesNotContain("widen the live-test settings", refused.Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TheWorkstation_GrantsItsOtherPrimaryMailboxes_NoIdentityDraftAnyMore()
    {
        // These two hold real mail. On a machine that may write, the identity grant would let a test make and delete drafts in
        // them.
        LiveTestSettings settings = Workstation();
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);

        Assert.Empty(allowlist.IdentityAccountsAmong(settings.ExpectedStoreDisplayNames));
        foreach (string primary in new[] { Identity, SecondPrimary })
        {
            Assert.False(allowlist.IsAllowed(primary, StoreWriteKind.Draft));
            Assert.False(allowlist.IsAllowed(primary, StoreWriteKind.Delete));
        }
    }

    [Fact]
    public void ASettingsFileThatDeclaresNoProfile_IsReadOnly()
    {
        // Read by the real parser, so that this is the default the loader applies.
        LiveTestSettings parsed = LiveTestSettings.Parse(
            "{ \"testHubStoreDisplayName\": \"" + Hub + "\", "
            + "\"expectedStoreDisplayNames\": [\"" + Hub + "\", \"" + Identity + "\"], "
            + "\"probeTerm\": \"term\", "
            + "\"subjectOnlyProbe\": { \"storeDisplayName\": \"" + Hub + "\", \"folderPath\": \"Inbox\", "
            + "\"subjectTerm\": \"term\", \"senderFragment\": \"term\" } }");

        Assert.Equal(LiveMachineProfile.Production, parsed.MachineProfile);
        Assert.True(parsed.RefusesEveryWrite);
        Assert.False(LiveStoreWriteGuard.Build(parsed).IsAllowed(Hub, StoreWriteKind.Draft));
    }

    [Fact]
    public void ATestGuest_KeepsItsWriteAccess()
    {
        // The settings of a test guest declare Portable, and the live tests that write need the hub's full rights and the identity
        // grant there.
        LiveTestSettings guest = new()
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity, "bystander@example.test" },
            BystanderStoreDisplayNames = new List<string> { "bystander@example.test" },
        };

        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(guest);

        Assert.False(allowlist.RefusesEveryWrite);
        Assert.All(Enum.GetValues<StoreWriteKind>(), kind => Assert.True(allowlist.IsAllowed(Hub, kind)));
        Assert.True(allowlist.IsAllowed(Identity, StoreWriteKind.Draft));
        Assert.False(allowlist.IsAllowed("bystander@example.test", StoreWriteKind.Draft));
    }

    // ------------------------------------------------------------------ contacts in a second mailbox

    private const string Bystander = "bystander@example.test";

    /// <summary>A hub, an identity mailbox, a declared bystander and a delegate mailbox, on a machine of this profile.</summary>
    private static StoreWriteAllowlist On(LiveMachineProfile profile)
    {
        return LiveStoreWriteGuard.Build(new LiveTestSettings
        {
            MachineProfile = profile,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Identity, Bystander },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore },
            BystanderStoreDisplayNames = new List<string> { Bystander },
        });
    }

    [Fact]
    public void OnADataFileGuest_TheIdentityMailboxTakesContactsAndATestsFolderToo_ButNoSendAndNoMove()
    {
        StoreWriteAllowlist allowlist = On(LiveMachineProfile.Portable);

        Assert.Equal(
            new[] { StoreWriteKind.Draft, StoreWriteKind.Delete, StoreWriteKind.Folder, StoreWriteKind.Contact },
            Enum.GetValues<StoreWriteKind>().Where(kind => allowlist.IsAllowed(Identity, kind)));
        Assert.Contains(
            "draft+delete+contact+folder only",
            Assert.Throws<InvalidOperationException>(() => allowlist.Assert(Identity, StoreWriteKind.Move, "unit")).Message,
            StringComparison.Ordinal);
        Assert.True(allowlist.HoldsTestContacts(Hub));
        Assert.True(allowlist.HoldsTestContacts(Identity.ToUpperInvariant()));
    }

    [Theory]
    [MemberData(nameof(EveryKindOfWrite))]
    public void OnADataFileGuest_TheWatchedMailboxesStillTakeNothing(StoreWriteKind kind)
    {
        StoreWriteAllowlist allowlist = On(LiveMachineProfile.Portable);

        foreach (string store in new[] { Bystander, DelegateStore, "stranger@example.test" })
        {
            Assert.False(allowlist.IsAllowed(store, kind), store + " permits " + kind);
            Assert.False(allowlist.HoldsTestContacts(store), store + " may hold a test's contacts");
        }
    }

    [Fact]
    public void OnEveryOtherMachine_NoMailboxButTheHubTakesContactsOrAFolder()
    {
        foreach (LiveMachineProfile profile in Enum.GetValues<LiveMachineProfile>().Where(p => p != LiveMachineProfile.Portable))
        {
            StoreWriteAllowlist allowlist = On(profile);
            foreach (string store in new[] { Identity, Bystander, DelegateStore, "stranger@example.test" })
            {
                Assert.False(allowlist.IsAllowed(store, StoreWriteKind.Contact), store + " takes contacts on " + profile);
                Assert.False(allowlist.IsAllowed(store, StoreWriteKind.Folder), store + " takes a folder on " + profile);
                Assert.False(allowlist.HoldsTestContacts(store), store + " may hold a test's contacts on " + profile);
            }
        }
    }

    [Fact]
    public void AReadOnlyAllowlist_StillKnowsWhichStoreIsWhich_AndStillRefusesAContradiction()
    {
        // The tripwire and the sweep for leftovers ask the allowlist which kind of store each one is, on a read-only machine too.
        StoreWriteAllowlist allowlist = StoreWriteAllowlist.RefusingEveryWrite(
            "unit reason", Hub, new[] { Identity }, new[] { DelegateStore }, new[] { "bystander@example.test" });

        Assert.True(allowlist.IsHub(Hub));
        Assert.True(allowlist.IsKnownReadOnly(DelegateStore));
        Assert.True(allowlist.IsBystander("bystander@example.test"));
        Assert.Contains("unit reason", allowlist.Explain(Hub, StoreWriteKind.Send, "unit"), StringComparison.Ordinal);

        Assert.Throws<ArgumentException>(() => StoreWriteAllowlist.RefusingEveryWrite(
            "unit reason", Hub, identityDraftStores: new[] { DelegateStore }, knownReadOnlyStores: new[] { DelegateStore }));
        Assert.Throws<ArgumentException>(() => StoreWriteAllowlist.RefusingEveryWrite(" ", Hub));
    }

    [Fact]
    public void OnTheReadOnlyWorkstation_TheTripwirePolicesEveryStore_TheHubIncluded()
    {
        // Nothing is writable on such a machine, so a change in any store is not a test's own, and none is exempt, the hub
        // included (LiveStoreCountTripwire.ExemptHub).
        LiveTestSettings settings = Workstation();
        TripwireWatchReport report = TripwireWatchSoundness.Assess(
            LiveStoreCountTripwire.WatchedStores(settings), LiveStoreWriteGuard.Build(settings), settings.BystanderStoreDisplayNames);

        Assert.Empty(report.Writable);
        Assert.Equal(new[] { Hub, Identity, SecondPrimary, DelegateStore, "Another Person" }, report.Policed);
        Assert.Null(report.Refusal());
    }
}
