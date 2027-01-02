// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The sweep after a live run visits every watched store, deletes tagged items only where the write allowlist permits a
/// delete, and fails on a tagged item in any other store.
/// <para>
/// The watched stores hold real mail and the measurement corpus too. Without this rule a tagged subject there would be enough
/// to start a delete in a mailbox no test may write to. The count tripwire does not replace it: that one fails when a store
/// loses items, and a tagged item that turns up is one more.
/// </para>
/// <para>
/// The rule is pure code, so it is tested here with made-up store names and the committed example settings. The live tests
/// that use it do not run with this suite.
/// </para>
/// </summary>
public sealed class ArtifactSweepPlanTests
{
    private const string Hub = "hub@example.test";
    private const string Business = "other@example.test";
    private const string Bystander = "OutlookAI Bystander";
    private const string SecondBystander = "Corpus A";
    private const string Delegate = "Shared Mailbox";

    // ------------------------------------------------------------------ the VM layout

    [Fact]
    public void OnTheDocumentedVmLayoutOnlyTheHubIsSweptAndBothBystandersAreCounted()
    {
        // Read from the committed example, so that this fails when that layout changes.
        LiveTestSettings settings = ExampleLiveSettings.Load();
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(settings);

        Assert.Equal(LiveStoreCountTripwire.WatchedStores(settings).Count, plan.Steps.Count);
        Assert.Equal(new[] { settings.TestHubStoreDisplayName }, plan.Swept);
        Assert.Equal(settings.BystanderStoreDisplayNames.Count, plan.CountedOnly.Count);
        Assert.Contains(settings.Corpus!.StoreDisplayName, plan.CountedOnly, StringComparer.OrdinalIgnoreCase);
        Assert.All(plan.Steps.Where(s => !s.MayDelete), s => Assert.True(s.DeclaredBystander));
    }

    [Fact]
    public void TheCorpusStoreIsNeverHandedToADelete()
    {
        LiveTestSettings settings = ExampleLiveSettings.Load();
        string corpus = settings.Corpus!.StoreDisplayName;
        List<string> purged = new();

        // Every store reports tagged items: the worst case.
        Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(
                ArtifactSweepPolicy.Assess(settings), _ => 20_000, purged.Add, _ => { }));

        Assert.DoesNotContain(corpus, purged, StringComparer.OrdinalIgnoreCase);
    }

    // ------------------------------------------------------------------ the safety property

    [Fact]
    public void NeverPurgesAStoreTheAllowlistRefuses()
    {
        // Every count is above zero, so the plan is the only thing that keeps the bystander from being purged.
        List<string> purged = new();
        List<string> counted = new();
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(
            new[] { Hub, Business, Bystander },
            new StoreWriteAllowlist(Hub, new[] { Business, Bystander }, null, new[] { Bystander }));

        Assert.ThrowsAny<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(
                plan,
                store =>
                {
                    counted.Add(store);
                    return 4;
                },
                purged.Add,
                _ => { }));

        // The bystander is counted and not skipped: a skip would hide a tagged item there.
        Assert.Contains(Bystander, counted, StringComparer.OrdinalIgnoreCase);

        Assert.DoesNotContain(Bystander, purged, StringComparer.OrdinalIgnoreCase);
        Assert.Equal(new[] { Hub, Business }, purged.Distinct(StringComparer.OrdinalIgnoreCase));
    }

    [Fact]
    public void TheCountedStoresAreExactlyTheOnesTheAllowlistRefusesADelete()
    {
        // The split is the allowlist's own answer. A second opinion on where a delete is allowed could differ from it.
        foreach (LiveTestSettings settings in EveryShape())
        {
            StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);
            ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(settings);
            IReadOnlyList<string> watched = LiveStoreCountTripwire.WatchedStores(settings);

            Assert.Equal(watched.Where(s => allowlist.IsAllowed(s, StoreWriteKind.Delete)), plan.Swept);
            Assert.Equal(watched.Where(s => !allowlist.IsAllowed(s, StoreWriteKind.Delete)), plan.CountedOnly);
        }
    }

    // ------------------------------------------------------------------ the walk set

    [Fact]
    public void TheSweepVisitsEveryStoreTheCountTripwireWatches()
    {
        // The tripwire sees a store lose items, the sweep sees a tagged item arrive. A store that only one of the two visits
        // is unguarded in one direction.
        foreach (LiveTestSettings settings in EveryShape())
        {
            Assert.Equal(
                LiveStoreCountTripwire.WatchedStores(settings),
                ArtifactSweepPolicy.Assess(settings).Steps.Select(s => s.Store));
        }
    }

    [Fact]
    public void ADelegateMailboxIsCountedNeverSwept_AndTheRefusalCallsItOne()
    {
        // A delegate or shared mailbox is somebody else's mail: it is visited, never deleted from, and the refusal says what
        // kind of mailbox it is. "The allowlist grants no delete" would read as a gap in the settings.
        LiveTestSettings settings = Settings(
            LiveMachineProfile.Production, new[] { Hub, Business }, bystander: null, delegates: new[] { Delegate });
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(settings);
        List<string> lines = new();

        Assert.Contains(Delegate, plan.CountedOnly, StringComparer.OrdinalIgnoreCase);
        Assert.DoesNotContain(Delegate, plan.Swept, StringComparer.OrdinalIgnoreCase);
        ArtifactSweepStep step = plan.Steps.Single(s => s.Store == Delegate);
        Assert.True(step.ReadOnlyDelegate);
        Assert.False(step.DeclaredBystander);

        string message = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(plan, store => store == Delegate ? 1 : 0, ShouldNotPurge, lines.Add))
            .Message;

        Assert.Contains(ArtifactSweepPolicy.Residue, message, StringComparison.Ordinal);
        Assert.Contains("DELEGATE/SHARED mailbox", message, StringComparison.Ordinal);
        Assert.Contains("mailbox-safety rule 3", message, StringComparison.Ordinal);
        Assert.DoesNotContain("declared BYSTANDER", message, StringComparison.Ordinal);

        // The line of the store says it too, not only the refusal.
        Assert.Contains("COUNTED, NOT SWEPT", Assert.Single(
            lines, l => l.StartsWith("sweep[" + Delegate + "]", StringComparison.Ordinal)), StringComparison.Ordinal);
    }

    [Fact]
    public void ABystanderDeclaredOnlyAmongTheDelegatesIsStillVisited()
    {
        // BystanderCorpusDeclarationTests allows a bystander that is declared only among the delegates. The profile is
        // portable, because on a production one not even the hub is swept (the next test).
        LiveTestSettings settings = Settings(
            LiveMachineProfile.Portable, new[] { Hub }, Delegate, delegates: new[] { Delegate });
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(settings);

        Assert.Equal(new[] { Hub, Delegate }, plan.Steps.Select(s => s.Store));
        Assert.Equal(new[] { Delegate }, plan.CountedOnly);

        // Both are refusals; the bystander one is named because somebody decided it about this store.
        Assert.True(plan.Steps.Single(s => s.Store == Delegate).DeclaredBystander);
    }

    [Fact]
    public void OnTheReadOnlyMachine_TheSweepCountsEveryStore_AndPurgesNone_TheHubIncluded()
    {
        // On a production profile no store may be deleted from, so a tagged item is reported there and not removed.
        LiveTestSettings settings = Settings(
            LiveMachineProfile.Production, new[] { Hub, Business }, bystander: null, delegates: new[] { Delegate });
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(settings);

        Assert.Empty(plan.Swept);
        Assert.Equal(new[] { Hub, Business, Delegate }, plan.CountedOnly);
        Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(plan, store => store == Hub ? 1 : 0, ShouldNotPurge, _ => { }));
        ArtifactSweepPolicy.Run(plan, _ => 0, ShouldNotPurge, _ => { });
    }

    // ------------------------------------------------------------------ what a run says

    [Fact]
    public void ABystanderAtZeroPassesAndTheRunStatesThatItWasNotSwept()
    {
        // A line that says only "taggedArtifacts=0" would claim a sweep that did not happen.
        List<string> lines = new();

        ArtifactSweepPolicy.Run(Plan(), _ => 0, ShouldNotPurge, lines.Add);

        string bystanderLine = Assert.Single(lines, l => l.StartsWith("sweep[" + Bystander + "]", StringComparison.Ordinal));
        Assert.Contains("taggedArtifacts=0", bystanderLine, StringComparison.Ordinal);
        Assert.Contains("COUNTED, NOT SWEPT", bystanderLine, StringComparison.Ordinal);
        Assert.Contains("declared BYSTANDER", bystanderLine, StringComparison.Ordinal);

        Assert.DoesNotContain("COUNTED, NOT SWEPT", Assert.Single(
            lines, l => l.StartsWith("sweep[" + Hub + "]", StringComparison.Ordinal)), StringComparison.Ordinal);
    }

    [Fact]
    public void ThePlanLineSaysHowManyStoresWereLeftAloneAndWhichOnes()
    {
        List<string> lines = new();

        ArtifactSweepPolicy.Run(Plan(), _ => 0, ShouldNotPurge, lines.Add);

        string summary = lines[0];
        Assert.StartsWith("artifact sweep: 3 store(s) - 2 swept, 1 counted and left alone", summary, StringComparison.Ordinal);
        Assert.Contains("'" + Bystander + "'", summary, StringComparison.Ordinal);
    }

    [Fact]
    public void ASweptStoreIsPurgedOnceAndThenRecounted()
    {
        // One purge, because the copies of sent mail arrive late. After it the count is believed: this is no retry loop.
        Dictionary<string, int> counts = new(StringComparer.OrdinalIgnoreCase)
        {
            [Hub] = 3, [Business] = 0, [Bystander] = 0,
        };
        List<string> purged = new();
        List<string> lines = new();

        ArtifactSweepPolicy.Run(
            Plan(),
            store => counts[store],
            store =>
            {
                purged.Add(store);
                counts[store] = 0;
            },
            lines.Add);

        Assert.Equal(new[] { Hub }, purged);
        Assert.Contains(lines, l => l.Contains("late-materialized tagged artifact(s) found - purging", StringComparison.Ordinal));
        Assert.Contains(lines, l => l == "sweep[" + Hub + "]: taggedArtifacts=0");
    }

    [Fact]
    public void ACleanStoreIsNotPurgedAtAll()
    {
        ArtifactSweepPolicy.Run(Plan(), _ => 0, ShouldNotPurge, _ => { });
    }

    // ------------------------------------------------------------------ the refusals

    [Fact]
    public void ABystanderHoldingArtifactsFailsTheRunNamingTheStoreAndTheCount()
    {
        Dictionary<string, int> counts = new(StringComparer.OrdinalIgnoreCase)
        {
            [Hub] = 0, [Business] = 0, [Bystander] = 7,
        };

        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), store => counts[store], ShouldNotPurge, _ => { }));

        Assert.Contains(ArtifactSweepPolicy.Residue, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("'" + Bystander + "'", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("7 item(s)", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheRefusalSaysWhyNothingElseWouldCatchIt()
    {
        // Somebody who reads the refusal may think that the count tripwire would have noticed. The message says why it does
        // not.
        string message = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), store => store == Bystander ? 1 : 0, ShouldNotPurge, _ => { }))
            .Message;

        Assert.Contains("DECREASE", message, StringComparison.Ordinal);
        Assert.Contains("increase", message, StringComparison.Ordinal);
        Assert.Contains("NOTHING HERE WILL DELETE THEM", message, StringComparison.Ordinal);
    }

    [Fact]
    public void ASweptStoreStillDirtyAfterItsPurgeFailsToo()
    {
        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), store => store == Hub ? 2 : 0, _ => { }, _ => { }));

        Assert.Contains("sweep[" + Hub + "]: 2 tagged artifact(s) still present", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(ArtifactSweepPolicy.Residue, refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void EveryStoreIsVisitedEvenAfterOneHasAlreadyFailed()
    {
        // A live run takes minutes and a mailbox, so one run reports every problem.
        List<string> counted = new();

        string message = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(
                ArtifactSweepPolicy.Assess(
                    new[] { Hub, Bystander, SecondBystander },
                    new StoreWriteAllowlist(Hub, null, null, new[] { Bystander, SecondBystander })),
                store =>
                {
                    counted.Add(store);
                    return store == Hub ? 0 : 1;
                },
                ShouldNotPurge,
                _ => { }))
            .Message;

        Assert.Equal(new[] { Hub, Bystander, SecondBystander }, counted);
        Assert.Contains("'" + Bystander + "'", message, StringComparison.Ordinal);
        Assert.Contains("'" + SecondBystander + "'", message, StringComparison.Ordinal);
    }

    [Fact]
    public void AStoreTheAllowlistSimplyDoesNotGrantIsCountedToo_AndSaysSoDifferently()
    {
        // "Somebody declared this store off limits" and "nothing grants a delete here" are different problems for the reader.
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(
            new[] { Hub, Business }, new StoreWriteAllowlist(Hub));
        List<string> lines = new();

        string message = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(plan, store => store == Business ? 1 : 0, ShouldNotPurge, lines.Add))
            .Message;

        Assert.Equal(new[] { Business }, plan.CountedOnly);
        Assert.False(plan.Steps.Single(s => s.Store == Business).DeclaredBystander);
        Assert.Contains("grants no delete on it", message, StringComparison.Ordinal);
        Assert.DoesNotContain("declared BYSTANDER", message, StringComparison.Ordinal);
    }

    [Fact]
    public void ASweepOverNoStoreAtAllIsRefusedRatherThanReportedClean()
    {
        // A sweep of no store finds nothing, and would otherwise look like a clean run.
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(new[] { " ", string.Empty }, new StoreWriteAllowlist(Hub));

        Assert.True(plan.ProvesNothing);
        Assert.Contains(
            ArtifactSweepPolicy.NothingToVisit,
            Assert.Throws<InvalidOperationException>(
                () => ArtifactSweepPolicy.Run(plan, _ => 0, ShouldNotPurge, _ => { })).Message,
            StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the arithmetic

    [Fact]
    public void ARepeatedStoreIsVisitedOnce()
    {
        // A store that is visited twice gets two purges, or reports one item as two.
        List<string> counted = new();

        ArtifactSweepPolicy.Run(
            ArtifactSweepPolicy.Assess(
                new[] { Hub, Bystander, Bystander, Hub },
                new StoreWriteAllowlist(Hub, null, null, new[] { Bystander })),
            store =>
            {
                counted.Add(store);
                return 0;
            },
            ShouldNotPurge,
            _ => { });

        Assert.Equal(new[] { Hub, Bystander }, counted);
    }

    [Fact]
    public void TheHubIsSweptEvenWhenSomebodyDeclaredItABystander()
    {
        // The allowlist always permits the hub. TripwireWatchSoundness refuses such settings at the start of a run and names
        // the clash; the sweep does not decide it a second time.
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(
            new[] { Hub }, new StoreWriteAllowlist(Hub, null, null, new[] { Hub }));

        Assert.Equal(new[] { Hub }, plan.Swept);
        Assert.Empty(plan.CountedOnly);
    }

    // ------------------------------------------------------------------ the two call sites

    [Fact]
    public void NeitherSweepStillWalksTheStoreListItself()
    {
        // The one thing a pure function cannot pin: that the live tests still ASK it. Re-deriving
        // the walk from ExpectedStoreDisplayNames compiles, and would restore the delete aimed at
        // a declared bystander exactly. Both sweeps run LiveArtifactSweep's one proof (Q154), so that is what
        // each must call, and the proof is what must ask the policy.
        foreach (string type in new[] { "LiveDraftTests", "LiveSendTests" })
        {
            string source = SourceText.LiveSource(type);

            Assert.Contains("LiveArtifactSweep.ProveNoTaggedArtifactRemains(", source, StringComparison.Ordinal);
            Assert.DoesNotContain("in _fixture.Settings.ExpectedStoreDisplayNames", source, StringComparison.Ordinal);
        }

        string proof = SourceText.MemberBody(
            SourceText.Lines(SourceText.LiveSource("LiveArtifactSweep")),
            "public static void ProveNoTaggedArtifactRemains(", "    ", "LiveArtifactSweep");
        Assert.Contains("ArtifactSweepPolicy.Run(", proof, StringComparison.Ordinal);
        Assert.DoesNotContain("ExpectedStoreDisplayNames", proof, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ helpers

    /// <summary>A purge delegate that fails the test if anything reaches it.</summary>
    private static void ShouldNotPurge(string store)
    {
        Assert.Fail("the sweep purged '" + store + "', which nothing in this test entitles it to");
    }

    /// <summary>Hub + one granted business account + one declared bystander.</summary>
    private static ArtifactSweepPlan Plan()
    {
        return ArtifactSweepPolicy.Assess(
            new[] { Hub, Business, Bystander },
            new StoreWriteAllowlist(Hub, new[] { Business, Bystander }, null, new[] { Bystander }));
    }

    private static LiveTestSettings Settings(
        LiveMachineProfile profile,
        IEnumerable<string> stores,
        string? bystander,
        IEnumerable<string>? delegates = null)
    {
        return new LiveTestSettings
        {
            MachineProfile = profile,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = stores.ToList(),
            ExpectedDelegateStoreDisplayNames = (delegates ?? []).ToList(),
            BystanderStoreDisplayNames = bystander == null ? new List<string>() : new List<string> { bystander },
        };
    }

    /// <summary>
    /// The settings that every rule about the whole set is tested with: the committed example, a hub with a business account,
    /// a declared bystander, a delegate mailbox beside one, and a bystander declared only among the delegates.
    /// </summary>
    private static IEnumerable<LiveTestSettings> EveryShape()
    {
        yield return ExampleLiveSettings.Load();
        yield return Settings(LiveMachineProfile.Production, new[] { Hub, Business }, bystander: null);
        yield return Settings(LiveMachineProfile.Portable, new[] { Hub, Business, Bystander }, Bystander);
        yield return Settings(
            LiveMachineProfile.Production, new[] { Hub, Business }, Bystander,
            delegates: new[] { Delegate, "Second Shared Mailbox" });
        yield return Settings(
            LiveMachineProfile.Production, new[] { Hub }, Delegate, delegates: new[] { Delegate });
    }
}
