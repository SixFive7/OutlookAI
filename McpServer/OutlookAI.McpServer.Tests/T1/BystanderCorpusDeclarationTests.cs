// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The committed example of the live tests' settings, <c>Testbed/live-test-settings.example.json</c>, loads through the real
/// loader, and it declares the mailbox of the measurement corpus a bystander: a store that no test may write to.
/// <para>
/// The corpus has to be in <c>expectedStoreDisplayNames</c> for the census to count it, and every store there but the hub is
/// one in which the identity tests make a draft. Only the declaration keeps them out of the corpus. Against the sweep after a
/// run, which deletes what carries the live tests' tag, it is the second guard: a corpus item carries another tag
/// (<c>T1/CorpusTagSeparationTests</c>).
/// </para>
/// </summary>
public sealed class BystanderCorpusDeclarationTests
{
    [Fact]
    public void TheCommittedExampleStillLoadsThroughTheRealLoader()
    {
        // Somebody who builds a test machine copies this file, and no other test reads it as the loader does.
        LiveTestSettings settings = ExampleLiveSettings.Load();

        Assert.Equal(LiveMachineProfile.Portable, settings.MachineProfile);
        Assert.NotEmpty(settings.TestHubStoreDisplayName);
        Assert.Contains(settings.TestHubStoreDisplayName, settings.ExpectedStoreDisplayNames);
        Assert.NotNull(settings.Corpus);
        Assert.True(settings.Corpus!.IsComplete);
    }

    [Fact]
    public void TheStoreTheCorpusBlockNamesIsDeclaredABystander()
    {
        // Taken from the corpus block, so that another name for the store there cannot drop it out of the declaration unseen.
        LiveTestSettings settings = ExampleLiveSettings.Load();
        string corpusStore = settings.Corpus!.StoreDisplayName;

        Assert.Contains(
            corpusStore, settings.BystanderStoreDisplayNames, StringComparer.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(StoreWriteKind.Send)]
    [InlineData(StoreWriteKind.Draft)]
    [InlineData(StoreWriteKind.Delete)]
    [InlineData(StoreWriteKind.Move)]
    [InlineData(StoreWriteKind.Folder)]
    public void NothingMayWriteToTheCorpusStore(StoreWriteKind kind)
    {
        LiveTestSettings settings = ExampleLiveSettings.Load();
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);
        string corpusStore = settings.Corpus!.StoreDisplayName;

        Assert.False(allowlist.IsAllowed(corpusStore, kind));
        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(
            () => allowlist.Assert(corpusStore, kind, "unit"));
        Assert.Contains("BYSTANDER", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheIdentityTestsWouldNotDraftIntoTheCorpus()
    {
        // LivePhase4Fixture.IdentityAccounts asks exactly this.
        LiveTestSettings settings = ExampleLiveSettings.Load();

        IReadOnlyList<string> accounts = LiveStoreWriteGuard.Build(settings)
            .IdentityAccountsAmong(settings.ExpectedStoreDisplayNames);

        Assert.DoesNotContain(settings.Corpus!.StoreDisplayName, accounts, StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    public void TheCensusStillWatchesEveryDeclaredBystanderIncludingTheCorpus()
    {
        LiveTestSettings settings = ExampleLiveSettings.Load();
        IReadOnlyList<string> watched = LiveStoreCountTripwire.WatchedStores(settings);

        foreach (string bystander in settings.BystanderStoreDisplayNames)
        {
            Assert.Contains(bystander, watched, StringComparer.OrdinalIgnoreCase);
        }

        Assert.Contains(settings.Corpus!.StoreDisplayName, watched, StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    public void EveryDeclaredBystanderIsAStoreTheExampleProfileActuallyMounts()
    {
        // A declared bystander is watched. One that the profile does not hold is not found, and the live tests refuse to
        // start. So a store of another Windows account's profile belongs in that machine's settings, and not here.
        LiveTestSettings settings = ExampleLiveSettings.Load();

        foreach (string bystander in settings.BystanderStoreDisplayNames)
        {
            Assert.Contains(
                bystander,
                settings.ExpectedStoreDisplayNames.Concat(settings.ExpectedDelegateStoreDisplayNames),
                StringComparer.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void TheExampleIsAConfigurationTheTripwireWouldAccept()
    {
        // The example as a whole: the count tripwire takes it, and there are stores in which it can find a loss.
        LiveTestSettings settings = ExampleLiveSettings.Load();

        TripwireWatchReport report = TripwireWatchSoundness.Require(
            LiveStoreCountTripwire.WatchedStores(settings),
            LiveStoreWriteGuard.Build(settings),
            settings.BystanderStoreDisplayNames);

        Assert.True(report.Usable);
        Assert.False(report.ProvesNothing);
        Assert.Empty(report.Writable);
        Assert.Contains(settings.Corpus!.StoreDisplayName, report.Policed, StringComparer.OrdinalIgnoreCase);
        Assert.Equal(settings.BystanderStoreDisplayNames.Count, report.Policed.Count);
    }
}
