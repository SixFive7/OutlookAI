// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The live tests that make a draft in each other account of the profile never pass without having made one. On the
/// documented machine with three stores the other two are bystanders, so the list of accounts is empty, and a test that only
/// loops over it would be green having checked nothing.
/// <para>
/// Whether there is anything to test, and what the run says when there is not, is decided in
/// <see cref="IdentityDraftCoverage"/>, which needs no Outlook and is tested here.
/// <see cref="NeitherIdentityTestCanReachTheAccountListWithoutTheGuard"/> reads in the live tests' source that they ask it.
/// </para>
/// <para>The store names are made up. The committed example settings are read, and no settings of a machine.</para>
/// </summary>
public sealed class IdentityDraftCoverageTests
{
    private const string Hub = "hub@example.test";
    private const string Business = "other@example.test";
    private const string SecondBusiness = "third@example.test";
    private const string Bystander = "OutlookAI Bystander";

    // ------------------------------------------------------------------ the VM layout

    [Fact]
    public void TheDocumentedVmLayoutGrantsNoIdentityAccountAtAll()
    {
        // Read from the committed example, so that this follows the layout when it changes.
        LiveTestSettings settings = ExampleLiveSettings.Load();

        IdentityDraftCoverageReport coverage = IdentityDraftCoverage.Assess(settings);

        Assert.Empty(coverage.Accounts);
        Assert.True(coverage.ProvesNothing);
        Assert.False(coverage.Partial);
        Assert.Equal(2, coverage.NonHubStoreCount);
        Assert.Equal(settings.BystanderStoreDisplayNames.Count, coverage.Withheld.Count);
        Assert.Contains(settings.Corpus!.StoreDisplayName, coverage.Withheld, StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    public void OnThatLayoutTheRunSaysProvedNothingInsteadOfPassingQuietly()
    {
        LiveTestSettings settings = ExampleLiveSettings.Load();
        List<string> lines = new();

        IReadOnlyList<string> accounts = IdentityDraftCoverage.AccountsToDraftIn(
            settings, lines.Add, "the per-account identity draft");

        // Empty, and no failure: this machine is not meant for these tests.
        Assert.Empty(accounts);

        string provedNothing = Assert.Single(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
        Assert.Contains("the per-account identity draft", provedNothing, StringComparison.Ordinal);
        Assert.Contains("declared BYSTANDER", provedNothing, StringComparison.Ordinal);
        Assert.Contains(settings.Corpus!.StoreDisplayName, provedNothing, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the two profiles

    [Fact]
    public void AProductionProfileWithNoIdentityAccountRefusesTheRun()
    {
        // On a Production profile an empty list means that the settings are wrong, and the run has to stop.
        LiveTestSettings settings = Settings(LiveMachineProfile.Production, new[] { Hub, Bystander }, Bystander);
        List<string> lines = new();

        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => IdentityDraftCoverage.AccountsToDraftIn(settings, lines.Add, "the per-account identity draft"));

        Assert.Contains(IdentityDraftCoverage.Population, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Production", refusal.Message, StringComparison.Ordinal);

        // It refuses before it says anything else: PROVED NOTHING is for machines where an empty list is right.
        Assert.DoesNotContain(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
    }

    [Fact]
    public void APortableProfileWithNoIdentityAccountDoesNotRefuse()
    {
        LiveTestSettings settings = Settings(LiveMachineProfile.Portable, new[] { Hub, Bystander }, Bystander);
        List<string> lines = new();

        IReadOnlyList<string> accounts = IdentityDraftCoverage.AccountsToDraftIn(
            settings, lines.Add, "the signature-placement matrix");

        Assert.Empty(accounts);
        Assert.Contains(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
    }

    // ------------------------------------------------------------------ what a real run says

    [Fact]
    public void AMachineThatGrantsEveryPrimaryProceedsAndStillSaysHowMany()
    {
        // The line is printed in every run, so nobody has to guess from a test's name how many accounts it visited. Portable: a
        // Production profile grants no draft at all.
        LiveTestSettings settings = Settings(
            LiveMachineProfile.Portable, new[] { Hub, Business, SecondBusiness }, bystander: null);
        List<string> lines = new();

        IReadOnlyList<string> accounts = IdentityDraftCoverage.AccountsToDraftIn(
            settings, lines.Add, "the per-account identity draft");

        Assert.Equal(new[] { Business, SecondBusiness }, accounts);
        string coverage = Assert.Single(lines);
        Assert.StartsWith("identity coverage: 2 of 2", coverage, StringComparison.Ordinal);
        Assert.DoesNotContain("PROVED NOTHING", coverage, StringComparison.Ordinal);
        Assert.DoesNotContain("PARTIAL", coverage, StringComparison.Ordinal);
    }

    [Fact]
    public void PartialCoverageIsAnnouncedAndNeverRefused()
    {
        // A machine that grants two of three does test these drafts, and the third was left out by a declaration somebody made. So
        // it gets a note and no refusal.
        LiveTestSettings settings = Settings(
            LiveMachineProfile.Portable, new[] { Hub, Business, SecondBusiness, Bystander }, Bystander);
        List<string> lines = new();

        IdentityDraftCoverageReport coverage = IdentityDraftCoverage.Assess(settings);
        IReadOnlyList<string> accounts = IdentityDraftCoverage.AccountsToDraftIn(
            settings, lines.Add, "the per-account identity draft");

        Assert.True(coverage.Partial);
        Assert.False(coverage.ProvesNothing);
        Assert.Equal(new[] { Business, SecondBusiness }, accounts);
        Assert.Equal(new[] { Bystander }, coverage.Withheld);

        string line = Assert.Single(lines);
        Assert.StartsWith("identity coverage: 2 of 3", line, StringComparison.Ordinal);
        Assert.Contains("PARTIAL", line, StringComparison.Ordinal);
        Assert.Contains("'" + Bystander + "' declared BYSTANDER", line, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the arithmetic

    [Fact]
    public void TheAccountsAreExactlyWhatTheWriteAllowlistWouldPermit()
    {
        // What is granted is asked of IdentityAccountsAmong itself. A second rule for which stores may be written could let a live
        // test draft where it must not.
        foreach (LiveTestSettings settings in new[]
                 {
                     ExampleLiveSettings.Load(),
                     Settings(LiveMachineProfile.Production, new[] { Hub, Business, SecondBusiness }, null),
                     Settings(LiveMachineProfile.Portable, new[] { Hub, Business, Bystander }, Bystander),
                 })
        {
            Assert.Equal(
                LiveStoreWriteGuard.Build(settings).IdentityAccountsAmong(settings.ExpectedStoreDisplayNames),
                IdentityDraftCoverage.Assess(settings).Accounts);
        }
    }

    [Fact]
    public void AStoreTheAllowlistSimplyDoesNotGrantIsWithheldToo()
    {
        // Anything the allowlist would refuse is counted and named too, so the line never hides what was skipped.
        IdentityDraftCoverageReport coverage = IdentityDraftCoverage.Assess(
            new[] { Hub, Business }, new StoreWriteAllowlist(Hub));

        Assert.Empty(coverage.Accounts);
        Assert.Equal(new[] { Business }, coverage.Withheld);
        Assert.Contains("not granted a draft", coverage.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheHubIsNeitherGrantedNorWithheld()
    {
        // With the hub alone there is nothing to test, and the line says that, not "0 of 0".
        IdentityDraftCoverageReport coverage = IdentityDraftCoverage.Assess(
            Settings(LiveMachineProfile.Portable, new[] { Hub }, bystander: null));

        Assert.Equal(0, coverage.NonHubStoreCount);
        Assert.Empty(coverage.Withheld);
        Assert.True(coverage.ProvesNothing);
        Assert.Contains(
            "declares none besides the hub", coverage.ProvedNothing("the identity draft"), StringComparison.Ordinal);
    }

    [Fact]
    public void ARepeatedStoreIsCountedOnce()
    {
        IdentityDraftCoverageReport coverage = IdentityDraftCoverage.Assess(
            new[] { Hub, Bystander, Bystander, Hub },
            new StoreWriteAllowlist(Hub, new[] { Bystander }, null, new[] { Bystander }));

        Assert.Equal(new[] { Bystander }, coverage.Withheld);
        Assert.Equal(1, coverage.NonHubStoreCount);
    }

    // ------------------------------------------------------------------ the two call sites

    [Fact]
    public void NeitherIdentityTestCanReachTheAccountListWithoutTheGuard()
    {
        // The one thing a pure function cannot pin: that the live tests still ASK it. Obtaining
        // the list now requires a sink to announce through and a name for what would not run, so
        // the old zero-argument property no longer compiles - but re-deriving the list from
        // IdentityAccountsAmong would, and would restore the silent green pass exactly.
        foreach (string type in new[] { "LiveDraftTests", "LiveDraftOptionsTests" })
        {
            string source = SourceText.LiveSource(type);

            Assert.Contains("_fixture.IdentityAccounts(", source, StringComparison.Ordinal);
            Assert.DoesNotContain("IdentityAccountsAmong", source, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void BothIdentityTestsAlsoDECLARETheAccountTheyNeed()
    {
        // The trait lets a machine without a second account leave these tests out of the run. The line above is for a machine that
        // runs them all the same. Both are needed.
        foreach ((Type type, string name) in new[]
                 {
                     (typeof(LiveDraftTests),
                         "IdentityDrafts_BusinessAccounts_RightStore_NeverDisplayed_DeletedImmediately"),
                     (typeof(LiveDraftOptionsTests),
                         "NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature"),
                 })
        {
            MethodInfo? method = type.GetMethod(name);
            Assert.True(method != null, type.Name + "." + name + " is not there under that name, so this test does not reach it");
            Assert.Contains(
                IdentityAccountCapability,
                method!.GetCustomAttributesData()
                    .Where(a => a.AttributeType == typeof(TraitAttribute) && a.ConstructorArguments.Count == 2)
                    .Where(a => string.Equals(a.ConstructorArguments[0].Value as string, "Requires", StringComparison.Ordinal))
                    .Select(a => (a.ConstructorArguments[1].Value as string) ?? string.Empty),
                StringComparer.Ordinal);
        }
    }

    /// <summary>Written out here, so that a rename in <c>LiveTierInventoryTests</c> fails this test.</summary>
    private const string IdentityAccountCapability = "IdentityAccount";

    // ------------------------------------------------------------------ helpers

    private static LiveTestSettings Settings(
        LiveMachineProfile profile, IEnumerable<string> stores, string? bystander)
    {
        return new LiveTestSettings
        {
            MachineProfile = profile,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = stores.ToList(),
            BystanderStoreDisplayNames = bystander == null ? new List<string>() : new List<string> { bystander },
        };
    }
}
