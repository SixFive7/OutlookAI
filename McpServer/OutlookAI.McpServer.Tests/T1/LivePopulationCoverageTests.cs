// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds that a live test with nothing to go over does not pass without a word.
/// <para>
/// A <c>foreach</c> or an <c>Assert.All</c> over an empty list asserts nothing and still passes, and which list is empty
/// depends on the machine: <c>expectedDelegateStoreDisplayNames</c> is empty on a machine without a shared mailbox, and
/// <c>list_signatures</c> can return no account rows.
/// </para>
/// <para>
/// The live tests do not run here. What they say about an empty list is decided in <see cref="LivePopulationCoverage"/>,
/// which is pure, and every branch of it runs here. That they ask it is read out of their source
/// (<see cref="BothCallSitesStillGoThroughTheGuard"/>).
/// </para>
/// <para>
/// Made-up names throughout. Nothing touches Outlook, a mailbox or this machine's settings file.
/// </para>
/// </summary>
public sealed class LivePopulationCoverageTests
{
    private const string Population = "a delegate or shared mailbox to resolve folders in";
    private const string WhatWouldNotRun = "the delegate first-level folder probe";
    private const string Remedy = "To exercise it, open one and name it in the settings.";

    // ------------------------------------------------------------------ the two profiles

    [Fact]
    public void APortableProfileWithNothingToIterateSaysSoInsteadOfPassingQuietly()
    {
        List<string> lines = new();

        IReadOnlyList<string> found = LivePopulationCoverage.Require(
            HubOnlyLiveSettings.For(LiveMachineProfile.Portable), Array.Empty<string>(),
            Population, WhatWouldNotRun, Remedy, lines.Add);

        // Empty, and no failure: this machine was never meant to run this test.
        Assert.Empty(found);

        string provedNothing = Assert.Single(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
        Assert.Contains(WhatWouldNotRun, provedNothing, StringComparison.Ordinal);
        Assert.Contains(Population, provedNothing, StringComparison.Ordinal);
        Assert.Contains(Remedy, provedNothing, StringComparison.Ordinal);
    }

    [Fact]
    public void AProductionProfileWithNothingToIterateRefusesTheRun()
    {
        // On the profile the test is written for, an empty list means that the machine or its settings have changed,
        // and a green test would hide that.
        List<string> lines = new();

        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => LivePopulationCoverage.Require(
                HubOnlyLiveSettings.For(LiveMachineProfile.Production), Array.Empty<string>(),
                Population, WhatWouldNotRun, Remedy, lines.Add));

        Assert.Contains(Population, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Production", refusal.Message, StringComparison.Ordinal);

        // It refuses before it announces anything: on a Production machine nothing may read as an acceptable emptiness.
        Assert.Single(lines);
        Assert.DoesNotContain(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(LiveMachineProfile.Portable)]
    [InlineData(LiveMachineProfile.Production)]
    public void APopulationThatEXISTSIsReturnedUnchangedOnEitherProfile(LiveMachineProfile profile)
    {
        string[] stores = { "delegate-one@example.test", "delegate-two@example.test" };
        List<string> lines = new();

        IReadOnlyList<string> found = LivePopulationCoverage.Require(
            HubOnlyLiveSettings.For(profile), stores, Population, WhatWouldNotRun, Remedy, lines.Add);

        Assert.Equal(stores, found);

        // The line is printed in every run, so a reader of a passed test sees how much it went over.
        string coverage = Assert.Single(lines);
        Assert.Contains("coverage: 2 " + Population, coverage, StringComparison.Ordinal);
        Assert.DoesNotContain("PROVED NOTHING", coverage, StringComparison.Ordinal);
    }

    [Fact]
    public void ANullPopulationIsTheSameAsAnEmptyOne()
    {
        // list_signatures can return no account list at all, and that means the same as an empty one.
        List<string> lines = new();

        IReadOnlyList<string> found = LivePopulationCoverage.Require<string>(
            HubOnlyLiveSettings.For(LiveMachineProfile.Portable), null,
            Population, WhatWouldNotRun, Remedy, lines.Add);

        Assert.Empty(found);
        Assert.Contains(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
    }

    // ------------------------------------------------------------------ the lines themselves

    [Fact]
    public void TheCoverageLineNamesTheCountThePopulationAndTheTest()
    {
        LivePopulationReport report = LivePopulationCoverage.Assess(Population, WhatWouldNotRun, 3, Remedy);

        Assert.False(report.ProvesNothing);
        Assert.Equal(3, report.Found);
        Assert.Contains("coverage: 3 " + Population, report.Describe(), StringComparison.Ordinal);
        Assert.Contains(WhatWouldNotRun, report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheProvedNothingLineSaysWhatAGreenResultHereDoesAndDoesNotMean()
    {
        // A reader needs to know that the assertions did not run, that green therefore says nothing, and what to do
        // about it.
        string line = LivePopulationCoverage.Assess(Population, WhatWouldNotRun, 0, Remedy).ProvedNothing();

        Assert.StartsWith("PROVED NOTHING:", line, StringComparison.Ordinal);
        Assert.Contains("iterated nothing", line, StringComparison.Ordinal);
        Assert.Contains("a green result on this machine says only", line, StringComparison.Ordinal);
        Assert.Contains(Remedy, line, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("", WhatWouldNotRun, Remedy)]
    [InlineData("   ", WhatWouldNotRun, Remedy)]
    [InlineData(Population, "", Remedy)]
    [InlineData(Population, WhatWouldNotRun, "")]
    [InlineData(Population, WhatWouldNotRun, "  ")]
    public void ACoverageLineThatWouldNameNothingIsRefused(string population, string what, string remedy)
    {
        // A line that does not name what was looked for and which test did not run tells a reader nothing.
        Assert.Throws<ArgumentException>(() => LivePopulationCoverage.Assess(population, what, 0, remedy));
    }

    [Fact]
    public void ANegativePopulationIsRefusedRatherThanReadAsEmpty()
    {
        Assert.Throws<ArgumentOutOfRangeException>(
            () => LivePopulationCoverage.Assess(Population, WhatWouldNotRun, -1, Remedy));
    }

    [Fact]
    public void ZeroIsTheOnlySizeThatProvesNothing()
    {
        Assert.True(LivePopulationCoverage.Assess(Population, WhatWouldNotRun, 0, Remedy).ProvesNothing);
        Assert.False(LivePopulationCoverage.Assess(Population, WhatWouldNotRun, 1, Remedy).ProvesNothing);
    }

    [Fact]
    public void TheSinkAndTheSettingsAreBothRequired()
    {
        Assert.Throws<ArgumentNullException>(() => LivePopulationCoverage.Require(
            null!, Array.Empty<string>(), Population, WhatWouldNotRun, Remedy, _ => { }));
        Assert.Throws<ArgumentNullException>(() => LivePopulationCoverage.Require(
            HubOnlyLiveSettings.For(LiveMachineProfile.Portable), Array.Empty<string>(),
            Population, WhatWouldNotRun, Remedy, null!));
    }

    // ------------------------------------------------------------------ the call sites

    [Fact]
    public void BothCallSitesStillGoThroughTheGuard()
    {
        // The one thing a pure function cannot pin: that the live tests still ASK it. Unlike the
        // identity pair - where obtaining the list needs a sink, so the old property no longer
        // compiles - these two populations are a public settings property and a public tool
        // result, and nothing can stop a future edit reading them directly again. So this reads
        // the sources, which is the substitute this file's own precedent already uses.
        // The delegate tests moved out of LiveFolderScopeTests into their own class on
        // 2026-10-03 (Q74 B1) - its collection fixture writes, and they run only on the read-only
        // workstation. The guard moved with them, and the old file keeps no copy of the read.
        string folderScope = SourceText.LiveSource("LiveDelegateFolderScopeTests");
        Assert.Equal(0, Occurrences(SourceText.LiveSource("LiveFolderScopeTests"), "ExpectedDelegateStoreDisplayNames"));

        // One read of the settings list in the whole file, the guard's own, and every test there asks the guard.
        Assert.Equal(1, Occurrences(folderScope, "ExpectedDelegateStoreDisplayNames"));
        Assert.Equal(Occurrences(folderScope, "    [Fact]"), Occurrences(folderScope, "DelegateStores(\""));

        string signatures = SourceText.LiveSource("LiveSignatureTests");
        Assert.Contains("LivePopulationCoverage.Require(", signatures, StringComparison.Ordinal);

        // An empty list satisfies this line without a look at any row.
        Assert.DoesNotContain("Assert.All(outcome.Accounts", signatures, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ helpers

    private static int Occurrences(string haystack, string needle)
    {
        int count = 0;
        for (int i = haystack.IndexOf(needle, StringComparison.Ordinal);
             i >= 0;
             i = haystack.IndexOf(needle, i + needle.Length, StringComparison.Ordinal))
        {
            count++;
        }

        return count;
    }
}
