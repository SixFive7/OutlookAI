// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds what a machine must declare before the live tests run on it. The settings file is not in the repository, so
/// its check is held here. A test machine without a search index or real mail can supply neither a probe term nor a
/// mail with a word in its subject alone, and a demand for them would only be met with made-up values.
/// </summary>
public sealed class LiveTestSettingsTests
{
    private const string Hub = "hub@example.test";

    private static LiveTestSettings Portable()
    {
        return new LiveTestSettings
        {
            MachineProfile = LiveMachineProfile.Portable,
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, "Corpus Data File" },
        };
    }

    private static SubjectOnlyProbeSettings CompleteProbe()
    {
        return new SubjectOnlyProbeSettings
        {
            StoreDisplayName = "Some Store",
            FolderPath = "Deleted Items",
            SubjectTerm = "term",
            SenderFragment = "term",
        };
    }

    [Fact]
    public void ProductionIsTheDefault_SoAnOlderSettingsFileKeepsItsStrictValidation()
    {
        Assert.Equal(LiveMachineProfile.Production, new LiveTestSettings().MachineProfile);
    }

    [Fact]
    public void APortableMachine_NeedsOnlyAHubAndTheStoresToWatch()
    {
        // No probeTerm and no subjectOnlyProbe: a machine without a search index and real mail has neither, and made-up
        // ones fail a test far away from the mistake.
        LiveTestSettings.Validate(Portable());
    }

    [Fact]
    public void AProductionMachine_StillNeedsTheProbeTermAndTheSubjectOnlyPopulation()
    {
        LiveTestSettings settings = Portable();
        settings.MachineProfile = LiveMachineProfile.Production;

        InvalidOperationException noTerm = Assert.Throws<InvalidOperationException>(
            () => LiveTestSettings.Validate(settings));
        Assert.Contains("probeTerm", noTerm.Message, StringComparison.Ordinal);

        settings.ProbeTerm = "factuur";
        InvalidOperationException noProbe = Assert.Throws<InvalidOperationException>(
            () => LiveTestSettings.Validate(settings));
        Assert.Contains("subjectOnlyProbe", noProbe.Message, StringComparison.Ordinal);

        settings.SubjectOnlyProbe = CompleteProbe();
        LiveTestSettings.Validate(settings);
    }

    [Fact]
    public void TheHubAndTheWatchedStores_AreRequiredOnEveryMachine()
    {
        LiveTestSettings noHub = Portable();
        noHub.TestHubStoreDisplayName = " ";
        Assert.Throws<InvalidOperationException>(() => LiveTestSettings.Validate(noHub));

        LiveTestSettings noStores = Portable();
        noStores.ExpectedStoreDisplayNames = new List<string>();
        Assert.Throws<InvalidOperationException>(() => LiveTestSettings.Validate(noStores));
    }

    [Fact]
    public void AHalfWrittenProbeBlock_IsRefusedEvenOnAPortableMachine()
    {
        // Absent means that this machine has no such mail. Three fields out of four mean that somebody stopped halfway:
        // it reads as configured and behaves as absent.
        LiveTestSettings settings = Portable();
        settings.SubjectOnlyProbe = CompleteProbe();
        settings.SubjectOnlyProbe.SenderFragment = string.Empty;

        InvalidOperationException error = Assert.Throws<InvalidOperationException>(
            () => LiveTestSettings.Validate(settings));
        Assert.Contains("partially filled", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AMissingPopulation_FailsOnProduction_AndIsToleratedOnAPortableMachine()
    {
        LiveTestSettings portable = Portable();
        portable.RequireProductionPopulation("the delegate nested-folder probe");

        LiveTestSettings production = Portable();
        production.MachineProfile = LiveMachineProfile.Production;
        InvalidOperationException error = Assert.Throws<InvalidOperationException>(
            () => production.RequireProductionPopulation("the delegate nested-folder probe"));
        Assert.Contains("delegate nested-folder probe", error.Message, StringComparison.Ordinal);
        Assert.Contains("Portable", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Describe_NamesTheProfileAndWhetherTheOptionalBlocksArePresent()
    {
        // Printed at the top of a live run, so that a run with another machine's settings shows it before it touches a
        // mailbox.
        string portable = Portable().Describe();
        Assert.Contains("machineProfile=Portable", portable, StringComparison.Ordinal);
        Assert.Contains("probeTerm=none", portable, StringComparison.Ordinal);
        Assert.Contains("subjectOnlyProbe=none", portable, StringComparison.Ordinal);

        LiveTestSettings full = Portable();
        full.ProbeTerm = "factuur";
        full.SubjectOnlyProbe = CompleteProbe();
        Assert.Contains("probeTerm=set", full.Describe(), StringComparison.Ordinal);
        Assert.Contains("subjectOnlyProbe=set", full.Describe(), StringComparison.Ordinal);
    }
}
