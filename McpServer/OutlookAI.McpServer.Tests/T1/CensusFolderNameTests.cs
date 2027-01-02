// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The name of a folder decides nothing in the count guard: a mail that goes from a folder fails the run, whatever the folder
/// is called, and only the folders that Outlook empties by itself are left out. Here the real reading and the real comparison
/// run over a made-up mailbox.
/// </summary>
public sealed class CensusFolderNameTests
{
    private const string Hub = "hub@example.test";
    private const string Bystander = "bystander@example.test";

    private readonly StandInStore _store = new(Bystander);

    private Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Count()
    {
        Dictionary<string, FolderCensus> census = new(StringComparer.OrdinalIgnoreCase);
        LiveOutlookTestMailer.CollectMailFolderCensus(
            _store.Root, string.Empty, census, 0, new HashSet<string>(StringComparer.Ordinal) { _store.DeletedItems.EntryID }, false, CensusIdentityPlan.Baseline());
        return new(StringComparer.OrdinalIgnoreCase) { [Bystander] = census };
    }

    /// <summary>The failures after one mail went from <paramref name="folder"/>, which held two.</summary>
    private IReadOnlyList<string> WhenOneMailGoesFrom(StandInFolder folder)
    {
        folder.Put("Lunch", "IPM.Note");
        folder.Put("Dinner", "IPM.Note");
        var before = Count();
        folder.Held.RemoveAt(0);
        return StoreCountTripwire.Evaluate(before, Count(), Hub).Failures;
    }

    [Theory]
    [InlineData("~Work")]
    [InlineData("~")]
    [InlineData("Work~")]
    [InlineData("A/B")]
    [InlineData("50% off")]
    public void AMailThatGoes_FailsTheRun_WhateverTheFolderIsCalled(string name)
    {
        string failure = Assert.Single(WhenOneMailGoesFrom(_store.Root.Add(name, 0)));
        Assert.Contains("folder '" + name + "' ", failure, StringComparison.Ordinal);

        failure = Assert.Single(WhenOneMailGoesFrom(_store.Root.Add(name, 0).Add("Paid", 0)));
        Assert.Contains("/Paid", failure, StringComparison.Ordinal);
    }

    [Fact]
    public void AMailThatGoesFromAFolderOutlookEmptiesByItself_DoesNot()
    {
        Assert.Empty(WhenOneMailGoesFrom(_store.DeletedItems));
        Assert.Empty(WhenOneMailGoesFrom(_store.DeletedItems.Add("Below", 0)));
    }

    [Fact]
    public void AFolderWithASlashInItsName_IsNotAFolderInAnother()
    {
        // Both are "A/B" when a name goes into the key as it stands, and one would hide the other.
        StandInFolder slash = _store.Root.Add("A/B", 0);
        StandInFolder inside = _store.Root.Add("A", 0).Add("B", 0);

        Assert.Single(WhenOneMailGoesFrom(slash));
        Assert.Single(WhenOneMailGoesFrom(inside));
    }

    [Fact]
    public void TwoFoldersOfOneNameSideBySide_AreBothCounted()
    {
        StandInFolder first = _store.Root.Add("Twins", 0);
        StandInFolder second = _store.Root.Add("Twins", 0);

        Assert.Single(WhenOneMailGoesFrom(first));
        Assert.Single(WhenOneMailGoesFrom(second));
    }

    [Fact]
    public void AMailboxTooDeepToCount_IsNotCountedInPart()
    {
        StandInFolder folder = _store.Root;
        for (int depth = 0; depth < 40; depth++)
        {
            folder = folder.Add("Below", 0);
        }

        Assert.Throws<InvalidOperationException>(Count);
    }
}
