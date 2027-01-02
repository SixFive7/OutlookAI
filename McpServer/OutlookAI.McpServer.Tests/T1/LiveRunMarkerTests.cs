// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The marker every item of a run carries (<see cref="LiveRunMarker"/>), by which the sweep knows whose it is.</summary>
public sealed class LiveRunMarkerTests
{
    private static readonly DateTime When = new(2026, 10, 8, 15, 30, 0, DateTimeKind.Utc);

    [Fact]
    public void TheRunnersMarkerIsUsed_AndSaidToBeRecorded()
    {
        (string marker, bool recorded) = LiveRunMarker.Decide(" oair20261008153000 ", When, Guid.Empty);
        Assert.Equal("oair20261008153000", marker);
        Assert.True(recorded);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("short")]
    [InlineData("OAIR20261008153000")]
    [InlineData("oair-2026-10-08")]
    [InlineData("oair2026100815300'0")]
    public void WithoutAWellFormedOne_TheProcessMakesItsOwn_WhichNothingRecorded(string? fromRunner)
    {
        (string marker, bool recorded) = LiveRunMarker.Decide(fromRunner, When, new Guid("0123456789abcdef0123456789abcdef"));
        Assert.Equal("oaix2026100815300001234567", marker);
        Assert.False(recorded);
        Assert.True(LiveRunMarker.IsWellFormed(marker));
    }

    [Fact]
    public void PriorMarkers_AreTheWellFormedOnes_OnceEach_NeverThisRuns()
    {
        Assert.Equal(
            new[] { "oair20261007100000", "oair20261006100000" },
            LiveRunMarker.ParsePrior("oair20261007100000; bad , oair20261006100000,oair20261007100000,oair20261008153000", "oair20261008153000"));
        Assert.Empty(LiveRunMarker.ParsePrior(null, "oair20261008153000"));
        Assert.Empty(LiveRunMarker.ParsePrior("  ", "oair20261008153000"));
    }

    [Fact]
    public void OnlyTheExchangeTestAccount_RefusesAnUnrecordedMarker()
    {
        Assert.Contains(LiveRunMarker.EnvironmentVariable, LiveRunMarker.RefusalFor(LiveMachineProfile.ExchangeTestAccount, recorded: false)!, StringComparison.Ordinal);
        Assert.Null(LiveRunMarker.RefusalFor(LiveMachineProfile.ExchangeTestAccount, recorded: true));
        foreach (LiveMachineProfile other in new[] { LiveMachineProfile.Portable, LiveMachineProfile.ExchangeGuest, LiveMachineProfile.Production })
        {
            Assert.Null(LiveRunMarker.RefusalFor(other, recorded: false));
        }
    }

    [Fact]
    public void AFixturesMarker_EndsWithTheRunsAndIsLongEnoughForTheMailersDeleteFilter()
    {
        string fixture = LiveRunMarker.ForFixture("p4");
        Assert.StartsWith("p4", fixture, StringComparison.Ordinal);
        Assert.EndsWith(LiveRunMarker.Current, fixture, StringComparison.Ordinal);
        Assert.True(LiveRunMarker.Current.Length >= 12);
    }
}
