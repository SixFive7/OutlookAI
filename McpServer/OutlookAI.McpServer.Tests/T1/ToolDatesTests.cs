// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Globalization;
using System.Reflection;

using ModelContextProtocol.Server;

using OutlookAI.McpServer.Tools;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>after</c> and <c>before</c>, in time zones of the tests' own. A date without an offset is in this PC's time zone.
/// Taken as UTC, "after 1 July" on a PC two hours east of it would leave out the first two hours of that day.
/// </summary>
public sealed class ToolDatesTests
{
    [Theory]
    [InlineData("2026-07-01", "2026-06-30T16:47:00")]
    [InlineData("2026-07-01T08:00", "2026-07-01T00:47:00")]
    [InlineData("2026-07-01 08:00", "2026-07-01T00:47:00")]
    [InlineData("2026-07-01T08:00:30", "2026-07-01T00:47:30")]
    [InlineData(" 2026-07-01T08:00:30.5 ", "2026-07-01T00:47:30.5")]
    public void WithoutAnOffset_ItIsTheWallTimeOfThisPc(string value, string utc)
    {
        Assert.Equal(Utc(utc), ToolDates.After(value, ComDateValueTests.OddFixedZone));
    }

    [Theory]
    [InlineData("2026-07-01T08:00:00Z", "2026-07-01T08:00:00")]
    [InlineData("2026-07-01T08:00Z", "2026-07-01T08:00:00")]
    [InlineData("2026-07-01T08:00:00.123Z", "2026-07-01T08:00:00.123")]
    [InlineData("2026-07-01T08:00:00+02:00", "2026-07-01T06:00:00")]
    [InlineData("2026-07-01 08:00-05:30", "2026-07-01T13:30:00")]
    public void WithAnOffset_ItIsThatMoment_WhateverThisPcHas(string value, string utc)
    {
        Assert.Equal(Utc(utc), ToolDates.After(value, ComDateValueTests.OddFixedZone));
    }

    /// <summary>The offset is the one of that day, and a time the clock skipped is no reason to refuse.</summary>
    [Theory]
    [InlineData("2026-01-15", "2026-01-14T16:47:00")]
    [InlineData("2026-07-15", "2026-07-14T15:47:00")]
    [InlineData("2026-04-01T02:30", "2026-03-31T19:17:00")]
    public void SummerTime_IsThatOfTheDayAskedFor(string value, string utc)
    {
        Assert.Equal(Utc(utc), ToolDates.Before(value, ComDateValueTests.OddDaylightZone));
    }

    /// <summary>The hour that comes twice: a search may find too much and may leave nothing out.</summary>
    [Fact]
    public void ATimeThatComesTwice_IsTheFirstForAfter_AndTheSecondForBefore()
    {
        Assert.Equal(Utc("2026-09-30T18:17:00"), ToolDates.After("2026-10-01T02:30", ComDateValueTests.OddDaylightZone));
        Assert.Equal(Utc("2026-09-30T19:17:00"), ToolDates.Before("2026-10-01T02:30", ComDateValueTests.OddDaylightZone));
    }

    /// <summary>.NET gives one and the same object for the zone it read first, so another one each time was read again.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheZoneOfThePc_IsReadAgainEachTime()
    {
        Assert.NotSame(ToolDates.PcZone, ToolDates.PcZone);
    }

    /// <summary>.NET keeps the zone the process began with. Only <see cref="ToolDates.PcZone"/> asks Windows again.</summary>
    [Fact]
    public void NoToolAsksForTheZoneInAnotherWay()
    {
        string tools = Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.McpServer", "Tools");
        Assert.Equal(["ToolDates.cs"], Directory.GetFiles(tools, "*.cs")
            .Where(file => File.ReadAllText(file).Contains("TimeZoneInfo.Local", StringComparison.Ordinal)).Select(Path.GetFileName));
    }

    /// <summary>The first two can mean 1 July or 7 January.</summary>
    [Theory]
    [InlineData("01/07/2026")]
    [InlineData("01-07-2026")]
    [InlineData("1 July 2026")]
    [InlineData("2026-7-1")]
    [InlineData("2026-07-32")]
    [InlineData("08:00")]
    [InlineData("yesterday")]
    public void AnyOtherForm_IsRefused_WithTheOneToUse(string value)
    {
        ArgumentException refused = Assert.Throws<ArgumentException>(() => ToolDates.Before(value, ComDateValueTests.OddFixedZone));
        Assert.StartsWith("'before' has to be a date in the form 2026-07-01", refused.Message, StringComparison.Ordinal);
        Assert.EndsWith(value, refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    public void Nothing_IsNoLimit(string? value)
    {
        Assert.Null(ToolDates.After(value, ComDateValueTests.OddFixedZone));
    }

    /// <summary>One rule for every tool that has them, and each description says which.</summary>
    [Fact]
    public void EveryToolThatTakesThem_SaysTheirZone()
    {
        List<(string Tool, ParameterInfo Parameter)> dates = typeof(OutlookTools).GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Where(m => m.GetCustomAttribute<McpServerToolAttribute>() != null)
            .SelectMany(m => m.GetParameters().Where(p => p.Name is "after" or "before").Select(p => (m.Name, p)))
            .ToList();

        Assert.Equal(["AuditLog", "AuditLog", "Search", "Search"], dates.Select(d => d.Tool).Order(StringComparer.Ordinal));
        Assert.All(dates, d => Assert.Contains(
            "in this PC's time zone", d.Parameter.GetCustomAttribute<DescriptionAttribute>()!.Description, StringComparison.Ordinal));
    }

    private static DateTime Utc(string text) =>
        DateTime.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal);
}
