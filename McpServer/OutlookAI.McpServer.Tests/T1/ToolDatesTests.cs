// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Globalization;
using System.Reflection;

using ModelContextProtocol.Server;

using OutlookAI.McpServer.Tools;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>after</c> and <c>before</c>, in zones of the tests' own. Until 2026-12-29 a date without an offset was taken as UTC, unsaid: a search for mail
/// "after 1 July" on a PC two hours east of it left out the first two hours of that day.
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
        Assert.Equal(Utc(utc), ToolDates.ToUtc(value, "after", ComDateValueTests.OddFixedZone));
    }

    [Theory]
    [InlineData("2026-07-01T08:00:00Z", "2026-07-01T08:00:00")]
    [InlineData("2026-07-01T08:00Z", "2026-07-01T08:00:00")]
    [InlineData("2026-07-01T08:00:00.123Z", "2026-07-01T08:00:00.123")]
    [InlineData("2026-07-01T08:00:00+02:00", "2026-07-01T06:00:00")]
    [InlineData("2026-07-01 08:00-05:30", "2026-07-01T13:30:00")]
    public void WithAnOffset_ItIsThatMoment_WhateverThisPcHas(string value, string utc)
    {
        Assert.Equal(Utc(utc), ToolDates.ToUtc(value, "after", ComDateValueTests.OddFixedZone));
    }

    /// <summary>The offset is the one of that day, and a time the clock skipped is no reason to refuse.</summary>
    [Theory]
    [InlineData("2026-01-15", "2026-01-14T16:47:00")]
    [InlineData("2026-07-15", "2026-07-14T15:47:00")]
    [InlineData("2026-04-01T02:30", "2026-03-31T19:17:00")]
    public void SummerTime_IsThatOfTheDayAskedFor(string value, string utc)
    {
        Assert.Equal(Utc(utc), ToolDates.ToUtc(value, "before", ComDateValueTests.OddDaylightZone));
    }

    /// <summary>The first two were read as 7 January, whatever was meant.</summary>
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
        ArgumentException refused = Assert.Throws<ArgumentException>(() => ToolDates.ToUtc(value, "before", ComDateValueTests.OddFixedZone));
        Assert.StartsWith("'before' has to be a date in the form 2026-07-01", refused.Message, StringComparison.Ordinal);
        Assert.EndsWith(value, refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    public void Nothing_IsNoLimit(string? value)
    {
        Assert.Null(ToolDates.ToUtc(value, "after", ComDateValueTests.OddFixedZone));
    }

    /// <summary>One rule for every tool that takes them, and each says which.</summary>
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
