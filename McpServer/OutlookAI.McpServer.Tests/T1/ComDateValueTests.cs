// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Reflection;

using OutlookAI.Core.Com;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The two readings of a date from Outlook, which differ on purpose: a date on an opened item is local time, and one from a
/// table follows the spelling of its column. COM gives every date without a zone, so the value cannot tell, and a wrong
/// choice is off by the PC's distance from UTC, which is easily overlooked.
/// <para>
/// On a PC at UTC the two readings are the same, so a test in the PC's own zone cannot see there whether anything was
/// converted. The tests of what the conversion does therefore name <see cref="OddFixedZone"/> or
/// <see cref="OddDaylightZone"/> and write the expected moment out.
/// <see cref="TheMachineOverload_GivesTheAnswerTheProductAlwaysGave"/> holds the overload that the product calls to .NET's
/// own conversion, in the PC's zone.
/// </para>
/// </summary>
public sealed class ComDateValueTests
{
    /// <summary>A time without a zone, as COM gives every date.</summary>
    private static readonly DateTime Unspecified =
        new DateTime(2026, 6, 22, 14, 4, 23, DateTimeKind.Unspecified);

    /// <summary>
    /// UTC+07:13 all year. Every real zone is a whole quarter of an hour from UTC, so a conversion that used the PC's own
    /// zone cannot give the same moment by chance. It is made here and not looked up, so it is the same on every PC.
    /// </summary>
    internal static readonly TimeZoneInfo OddFixedZone = TimeZoneInfo.CreateCustomTimeZone(
        "OutlookAI-Test-UTC+07:13", new TimeSpan(7, 13, 0), "OutlookAI test zone (UTC+07:13)", "OutlookAI test zone");

    /// <summary>
    /// The same zone with an hour of summer time from 1 April 02:00 to 1 October 03:00, every year: UTC+08:13 in summer and
    /// UTC+07:13 in winter. It shows a conversion that uses the zone's ordinary distance from UTC and not the one of that
    /// day.
    /// </summary>
    internal static readonly TimeZoneInfo OddDaylightZone = TimeZoneInfo.CreateCustomTimeZone(
        "OutlookAI-Test-UTC+07:13-DST",
        new TimeSpan(7, 13, 0),
        "OutlookAI test zone (UTC+07:13, daylight saving)",
        "OutlookAI test zone",
        "OutlookAI test zone (daylight)",
        new[]
        {
            TimeZoneInfo.AdjustmentRule.CreateAdjustmentRule(
                DateTime.MinValue.Date,
                DateTime.MaxValue.Date,
                TimeSpan.FromHours(1),
                TimeZoneInfo.TransitionTime.CreateFixedDateRule(new DateTime(1, 1, 1, 2, 0, 0), 4, 1),
                TimeZoneInfo.TransitionTime.CreateFixedDateRule(new DateTime(1, 1, 1, 3, 0, 0), 10, 1)),
        });

    /// <summary>
    /// A date without a zone from a column with a namespace name is UTC: the time stays, and only its kind is filled in.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ATableValue_WithNoKind_IsTakenAsAlreadyUtc()
    {
        DateTime? read = ComDateValue.FromTableValue(Unspecified);

        Assert.NotNull(read);
        Assert.Equal(DateTimeKind.Utc, read!.Value.Kind);
        Assert.Equal(Unspecified.Ticks, read.Value.Ticks);
    }

    /// <summary>A value that says which zone it is in is taken at its word.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ATableValue_ThatStatesItsKind_IsBelieved()
    {
        DateTime utc = DateTime.SpecifyKind(Unspecified, DateTimeKind.Utc);
        DateTime local = DateTime.SpecifyKind(Unspecified, DateTimeKind.Local);

        Assert.Equal(utc, ComDateValue.FromTableValue(utc));
        Assert.Equal(local.ToUniversalTime(), ComDateValue.FromTableValue(local));
    }

    /// <summary>
    /// A row without the date, and a column that gave something else, have no date. A default one would become the limit from
    /// which a scan goes on.
    /// </summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(null)]
    [InlineData("2026-06-22T14:04:23Z")]
    [InlineData(0)]
    public void ATableValue_ThatIsNotADate_IsNoDate(object? value)
    {
        Assert.Null(ComDateValue.FromTableValue(value));
    }

    /// <summary>
    /// A table gives a date in the zone that the spelling of its column asks for. On Office LTSC 2024, on a PC at UTC+2, a
    /// mail that arrived at 11:44:18 UTC read 13:44:18 under <c>ReceivedTime</c> and 11:44:18 under
    /// <c>urn:schemas:httpmail:datereceived</c>.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ATableValue_IsReadInTheZoneItsColumnSpellingReportsIn()
    {
        DateTime expectedFromLocal = new DateTime(2026, 6, 22, 6, 51, 23, DateTimeKind.Utc); // 14:04:23 - 07:13

        Assert.Equal(expectedFromLocal, ComDateValue.FromTableValue(Unspecified, "ReceivedTime", OddFixedZone));
        Assert.Equal(expectedFromLocal, ComDateValue.FromTableValue(Unspecified, "SentOn", OddFixedZone));

        DateTime asUtc = DateTime.SpecifyKind(Unspecified, DateTimeKind.Utc);
        Assert.Equal(asUtc, ComDateValue.FromTableValue(Unspecified, "urn:schemas:httpmail:datereceived", OddFixedZone));
        Assert.Equal(
            asUtc,
            ComDateValue.FromTableValue(Unspecified, "http://schemas.microsoft.com/mapi/proptag/0x0E060040", OddFixedZone));

        // A built-in name reads as an item does, and a namespace name as the reading without a spelling.
        Assert.Equal(ComDateValue.FromItemValue(Unspecified, OddFixedZone), ComDateValue.FromTableValue(Unspecified, "ReceivedTime", OddFixedZone));
        Assert.Equal(ComDateValue.FromTableValue(Unspecified), ComDateValue.FromTableValue(Unspecified, "urn:schemas:httpmail:datereceived", OddFixedZone));
    }

    /// <summary>
    /// A scan goes on from the date of the last row. Read as UTC, the 15:29:46 that a table at UTC+2 gave for a mail of
    /// 13:29:46 UTC is a limit two hours late, and that mail comes up a second time.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheMeasuredDuplicate_IsGoneWhenTheExplicitColumnIsReadAsLocal()
    {
        TimeZoneInfo utcPlusTwo = TimeZoneInfo.CreateCustomTimeZone("OutlookAI-Test-UTC+2", TimeSpan.FromHours(2), "UTC+2", "UTC+2");
        DateTime tableValue = new DateTime(2026, 9, 30, 15, 29, 46, DateTimeKind.Unspecified);
        DateTime received = new DateTime(2026, 9, 30, 13, 29, 46, DateTimeKind.Utc);

        Assert.Equal(received, ComDateValue.FromTableValue(tableValue, "ReceivedTime", utcPlusTwo));
        Assert.NotEqual(received, ComDateValue.FromTableValue(tableValue)); // read as UTC: two hours late
    }

    [Theory]
    [InlineData("ReceivedTime", false)]
    [InlineData("SentOn", false)]
    [InlineData("urn:schemas:httpmail:datereceived", true)]
    [InlineData("URN:schemas:httpmail:date", true)]
    [InlineData("http://schemas.microsoft.com/mapi/proptag/0x0E060040", true)]
    [InlineData("https://schemas.example/whatever", true)]
    public void AColumnSpelling_IsANamespaceReference_OnlyWhenItLooksLikeOne(string spelling, bool expected)
    {
        Assert.Equal(expected, ComDateValue.IsNamespaceReference(spelling));
    }

    /// <summary>A date on an opened item is local time: Outlook's object model gives it so.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnItemValue_WithNoKind_IsTakenAsLocalWallTime()
    {
        DateTime? read = ComDateValue.FromItemValue(Unspecified);

        Assert.NotNull(read);
        Assert.Equal(DateTimeKind.Utc, read!.Value.Kind);
        Assert.Equal(DateTime.SpecifyKind(Unspecified, DateTimeKind.Local).ToUniversalTime(), read.Value);
    }

    /// <summary>A date that says it is UTC is not converted.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnItemValue_AlreadyUtc_IsNotShiftedAgain()
    {
        DateTime utc = DateTime.SpecifyKind(Unspecified, DateTimeKind.Utc);

        Assert.Equal(utc, ComDateValue.FromItemValue(utc));
    }

    /// <summary>An item without a received time has no date.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnItemValue_ThatIsAbsent_StaysAbsent()
    {
        Assert.Null(ComDateValue.FromItemValue(null));
    }

    /// <summary>
    /// The same value read both ways differs by the PC's distance from UTC at that time. That is asked of Windows here and
    /// not written out, so this holds in every zone and in summer and winter.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheTwoReadings_DifferByExactlyTheLocalOffset()
    {
        TimeSpan offset = TimeZoneInfo.Local.GetUtcOffset(Unspecified);

        DateTime table = ComDateValue.FromTableValue(Unspecified)!.Value;
        DateTime item = ComDateValue.FromItemValue(Unspecified)!.Value;

        Assert.Equal(table - offset, item);
    }

    /// <summary>
    /// The date in the filter that selects a row and the date read from that row are the same moment. Otherwise the limit
    /// from which a scan goes on would be written in one zone and compared in another.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheTableReading_AgreesWithTheDaslLiteralThatSelectedTheRow()
    {
        string literal = DaslDateLiteral.FormatUtc(Unspecified);
        DateTime read = ComDateValue.FromTableValue(Unspecified)!.Value;

        Assert.Equal(literal, read.ToString(DaslDateLiteral.Format, CultureInfo.InvariantCulture));
    }

    // ------------------------------------------- the reading of an item, in a zone of the test's own

    /// <summary>
    /// 14:04:23 at UTC+07:13 is 06:51:23 UTC. The expected moment is written out, so it cannot share a fault with the code
    /// that is tested.
    /// </summary>
    [Fact]
    public void AnItemValue_IsReadInTheZoneItIsGiven_NotInTheMachines()
    {
        DateTime? read = ComDateValue.FromItemValue(Unspecified, OddFixedZone);

        Assert.NotNull(read);
        Assert.Equal(DateTimeKind.Utc, read!.Value.Kind);
        Assert.Equal(new DateTime(2026, 6, 22, 6, 51, 23, DateTimeKind.Utc), read.Value);
    }

    /// <summary>The distance from UTC is the one of that day: in summer the moment is an hour earlier in UTC.</summary>
    [Fact]
    public void AnItemValue_UsesTheOffsetItsZoneHoldsAtThatInstant()
    {
        DateTime summer = new(2026, 6, 22, 14, 4, 23, DateTimeKind.Unspecified);
        DateTime winter = new(2026, 1, 22, 14, 4, 23, DateTimeKind.Unspecified);

        Assert.Equal(new DateTime(2026, 6, 22, 5, 51, 23, DateTimeKind.Utc), ComDateValue.FromItemValue(summer, OddDaylightZone));
        Assert.Equal(new DateTime(2026, 1, 22, 6, 51, 23, DateTimeKind.Utc), ComDateValue.FromItemValue(winter, OddDaylightZone));
    }

    /// <summary>
    /// The same as <see cref="TheTwoReadings_DifferByExactlyTheLocalOffset"/> in a zone where the difference is never zero.
    /// On a PC at UTC, a reading that forgot to convert passes that one.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheTwoReadings_DifferByExactlyTheZonesOffset_OnEveryMachine()
    {
        DateTime table = ComDateValue.FromTableValue(Unspecified)!.Value;
        DateTime item = ComDateValue.FromItemValue(Unspecified, OddFixedZone)!.Value;

        Assert.Equal(new TimeSpan(7, 13, 0), table - item);
    }

    /// <summary>A date that says it is UTC is not converted, whatever zone is given.</summary>
    [Fact]
    public void AnItemValue_AlreadyUtc_IsNotShiftedByTheZoneEither()
    {
        DateTime utc = DateTime.SpecifyKind(Unspecified, DateTimeKind.Utc);

        Assert.Equal(utc, ComDateValue.FromItemValue(utc, OddFixedZone));
        Assert.Null(ComDateValue.FromItemValue(null, OddFixedZone));
        Assert.Throws<ArgumentNullException>(() => ComDateValue.FromItemValue(Unspecified, null!));
    }

    /// <summary>
    /// The overload that the product calls gives what .NET's own conversion gives, <c>DateTime.SpecifyKind(value,
    /// DateTimeKind.Local).ToUniversalTime()</c>, in value and kind: over every quarter of an hour of two years in the PC's
    /// zone, with the hours that the clocks skip and repeat, at both ends of the range of <see cref="DateTime"/>, and for a
    /// value that is marked Local.
    /// <para>
    /// On a PC at UTC both sides convert nothing, so this proves something only where the clocks change.
    /// </para>
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheMachineOverload_GivesTheAnswerTheProductAlwaysGave()
    {
        List<DateTime> wallTimes = new() { DateTime.MinValue, DateTime.MaxValue };
        for (DateTime t = new(2025, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);
             t < new DateTime(2027, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);
             t = t.AddMinutes(15))
        {
            wallTimes.Add(t);
        }

        int compared = 0;
        foreach (DateTime wall in wallTimes)
        {
            foreach (DateTime input in new[] { wall, DateTime.SpecifyKind(wall, DateTimeKind.Local) })
            {
                DateTime before = DateTime.SpecifyKind(input, DateTimeKind.Local).ToUniversalTime();
                DateTime? now = ComDateValue.FromItemValue(input);
                DateTime? explicitLocal = ComDateValue.FromItemValue(input, TimeZoneInfo.Local);

                bool same = now.HasValue && explicitLocal.HasValue
                    && now.Value.Ticks == before.Ticks && now.Value.Kind == before.Kind
                    && explicitLocal.Value.Ticks == before.Ticks && explicitLocal.Value.Kind == before.Kind;
                if (!same)
                {
                    Assert.Fail(
                        $"{input:o} ({input.Kind}) in {TimeZoneInfo.Local.Id}: was {before:o} ({before.Kind}), is now "
                        + $"{now:o} ({now?.Kind}) through the machine overload and {explicitLocal:o} ({explicitLocal?.Kind}) "
                        + "with the machine's zone passed in.");
                }

                compared++;
            }
        }

        // Two years of quarter hours in both kinds, and the two ends.
        Assert.Equal(2 * (((365 + 365) * 24 * 4) + 2), compared);
    }

    /// <summary>
    /// The overload that the product calls passes the PC's own zone. This reads its compiled code: on a PC at UTC, an
    /// overload that passed UTC would pass every other test and be wrong for everybody elsewhere.
    /// </summary>
    [Fact]
    public void TheMachineOverload_PassesTheMachinesZone()
    {
        MethodInfo zoneLess = typeof(ComDateValue).GetMethod(
            nameof(ComDateValue.FromItemValue), new[] { typeof(DateTime?) })!;

        List<MethodBase> called = IlReader.CalleesOf(zoneLess);

        Assert.Contains(called, m => IsMethod(m, typeof(TimeZoneInfo), "get_Local"));
        Assert.DoesNotContain(called, m => IsMethod(m, typeof(TimeZoneInfo), "get_Utc"));
        Assert.Contains(called, m => IsMethod(
            m, typeof(ComDateValue), nameof(ComDateValue.FromItemValue), typeof(DateTime?), typeof(TimeZoneInfo)));
    }

    /// <summary>
    /// True when <paramref name="method"/> is <paramref name="name"/> on <paramref name="declaringType"/> and takes exactly
    /// <paramref name="parameters"/>. It compares names and types, because the same method found in two ways can be two
    /// objects.
    /// </summary>
    internal static bool IsMethod(MethodBase method, Type declaringType, string name, params Type[] parameters)
    {
        return method.DeclaringType == declaringType
            && string.Equals(method.Name, name, StringComparison.Ordinal)
            && method.GetParameters().Select(p => p.ParameterType).SequenceEqual(parameters);
    }
}
