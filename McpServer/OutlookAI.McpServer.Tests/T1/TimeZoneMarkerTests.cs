// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Reflection;
using System.Text;
using OutlookAI.Core.Com;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every test that can read the time zone of the PC carries <c>[Trait("TimeZone", "Machine")]</c>. The build VM runs
/// all tests in UTC, and the marked ones a second time in W. Europe Standard Time: only there do a local time and a UTC
/// time differ, so that a test which compares them can fail. A test without the mark would never run there.
/// <para>
/// <see cref="MachineZoneReads"/> finds these tests, and says how and what it cannot see. The methods of
/// <see cref="MachineZoneReadControls"/>, which nothing runs, show that it sees each way to read the zone, and takes
/// nothing else for one.
/// </para>
/// <para>
/// Better than the mark is a test with a time zone of its own, as <see cref="ComDateValueTests"/> has with
/// <see cref="ComDateValueTests.OddFixedZone"/>.
/// </para>
/// </summary>
public sealed class TimeZoneMarkerTests
{
    private readonly ITestOutputHelper _output;

    public TimeZoneMarkerTests(ITestOutputHelper output)
    {
        _output = output;
    }

    /// <summary>Each control, and whether a read of the PC's time zone has to be found in it.</summary>
    public static TheoryData<string, bool> Controls => new()
    {
        { nameof(MachineZoneReadControls.ReadsTheClock), true },
        { nameof(MachineZoneReadControls.ReadsTheZone), true },
        { nameof(MachineZoneReadControls.ConvertsToUtc), true },
        { nameof(MachineZoneReadControls.InALambda), true },
        { nameof(MachineZoneReadControls.InAnAsyncMethod), true },
        { nameof(MachineZoneReadControls.InALocalFunction), true },
        { nameof(MachineZoneReadControls.ThroughAStaticField), true },
        { nameof(MachineZoneReadControls.ThroughAnInterfaceImplementedHere), true },
        { nameof(MachineZoneReadControls.ThroughTheProduct), true },
        { nameof(MachineZoneReadControls.FormatsTheOffset), true },
        { nameof(MachineZoneReadControls.InterpolatesTheOffset), true },
        { nameof(MachineZoneReadControls.ParsesWithoutStyles), true },
        { nameof(MachineZoneReadControls.ReadsTheUtcClock), false },
        { nameof(MachineZoneReadControls.ConvertsInAZoneOfItsOwn), false },
        { nameof(MachineZoneReadControls.ThroughTheProductInAZoneOfItsOwn), false },
        { nameof(MachineZoneReadControls.FormatsRoundTrip), false },
        { nameof(MachineZoneReadControls.FormatsAQuotedZ), false },
        { nameof(MachineZoneReadControls.ParsesWithStyles), false },
    };

    /// <summary>
    /// Every test outside the live ones that can come to a read of the PC's time zone has the mark, on itself or on its
    /// class. The message names the calls that lead there.
    /// </summary>
    [Fact]
    public void EveryTestThatCanReadTheMachinesZone_CarriesTheMarker()
    {
        MachineZoneReads.ZoneSurvey survey = MachineZoneReads.Survey();
        List<MachineZoneReads.ZoneReadingTest> reading = survey.Tests.Where(t => t.Chain != null).ToList();
        List<MachineZoneReads.ZoneReadingTest> unmarked = reading.Where(t => !t.IsMarked).ToList();
        List<MachineZoneReads.ZoneReadingTest> markedOnly = survey.Tests.Where(t => t.Chain == null && t.IsMarked).ToList();

        _output.WriteLine(
            $"{survey.Tests.Count} non-live test methods, {survey.MethodsWalked} methods walked; {reading.Count} can read the "
            + $"machine's zone, in {reading.Select(t => t.TestClass).Distinct().Count()} classes; {unmarked.Count} of them unmarked; "
            + $"{markedOnly.Count} marked tests read it in no way this walk sees:" + string.Concat(markedOnly.Select(t => "\n  " + t.Name)));

        if (unmarked.Count > 0)
        {
            StringBuilder message = new();
            message.AppendLine(
                $"{unmarked.Count} test(s) can read the machine's time zone but do not carry [Trait(\"{MachineZoneReads.TraitName}\", "
                + $"\"{MachineZoneReads.TraitValue}\")]. The build VM runs the suite in UTC, where that zone and UTC are one zone; "
                + "the runner runs the marked tests again in W. Europe Standard Time (Testbed/README.md section 1c). Mark each one - "
                + "on the method, or on its class when every test in the class reads the zone - or rewrite it to use a zone of its "
                + "own, as ComDateValueTests does with OddFixedZone:");
            foreach (MachineZoneReads.ZoneReadingTest test in unmarked)
            {
                message.AppendLine("  " + test.Name);
                message.AppendLine("      " + string.Join(" -> ", test.Chain!));
            }

            Assert.Fail(message.ToString());
        }
    }

    /// <summary>
    /// The check above is not green because it finds nothing: it finds a test that reads
    /// <see cref="TimeZoneInfo.Local"/> itself, passes over one that names a zone of its own, and goes far into the
    /// product.
    /// </summary>
    [Fact]
    public void TheSurvey_FindsAKnownReader_AndPassesOverAZoneExplicitTest()
    {
        MachineZoneReads.ZoneSurvey survey = MachineZoneReads.Survey();

        MachineZoneReads.ZoneReadingTest reader = Single(survey, nameof(ComDateValueTests.TheTwoReadings_DifferByExactlyTheLocalOffset));
        Assert.NotNull(reader.Chain);
        Assert.Equal("reads TimeZoneInfo.Local", reader.Chain![^1]);

        Assert.Null(Single(survey, nameof(ComDateValueTests.AnItemValue_IsReadInTheZoneItIsGiven_NotInTheMachines)).Chain);

        Assert.True(survey.Tests.Count > 1000, $"only {survey.Tests.Count} non-live tests were surveyed");
        Assert.True(survey.MethodsWalked > 5000, $"the walk read only {survey.MethodsWalked} method bodies");

        static MachineZoneReads.ZoneReadingTest Single(MachineZoneReads.ZoneSurvey survey, string name)
        {
            return Assert.Single(survey.Tests, t => t.TestClass == typeof(ComDateValueTests) && t.Test.Name == name);
        }
    }

    /// <summary>Each way to read the zone is seen, and nothing else is taken for one.</summary>
    [Theory]
    [MemberData(nameof(Controls))]
    public void TheWalk_SeesEachWayAControlReadsTheZone_AndNoMore(string control, bool reads)
    {
        MethodInfo method = typeof(MachineZoneReadControls).GetMethod(control, BindingFlags.NonPublic | BindingFlags.Static)
            ?? throw new InvalidOperationException("no control named " + control);

        IReadOnlyList<string>? chain = MachineZoneReads.ChainFrom(new[] { ((MethodBase)method, control) });

        Assert.True(
            (chain != null) == reads,
            control + (reads ? " reads the machine's zone, and the walk did not see it" : " was taken for a read: " + string.Join(" -> ", chain ?? Array.Empty<string>())));
    }

    /// <summary>
    /// What xunit runs around a test is followed too: the static constructor of its class, and the member that a
    /// <c>[MemberData]</c> names, which makes the test's arguments.
    /// </summary>
    [Fact]
    public void WhatXunitRunsAroundATest_IsWalkedToo()
    {
        MethodInfo plain = typeof(ZoneReadingClassControl).GetMethod(nameof(ZoneReadingClassControl.ReadsNothingItself))!;
        Assert.Null(MachineZoneReads.ChainFrom(new[] { ((MethodBase)plain, "the method alone") }));
        Assert.NotNull(MachineZoneReads.ChainFrom(MachineZoneReads.RootsOf(typeof(ZoneReadingClassControl), plain)));

        MethodInfo theory = typeof(TimeZoneMarkerTests).GetMethod(nameof(TheWalk_SeesEachWayAControlReadsTheZone_AndNoMore))!;
        Assert.Contains(
            MachineZoneReads.RootsOf(typeof(TimeZoneMarkerTests), theory),
            r => r.Root == typeof(TimeZoneMarkerTests).GetProperty(nameof(Controls))!.GetMethod);
    }

    /// <summary>
    /// Writing a time reads the zone when the format writes the PC's offset (<c>z</c>, unless it is quoted or escaped)
    /// or converts by it (<c>U</c>). <c>o</c> and <c>K</c> write the offset only of a local time, and do not count.
    /// </summary>
    [Theory]
    [InlineData("zzz", true)]
    [InlineData("yyyy-MM-dd'T'HH:mm:ss.fffzzz", true)]
    [InlineData("%z", true)]
    [InlineData("U", true)]
    [InlineData("HH:mm'z'", false)]
    [InlineData("HH:mm\"zone\"", false)]
    [InlineData("HH:mm\\z", false)]
    [InlineData("o", false)]
    [InlineData("u", false)]
    [InlineData("yyyy-MM-ddTHH:mm:ssK", false)]
    [InlineData("yyyy-MM-dd HH:mm:ss", false)]
    public void AFormat_ReadsTheZone_OnlyWhenItWritesOrConvertsByTheMachinesOffset(string format, bool reads)
    {
        Assert.Equal(reads, MachineZoneReads.FormatWritesTheMachinesOffset(format));
    }

    /// <summary>
    /// The script on the build VM selects the tests of the second run by this mark. Spelled otherwise there, none of
    /// them would run, and the check above would stay green.
    /// </summary>
    [Fact]
    public void TheMarker_IsWhatTheBuildVmRunnersSecondPassSelects()
    {
        string guestScript = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "guest", "Invoke-BuildVmRun.ps1"));

        Assert.Contains("$ZonePassMarker = '" + MachineZoneReads.Filter + "'", guestScript, StringComparison.Ordinal);
    }
}

/// <summary>
/// A class whose static field reads the PC's time zone, so that every test in it would. Only its static constructor
/// shows that. Never constructed.
/// </summary>
internal sealed class ZoneReadingClassControl
{
    private static readonly DateTime Today = DateTime.Today;

    public int ReadsNothingItself() => 1;

    public override string ToString() => Today.Ticks.ToString(CultureInfo.InvariantCulture);
}

/// <summary>An interface, so that a read behind it is found only through the class that has it.</summary>
internal interface IZoneClockControl
{
    DateTime Read();
}

/// <summary>The class behind the interface.</summary>
internal sealed class LocalZoneClockControl : IZoneClockControl
{
    public DateTime Read() => DateTime.Now;
}

/// <summary>A static field set from the PC's time zone, read by a method that calls nothing.</summary>
internal static class ZoneReadingStaticControl
{
    internal static readonly DateTime Today = DateTime.Today;
}

/// <summary>
/// The methods that <see cref="TimeZoneMarkerTests"/> looks through. Nothing may call them: the tests find them by
/// name, because a test that called one would read the zone itself and need the mark.
/// </summary>
internal static class MachineZoneReadControls
{
    internal static DateTime ReadsTheClock() => DateTime.Now;

    internal static TimeSpan ReadsTheZone(DateTime value) => TimeZoneInfo.Local.GetUtcOffset(value);

    internal static DateTime ConvertsToUtc(DateTime value) => value.ToUniversalTime();

    internal static Func<DateTime> InALambda() => () => DateTime.Now;

    internal static async Task<DateTime> InAnAsyncMethod()
    {
        await Task.Yield();
        return DateTime.Now;
    }

    internal static DateTime InALocalFunction()
    {
        return Read();

        static DateTime Read() => DateTime.Today;
    }

    internal static DateTime ThroughAStaticField() => ZoneReadingStaticControl.Today;

    internal static DateTime ThroughAnInterfaceImplementedHere(IZoneClockControl clock) => clock.Read();

    /// <summary>The product's conversion in the time zone of the PC.</summary>
    internal static DateTime? ThroughTheProduct(DateTime? value) => ComDateValue.FromItemValue(value);

    internal static string FormatsTheOffset(DateTime value) => value.ToString("yyyy-MM-dd HH:mm zzz", CultureInfo.InvariantCulture);

    internal static string InterpolatesTheOffset(DateTime value) => string.Create(CultureInfo.InvariantCulture, $"{value:HH:mm zzz}");

    internal static DateTime ParsesWithoutStyles(string text) => DateTime.Parse(text, CultureInfo.InvariantCulture);

    internal static DateTime ReadsTheUtcClock() => DateTime.UtcNow;

    internal static DateTime ConvertsInAZoneOfItsOwn(DateTime utc) => TimeZoneInfo.ConvertTimeFromUtc(utc, ComDateValueTests.OddFixedZone);

    /// <summary>The same conversion in a zone that is given to it.</summary>
    internal static DateTime? ThroughTheProductInAZoneOfItsOwn(DateTime? value) => ComDateValue.FromItemValue(value, ComDateValueTests.OddFixedZone);

    internal static string FormatsRoundTrip(DateTime value) => value.ToString("o", CultureInfo.InvariantCulture);

    internal static string FormatsAQuotedZ(DateTime value) => value.ToString("HH:mm'z'", CultureInfo.InvariantCulture);

    internal static DateTime ParsesWithStyles(string text) => DateTime.Parse(
        text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal);
}
