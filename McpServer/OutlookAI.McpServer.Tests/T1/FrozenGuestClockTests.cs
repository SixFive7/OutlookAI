// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json.Nodes;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The two Outlook test guests run with Hyper-V time synchronisation off, and every live run restores the frozen checkpoint
/// that <c>Testbed/testbed.json</c> records under <c>frozenClocks</c>. So every run starts at the same instant, just after
/// the test data was built, and every date check of the live tests has to hold from there to <c>checksHoldForMinutes</c>
/// after it. These tests prove that from the record, with the code the live tests use:
/// <see cref="LiveHubPopulationFreshness"/>, Corpus A's windows (<see cref="CorpusFreshness"/>) and the seven days an
/// unindexed guest looks back (<see cref="MailService.EmptyIndexSweepWindow"/>). A checkpoint recorded too far from its data
/// fails here, before a guest runs it.
/// </summary>
public sealed class FrozenGuestClockTests
{
    private static readonly string[] OutlookGuests = { "OutlookAI-Indexed", "OutlookAI-Unindexed" };

    /// <summary>Every frozen checkpoint a run may start from: each guest's own, and those its record lists beside it.</summary>
    public static TheoryData<string, string> Checkpoints
    {
        get
        {
            TheoryData<string, string> all = new();
            foreach (string guest in OutlookGuests)
            {
                JsonObject own = Record(guest);
                all.Add(guest, own["checkpoint"]!.GetValue<string>());
                foreach (JsonNode? other in own["otherCheckpoints"]?.AsArray() ?? new JsonArray())
                {
                    all.Add(guest, other!["checkpoint"]!.GetValue<string>());
                }
            }

            return all;
        }
    }

    // ================================================================ the records

    [Fact]
    public void ExactlyTheTwoOutlookGuestsAreFrozen_NeverTheBuildVm_NorTheExchangeVm()
    {
        // The build VM's runner requires the host's clock within 2 s (Invoke-TestsOnBuildVm.ps1), and the sign-in to Microsoft 365
        // on OutlookAI-Exchange needs real time.
        string[] frozen = FrozenClocks().Select(p => p.Key).Where(k => !k.StartsWith('_')).OrderBy(k => k, StringComparer.Ordinal).ToArray();
        Assert.Equal(OutlookGuests.OrderBy(k => k, StringComparer.Ordinal), frozen);
    }

    [Theory]
    [MemberData(nameof(Checkpoints))]
    public void TheRecord_NamesItsCheckpoints_AndItsTwoInstantsAgree(string guest, string checkpoint)
    {
        JsonObject r = Record(guest, checkpoint);
        string parent = r["parentCheckpoint"]!.GetValue<string>();
        Assert.False(string.IsNullOrWhiteSpace(checkpoint));
        Assert.False(string.IsNullOrWhiteSpace(parent));
        Assert.NotEqual(parent, checkpoint);

        // Scripts read the Unix count, because ConvertFrom-Json loses the zone of an ISO text (Testbed/README.md section 5b).
        // People read the text. Both must be the same instant.
        DateTime text = ParseUtc(r["frozenUtc"]!.GetValue<string>());
        DateTime unix = DateTime.UnixEpoch.AddSeconds(r["frozenUnix"]!.GetValue<long>());
        Assert.Equal(text, unix);

        int start = r["suiteStartWithinMinutes"]!.GetValue<int>();
        int hold = r["checksHoldForMinutes"]!.GetValue<int>();
        Assert.InRange(start, 1, hold - 1);
    }

    // ================================================================ every check holds for every run

    [Theory]
    [MemberData(nameof(Checkpoints))]
    public void TheFrontierCheck_HoldsFromTheFrozenInstant_ToTheEndOfAnyRun(string guest, string checkpoint)
    {
        JsonObject r = Record(guest, checkpoint);
        (DateTime frozen, DateTime last) = Span(r);
        HubPopulationFact fact = LiveHubPopulationFreshness.Read(HubManifestHeader(guest, r));
        Assert.Equal(ParseUtc(r["hubPopulation"]!["anchorUtc"]!.GetValue<string>()), fact.AnchorUtc);

        // The guest's offset is that of the frozen date, summer time (+2 h), and it is the same at the end of any run. No run
        // crosses 2026-10-25, when winter time would leave a margin of only 55 minutes.
        TimeZoneInfo zone = TimeZoneInfo.FindSystemTimeZoneById(r["timeZone"]!.GetValue<string>());
        TimeSpan offset = zone.GetUtcOffset(frozen);
        Assert.Equal(offset, zone.GetUtcOffset(last));
        Assert.Equal(TimeSpan.FromHours(2), offset);

        // A restore comes up seconds before the instant; the guard allows two minutes either side of that.
        foreach (DateTime clock in new[] { frozen.AddMinutes(-2), frozen, last })
        {
            (bool proceed, string message) = LiveHubPopulationFreshness.Decide(fact, clock, offset);
            Assert.True(proceed, $"{guest} at {CorpusManifest.FormatUtc(clock)}: {message}");
        }
    }

    [Fact]
    public void OnTheIndexedGuest_CorpusAIsFreshForEveryRun_WhereARealClockWouldHaveStoppedTheTier()
    {
        JsonObject r = Record("OutlookAI-Indexed");
        (DateTime frozen, DateTime last) = Span(r);
        JsonObject corpus = LiveSettings("OutlookAI-Indexed")["corpus"]!.AsObject();
        int[] windows = corpus["windowDays"]!.AsArray().Select(n => n!.GetValue<int>()).ToArray();
        DateTime anchor = ParseUtc(corpus["anchorUtc"]!.GetValue<string>());
        var plan = new CorpusPlan(new CorpusPlanOptions(corpus["corpusId"]!.GetValue<string>(), corpus["seed"]!.GetValue<long>(), anchor));
        int count = corpus["itemCount"]!.GetValue<int>();

        Assert.Equal(CorpusFreshnessVerdict.Fresh, CorpusFreshness.Evaluate(plan, count, TimeSpan.Zero, frozen, windows).Verdict);
        Assert.Equal(CorpusFreshnessVerdict.Fresh, CorpusFreshness.Evaluate(plan, count, TimeSpan.Zero, last, windows).Verdict);

        // With a running clock the live tests would refuse from 2026-11-02, when these windows are empty.
        Assert.Equal(
            CorpusFreshnessVerdict.WindowsEmptied,
            CorpusFreshness.Evaluate(plan, count, TimeSpan.Zero, new DateTime(2026, 11, 2, 0, 0, 0, DateTimeKind.Utc), windows).Verdict);
    }

    [Fact]
    public void OnTheUnindexedGuest_NoHubItemLeavesTheSevenDayReach_DuringAnyRun()
    {
        // A search of an unindexed store reaches back MailService.EmptyIndexSweepWindow from the clock, so the tests there see
        // exactly the hub's items that are younger. The frozen clock keeps those the ones the hub was built with.
        JsonObject r = Record("OutlookAI-Unindexed");
        DateTime last = Span(r).Last;
        JsonObject hub = r["hubPopulation"]!.AsObject();
        DateTime anchor = ParseUtc(hub["anchorUtc"]!.GetValue<string>());
        var options = HubOptions(hub, anchor);
        var plan = new CorpusPlan(options);

        List<DateTime> dated = new();
        for (int ordinal = 1; ordinal <= plan.FixedItemCount!.Value; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            if (!spec.IsUndated)
            {
                dated.Add(spec.ReceivedUtc);
            }
        }

        int atTheBuild = dated.Count(d => d > anchor - MailService.EmptyIndexSweepWindow);
        int atTheEndOfAnyRun = dated.Count(d => d > last - MailService.EmptyIndexSweepWindow);
        Assert.True(atTheBuild > 0, "the hub has no item inside the seven-day reach at all");
        Assert.Equal(atTheBuild, atTheEndOfAnyRun);
    }

    [Fact]
    public void AHubThatReadsStaleOrFuture_OnAFrozenGuest_NamesTheMovedClock_NotOnlyTheRebuild()
    {
        // On a frozen guest these checks fail only because the clock moved. The message says so, and names the restore and the
        // guard.
        JsonObject r = Record("OutlookAI-Indexed");
        HubPopulationFact fact = LiveHubPopulationFreshness.Read(HubManifestHeader("OutlookAI-Indexed", r));
        TimeSpan summer = TimeSpan.FromHours(2);

        (bool stale, string late) = LiveHubPopulationFreshness.Decide(fact, fact.NewestDatedUtc.AddDays(40), summer);
        (bool future, string early) = LiveHubPopulationFreshness.Decide(fact, fact.NewestDatedUtc.AddHours(-50), summer);
        Assert.False(stale);
        Assert.False(future);
        foreach (string message in new[] { late, early })
        {
            Assert.Contains("FROZEN Outlook guest", message, StringComparison.Ordinal);
            Assert.Contains("Set-GuestClockFrozen.ps1 -Verify", message, StringComparison.Ordinal);
        }
    }

    // ================================================================ helpers

    private static (DateTime Frozen, DateTime Last) Span(JsonObject record)
    {
        DateTime frozen = ParseUtc(record["frozenUtc"]!.GetValue<string>());
        return (frozen, frozen.AddMinutes(record["checksHoldForMinutes"]!.GetValue<int>()));
    }

    private static CorpusPlanOptions HubOptions(JsonObject hub, DateTime anchor)
    {
        var options = new CorpusPlanOptions(hub["corpusId"]!.GetValue<string>(), hub["seed"]!.GetValue<long>(), anchor)
        {
            Population = CorpusPopulationKind.Hub,
            Owner = CorpusMailboxOwner.ForStore(hub["store"]!.GetValue<string>()),
            IncludeUndatedContacts = hub["includeUndatedContacts"]!.GetValue<bool>(),
            IncludeAllKinds = hub["includeAllKinds"]!.GetValue<bool>(),
        };

        // The recorded shape key is the one in the guest's manifest. The generator has to give the same one from the record.
        Assert.Equal(hub["shapeKey"]!.GetValue<string>(), options.ShapeKey);
        return options;
    }

    /// <summary>The hub manifest's header line as the frozen checkpoint holds it, from the record.</summary>
    private static string[] HubManifestHeader(string guest, JsonObject record)
    {
        JsonObject hub = record["hubPopulation"]!.AsObject();
        DateTime anchor = ParseUtc(hub["anchorUtc"]!.GetValue<string>());
        CorpusPlanOptions options = HubOptions(hub, anchor);
        Assert.Equal(LiveSettings(guest)["testHubStoreDisplayName"]!.GetValue<string>(), hub["store"]!.GetValue<string>());
        var header = new CorpusManifestHeader(
            CorpusManifest.CurrentVersion, options.CorpusId, options.Seed, CorpusManifest.FormatUtc(anchor),
            options.ShapeKey, hub["store"]!.GetValue<string>(), null, "PropertyAccessorDates", "PostAsNote");
        return new[] { CorpusManifest.RenderLine(header) };
    }

    private static DateTime ParseUtc(string text)
        => CorpusManifest.ParseUtc(text) ?? throw new InvalidOperationException($"'{text}' is not a UTC instant");

    private static JsonObject Record(string guest) => FrozenClocks()[guest]!.AsObject();

    /// <summary>
    /// The record of one of a guest's frozen checkpoints. One beside the guest's own is the same guest with something
    /// else in it, so its time zone and its hub are the guest's.
    /// </summary>
    private static JsonObject Record(string guest, string checkpoint)
    {
        JsonObject own = Record(guest);
        if (own["checkpoint"]!.GetValue<string>() == checkpoint)
        {
            return own;
        }

        JsonObject other = own["otherCheckpoints"]!.AsArray()
            .Single(o => o!["checkpoint"]!.GetValue<string>() == checkpoint)!.DeepClone().AsObject();
        other["timeZone"] = own["timeZone"]!.DeepClone();
        other["hubPopulation"] = own["hubPopulation"]!.DeepClone();
        return other;
    }

    private static JsonObject FrozenClocks() => Testbed()["frozenClocks"]!.AsObject();

    private static JsonObject LiveSettings(string guest) => Testbed()["liveTestSettings"]![guest]!.AsObject();

    private static JsonObject Testbed()
        => JsonNode.Parse(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "testbed.json")))!.AsObject();

}
