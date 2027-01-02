// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Whether a made-up mailbox still has mail in the periods it was made for (<see cref="CorpusFreshness"/>), and
/// whether the store holds what the plan says (<see cref="CorpusCensus"/>).
/// <para>
/// The live tests refuse a mailbox by these answers, and look for the mail sink before their first send, so their
/// settings and that look are tested here too.
/// </para>
/// </summary>
public class CorpusFreshnessTests
{
    private static readonly DateTime Anchor = new(2026, 8, 1, 0, 0, 0, DateTimeKind.Utc);

    private static CorpusPlan Plan(long seed = 4242, string id = "vm1")
        => new(new CorpusPlanOptions(id, seed, Anchor));

    /// <summary>A manifest holding every ordinal, each dated as if built with <paramref name="shift"/> applied.</summary>
    private static CorpusManifest ManifestFor(CorpusPlan plan, int count, TimeSpan shift, int undatedEvery = 0)
    {
        CorpusManifest manifest = CorpusManifest.Create(new CorpusManifestHeader(
            CorpusManifest.CurrentVersion,
            plan.Options.CorpusId,
            plan.Options.Seed,
            CorpusManifest.FormatUtc(plan.Options.AnchorUtc),
            plan.Options.ShapeKey,
            "Synthetic Data File",
            null,
            "PropertyAccessor",
            "InPlaceWithSentFlag"));
        for (int ordinal = 1; ordinal <= count; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            bool undated = undatedEvery > 0 && ordinal % undatedEvery == 0;
            manifest.Add(new CorpusManifestItem(
                ordinal,
                "SYNTH" + ordinal.ToString("D8", System.Globalization.CultureInfo.InvariantCulture),
                spec.FolderId,
                spec.BodyBytes,
                undated ? null : CorpusManifest.FormatUtc(spec.ReceivedUtc + shift)));
        }

        return manifest;
    }

    // ------------------------------------------------------------------ freshness

    [Fact]
    public void Freshness_IsFreshWhileTheCorpusSitsOnItsAnchor()
    {
        CorpusFreshnessReport report =
            CorpusFreshness.Evaluate(Plan(), 4_000, TimeSpan.Zero, Anchor.AddMinutes(30));
        Assert.Equal(CorpusFreshnessVerdict.Fresh, report.Verdict);
        Assert.True(CorpusFreshness.Decide(report).Proceed);
        Assert.All(report.Windows, w => Assert.True(w.StillInWindow > 0));
    }

    [Fact]
    public void Freshness_SixWeeksOnTheSevenDayWindowIsEmptyAndTheCheckFails()
    {
        // After six weeks the store still holds thousands of mails, and a question about the last seven days rightly
        // finds none. A test that asks it would pass and measure nothing.
        CorpusFreshnessReport report =
            CorpusFreshness.Evaluate(Plan(), 4_000, TimeSpan.Zero, Anchor.AddDays(42));

        Assert.Equal(CorpusFreshnessVerdict.WindowsEmptied, report.Verdict);
        Assert.Contains(7, report.EmptiedWindowDays);
        Assert.Contains(30, report.EmptiedWindowDays);
        Assert.DoesNotContain(365, report.EmptiedWindowDays);

        (bool proceed, string message) = CorpusFreshness.Decide(report);
        Assert.False(proceed);
        Assert.Contains("STALE", message, StringComparison.Ordinal);
        // The remedy is a rebuild, and this message is where an operator meets it.
        Assert.Contains("REBUILD", message, StringComparison.Ordinal);
        Assert.Contains("corpus-build", message, StringComparison.Ordinal);
        // The refusal states the consequence as a count, so an operator sees what a stale corpus costs.
        Assert.Contains("select 0 items", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Freshness_PastTheWidestWindowIsDeadRatherThanMerelyStale()
    {
        CorpusFreshnessReport report =
            CorpusFreshness.Evaluate(Plan(), 4_000, TimeSpan.Zero, Anchor.AddDays(400));
        Assert.Equal(CorpusFreshnessVerdict.Dead, report.Verdict);
        Assert.Equal(0, report.Windows[^1].StillInWindow);

        (bool proceed, string message) = CorpusFreshness.Decide(report);
        Assert.False(proceed);
        Assert.Contains("DEAD", message, StringComparison.Ordinal);
        Assert.Contains("EVERY window", message, StringComparison.Ordinal);
    }

    private static CorpusFreshnessReport OfManifest(CorpusPlan plan, CorpusManifest manifest, string? store, int count)
        => CorpusFreshness.OfManifest(plan, manifest, store, count, Anchor.AddMinutes(30), Array.Empty<int>(), out _);

    [Fact]
    public void Freshness_OfAManifest_CountsOnlyWhatItRecords()
    {
        CorpusPlan plan = Plan();
        Assert.Equal(CorpusFreshnessVerdict.Fresh, OfManifest(plan, ManifestFor(plan, 400, TimeSpan.Zero), "Synthetic Data File", 400).Verdict);

        // A build that stopped after its oldest items. The plan puts hundreds in every window, and the store holds none there.
        int oldest = Enumerable.Range(1, 400).MinBy(ordinal => plan.Describe(ordinal).ReceivedUtc);
        CorpusManifest stopped = CorpusManifest.Create(ManifestFor(plan, 0, TimeSpan.Zero).Header);
        stopped.Add(ManifestFor(plan, 400, TimeSpan.Zero).Items[oldest]);

        CorpusFreshnessReport report = OfManifest(plan, stopped, "Synthetic Data File", 400);
        Assert.NotEqual(CorpusFreshnessVerdict.Fresh, report.Verdict);
        Assert.All(report.Windows.Where(w => w.Days <= 30), w => Assert.Equal(0, w.StillInWindow));
    }

    [Theory]
    [InlineData(4243, "Synthetic Data File")]
    [InlineData(4242, "Another Data File")]
    public void Freshness_OfAnotherCorpussManifest_IsNotProven(long seed, string store)
    {
        CorpusManifest manifest = ManifestFor(Plan(seed), 400, TimeSpan.Zero);

        // With the dates of this plan in it, so that only its header tells.
        CorpusManifest dated = CorpusManifest.Create(manifest.Header);
        foreach (CorpusManifestItem item in ManifestFor(Plan(), 400, TimeSpan.Zero).Items.Values)
        {
            dated.Add(item);
        }

        CorpusFreshnessReport report = OfManifest(Plan(), dated, store, 400);

        Assert.Equal(CorpusFreshnessVerdict.Unprovable, report.Verdict);
        Assert.False(CorpusFreshness.Decide(report).Proceed);
    }

    [Fact]
    public void Freshness_AnAppliedShiftIsWhatKeepsItFresh()
    {
        // What counts is the date the store carries, not the one the plan gave.
        DateTime now = Anchor.AddDays(42);
        CorpusFreshnessReport report =
            CorpusFreshness.Evaluate(Plan(), 4_000, TimeSpan.FromDays(42), now);
        Assert.Equal(CorpusFreshnessVerdict.Fresh, report.Verdict);
        Assert.Equal(now, report.EffectiveAnchorUtc);
    }

    [Fact]
    public void Freshness_HonoursTheWindowsTheCallerActuallyTests()
    {
        // A machine that never asks about seven days is not broken when that period is empty. It names its own
        // periods.
        CorpusFreshnessReport all =
            CorpusFreshness.Evaluate(Plan(), 4_000, TimeSpan.Zero, Anchor.AddDays(42));
        CorpusFreshnessReport narrow =
            CorpusFreshness.Evaluate(Plan(), 4_000, TimeSpan.Zero, Anchor.AddDays(42), new[] { 60, 365 });

        Assert.Equal(CorpusFreshnessVerdict.WindowsEmptied, all.Verdict);
        Assert.Equal(CorpusFreshnessVerdict.Fresh, narrow.Verdict);
        Assert.Equal(new[] { 60, 365 }, narrow.Windows.Select(w => w.Days).ToArray());
    }

    [Fact]
    public void Freshness_AnUnprovableShiftRefusesRatherThanReadingAsFresh()
    {
        CorpusFreshnessReport report = CorpusFreshness.Evaluate(
            Plan(), 4_000, TimeSpan.Zero, Anchor.AddMinutes(30), windowDays: null, shiftProvable: false);
        Assert.Equal(CorpusFreshnessVerdict.Unprovable, report.Verdict);

        (bool proceed, string message) = CorpusFreshness.Decide(report);
        Assert.False(proceed);
        Assert.Contains("UNPROVABLE", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Freshness_WindowsAreReportedNarrowestFirstAndCountsNeverShrinkWithWidth()
    {
        CorpusFreshnessReport report =
            CorpusFreshness.Evaluate(Plan(), 4_000, TimeSpan.Zero, Anchor.AddDays(10));
        for (int i = 1; i < report.Windows.Count; i++)
        {
            Assert.True(report.Windows[i].Days > report.Windows[i - 1].Days);
            Assert.True(report.Windows[i].StillInWindow >= report.Windows[i - 1].StillInWindow);
            Assert.True(report.Windows[i].PlannedCount >= report.Windows[i - 1].PlannedCount);
        }
    }

    [Fact]
    public void Freshness_PlannedCountsAgreeWithThePlanReportItself()
    {
        // The plan's report and this check both count the items of a period. If their counts could differ, the check
        // would speak of numbers that the corpus never held.
        CorpusPlan plan = Plan();
        CorpusPlanReport sheet = plan.Report(1, 4_000);
        CorpusFreshnessReport freshness =
            CorpusFreshness.Evaluate(plan, 4_000, TimeSpan.Zero, Anchor.AddDays(42));

        Assert.Equal(CorpusPlan.MeasurementWindowDays.Count, freshness.Windows.Count);
        foreach (CorpusWindowFreshness window in freshness.Windows)
        {
            Assert.Equal(sheet.WithinDays[window.Days], window.PlannedCount);
        }
    }

    [Fact]
    public void Freshness_LiveCountsAreThePlannedOnesShiftedByTheCorpusAge()
    {
        // On the day of the anchor, what is still in each period is what was planned for it.
        CorpusPlan plan = Plan();
        CorpusPlanReport sheet = plan.Report(1, 4_000);
        CorpusFreshnessReport onAnchor =
            CorpusFreshness.Evaluate(plan, 4_000, TimeSpan.Zero, Anchor);

        foreach (CorpusWindowFreshness window in onAnchor.Windows)
        {
            Assert.Equal(sheet.WithinDays[window.Days], window.StillInWindow);
        }
    }

    // ------------------------------------------------------------------ shift derivation

    [Fact]
    public void Shift_IsDerivedFromTheManifestRatherThanRecordedAnywhere()
    {
        CorpusPlan plan = Plan();
        TimeSpan applied = TimeSpan.FromDays(42);
        (TimeSpan shift, bool provable) = CorpusFreshness.DeriveAppliedShift(
            plan, ManifestFor(plan, 500, applied), out int agreeing, out int dated);

        Assert.True(provable);
        Assert.Equal(applied, shift);
        Assert.Equal(500, agreeing);
        Assert.Equal(500, dated);
    }

    [Fact]
    public void Shift_SurvivesAMinorityOfItemsThatDisagree()
    {
        CorpusPlan plan = Plan();
        CorpusManifest manifest = ManifestFor(plan, 500, TimeSpan.FromDays(42));

        // Twenty items with a wrong date. A mean would move with them, and the most common shift does not.
        for (int ordinal = 1; ordinal <= 20; ordinal++)
        {
            manifest.Add(new CorpusManifestItem(
                ordinal, "SYNTH", 6, 100, CorpusManifest.FormatUtc(new DateTime(2001, 1, 1, 0, 0, 0, DateTimeKind.Utc))));
        }

        (TimeSpan shift, bool provable) =
            CorpusFreshness.DeriveAppliedShift(plan, manifest, out int agreeing, out _);
        Assert.True(provable);
        Assert.Equal(TimeSpan.FromDays(42), shift);
        Assert.Equal(480, agreeing);
    }

    [Fact]
    public void Shift_IsNotProvableWhenTooFewItemsAgree()
    {
        CorpusPlan plan = Plan();
        CorpusManifest manifest = ManifestFor(plan, 500, TimeSpan.FromDays(42));
        for (int ordinal = 1; ordinal <= 200; ordinal++)
        {
            manifest.Add(new CorpusManifestItem(
                ordinal,
                "SYNTH",
                6,
                100,
                CorpusManifest.FormatUtc(plan.Describe(ordinal).ReceivedUtc.AddDays(ordinal))));
        }

        (_, bool provable) = CorpusFreshness.DeriveAppliedShift(plan, manifest, out _, out _);
        Assert.False(provable);
    }

    [Fact]
    public void Shift_IsNotProvableWhenNothingIsDated()
    {
        CorpusPlan plan = Plan();
        CorpusManifest manifest = ManifestFor(plan, 100, TimeSpan.Zero, undatedEvery: 1);
        (TimeSpan shift, bool provable) = CorpusFreshness.DeriveAppliedShift(plan, manifest, out _, out int dated);
        Assert.False(provable);
        Assert.Equal(0, dated);
        Assert.Equal(TimeSpan.Zero, shift);
    }

    [Fact]
    public void Manifest_TakesTheLastLineForAnOrdinal()
    {
        // The manifest is append-only: a later line about an item replaces the earlier one.
        string header = CorpusManifest.RenderLine(new CorpusManifestHeader(
            CorpusManifest.CurrentVersion, "vm1", 4242, CorpusManifest.FormatUtc(Anchor),
            "shape", "Synthetic Data File", null, "PropertyAccessor", "InPlaceWithSentFlag"));
        string first = CorpusManifest.RenderLine(
            new CorpusManifestItem(1, "ID1", 6, 100, CorpusManifest.FormatUtc(Anchor.AddDays(-3))));
        string second = CorpusManifest.RenderLine(
            new CorpusManifestItem(1, "ID1", 0, 0, CorpusManifest.FormatUtc(Anchor.AddDays(39))));

        CorpusManifest manifest = CorpusManifest.Parse(new[] { header, first, second });
        Assert.Single(manifest.Items);
        Assert.Equal(CorpusManifest.FormatUtc(Anchor.AddDays(39)), manifest.Items[1].ReceivedUtc);
    }

    // ------------------------------------------------------------------ census

    private static IEnumerable<CorpusSighting> AsPlanned(CorpusPlan plan, int count)
    {
        for (int ordinal = 1; ordinal <= count; ordinal++)
        {
            yield return new CorpusSighting(ordinal, plan.Describe(ordinal).FolderId);
        }
    }

    [Fact]
    public void Census_IsCleanWhenEveryOrdinalExistsOnceWhereThePlanPutsIt()
    {
        CorpusPlan plan = Plan();
        CorpusCensusReport report = CorpusCensus.Compare(plan, 1_000, AsPlanned(plan, 1_000));
        Assert.Equal(0, report.Misplaced);
        Assert.Equal(0, report.DuplicatedOrdinals);
        Assert.Equal(0, report.MissingOrdinals);
        Assert.True(CorpusCensus.Decide(report).Clean);
    }

    [Fact]
    public void Census_CatchesTheWholeCorpusFiledAsDrafts()
    {
        // Outlook can file every item as a draft and report no failure. The check of recent mail then finds nearly
        // none of them.
        CorpusPlan plan = Plan();
        CorpusCensusReport report = CorpusCensus.Compare(
            plan,
            1_000,
            Enumerable.Range(1, 1_000).Select(o => new CorpusSighting(o, CorpusCensus.DraftsFolderId)));

        Assert.Equal(1_000, report.StrayDrafts);
        (bool clean, string message) = CorpusCensus.Decide(report);
        Assert.False(clean);
        Assert.Contains("DRAFTS", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Census_SplitsOutboxStraysByThePlannedReadState()
    {
        // Outlook can also queue unread items for sending. When every stray in the Outbox is an item that the plan
        // wants unread, writing the read state is the cause.
        CorpusPlan plan = Plan();
        var sightings = new List<CorpusSighting>();
        for (int ordinal = 1; ordinal <= 2_000; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            sightings.Add(new CorpusSighting(ordinal, spec.FolderId));
            if (!spec.IsRead)
            {
                sightings.Add(new CorpusSighting(ordinal, CorpusCensus.OutboxFolderId));
            }
        }

        CorpusCensusReport report = CorpusCensus.Compare(plan, 2_000, sightings);
        Assert.True(report.StrayOutbox > 0);
        Assert.Equal(report.StrayOutbox, report.StrayOutboxPlannedUnread);
        Assert.Equal(0, report.StrayOutboxPlannedRead);
        Assert.Equal(report.PlannedUnread, report.StrayOutboxPlannedUnread);

        (bool clean, string message) = CorpusCensus.Decide(report);
        Assert.False(clean);
        Assert.Contains("OUTBOX", message, StringComparison.Ordinal);
        Assert.Contains("queued for", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Census_ReportsTheUnreadPopulationTheOutboxCountHasToBeMatchedAgainst()
    {
        // The number of unread items in the plan of 40,000, against which the strays in an Outbox are held.
        CorpusPlanReport report = Plan().Report(1, 40_000);
        Assert.Equal(5_532, report.UnreadItems);
    }

    [Fact]
    public void Census_CountsDuplicatesAndMissingSeparately()
    {
        CorpusPlan plan = Plan();
        var sightings = AsPlanned(plan, 500).ToList();
        sightings.Add(new CorpusSighting(7, plan.Describe(7).FolderId));
        sightings.RemoveAll(s => s.Ordinal == 9);

        CorpusCensusReport report = CorpusCensus.Compare(plan, 500, sightings);
        Assert.Equal(1, report.DuplicatedOrdinals);
        Assert.Equal(1, report.MissingOrdinals);
        Assert.False(CorpusCensus.Decide(report).Clean);
    }

    // ------------------------------------------------------------------ placement probe

    [Fact]
    public void Placement_AnUnansweredTableCheckIsNotAFailedRung()
    {
        // The walk of a large folder's table can end at its row limit before it meets the item. That is no answer,
        // and may not read as "the item is not there".
        var inconclusive = new CorpusPlacementProbe(
            CorpusPlacementMethod.InPlaceWithSentFlag, "Inbox",
            ParentIsTargetFolder: true, TargetFolderTableContainsIt: false, SentFlagSet: true,
            LandedInFolderName: "Inbox", Error: null, TableCheckConclusive: false);

        Assert.False(CorpusPlacement.IsUsable(inconclusive));
        (bool proceed, string message) = CorpusPlacement.Decide(
            CorpusPlacementMethod.None, itemCount: 40_000, probes: new[] { inconclusive });

        Assert.False(proceed);
        Assert.Contains("UNPROVEN", message, StringComparison.Ordinal);
        Assert.DoesNotContain("NOT ACHIEVABLE", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Placement_AConclusiveAbsenceIsStillARefusalAboutTheStore()
    {
        var absent = new CorpusPlacementProbe(
            CorpusPlacementMethod.InPlaceWithSentFlag, "Inbox",
            ParentIsTargetFolder: true, TargetFolderTableContainsIt: false, SentFlagSet: true,
            LandedInFolderName: "Drafts", Error: null, TableCheckConclusive: true);

        (bool proceed, string message) = CorpusPlacement.Decide(
            CorpusPlacementMethod.None, itemCount: 40_000, probes: new[] { absent });
        Assert.False(proceed);
        Assert.Contains("NOT ACHIEVABLE", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Placement_ATableCheckIsConclusiveUnlessSaidOtherwise()
    {
        var probe = new CorpusPlacementProbe(
            CorpusPlacementMethod.InPlaceWithSentFlag, "Inbox", true, true, true, "Inbox", null);
        Assert.True(probe.TableCheckConclusive);
        Assert.True(CorpusPlacement.IsUsable(probe));
    }

    [Fact]
    public void ProbeFragment_IsBracketFreeAndSelectsOneOrdinal()
    {
        // No brackets: in a DASL LIKE pattern a '[' opens a set of characters, which matches nearly every subject,
        // and real mail would be selected.
        string fragment = CorpusPlan.DaslSubjectFragment("vm1", CorpusPlan.ProbeOrdinal);
        Assert.DoesNotContain('[', fragment);
        Assert.DoesNotContain(']', fragment);
        Assert.DoesNotContain('%', fragment);

        // And it must actually occur in the subject it is meant to select.
        string subject = new CorpusPlan(new CorpusPlanOptions("vm1", 4242, Anchor)).BuildSubject(1234);
        Assert.Contains(CorpusPlan.DaslSubjectFragment("vm1", 1234), subject, StringComparison.Ordinal);
        Assert.DoesNotContain(CorpusPlan.DaslSubjectFragment("vm1", 1235), subject, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ live settings block

    [Fact]
    public void CorpusSettings_AreCompleteOnlyWithEveryFieldTheCheckNeeds()
    {
        var complete = new CorpusSettings
        {
            StoreDisplayName = "Corpus A",
            ManifestPath = @"C:\corpus\vm1.jsonl",
            CorpusId = "vm1",
            Seed = 4242,
            AnchorUtc = "2026-08-01T00:00:00Z",
            ItemCount = 40_000,
        };
        Assert.True(complete.IsComplete);

        Assert.False(new CorpusSettings { StoreDisplayName = "Corpus A" }.IsComplete);
        Assert.False(new CorpusSettings
        {
            StoreDisplayName = "Corpus A",
            ManifestPath = @"C:\corpus\vm1.jsonl",
            CorpusId = "vm1",
            Seed = 4242,
            AnchorUtc = "2026-08-01T00:00:00Z",
            ItemCount = 0,
        }.IsComplete);
    }

    [Fact]
    public void LiveSettings_AcceptMachineProfileSpelledAsAString()
    {
        // The documented example spells it "Portable". A settings file written like that must not keep the live tests
        // from starting.
        const string json = """
        {
          "machineProfile": "Portable",
          "testHubStoreDisplayName": "test@vm.invalid",
          "expectedStoreDisplayNames": [ "test@vm.invalid" ]
        }
        """;
        LiveTestSettings settings = LiveTestSettings.Parse(json);
        Assert.Equal(LiveMachineProfile.Portable, settings.MachineProfile);
    }

    [Fact]
    public void LiveSettings_StillAcceptMachineProfileSpelledAsANumber()
    {
        const string json = """
        {
          "machineProfile": 1,
          "testHubStoreDisplayName": "test@vm.invalid",
          "expectedStoreDisplayNames": [ "test@vm.invalid" ]
        }
        """;
        Assert.Equal(LiveMachineProfile.Portable, LiveTestSettings.Parse(json).MachineProfile);
    }

    // ------------------------------------------------------------------ mail sink

    [Fact]
    public void Sink_IsCompleteOnlyWithBothHalves()
    {
        Assert.True(new MailSinkSettings().IsComplete);
        Assert.False(new MailSinkSettings { SubmitPort = 0 }.IsComplete);
        Assert.False(new MailSinkSettings { RetrievePort = 0 }.IsComplete);
        Assert.False(new MailSinkSettings { SubmitHost = "  " }.IsComplete);
        Assert.False(new MailSinkSettings { RetrieveHost = string.Empty }.IsComplete);
    }

    [Fact]
    public void LiveSettings_RejectAHalfWrittenMailSinkBlock()
    {
        const string json = """
        {
          "machineProfile": "Portable",
          "testHubStoreDisplayName": "test@vm.invalid",
          "expectedStoreDisplayNames": [ "test@vm.invalid" ],
          "mailSink": { "submitHost": "127.0.0.1", "submitPort": 25, "retrievePort": 0 }
        }
        """;
        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(() => LiveTestSettings.Parse(json));
        Assert.Contains("partially filled 'mailSink' block", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void LiveSettings_AbsentMailSinkMeansRealTransport()
    {
        const string json = """
        {
          "machineProfile": "Portable",
          "testHubStoreDisplayName": "test@vm.invalid",
          "expectedStoreDisplayNames": [ "test@vm.invalid" ]
        }
        """;
        LiveTestSettings settings = LiveTestSettings.Parse(json);
        Assert.Null(settings.MailSink);
        Assert.Contains("mailSink=none (real transport)", settings.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void LiveSettings_RejectAHalfWrittenCorpusBlock()
    {
        const string json = """
        {
          "machineProfile": "Portable",
          "testHubStoreDisplayName": "test@vm.invalid",
          "expectedStoreDisplayNames": [ "test@vm.invalid" ],
          "corpus": { "storeDisplayName": "Corpus A", "corpusId": "vm1" }
        }
        """;
        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(() => LiveTestSettings.Parse(json));
        Assert.Contains("partially filled 'corpus' block", ex.Message, StringComparison.Ordinal);
    }
}
