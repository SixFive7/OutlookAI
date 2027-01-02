// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the corpus tool decides before it writes an item: sizes, dates, the same result for the same seed, which
/// stores it refuses, what a teardown may delete, the form of the manifest, and whether a store keeps the dates it is
/// given. What Outlook does with the calls is not covered.
/// <para>
/// Two groups protect mail. The refusals decide in which store tens of thousands of items may be written. The
/// teardown's rule decides what may be deleted: a pattern over subjects can match real mail.
/// </para>
/// </summary>
public class CorpusGeneratorTests
{
    private static readonly DateTime Anchor = new(2026, 8, 1, 0, 0, 0, DateTimeKind.Utc);

    private static CorpusPlan Plan(long seed = 4242, string id = "vm1")
        => new(new CorpusPlanOptions(id, seed, Anchor));

    // ------------------------------------------------------------------ determinism

    [Fact]
    public void Describe_IsIdenticalAcrossTwoPlansWithTheSameSeed()
    {
        CorpusPlan a = Plan();
        CorpusPlan b = Plan();
        for (int ordinal = 1; ordinal <= 200; ordinal++)
        {
            Assert.Equal(a.Describe(ordinal), b.Describe(ordinal));
        }
    }

    [Fact]
    public void Describe_ChangesWithTheSeed()
    {
        CorpusPlan a = Plan(seed: 1);
        CorpusPlan b = Plan(seed: 2);
        int differences = 0;
        for (int ordinal = 1; ordinal <= 200; ordinal++)
        {
            if (a.Describe(ordinal) != b.Describe(ordinal))
            {
                differences++;
            }
        }

        // A seed that changes nothing is not used.
        Assert.True(differences > 190, $"only {differences} of 200 items changed with the seed");
    }

    [Fact]
    public void Describe_DoesNotDependOnHowManyItemsWereAskedFor()
    {
        // Nothing in the making of item N knows how many items were asked for, so a corpus can be added to.
        CorpusPlan plan = Plan();
        CorpusPlanReport small = plan.Report(1, 100);
        CorpusPlanReport large = plan.Report(1, 50_000);
        for (int ordinal = 1; ordinal <= 100; ordinal++)
        {
            Assert.Equal(plan.Describe(ordinal), Plan().Describe(ordinal));
        }

        Assert.Equal(100, small.ItemCount);
        Assert.Equal(50_000, large.ItemCount);
    }

    [Fact]
    public void Draw_PinsItsSequence()
    {
        // The same arguments give the same number, and each of them counts.
        Assert.Equal(CorpusPlan.Draw(1, 1, 1), CorpusPlan.Draw(1, 1, 1));
        Assert.NotEqual(CorpusPlan.Draw(1, 1, 1), CorpusPlan.Draw(1, 1, 2));
        Assert.NotEqual(CorpusPlan.Draw(1, 1, 1), CorpusPlan.Draw(1, 2, 1));
        Assert.NotEqual(CorpusPlan.Draw(1, 1, 1), CorpusPlan.Draw(2, 1, 1));
    }

    [Fact]
    public void BuildBody_IsExactlyTheAdvertisedLength()
    {
        CorpusPlan plan = Plan();
        foreach (int ordinal in new[] { 1, 7, 33, 512, 4_096 })
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            Assert.Equal(spec.BodyBytes, plan.BuildBody(spec).Length);
        }
    }

    [Fact]
    public void BuildBody_IsDeterministicAndAscii()
    {
        CorpusPlan a = Plan();
        CorpusPlan b = Plan();
        CorpusItemSpec spec = a.Describe(99);
        string body = a.BuildBody(spec);
        Assert.Equal(body, b.BuildBody(b.Describe(99)));

        // Other characters are written as \uXXXX in an answer, so the number of bytes would no longer follow from the
        // number of characters.
        Assert.All(body, c => Assert.True(c < 128, $"non-ASCII char U+{(int)c:X4} in body"));
    }

    [Fact]
    public void BuildBody_UsesQuotedHistoryForLargeItems()
    {
        CorpusPlan plan = Plan();
        CorpusItemSpec spec = FindSpec(plan, s => s.BodyBytes >= 40_000);
        Assert.Contains(">", plan.BuildBody(spec), StringComparison.Ordinal);
    }

    [Fact]
    public void BuildSubject_CarriesBothTagsAndTheOrdinal()
    {
        CorpusPlan plan = Plan();
        string subject = plan.BuildSubject(1234);
        Assert.Contains(CorpusPlan.SubjectTag, subject, StringComparison.Ordinal);
        Assert.Contains(CorpusPlan.CorpusTagOpen, subject, StringComparison.Ordinal);
        Assert.True(CorpusPlan.TryParseOrdinal(subject, "vm1", out int ordinal));
        Assert.Equal(1234, ordinal);
    }

    [Fact]
    public void SubjectTag_IsNotTheLiveTiersArtifactTag()
    {
        // The live tests' sweep may never select a corpus item. CorpusTagSeparationTests holds the whole rule.
        Assert.NotEqual(LiveOutlookTestMailer.SubjectTag, CorpusPlan.SubjectTag);
    }

    // ----------------------------------------------------------- size distribution

    [Fact]
    public void BodySizes_StayInsideTheirClass()
    {
        CorpusPlan plan = Plan();
        var byName = CorpusPlanOptions.DefaultSizeClasses.ToDictionary(c => c.Name, StringComparer.Ordinal);
        for (int ordinal = 1; ordinal <= 5_000; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            CorpusSizeClass sizeClass = byName[spec.SizeClass];
            Assert.InRange(spec.BodyBytes, sizeClass.MinBytes, sizeClass.MaxBytes - 1);
        }
    }

    [Fact]
    public void BodySizes_FollowTheConfiguredWeightsWithinTolerance()
    {
        CorpusPlanReport report = Plan().Report(1, 40_000);
        int total = CorpusPlanOptions.DefaultSizeClasses.Sum(c => c.Weight);
        foreach (CorpusSizeClass sizeClass in CorpusPlanOptions.DefaultSizeClasses)
        {
            double expected = 40_000.0 * sizeClass.Weight / total;
            double actual = report.BySizeClass[sizeClass.Name];
            Assert.True(
                Math.Abs(actual - expected) < Math.Max(60, expected * 0.08),
                $"{sizeClass.Name}: expected ~{expected:F0}, got {actual:F0}");
        }
    }

    [Fact]
    public void BodySizes_HaveALongTailRatherThanOneShape()
    {
        CorpusPlanReport report = Plan().Report(1, 40_000);
        Assert.True(report.BodiesAtLeast24Kb > 2_000, $"only {report.BodiesAtLeast24Kb} bodies >= 24 KB");
        Assert.True(report.BodiesAtLeast96Kb > 200, $"only {report.BodiesAtLeast96Kb} bodies >= 96 KB");

        // A median far below the mean is the long tail of a real mailbox. Bodies of one size would not show what a
        // large one costs.
        var sizes = new List<int>(40_000);
        CorpusPlan plan = Plan();
        for (int ordinal = 1; ordinal <= 40_000; ordinal++)
        {
            sizes.Add(plan.Describe(ordinal).BodyBytes);
        }

        sizes.Sort();
        int median = sizes[sizes.Count / 2];
        Assert.True(median * 4 < report.MeanBodyBytes, $"median {median} is not far below mean {report.MeanBodyBytes}");
        Assert.True(sizes[^1] > 500_000, $"largest body is only {sizes[^1]}");
    }

    [Fact]
    public void BodySizes_ReachPastTheSweepBodyCapSoCappingCanBeObserved()
    {
        // Without a body over the cap, the corpus could never show what cutting costs.
        CorpusPlanReport report = Plan().Report(1, 40_000);
        Assert.True(
            report.BodiesOverSweepBodyCap > 0,
            $"no body exceeds the {OutlookComSession.SweepBodyCharsCap} char sweep cap");
        Assert.True(report.BodiesOverSweepBodyCap < report.ItemCount / 100);
    }

    [Fact]
    public void TotalBodyBytes_IsTheSumOfTheItems()
    {
        CorpusPlan plan = Plan();
        long expected = 0;
        for (int ordinal = 1; ordinal <= 1_000; ordinal++)
        {
            expected += plan.Describe(ordinal).BodyBytes;
        }

        Assert.Equal(expected, plan.Report(1, 1_000).TotalBodyBytes);
    }

    // ---------------------------------------------------------------- date spread

    [Fact]
    public void Dates_StayInsideTheConfiguredSpan()
    {
        CorpusPlan plan = Plan();
        DateTime oldestAllowed = Anchor.AddDays(-1_460);
        for (int ordinal = 1; ordinal <= 5_000; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            Assert.InRange(spec.ReceivedUtc, oldestAllowed, Anchor);
            Assert.Equal(DateTimeKind.Utc, spec.ReceivedUtc.Kind);
        }
    }

    [Fact]
    public void Dates_MakeTheSevenDayAndSixtyDayWindowsSelectDifferentVolumes()
    {
        // If the two periods held the same mails, nothing measured over them would mean anything.
        CorpusPlanReport report = Plan().Report(1, 40_000);
        int within7 = report.WithinDays[7];
        int within60 = report.WithinDays[60];
        Assert.True(within7 > 0, "nothing falls inside 7 days");
        Assert.True(within60 > within7 * 2, $"60-day window ({within60}) is not meaningfully bigger than 7-day ({within7})");
        Assert.True(within60 < report.ItemCount, "the 60-day window selects the whole corpus");
    }

    [Fact]
    public void Dates_WindowCountsAreMonotonic()
    {
        CorpusPlanReport report = Plan().Report(1, 20_000);
        int[] marks = report.WithinDays.Keys.OrderBy(k => k).ToArray();
        for (int i = 1; i < marks.Length; i++)
        {
            Assert.True(
                report.WithinDays[marks[i]] >= report.WithinDays[marks[i - 1]],
                $"{marks[i]}d selects fewer than {marks[i - 1]}d");
        }
    }

    [Fact]
    public void Dates_SubmitTimeNeverFollowsDeliveryTime()
    {
        CorpusPlan plan = Plan();
        for (int ordinal = 1; ordinal <= 5_000; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            Assert.True(spec.SentUtc <= spec.ReceivedUtc, $"item {ordinal} was submitted after it was delivered");
            if (spec.FolderId == 5)
            {
                Assert.Equal(spec.ReceivedUtc, spec.SentUtc); // a sent item is its own origin
            }
        }
    }

    [Fact]
    public void Dates_AreControlledByTheAnchorRatherThanTheClock()
    {
        var earlier = new CorpusPlan(new CorpusPlanOptions("vm1", 4242, Anchor.AddYears(-2)));
        CorpusPlan later = Plan();
        Assert.Equal(
            earlier.Describe(1).ReceivedUtc.AddYears(2),
            later.Describe(1).ReceivedUtc);
    }

    [Fact]
    public void Plan_RefusesALocalAnchor()
    {
        // A local anchor moves with the machine's time zone and with daylight saving, so the same seed would give
        // another corpus.
        Assert.Throws<ArgumentException>(() =>
            new CorpusPlan(new CorpusPlanOptions("vm1", 1, new DateTime(2026, 8, 1, 0, 0, 0, DateTimeKind.Local))));
    }

    [Fact]
    public void Plan_RefusesAnUnusableShape()
    {
        Assert.Throws<ArgumentException>(() => new CorpusPlan(new CorpusPlanOptions(string.Empty, 1, Anchor)));
        Assert.Throws<ArgumentException>(() => new CorpusPlan(new CorpusPlanOptions("has space", 1, Anchor)));
        Assert.Throws<ArgumentException>(() => new CorpusPlan(new CorpusPlanOptions("bad]id", 1, Anchor)));
        Assert.Throws<ArgumentException>(() => new CorpusPlan(
            new CorpusPlanOptions("vm1", 1, Anchor) { SizeClasses = new[] { new CorpusSizeClass("x", 1, 10, 10) } }));
        Assert.Throws<ArgumentException>(() => new CorpusPlan(
            new CorpusPlanOptions("vm1", 1, Anchor) { DateBands = new[] { new CorpusDateBand("x", 1, 5, 5) } }));
        Assert.Throws<ArgumentException>(() => new CorpusPlan(
            new CorpusPlanOptions("vm1", 1, Anchor) { Folders = new[] { new CorpusFolderShare(6, "Inbox", 0) } }));
    }

    [Fact]
    public void Folders_CoverTheFourTheSweepVisits()
    {
        CorpusPlanReport report = Plan().Report(1, 20_000);
        foreach (int folderId in new[] { 6, 5, 3, 23 })
        {
            Assert.True(report.ByFolderId.TryGetValue(folderId, out int count) && count > 0,
                $"folder {folderId} got no items");
        }

        Assert.Equal(20_000, report.ByFolderId.Values.Sum());
    }

    [Fact]
    public void ReadState_LeavesAMinorityOfArrivalMailUnread()
    {
        CorpusPlan plan = Plan();
        int unread = 0;
        int arrivals = 0;
        for (int ordinal = 1; ordinal <= 20_000; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            if (spec.FolderId is 6 or 23)
            {
                arrivals++;
                if (!spec.IsRead)
                {
                    unread++;
                }
            }
            else
            {
                Assert.True(spec.IsRead);
            }
        }

        Assert.InRange(unread, arrivals / 10, arrivals / 2);
    }

    // ----------------------------------------------------------- shape key / resume

    [Fact]
    public void ShapeKey_ChangesWithEveryPartOfTheShape()
    {
        var baseline = new CorpusPlanOptions("vm1", 1, Anchor);
        Assert.Equal(baseline.ShapeKey, new CorpusPlanOptions("vm1", 1, Anchor).ShapeKey);
        Assert.NotEqual(baseline.ShapeKey, new CorpusPlanOptions("vm2", 1, Anchor).ShapeKey);
        Assert.NotEqual(baseline.ShapeKey, new CorpusPlanOptions("vm1", 2, Anchor).ShapeKey);
        Assert.NotEqual(baseline.ShapeKey, new CorpusPlanOptions("vm1", 1, Anchor.AddDays(1)).ShapeKey);
        Assert.NotEqual(
            baseline.ShapeKey,
            (baseline with { SizeClasses = new[] { new CorpusSizeClass("only", 1, 10, 20) } }).ShapeKey);
        Assert.NotEqual(
            baseline.ShapeKey,
            (baseline with { DateBands = new[] { new CorpusDateBand("only", 1, 0, 5) } }).ShapeKey);
        Assert.NotEqual(
            baseline.ShapeKey,
            (baseline with { Folders = new[] { new CorpusFolderShare(6, "Inbox", 1) } }).ShapeKey);
    }

    // -------------------------------------------------------------- store refusals

    private static CorpusStoreFacts GoodFacts(string name = "Corpus PST")
        => new(name, true, 3, @"D:\corpus\corpus.pst");

    [Fact]
    public void Store_AcceptedOnlyWhenTheAllowlistAndAllFourFactsAgree()
    {
        Assert.Equal(
            CorpusStoreRefusal.None,
            CorpusSafety.EvaluateStore(GoodFacts(), new[] { "Corpus PST" }));
    }

    [Fact]
    public void Store_RefusedWithoutAnAllowlist()
    {
        Assert.Equal(CorpusStoreRefusal.NoAllowlist, CorpusSafety.EvaluateStore(GoodFacts(), null));
        Assert.Equal(CorpusStoreRefusal.NoAllowlist, CorpusSafety.EvaluateStore(GoodFacts(), Array.Empty<string>()));
    }

    [Fact]
    public void Store_RefusedWhenItIsNotOnTheAllowlist()
    {
        Assert.Equal(
            CorpusStoreRefusal.NotOnAllowlist,
            CorpusSafety.EvaluateStore(GoodFacts("Production Mailbox"), new[] { "Corpus PST" }));
    }

    [Fact]
    public void Store_AllowlistMatchesWholeNamesOnlyAndNeverAPattern()
    {
        // A prefix, a suffix or a wildcard does not match: a pattern can match more than was meant.
        Assert.Equal(
            CorpusStoreRefusal.NotOnAllowlist,
            CorpusSafety.EvaluateStore(GoodFacts("Corpus PST (production)"), new[] { "Corpus PST" }));
        Assert.Equal(
            CorpusStoreRefusal.NotOnAllowlist,
            CorpusSafety.EvaluateStore(GoodFacts("Corpus"), new[] { "Corpus PST" }));
        Assert.Equal(
            CorpusStoreRefusal.NotOnAllowlist,
            CorpusSafety.EvaluateStore(GoodFacts("Corpus PST"), new[] { "*" }));
        Assert.Equal(
            CorpusStoreRefusal.NotOnAllowlist,
            CorpusSafety.EvaluateStore(GoodFacts("Corpus PST"), new[] { "%" }));
    }

    [Fact]
    public void Store_AllowlistIgnoresCaseAndSurroundingWhitespace()
    {
        Assert.Equal(
            CorpusStoreRefusal.None,
            CorpusSafety.EvaluateStore(GoodFacts("corpus pst"), new[] { "  Corpus PST  " }));
    }

    [Fact]
    public void Store_RefusedWhenItBelongsToAMailAccount()
    {
        Assert.Equal(
            CorpusStoreRefusal.NotADataFileStore,
            CorpusSafety.EvaluateStore(GoodFacts() with { IsDataFileStore = false }, new[] { "Corpus PST" }));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(4)]
    public void Store_RefusedForEveryExchangeStoreType(int exchangeStoreType)
    {
        Assert.Equal(
            CorpusStoreRefusal.ExchangeStore,
            CorpusSafety.EvaluateStore(
                GoodFacts() with { ExchangeStoreType = exchangeStoreType }, new[] { "Corpus PST" }));
    }

    [Theory]
    [InlineData(@"D:\corpus\corpus.ost")]
    [InlineData(@"D:\corpus\corpus")]
    [InlineData("")]
    public void Store_RefusedWhenTheBackingFileIsNotAPst(string filePath)
    {
        Assert.Equal(
            CorpusStoreRefusal.NotAPstFile,
            CorpusSafety.EvaluateStore(GoodFacts() with { FilePath = filePath }, new[] { "Corpus PST" }));
    }

    [Fact]
    public void Store_RefusedWhenAFactCouldNotBeRead()
    {
        // A store of which something is not known is not written to.
        foreach (CorpusStoreFacts facts in new[]
                 {
                     GoodFacts() with { IsDataFileStore = null },
                     GoodFacts() with { ExchangeStoreType = null },
                     GoodFacts() with { FilePath = null },
                 })
        {
            Assert.Equal(CorpusStoreRefusal.Unprovable, CorpusSafety.EvaluateStore(facts, new[] { "Corpus PST" }));
        }
    }

    [Fact]
    public void Store_RefusedWhenItHasNoName()
    {
        Assert.Equal(
            CorpusStoreRefusal.NoStoreName,
            CorpusSafety.EvaluateStore(GoodFacts() with { DisplayName = null }, new[] { "Corpus PST" }));
    }

    [Fact]
    public void Store_ExplanationNamesOnlyTheOffendingStore()
    {
        string text = CorpusSafety.Explain(
            CorpusStoreRefusal.NotOnAllowlist, GoodFacts("Production Mailbox"), NoAccounts());
        Assert.Contains("Production Mailbox", text, StringComparison.Ordinal);
        Assert.Contains("REFUSING", text, StringComparison.Ordinal);
        Assert.Contains("--allow-store", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Corpus PST", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Store_ExplanationNamesTheBoundProfileAndNotOnlyTheStore()
    {
        // The tool logs on with the default profile, which need not be that of the Outlook on the screen. The store's
        // name alone does not say which profile was looked at.
        string text = CorpusSafety.Explain(
            CorpusStoreRefusal.ProfileCanSend,
            GoodFacts() with { DisplayName = null },
            new CorpusProfileFacts(1, 0, 0, "Outlook Measurement Profile"));
        Assert.Contains("(unnamed store)", text, StringComparison.Ordinal);
        Assert.Contains("Outlook Measurement Profile", text, StringComparison.Ordinal);
        Assert.Contains("DEFAULT profile", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Store_ExplanationSaysSoWhenTheProfileNameCouldNotBeRead()
    {
        // An empty place would read as "there is no profile".
        string refusal = CorpusSafety.Explain(
            CorpusStoreRefusal.NotOnAllowlist,
            GoodFacts("Production Mailbox"),
            new CorpusProfileFacts(1, 0, 0));
        Assert.Contains("(profile name unreadable)", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void Store_AcceptanceAlsoNamesTheBoundProfile()
    {
        string text = CorpusSafety.Explain(
            CorpusStoreRefusal.None, GoodFacts(), new CorpusProfileFacts(0, 0, 0, "Measurement"));
        Assert.Contains("accepted as a corpus target", text, StringComparison.Ordinal);
        Assert.Contains("Measurement", text, StringComparison.Ordinal);
    }

    // -------------------------------------------------- profile / send capability

    private static CorpusProfileFacts NoAccounts() => new(0, 0, 0);

    [Fact]
    public void Profile_AcceptedOnlyWhenThereAreNoAccountsAtAll()
    {
        Assert.Equal(CorpusStoreRefusal.None, CorpusSafety.EvaluateProfile(NoAccounts()));
    }

    [Fact]
    public void Profile_RefusedWhenAnAccountDeliversIntoTheTargetStore()
    {
        // Items that end up in the Outbox would be sent by a profile with an account.
        Assert.Equal(
            CorpusStoreRefusal.TargetIsAccountDeliveryStore,
            CorpusSafety.EvaluateProfile(new CorpusProfileFacts(2, 1, 0)));
    }

    [Fact]
    public void Profile_RefusedWhenAnyAccountExistsEvenIfNoneDeliversHere()
    {
        // An account can send a mail from any store, because SendUsingAccount is set per mail. So only a profile
        // without accounts cannot send from this one.
        Assert.Equal(
            CorpusStoreRefusal.ProfileCanSend,
            CorpusSafety.EvaluateProfile(new CorpusProfileFacts(1, 0, 0)));
    }

    [Fact]
    public void Profile_RefusedWhenItCannotBeProven()
    {
        Assert.Equal(
            CorpusStoreRefusal.ProfileUnprovable,
            CorpusSafety.EvaluateProfile(new CorpusProfileFacts(null, 0, 0)));
        Assert.Equal(
            CorpusStoreRefusal.ProfileUnprovable,
            CorpusSafety.EvaluateProfile(new CorpusProfileFacts(3, 0, 1)));
    }

    [Fact]
    public void Profile_UnprovableOutranksDeliveringSoTheWeakerVerdictIsNeverReported()
    {
        // An account whose delivery store did not read may deliver here, so the answer is "not proven" and not "one
        // account delivers here".
        Assert.Equal(
            CorpusStoreRefusal.ProfileUnprovable,
            CorpusSafety.EvaluateProfile(new CorpusProfileFacts(3, 1, 1)));
    }

    [Fact]
    public void Evaluate_RequiresBothTheStoreAndTheProfileToPass()
    {
        Assert.Equal(
            CorpusStoreRefusal.None,
            CorpusSafety.Evaluate(GoodFacts(), NoAccounts(), new[] { "Corpus PST" }));

        // A local data file is not enough: it can be where an account delivers.
        Assert.Equal(
            CorpusStoreRefusal.TargetIsAccountDeliveryStore,
            CorpusSafety.Evaluate(GoodFacts(), new CorpusProfileFacts(1, 1, 0), new[] { "Corpus PST" }));

        // The store comes first when both fail: a wrong store is the likelier mistake.
        Assert.Equal(
            CorpusStoreRefusal.NotOnAllowlist,
            CorpusSafety.Evaluate(GoodFacts("Other"), new CorpusProfileFacts(1, 1, 0), new[] { "Corpus PST" }));
    }

    [Fact]
    public void Profile_RefusalMessageSaysWhatToDoAndOffersNoFlag()
    {
        string text = CorpusSafety.Explain(
            CorpusStoreRefusal.ProfileCanSend, GoodFacts(), new CorpusProfileFacts(1, 0, 0));
        Assert.Contains("no mail accounts", text, StringComparison.Ordinal);
        Assert.Contains("There is no flag for this", text, StringComparison.Ordinal);
        Assert.Contains("Outbox", text, StringComparison.Ordinal);
        Assert.DoesNotContain("--allow-store", text, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ placement

    private static CorpusPlacementProbe PlacementProbe(
        CorpusPlacementMethod method,
        bool parentMatches = true,
        bool inTable = true,
        bool sentFlag = true,
        string? landedIn = "Inbox",
        string? error = null)
        => new(method, "Inbox", parentMatches, inTable, sentFlag, landedIn, error);

    [Fact]
    public void Placement_IsUsableOnlyWhenTheItemIsParentedThereAndInThatFoldersTable()
    {
        Assert.True(CorpusPlacement.IsUsable(PlacementProbe(CorpusPlacementMethod.InPlaceWithSentFlag)));
        Assert.False(CorpusPlacement.IsUsable(
            PlacementProbe(CorpusPlacementMethod.InPlaceWithSentFlag, parentMatches: false)));
        Assert.False(CorpusPlacement.IsUsable(
            PlacementProbe(CorpusPlacementMethod.InPlaceWithSentFlag, inTable: false)));
        Assert.False(CorpusPlacement.IsUsable(
            PlacementProbe(CorpusPlacementMethod.InPlaceWithSentFlag, error: "refused")));
    }

    [Fact]
    public void Placement_DoesNotRequireTheSentFlagItself()
    {
        // What counts is that the item is in the folder and in its table, not how it came there.
        Assert.True(CorpusPlacement.IsUsable(
            PlacementProbe(CorpusPlacementMethod.DraftsThenMove, sentFlag: false)));
    }

    [Fact]
    public void Placement_FolderTableIsTheDecidingSignal()
    {
        // An item can have the right parent and still be missing from the table that the check of recent mail reads.
        // Such a corpus looks right in Outlook and measures as an empty store.
        Assert.False(CorpusPlacement.IsUsable(
            PlacementProbe(CorpusPlacementMethod.InPlaceWithSentFlag, parentMatches: true, inTable: false)));
    }

    [Fact]
    public void Placement_ChoosesTheCheapestRungThatVerified()
    {
        Assert.Equal(
            CorpusPlacementMethod.InPlaceWithSentFlag,
            CorpusPlacement.Choose(new[]
            {
                PlacementProbe(CorpusPlacementMethod.InPlaceWithSentFlag),
                PlacementProbe(CorpusPlacementMethod.DraftsThenMoveWithSentFlag),
            }));

        Assert.Equal(
            CorpusPlacementMethod.DraftsThenMoveWithSentFlag,
            CorpusPlacement.Choose(new[]
            {
                PlacementProbe(CorpusPlacementMethod.InPlaceWithSentFlag, inTable: false, landedIn: "Drafts"),
                PlacementProbe(CorpusPlacementMethod.DraftsThenMoveWithSentFlag),
                PlacementProbe(CorpusPlacementMethod.DraftsThenMove),
            }));

        Assert.Equal(CorpusPlacementMethod.None, CorpusPlacement.Choose(Array.Empty<CorpusPlacementProbe>()));
    }

    [Fact]
    public void Placement_LadderKeepsThePlainSaveAsAControlRung()
    {
        // InPlaceOnly shows what the store does with an item that is only saved. It is last, so it is never chosen
        // over one that works.
        Assert.Equal(CorpusPlacementMethod.InPlaceOnly, CorpusPlacement.Ladder[^1]);
        Assert.Equal(CorpusPlacementMethod.InPlaceWithSentFlag, CorpusPlacement.Ladder[0]);
        Assert.Equal(4, CorpusPlacement.Ladder.Length);
        Assert.Equal(CorpusPlacement.Ladder.Length, CorpusPlacement.Ladder.Distinct().Count());
    }

    [Fact]
    public void Placement_MechanicsMatchTheirRungNames()
    {
        Assert.False(CorpusPlacement.CreatesInDrafts(CorpusPlacementMethod.InPlaceWithSentFlag));
        Assert.False(CorpusPlacement.RequiresMove(CorpusPlacementMethod.InPlaceWithSentFlag));
        Assert.True(CorpusPlacement.WritesSentFlag(CorpusPlacementMethod.InPlaceWithSentFlag));

        Assert.True(CorpusPlacement.CreatesInDrafts(CorpusPlacementMethod.DraftsThenMoveWithSentFlag));
        Assert.True(CorpusPlacement.RequiresMove(CorpusPlacementMethod.DraftsThenMoveWithSentFlag));
        Assert.True(CorpusPlacement.WritesSentFlag(CorpusPlacementMethod.DraftsThenMoveWithSentFlag));

        Assert.True(CorpusPlacement.CreatesInDrafts(CorpusPlacementMethod.DraftsThenMove));
        Assert.True(CorpusPlacement.RequiresMove(CorpusPlacementMethod.DraftsThenMove));
        Assert.False(CorpusPlacement.WritesSentFlag(CorpusPlacementMethod.DraftsThenMove));

        Assert.False(CorpusPlacement.CreatesInDrafts(CorpusPlacementMethod.InPlaceOnly));
        Assert.False(CorpusPlacement.RequiresMove(CorpusPlacementMethod.InPlaceOnly));
        Assert.False(CorpusPlacement.WritesSentFlag(CorpusPlacementMethod.InPlaceOnly));
    }

    [Fact]
    public void Placement_RefusalStatesTheConsequenceAsACount()
    {
        (bool proceed, string message) =
            CorpusPlacement.Decide(CorpusPlacementMethod.None, allowDraftsPlacement: false, itemCount: 40_000);
        Assert.False(proceed);
        Assert.Contains("0 of 40,000 items", message, StringComparison.Ordinal);
        Assert.Contains("NOT Drafts", message, StringComparison.Ordinal);
        Assert.Contains("Refusing to build", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Placement_OverrideIsAllowedButSaysWhatIsLost()
    {
        (bool proceed, string message) =
            CorpusPlacement.Decide(CorpusPlacementMethod.None, allowDraftsPlacement: true, itemCount: 40_000);
        Assert.True(proceed);
        Assert.Contains("CANNOT be used to measure the freshness sweep at all", message, StringComparison.Ordinal);
        Assert.Contains("step 2", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Placement_VerifiedMessageWarnsWhenTheChosenRungMoves()
    {
        (_, string moved) = CorpusPlacement.Decide(
            CorpusPlacementMethod.DraftsThenMoveWithSentFlag, allowDraftsPlacement: false, itemCount: 10);
        Assert.Contains("POST-move EntryID", moved, StringComparison.Ordinal);

        (_, string inPlace) = CorpusPlacement.Decide(
            CorpusPlacementMethod.InPlaceWithSentFlag, allowDraftsPlacement: false, itemCount: 10);
        Assert.DoesNotContain("POST-move", inPlace, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ placement off the default store

    [Fact]
    public void Placement_ANonDefaultStore_IsProbedOnlyWithTheRungMeasuredToStayInIt()
    {
        // In a store that is not the profile's default one, the first save of a new unsent mail lands in the default
        // store's Drafts, also with InPlaceReceived. Only PostAsNote stays where it is aimed, so nothing else is
        // tried there.
        Assert.Equal(CorpusPlacement.Ladder, CorpusPlacement.LadderFor(targetIsDefaultStore: true));
        Assert.Equal(new[] { CorpusPlacementMethod.PostAsNote }, CorpusPlacement.LadderFor(targetIsDefaultStore: false));
        Assert.Empty(CorpusPlacement.Ladder.Intersect(CorpusPlacement.NonDefaultStoreLadder));

        // InPlaceReceived is in no ladder, and a result that names it is never chosen.
        Assert.DoesNotContain(CorpusPlacementMethod.InPlaceReceived, CorpusPlacement.LadderFor(true));
        Assert.DoesNotContain(CorpusPlacementMethod.InPlaceReceived, CorpusPlacement.LadderFor(false));
        Assert.Equal(CorpusPlacementMethod.None, CorpusPlacement.Choose(new[] { PlacementProbe(CorpusPlacementMethod.InPlaceReceived) }));

        // The ladder of the default store.
        Assert.Equal(
            new[]
            {
                CorpusPlacementMethod.InPlaceWithSentFlag, CorpusPlacementMethod.DraftsThenMoveWithSentFlag,
                CorpusPlacementMethod.DraftsThenMove, CorpusPlacementMethod.InPlaceOnly,
            },
            CorpusPlacement.Ladder);
    }

    [Fact]
    public void Placement_TheNonDefaultRung_NeverMovesAndNeverTouchesDrafts()
    {
        foreach (CorpusPlacementMethod method in CorpusPlacement.NonDefaultStoreLadder)
        {
            Assert.False(CorpusPlacement.CreatesInDrafts(method));
            Assert.False(CorpusPlacement.RequiresMove(method));
        }

        // InPlaceReceived writes PR_MESSAGE_FLAGS before the first save, which does not keep its item in the store.
        Assert.True(CorpusPlacement.WritesFlagsBeforeSave(CorpusPlacementMethod.InPlaceReceived));
        Assert.True(CorpusPlacement.WritesSentFlag(CorpusPlacementMethod.InPlaceReceived));
        Assert.False(CorpusPlacement.CreatesAsPost(CorpusPlacementMethod.InPlaceReceived));

        // Outlook makes a post in the sent state, so PostAsNote has no flag to clear.
        Assert.True(CorpusPlacement.CreatesAsPost(CorpusPlacementMethod.PostAsNote));
        Assert.False(CorpusPlacement.WritesFlagsBeforeSave(CorpusPlacementMethod.PostAsNote));
        Assert.False(CorpusPlacement.WritesSentFlag(CorpusPlacementMethod.PostAsNote));

        foreach (CorpusPlacementMethod method in CorpusPlacement.Ladder)
        {
            Assert.False(CorpusPlacement.WritesFlagsBeforeSave(method));
            Assert.False(CorpusPlacement.CreatesAsPost(method));
        }
    }

    [Fact]
    public void Placement_ARungWhoseFirstSaveLandedInAnotherStore_IsUnusable_WhateverElseItAchieved()
    {
        CorpusPlacementProbe outside = PlacementProbe(CorpusPlacementMethod.InPlaceReceived) with { WroteOutsideTargetStore = true };
        Assert.False(CorpusPlacement.IsUsable(outside));

        // And Choose skips it for the next rung that stayed.
        Assert.Equal(
            CorpusPlacementMethod.PostAsNote,
            CorpusPlacement.Choose(new[] { outside, PlacementProbe(CorpusPlacementMethod.PostAsNote) }));
        Assert.Equal(CorpusPlacementMethod.None, CorpusPlacement.Choose(new[] { outside }));
    }

    [Fact]
    public void Placement_AnItemInAFolderNobodyCanSee_IsUnusable_AndTheBuildIsRefused()
    {
        // For a data file without an Inbox GetDefaultFolder returns the nameless root above the folders that Outlook
        // shows. An item there is in its folder and in the folder's table, and nobody can see it.
        CorpusPlacementProbe hidden = new(
            CorpusPlacementMethod.DraftsThenMoveWithSentFlag, string.Empty, true, true, false, string.Empty, null, TargetVisible: false);
        Assert.False(CorpusPlacement.IsUsable(hidden));

        (bool proceed, string message) = CorpusPlacement.Decide(
            CorpusPlacement.Choose(new[] { hidden }), allowDraftsPlacement: true, itemCount: 300, probes: new[] { hidden });
        Assert.False(proceed);
        Assert.Contains("VISIBLE tree", message, StringComparison.Ordinal);
        Assert.Contains("Refusing to build", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Placement_AnOutsideWrite_IsReportedByRung_EvenWhenAnotherRungVerified()
    {
        CorpusPlacementProbe outside = PlacementProbe(CorpusPlacementMethod.InPlaceReceived) with { WroteOutsideTargetStore = true };
        CorpusPlacementProbe post = PlacementProbe(CorpusPlacementMethod.PostAsNote);

        (bool proceed, string message) = CorpusPlacement.Decide(
            CorpusPlacementMethod.PostAsNote, false, 56, new[] { outside, post }, targetIsDefaultStore: false);
        Assert.True(proceed, message);
        Assert.Contains("InPlaceReceived", message, StringComparison.Ordinal);
        Assert.Contains("OUTSIDE the target store", message, StringComparison.Ordinal);
        Assert.Contains("VERIFIED via PostAsNote", message, StringComparison.Ordinal);

        (bool none, string refused) = CorpusPlacement.Decide(
            CorpusPlacementMethod.None, true, 56, new[] { outside, outside with { Method = CorpusPlacementMethod.PostAsNote } }, targetIsDefaultStore: false);
        Assert.False(none);
        Assert.Contains("No rung that stays in the target store verified", refused, StringComparison.Ordinal);
    }

    [Fact]
    public void Placement_OnANonDefaultStore_TheDraftsOverrideCannotRescueABuild()
    {
        // --allow-drafts-placement builds a corpus that lives in Drafts. On a store that is not the
        // default, "Drafts" is ANOTHER STORE's Drafts - so the override is refused, and the refusal names
        // the route the maintainer decided for that case (Q88 (a), 2026-09-27).
        CorpusPlacementProbe failed = PlacementProbe(CorpusPlacementMethod.PostAsNote, parentMatches: false, inTable: false);
        (bool proceed, string message) = CorpusPlacement.Decide(
            CorpusPlacementMethod.None, allowDraftsPlacement: true, itemCount: 56,
            probes: new[] { failed }, targetIsDefaultStore: false);
        Assert.False(proceed);
        Assert.Contains("--allow-drafts-placement cannot help here", message, StringComparison.Ordinal);
        Assert.Contains("- PostAsNote -", message, StringComparison.Ordinal);
        Assert.Contains("a profile where it IS the default", message, StringComparison.Ordinal);

        // The default store's override is unchanged.
        Assert.True(CorpusPlacement.Decide(CorpusPlacementMethod.None, allowDraftsPlacement: true, itemCount: 56,
            probes: new[] { failed with { Method = CorpusPlacementMethod.InPlaceOnly } }, targetIsDefaultStore: true).Proceed);
    }

    [Fact]
    public void Placement_WhatTheHubProbeMeasured_DecidesPostAsNote()
    {
        // One whose first save went to another store, and the post that stayed: the build goes on with the post.
        CorpusPlacementProbe inPlace = new(
            CorpusPlacementMethod.InPlaceReceived, "Inbox", false, false, false, null,
            "its first save landed in another store", true, WroteOutsideTargetStore: true, TargetVisible: true);
        CorpusPlacementProbe post = new(
            CorpusPlacementMethod.PostAsNote, "Inbox", true, true, true, "Inbox", null, true, false, true);
        Assert.False(CorpusPlacement.IsUsable(inPlace));
        Assert.True(CorpusPlacement.IsUsable(post));
        Assert.Equal(CorpusPlacementMethod.PostAsNote, CorpusPlacement.Choose(new[] { inPlace, post }));

        (bool proceed, string message) = CorpusPlacement.Decide(
            CorpusPlacementMethod.PostAsNote, false, 68, new[] { inPlace, post }, targetIsDefaultStore: false);
        Assert.True(proceed, message);
        Assert.Contains("VERIFIED via PostAsNote", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Options_CarryTheDraftsPlacementOverrideSeparatelyFromTheDateOne()
    {
        CorpusOptions both = CorpusOptions.Parse(new[] { "--allow-undated", "--allow-drafts-placement" });
        Assert.True(both.AllowUndated);
        Assert.True(both.AllowDraftsPlacement);

        // The coupling that caused the incident, pinned apart: --allow-undated must not
        // imply anything about placement.
        CorpusOptions dateOnly = CorpusOptions.Parse(new[] { "--allow-undated" });
        Assert.True(dateOnly.AllowUndated);
        Assert.False(dateOnly.AllowDraftsPlacement);
    }

    // ------------------------------------------------------ teardown selection rule

    private const string CorpusId = "vm1";

    private static string TaggedSubject(int ordinal, string corpusId = CorpusId)
        => new CorpusPlan(new CorpusPlanOptions(corpusId, 1, Anchor)).BuildSubject(ordinal);

    [Fact]
    public void MayDelete_NeedsBothTheEntryIdAndTheTag()
    {
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ABC123" });
        Assert.True(CorpusSafety.MayDelete("ABC123", TaggedSubject(1), allowlist, CorpusId));
    }

    [Fact]
    public void MayDelete_RefusesAnIdThatIsNotOnTheAllowlist()
    {
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ABC123" });
        Assert.False(CorpusSafety.MayDelete("DEF456", TaggedSubject(1), allowlist, CorpusId));
    }

    [Fact]
    public void MayDelete_RefusesAnAllowlistedIdWhoseSubjectDoesNotCarryTheTags()
    {
        // The id alone is not enough: an EntryID can be mistyped, or stand for another item by now.
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ABC123" });
        Assert.False(CorpusSafety.MayDelete("ABC123", "Quarterly figures", allowlist, CorpusId));
        Assert.False(CorpusSafety.MayDelete("ABC123", null, allowlist, CorpusId));
        Assert.False(CorpusSafety.MayDelete("ABC123", string.Empty, allowlist, CorpusId));
    }

    [Fact]
    public void MayDelete_RefusesAnotherCorpusInTheSameStore()
    {
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ABC123" });
        Assert.False(CorpusSafety.MayDelete("ABC123", TaggedSubject(1, "vm2"), allowlist, CorpusId));
    }

    [Fact]
    public void MayDelete_RefusesASubjectMissingTheMailboxSafetyTag()
    {
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ABC123" });
        string corpusTagOnly = CorpusPlan.CorpusTagOpen + CorpusId + "#0000001] renewal invoice";
        Assert.False(CorpusSafety.MayDelete("ABC123", corpusTagOnly, allowlist, CorpusId));
    }

    [Fact]
    public void MayDelete_RefusesEverySubjectAWildcardMatchWouldHaveSwallowed()
    {
        // A pattern such as "-like '*[OutlookAI-Corpus:vm1]*'" reads the brackets as a set of characters. It then
        // matches nearly every subject in a mailbox, and a delete by it takes real mail. The rule looks for the text
        // itself, which is in none of these.
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ABC123" });
        foreach (string subject in new[]
                 {
                     "Outlook",
                     "Corpus",
                     "A",
                     "invoice renewal",
                     "OutlookAI-Corpus:vm1#0000001",           // the tag text without its brackets
                     "[OutlookAI-Corpus vm1#0000001]",          // no colon
                     "[OutlookAI-McpTest] plain test artifact", // safety tag but no corpus tag
                 })
        {
            Assert.False(
                CorpusSafety.MayDelete("ABC123", subject, allowlist, CorpusId),
                $"subject '{subject}' was accepted for deletion");
        }
    }

    [Fact]
    public void TryParseOrdinal_ReadsTheOrdinalBackExactly()
    {
        foreach (int ordinal in new[] { 1, 9, 1_234, 9_999_999 })
        {
            Assert.True(CorpusPlan.TryParseOrdinal(TaggedSubject(ordinal), CorpusId, out int parsed));
            Assert.Equal(ordinal, parsed);
        }
    }

    [Fact]
    public void TryParseOrdinal_RefusesRubbishRatherThanGuessing()
    {
        Assert.False(CorpusPlan.TryParseOrdinal(null, CorpusId, out _));
        Assert.False(CorpusPlan.TryParseOrdinal(TaggedSubject(1), null, out _));
        Assert.False(CorpusPlan.TryParseOrdinal(TaggedSubject(1), string.Empty, out _));
        Assert.False(CorpusPlan.TryParseOrdinal(
            CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + CorpusId + "#abc] x", CorpusId, out _));
        Assert.False(CorpusPlan.TryParseOrdinal(
            CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + CorpusId + "#0000000] x", CorpusId, out _));
        Assert.False(CorpusPlan.TryParseOrdinal(
            CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + CorpusId + "#12 x", CorpusId, out _));
    }

    [Fact]
    public void EntryIdAllowlist_IgnoresCase()
    {
        // An EntryID can come back with its hex digits in the other case. A list that missed its own entries would
        // leave items behind.
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "abc123", string.Empty, "  " });
        Assert.True(CorpusSafety.MayDelete("ABC123", TaggedSubject(1), allowlist, CorpusId));
        Assert.Single(allowlist);
    }

    // ------------------------------------------------------------------- manifest

    private static CorpusManifestHeader Header(string storeName = "Corpus PST", long seed = 4242, string id = "vm1")
        => new(
            CorpusManifest.CurrentVersion,
            id,
            seed,
            CorpusManifest.FormatUtc(Anchor),
            new CorpusPlanOptions(id, seed, Anchor).ShapeKey,
            storeName,
            @"D:\corpus\corpus.pst",
            CorpusDateWriteMethod.PropertyAccessorDates.ToString(),
            CorpusPlacementMethod.InPlaceWithSentFlag.ToString());

    [Fact]
    public void Manifest_RoundTrips()
    {
        var lines = new List<string> { CorpusManifest.RenderLine(Header()) };
        lines.Add(CorpusManifest.RenderLine(new CorpusManifestItem(1, "ID1", 6, 1_234, CorpusManifest.FormatUtc(Anchor))));
        lines.Add(CorpusManifest.RenderLine(new CorpusManifestItem(2, "ID2", 5, 4_321, null)));
        lines.Add(CorpusManifest.RenderLine(new CorpusManifestFolder("FID", CorpusManifest.CreatedFolderPrefix + "-Junk", 23)));

        CorpusManifest manifest = CorpusManifest.Parse(lines);
        Assert.Equal(Header(), manifest.Header);
        Assert.Equal(2, manifest.Items.Count);
        Assert.Equal("ID1", manifest.Items[1].EntryId);
        Assert.Equal(4_321, manifest.Items[2].BodyBytes);
        Assert.Single(manifest.Folders);
        Assert.Equal(23, manifest.Folders[0].FolderId);
        Assert.Empty(manifest.UnparseableLines);
    }

    [Fact]
    public void Manifest_SurvivesTheTruncatedLastLineAnInterruptedBuildLeaves()
    {
        var lines = new List<string>
        {
            CorpusManifest.RenderLine(Header()),
            CorpusManifest.RenderLine(new CorpusManifestItem(1, "ID1", 6, 10, null)),
            "{\"Ordinal\":2,\"EntryId\":\"ID",
        };

        CorpusManifest manifest = CorpusManifest.Parse(lines);
        Assert.Single(manifest.Items);
        Assert.Single(manifest.UnparseableLines);
    }

    [Fact]
    public void Manifest_RefusesAFileWithNoHeader()
    {
        Assert.Throws<InvalidOperationException>(() => CorpusManifest.Parse(Array.Empty<string>()));
    }

    [Fact]
    public void Manifest_MissingOrdinalsDriveResumption()
    {
        CorpusManifest manifest = CorpusManifest.Create(Header());
        manifest.Add(new CorpusManifestItem(1, "ID1", 6, 10, null));
        manifest.Add(new CorpusManifestItem(3, "ID3", 6, 10, null));
        Assert.Equal(new[] { 2, 4, 5 }, manifest.MissingOrdinals(5).ToArray());

        manifest.Add(new CorpusManifestItem(2, "ID2", 6, 10, null));
        manifest.Add(new CorpusManifestItem(4, "ID4", 6, 10, null));
        manifest.Add(new CorpusManifestItem(5, "ID5", 6, 10, null));
        Assert.Empty(manifest.MissingOrdinals(5));
    }

    [Fact]
    public void Manifest_AcceptsAContinuationThatSimplyWantsMoreItems()
    {
        // More items can be asked for later. The number is not compared, because item N does not depend on it.
        CorpusManifest manifest = CorpusManifest.Create(Header());
        Assert.Equal(
            CorpusManifestMismatch.None,
            manifest.CheckCompatible(new CorpusPlanOptions("vm1", 4242, Anchor), "Corpus PST"));
    }

    [Fact]
    public void Manifest_RefusesAContinuationWithADifferentShape()
    {
        CorpusManifest manifest = CorpusManifest.Create(Header());
        Assert.Equal(
            CorpusManifestMismatch.CorpusId,
            manifest.CheckCompatible(new CorpusPlanOptions("vm2", 4242, Anchor), "Corpus PST"));
        Assert.Equal(
            CorpusManifestMismatch.Shape,
            manifest.CheckCompatible(new CorpusPlanOptions("vm1", 9999, Anchor), "Corpus PST"));
        Assert.Equal(
            CorpusManifestMismatch.Shape,
            manifest.CheckCompatible(new CorpusPlanOptions("vm1", 4242, Anchor.AddDays(1)), "Corpus PST"));
        Assert.Equal(
            CorpusManifestMismatch.Store,
            manifest.CheckCompatible(new CorpusPlanOptions("vm1", 4242, Anchor), "Other PST"));
    }

    [Fact]
    public void Manifest_RefusesAnOlderFormatVersion()
    {
        CorpusManifest manifest = CorpusManifest.Create(Header() with { Version = 0 });
        Assert.Equal(
            CorpusManifestMismatch.Version,
            manifest.CheckCompatible(new CorpusPlanOptions("vm1", 4242, Anchor), "Corpus PST"));
    }

    [Fact]
    public void Manifest_TimestampsRoundTripAsUtc()
    {
        DateTime? parsed = CorpusManifest.ParseUtc(CorpusManifest.FormatUtc(Anchor));
        Assert.Equal(Anchor, parsed);
        Assert.Equal(DateTimeKind.Utc, parsed!.Value.Kind);
        Assert.Null(CorpusManifest.ParseUtc("not a date"));
    }

    // --------------------------------------------------------------- date fidelity

    private static CorpusDateProbe Probe(
        CorpusDateWriteMethod method,
        DateTime? readBack,
        bool selected = true,
        bool excluded = true,
        string? error = null)
        => new(method, Anchor, Anchor, readBack, selected, excluded, error);

    [Fact]
    public void DateProbe_IsUsableOnlyWhenAllThreeSignalsAgree()
    {
        Assert.True(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, Anchor)));
        Assert.False(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, null)));
        Assert.False(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, Anchor.AddDays(3))));
        Assert.False(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, Anchor, selected: false)));
        Assert.False(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, Anchor, excluded: false)));
        Assert.False(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, Anchor, error: "refused")));
    }

    [Fact]
    public void DateProbe_ExclusionIsWhatProvesTheDateActuallySelects()
    {
        // A date that reads back and does not select would pass a check of the reading alone, and every measurement
        // over a period would be wrong.
        Assert.False(CorpusDateFidelity.IsUsable(
            Probe(CorpusDateWriteMethod.PropertyAccessorDates, Anchor, selected: true, excluded: false)));
    }

    [Fact]
    public void DateProbe_ToleratesSubSecondDrift()
    {
        Assert.True(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, Anchor.AddMilliseconds(400))));
        Assert.False(CorpusDateFidelity.IsUsable(Probe(CorpusDateWriteMethod.ObjectModel, Anchor.AddSeconds(30))));
    }

    [Fact]
    public void ClassifyOffset_RecognisesTheLocalTimeConversion()
    {
        TimeSpan offset = TimeSpan.FromHours(2);
        Assert.Equal(CorpusDateOffsetVerdict.Exact, CorpusDateFidelity.ClassifyOffset(Anchor, Anchor, offset));
        Assert.Equal(
            CorpusDateOffsetVerdict.LocalOffsetApplied,
            CorpusDateFidelity.ClassifyOffset(Anchor, Anchor + offset, offset));
        Assert.Equal(
            CorpusDateOffsetVerdict.LocalOffsetApplied,
            CorpusDateFidelity.ClassifyOffset(Anchor, Anchor - offset, offset));
        Assert.Equal(
            CorpusDateOffsetVerdict.Unusable,
            CorpusDateFidelity.ClassifyOffset(Anchor, Anchor.AddDays(4), offset));
        Assert.Equal(CorpusDateOffsetVerdict.Unusable, CorpusDateFidelity.ClassifyOffset(Anchor, null, offset));
    }

    [Fact]
    public void CompensatedWriteValue_ReversesWhatWasObservedRatherThanAnAssumedSign()
    {
        TimeSpan offset = TimeSpan.FromHours(2);
        Assert.Equal(
            Anchor - offset,
            CorpusDateFidelity.CompensatedWriteValue(
                Anchor, CorpusDateOffsetVerdict.LocalOffsetApplied, offset, Anchor + offset));
        Assert.Equal(
            Anchor + offset,
            CorpusDateFidelity.CompensatedWriteValue(
                Anchor, CorpusDateOffsetVerdict.LocalOffsetApplied, offset, Anchor - offset));
        Assert.Equal(
            Anchor,
            CorpusDateFidelity.CompensatedWriteValue(Anchor, CorpusDateOffsetVerdict.Exact, offset, Anchor));
    }

    [Fact]
    public void Choose_TakesTheStrongestRungThatVerified()
    {
        Assert.Equal(
            CorpusDateWriteMethod.PropertyAccessorDates,
            CorpusDateFidelity.Choose(new[]
            {
                Probe(CorpusDateWriteMethod.PropertyAccessorDates, Anchor),
                Probe(CorpusDateWriteMethod.ObjectModel, Anchor),
            }));

        Assert.Equal(
            CorpusDateWriteMethod.ObjectModel,
            CorpusDateFidelity.Choose(new[]
            {
                Probe(CorpusDateWriteMethod.PropertyAccessorDates, Anchor, error: "refused"),
                Probe(CorpusDateWriteMethod.ObjectModel, Anchor),
            }));

        Assert.Equal(
            CorpusDateWriteMethod.None,
            CorpusDateFidelity.Choose(new[] { Probe(CorpusDateWriteMethod.ObjectModel, null) }));
        Assert.Equal(CorpusDateWriteMethod.None, CorpusDateFidelity.Choose(Array.Empty<CorpusDateProbe>()));
    }

    [Fact]
    public void Ladder_TriesTheStrongestMethodFirst()
    {
        Assert.Equal(
            new[] { CorpusDateWriteMethod.PropertyAccessorDates, CorpusDateWriteMethod.ObjectModel },
            CorpusDateFidelity.Ladder);
    }

    [Fact]
    public void DateLadder_NoLongerCarriesTheMessageFlagWrite()
    {
        // The message flag decides where an item lives, not what date it has. As a step of this ladder it would be
        // left out together with the dates, and every item would be filed as a draft.
        Assert.Equal(2, CorpusDateFidelity.Ladder.Length);
        Assert.DoesNotContain(
            CorpusDateFidelity.Ladder,
            m => m.ToString().Contains("Flag", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void Decide_RefusesAnUndatedCorpusUnlessItWasAskedFor()
    {
        (bool proceed, string message) =
            CorpusDateFidelity.Decide(CorpusDateWriteMethod.None, allowUndated: false, itemCount: 40_000);
        Assert.False(proceed);
        Assert.Contains("Refusing to build", message, StringComparison.Ordinal);

        (bool proceedAnyway, string allowedMessage) =
            CorpusDateFidelity.Decide(CorpusDateWriteMethod.None, allowUndated: true, itemCount: 40_000);
        Assert.True(proceedAnyway);
        Assert.Contains("CANNOT be used to measure the freshness sweep", allowedMessage, StringComparison.Ordinal);
    }

    [Fact]
    public void Decide_StatesTheUndatedConsequenceAsACountAndNotAsAnAllRecentCorpus()
    {
        // Said as a number, because "the items are dated now" reads as the hardest case for the check of recent mail,
        // and it is the opposite: an item whose delivery time the folder's table does not carry is in no period at
        // all.
        (_, string message) =
            CorpusDateFidelity.Decide(CorpusDateWriteMethod.None, allowUndated: false, itemCount: 40_000);
        Assert.Contains("0 of 40,000 items", message, StringComparison.Ordinal);
        Assert.Contains("invisible to the sweep, not merely mis-dated", message, StringComparison.Ordinal);
        Assert.Contains("NOT 'an all-recent corpus'", message, StringComparison.Ordinal);
        Assert.DoesNotContain("roughly 'now'", message, StringComparison.Ordinal);
    }

    [Fact]
    public void Decide_SaysWhatTheWeakestRungCannotCarry()
    {
        (bool proceed, string message) =
            CorpusDateFidelity.Decide(CorpusDateWriteMethod.ObjectModel, allowUndated: false, itemCount: 10);
        Assert.True(proceed);
        Assert.Contains("PR_CLIENT_SUBMIT_TIME", message, StringComparison.Ordinal);

        (_, string strong) =
            CorpusDateFidelity.Decide(CorpusDateWriteMethod.PropertyAccessorDates, allowUndated: false, itemCount: 10);
        Assert.DoesNotContain("PR_CLIENT_SUBMIT_TIME", strong, StringComparison.Ordinal);
    }

    // -------------------------------------------------------------- option parsing

    [Fact]
    public void Options_CollectAnAllowlistOfSeveralStores()
    {
        CorpusOptions options = CorpusOptions.Parse(new[]
        {
            "--store", "Corpus PST",
            "--allow-store", "Corpus PST",
            "--allow-store", "Second, with a comma",
            "--execute",
        });

        Assert.True(options.Execute);
        Assert.Equal("Corpus PST", options.Store);

        // Given once per store and not as a list with commas: a store's name may hold a comma, and this list decides
        // where tens of thousands of items may be written.
        Assert.Equal(new[] { "Corpus PST", "Second, with a comma" }, options.AllowStores);
    }

    [Fact]
    public void Options_RequireASeedAndAnAnchor()
    {
        CorpusOptions noSeed = CorpusOptions.Parse(new[] { "--corpus-id", "vm1", "--anchor", "2026-08-01" });
        ArgumentException seedError = Assert.Throws<ArgumentException>(() => noSeed.ToPlanOptions());
        Assert.Contains("reproducible", seedError.Message, StringComparison.Ordinal);

        CorpusOptions noAnchor = CorpusOptions.Parse(new[] { "--corpus-id", "vm1", "--seed", "1" });
        ArgumentException anchorError = Assert.Throws<ArgumentException>(() => noAnchor.ToPlanOptions());
        Assert.Contains("not defaulted to", anchorError.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Options_RejectAnUnknownSwitch()
    {
        Assert.Throws<ArgumentException>(() => CorpusOptions.Parse(new[] { "--nonsense", "x" }));
        Assert.Throws<ArgumentException>(() => CorpusOptions.Parse(new[] { "loose-argument" }));
    }

    [Theory]
    [InlineData("en-US")]
    [InlineData("nl-NL")]
    [InlineData("ar-SA")]
    public void Options_ParseTheAnchorTheSameWayUnderEveryCulture(string culture)
    {
        // Read in the machine's culture, 9 May can become 5 September. Every date of the corpus counts from the
        // anchor, so on such a machine the whole corpus would move.
        CultureInfo original = Thread.CurrentThread.CurrentCulture;
        try
        {
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture);
            DateTime parsed = CorpusOptions.ParseAnchor("2026-05-09");
            Assert.Equal(new DateTime(2026, 5, 9, 0, 0, 0, DateTimeKind.Utc), parsed);
            Assert.Equal(DateTimeKind.Utc, parsed.Kind);
        }
        finally
        {
            Thread.CurrentThread.CurrentCulture = original;
        }
    }

    [Fact]
    public void Options_RejectAnAnchorThatIsNotADate()
    {
        Assert.Throws<ArgumentException>(() => CorpusOptions.ParseAnchor("last tuesday"));
    }

    // ------------------------------------------------------------------- reporting

    [Fact]
    public void PlanCommand_ReportsWithoutTouchingOutlook()
    {
        // corpus-plan only looks ahead, so it runs on any machine.
        CorpusOptions options = CorpusOptions.Parse(new[]
        {
            "--corpus-id", "vm1", "--seed", "4242", "--anchor", "2026-08-01", "--count", "2000",
        });

        // Dutch groups with '.' and not ','. The report is kept beside results and compared between machines, so the
        // same number has to give the same text.
        CultureInfo original = Thread.CurrentThread.CurrentCulture;
        string text;
        try
        {
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("nl-NL");
            var writer = new StringWriter();
            Assert.Equal(0, CorpusCommands.RunPlan(options, writer));
            text = writer.ToString();
        }
        finally
        {
            Thread.CurrentThread.CurrentCulture = original;
        }

        Assert.Contains("items                 : 2,000", text, StringComparison.Ordinal);
        Assert.DoesNotContain("2.000", text, StringComparison.Ordinal);
        Assert.Contains("Inbox=", text, StringComparison.Ordinal);
        Assert.Contains("Junk Email=", text, StringComparison.Ordinal);
        Assert.Contains("7d=", text, StringComparison.Ordinal);
        Assert.Contains("60d=", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ATeardownsLineSaysItsFoldersWereMoved_InTheInvariantCulture()
    {
        CultureInfo original = CultureInfo.CurrentCulture;
        string line;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("nl-NL");
            line = CorpusCommands.TeardownLine(new ComCorpusMailbox.TeardownOutcome(
                Considered: 1_112, Deleted: 1_111, RefusedByRule: 0, AlreadyGone: 1, Failed: 0, FoldersMoved: 2, RemainingInStore: 0, LegacyTagged: 0));
        }
        finally
        {
            CultureInfo.CurrentCulture = original;
        }

        Assert.Equal(
            "Teardown: considered 1,112, deleted 1,111, refused by rule 0, already gone 1, failed 0, folders moved to Deleted Items 2.", line);
    }

    private static CorpusItemSpec FindSpec(CorpusPlan plan, Func<CorpusItemSpec, bool> predicate)
    {
        for (int ordinal = 1; ordinal <= 100_000; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            if (predicate(spec))
            {
                return spec;
            }
        }

        throw new InvalidOperationException("No matching item in the first 100 000 ordinals.");
    }
}
