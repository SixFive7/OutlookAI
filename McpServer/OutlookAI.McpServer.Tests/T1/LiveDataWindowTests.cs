// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json.Nodes;
using OutlookAI.Core.IndexSearch;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one live test that times a search by date asks for a window of the data and not of the clock
/// (<see cref="LiveDataWindow"/>). On the indexed guest it finds the same rows of the 160,000-item corpus on every run; by the
/// clock the window would be empty 30 days after the corpus was built, and the test would time nothing. A machine without a
/// corpus gets the last days of the clock. That the live test takes its window from there is read from its compiled code.
/// </summary>
public sealed class LiveDataWindowTests
{
    private static readonly DateTime Anchor = new(2026, 10, 3, 0, 0, 0, DateTimeKind.Utc);

    private static CorpusSettings Corpus(string anchorUtc = "2026-10-03T00:00:00Z") => new()
    {
        StoreDisplayName = "Corpus A",
        ManifestPath = @"C:\nowhere\corpus-vm-indexed.jsonl",
        CorpusId = "vm-indexed",
        Seed = 7777,
        AnchorUtc = anchorUtc,
        ItemCount = 160000,
        WindowDays = new List<int> { 30, 60 },
    };

    // ================================================================ the window

    [Fact]
    public void WithACorpus_TheWindowIsTheDaysBeforeItsAnchor_ClosedAtTheAnchor()
    {
        LiveDateWindow window = LiveDataWindow.Before(Corpus(), 30, new DateTime(2026, 10, 3, 17, 42, 0, DateTimeKind.Utc));

        Assert.Equal(Anchor.AddDays(-30), window.OnOrAfterUtc);
        Assert.Equal(Anchor, window.BeforeUtc);
        Assert.Equal(DateTimeKind.Utc, window.OnOrAfterUtc.Kind);
        Assert.Contains("vm-indexed", window.Basis, StringComparison.Ordinal);
        Assert.Contains("not the clock's", window.Basis, StringComparison.Ordinal);
    }

    [Fact]
    public void WithACorpus_TheClockDoesNotMoveTheWindow()
    {
        // The day the corpus was built, 30 days later, when a window of the clock would be empty, a year after that, and a time
        // that is not in UTC.
        DateTime[] clocks =
        {
            new(2026, 10, 3, 0, 1, 0, DateTimeKind.Utc),
            new(2026, 11, 2, 0, 0, 0, DateTimeKind.Utc),
            new(2027, 11, 2, 0, 0, 0, DateTimeKind.Utc),
            new(2026, 8, 1, 0, 0, 0, DateTimeKind.Local),
        };

        LiveDateWindow first = LiveDataWindow.Before(Corpus(), 30, clocks[0]);
        foreach (DateTime clock in clocks)
        {
            LiveDateWindow window = LiveDataWindow.Before(Corpus(), 30, clock);
            Assert.Equal(first.OnOrAfterUtc, window.OnOrAfterUtc);
            Assert.Equal(first.BeforeUtc, window.BeforeUtc);
        }
    }

    [Fact]
    public void WithADateOnlyAnchor_TheWindowIsTheSame()
    {
        // The day alone and the full instant both mean midnight in UTC.
        LiveDateWindow window = LiveDataWindow.Before(Corpus("2026-10-03"), 30, DateTime.UtcNow);
        Assert.Equal(Anchor.AddDays(-30), window.OnOrAfterUtc);
        Assert.Equal(Anchor, window.BeforeUtc);
    }

    [Fact]
    public void WithoutACorpus_TheWindowIsTheLastDaysOfTheClock_OpenEnded()
    {
        // Nothing there has a fixed date, so only the clock can say what is recent.
        var now = new DateTime(2026, 10, 3, 12, 0, 0, DateTimeKind.Utc);
        LiveDateWindow window = LiveDataWindow.Before(null, 30, now);

        Assert.Equal(now.AddDays(-30), window.OnOrAfterUtc);
        Assert.Null(window.BeforeUtc);
        Assert.Contains("declares no corpus", window.Basis, StringComparison.Ordinal);
    }

    [Fact]
    public void ACorpusWithNoAnchor_IsTreatedAsNoCorpus()
    {
        // The loader refuses settings with half a corpus before any test runs. Here no anchor is made up for them.
        var now = new DateTime(2026, 10, 3, 12, 0, 0, DateTimeKind.Utc);
        LiveDateWindow window = LiveDataWindow.Before(Corpus(anchorUtc: " "), 30, now);
        Assert.Equal(now.AddDays(-30), window.OnOrAfterUtc);
        Assert.Null(window.BeforeUtc);
    }

    [Fact]
    public void AnAnchorThatIsNotAnInstant_IsRefused_NeverReplacedByTheClock()
    {
        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(
            () => LiveDataWindow.Before(Corpus("last Tuesday"), 30, DateTime.UtcNow));
        Assert.Contains("last Tuesday", refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-30)]
    public void AWindowIsAtLeastOneDayWide(int days)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => LiveDataWindow.Before(Corpus(), days, DateTime.UtcNow));
    }

    [Fact]
    public void OnTheIndexedGuest_TheWindowSelectsCorpusAsRecordedThirtyDays_ForEver()
    {
        // The window selects exactly what corpus-plan recorded for 30 days in testbed.json (selectedByWindowDays), whatever the
        // clock says.
        JsonObject root = JsonNode.Parse(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "testbed.json")))!.AsObject();
        JsonObject declared = root["liveTestSettings"]!["OutlookAI-Indexed"]!["corpus"]!.AsObject();
        var corpus = new CorpusSettings
        {
            StoreDisplayName = declared["storeDisplayName"]!.GetValue<string>(),
            ManifestPath = declared["manifestPath"]!.GetValue<string>(),
            CorpusId = declared["corpusId"]!.GetValue<string>(),
            Seed = declared["seed"]!.GetValue<long>(),
            AnchorUtc = declared["anchorUtc"]!.GetValue<string>(),
            ItemCount = declared["itemCount"]!.GetValue<int>(),
        };

        JsonObject record = root["corpusIdConvention"]!["assigned"]!.AsArray()
            .Select(n => n!.AsObject())
            .Single(o => o["corpusId"]!.GetValue<string>() == corpus.CorpusId);
        int recorded = record["expectedPlan"]!["selectedByWindowDays"]!["30"]!.GetValue<int>();

        LiveDateWindow window = LiveDataWindow.Before(corpus, 30, new DateTime(2027, 1, 1, 0, 0, 0, DateTimeKind.Utc));
        DateTime anchor = CorpusManifest.ParseUtc(corpus.AnchorUtc)!.Value;
        var plan = new CorpusPlan(new CorpusPlanOptions(corpus.CorpusId, corpus.Seed, anchor));
        int selected = 0;
        for (int ordinal = 1; ordinal <= corpus.ItemCount; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            if (!spec.IsUndated && spec.ReceivedUtc >= window.OnOrAfterUtc && spec.ReceivedUtc < window.BeforeUtc!.Value)
            {
                selected++;
            }
        }

        Assert.Equal(recorded, selected);
        Assert.True(selected > 10_000, $"the window selects {selected} of Corpus A's items - not a big-store predicate");
    }

    // ================================================================ the live test that uses it, from its compiled code

    [Fact]
    public void TheDateRangeTest_TakesItsWindowFromTheData_AndComputesNoneOfItsOwn()
    {
        MethodInfo test = typeof(LiveIndexSearchTests).GetMethod(nameof(LiveIndexSearchTests.ProbeParity_DateRangeQuery_HitsUnder2s))!;
        IReadOnlyList<MethodBase> calls = IlReader.Read(test).Where(i => i.Method != null).Select(i => i.Method!).ToList();

        Assert.Contains(calls, m => m.DeclaringType == typeof(LiveDataWindow) && m.Name == nameof(LiveDataWindow.Before));
        Assert.Contains(calls, m => m.DeclaringType == typeof(LiveTestSettings) && m.Name == "get_" + nameof(LiveTestSettings.Corpus));
        Assert.Contains(calls, m => m.DeclaringType == typeof(IndexQuery) && m.Name == "set_" + nameof(IndexQuery.ReceivedOnOrAfterUtc));
        Assert.Contains(calls, m => m.DeclaringType == typeof(IndexQuery) && m.Name == "set_" + nameof(IndexQuery.ReceivedBeforeUtc));

        // Nor does it work out a window from the clock by itself.
        Assert.DoesNotContain(calls, m => m.DeclaringType == typeof(DateTime) && m.Name is "AddDays" or "AddHours" or "Subtract");
    }
}
