// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.RemediationTools;

/// <summary>What a freshness check concluded about a corpus.</summary>
public enum CorpusFreshnessVerdict
{
    /// <summary>Every window under test still selects at least one item.</summary>
    Fresh = 0,

    /// <summary>
    /// At least one window under test selects nothing, while the widest still selects something. Every test
    /// that asks about the empty window still passes.
    /// </summary>
    WindowsEmptied = 1,

    /// <summary>
    /// The newest item is older than the widest window under test, so no window selects anything.
    /// </summary>
    Dead = 2,

    /// <summary>
    /// The check could not be made: the manifest is another corpus's, records no received instants, or too few of
    /// them agree on one shift. Not treated as fresh, because nothing proves that it is.
    /// </summary>
    Unprovable = 3,
}

/// <summary>One measurement window, and what the corpus can still offer it.</summary>
/// <param name="Days">Window width in days, measured back from the moment of the check.</param>
/// <param name="PlannedCount">How many items the plan puts in a window this wide, measured back from the anchor.</param>
/// <param name="StillInWindow">How many of the items the manifest records are inside it now, given the shift the store carries.</param>
public sealed record CorpusWindowFreshness(int Days, int PlannedCount, int StillInWindow);

/// <summary>Everything the freshness check found.</summary>
/// <param name="PlanAnchorUtc">The anchor the corpus was generated against.</param>
/// <param name="AppliedShiftSeconds">How far the store's dates are from the plan's, in seconds.</param>
/// <param name="EffectiveAnchorUtc">Where the corpus's newest edge sits: the plan's anchor plus the shift.</param>
/// <param name="AsOfUtc">The instant the check was made against.</param>
/// <param name="AgeSeconds">How far the effective anchor has fallen behind <paramref name="AsOfUtc"/>.</param>
/// <param name="Windows">Per-window findings, narrowest first.</param>
/// <param name="Verdict">The conclusion.</param>
public sealed record CorpusFreshnessReport(
    DateTime PlanAnchorUtc,
    long AppliedShiftSeconds,
    DateTime EffectiveAnchorUtc,
    DateTime AsOfUtc,
    long AgeSeconds,
    IReadOnlyList<CorpusWindowFreshness> Windows,
    CorpusFreshnessVerdict Verdict)
{
    /// <summary>The shift the store carries, as a span.</summary>
    public TimeSpan AppliedShift => TimeSpan.FromSeconds(AppliedShiftSeconds);

    /// <summary>How far the corpus has fallen behind, as a span.</summary>
    public TimeSpan Age => TimeSpan.FromSeconds(AgeSeconds);

    /// <summary>Windows that now select nothing, narrowest first. Empty when the corpus is fresh.</summary>
    public IReadOnlyList<int> EmptiedWindowDays
        => Windows.Where(w => w.StillInWindow == 0).Select(w => w.Days).ToList();
}

/// <summary>
/// Whether a generated corpus can still answer the questions it was built to answer.
/// <para>
/// <b>Why this exists.</b> The corpus is generated against a fixed anchor, and a test that asks about "the last
/// N days" selects against the clock. Once N days have passed since the anchor that window selects nothing, and
/// the test still passes, because "no mail in the last seven days" is a valid answer about an empty window.
/// This check turns that silence into a failure that names the remedy: build the corpus again against a new
/// anchor. The same seed gives the same population.
/// </para>
/// <para>
/// <b>Why one empty window is enough.</b> A narrow window empties long before the widest does, and a test that
/// asserts on it says nothing from that moment on. So any window under test that selects nothing fails the
/// check, and the report names which ones.
/// </para>
/// </summary>
public static class CorpusFreshness
{
    /// <summary>
    /// The share of dated manifest entries that must agree on one shift before the answer is trusted. Below it
    /// nobody can account for the store's dates, and a freshness verdict on a guessed shift would be about a
    /// corpus that does not exist.
    /// </summary>
    public const double ShiftAgreementFloor = 0.90;

    /// <summary>
    /// The shift the store carries, derived from the manifest. For each dated entry it compares the instant
    /// Outlook reported after the write with the instant the plan asked for; the most frequent difference is
    /// the answer, so that a few items whose date write failed do not move it.
    /// </summary>
    /// <param name="plan">The corpus shape.</param>
    /// <param name="manifest">What the build recorded.</param>
    /// <param name="agreeing">How many dated entries carry the returned shift.</param>
    /// <param name="dated">How many entries carried a received instant that the plan asked for.</param>
    /// <returns>
    /// The shift, and whether it is provable: false when nothing is dated, or when fewer than
    /// <see cref="ShiftAgreementFloor"/> of the dated entries agree.
    /// </returns>
    public static (TimeSpan Shift, bool Provable) DeriveAppliedShift(
        CorpusPlan plan, CorpusManifest manifest, out int agreeing, out int dated)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(manifest);

        var tally = new Dictionary<long, int>();
        dated = 0;
        foreach (CorpusManifestItem item in manifest.Items.Values)
        {
            DateTime? recorded = CorpusManifest.ParseUtc(item.ReceivedUtc);
            if (recorded == null || item.Ordinal < 1)
            {
                continue;
            }

            // An appointment or a task can have a received date in the manifest, and the plan asked for none.
            CorpusItemSpec spec = plan.Describe(item.Ordinal);
            if (spec.IsUndated)
            {
                continue;
            }

            dated++;
            long seconds = (long)Math.Round((recorded.Value - spec.ReceivedUtc).TotalSeconds);
            tally[seconds] = tally.TryGetValue(seconds, out int n) ? n + 1 : 1;
        }

        if (dated == 0)
        {
            agreeing = 0;
            return (TimeSpan.Zero, false);
        }

        long mode = 0;
        int best = 0;
        foreach (KeyValuePair<long, int> pair in tally)
        {
            // A tie goes to the smaller shift, so the answer does not depend on the order of the entries.
            if (pair.Value > best || (pair.Value == best && pair.Key < mode))
            {
                mode = pair.Key;
                best = pair.Value;
            }
        }

        agreeing = best;
        return (TimeSpan.FromSeconds(mode), (double)best / dated >= ShiftAgreementFloor);
    }

    /// <summary>
    /// The whole check, for a manifest read from a file: whether it is this plan's and this store's, which shift the store
    /// carries, and what each window still selects of the items the manifest records. <paramref name="counted"/> says what the
    /// manifest holds.
    /// </summary>
    /// <param name="store">The store the corpus is in, or null when the caller names none.</param>
    public static CorpusFreshnessReport OfManifest(
        CorpusPlan plan,
        CorpusManifest manifest,
        string? store,
        int itemCount,
        DateTime asOfUtc,
        IReadOnlyList<int> windowDays,
        out string counted)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(manifest);
        ArgumentNullException.ThrowIfNull(windowDays);
        CorpusManifestMismatch mismatch = manifest.CheckCompatible(plan.Options, store ?? manifest.Header.StoreDisplayName);
        (TimeSpan applied, bool provable) = DeriveAppliedShift(plan, manifest, out int agreeing, out int dated);
        counted = string.Create(CultureInfo.InvariantCulture,
            $"The manifest records {manifest.Items.Count:N0} item(s), {dated:N0} of them dated; {agreeing:N0} agree on the shift now applied.")
            + (mismatch == CorpusManifestMismatch.None ? string.Empty : " It is not this corpus's: " + CorpusManifest.Explain(mismatch) + ".");
        return Evaluate(
            plan, itemCount, applied, asOfUtc, windowDays.Count > 0 ? windowDays : null,
            provable && mismatch == CorpusManifestMismatch.None, manifest);
    }

    /// <summary>Evaluates a corpus against the clock.</summary>
    /// <param name="plan">The corpus shape: the source of every item's intended received instant.</param>
    /// <param name="itemCount">How many ordinals the corpus holds.</param>
    /// <param name="appliedShift">
    /// How far the store's dates are from the plan's, as <see cref="DeriveAppliedShift"/> derives it
    /// from the manifest. <see cref="TimeSpan.Zero"/> for a corpus that carries the dates of its plan.
    /// </param>
    /// <param name="asOfUtc">The instant to measure against: the caller's clock, never taken here.</param>
    /// <param name="windowDays">
    /// The windows under test, <see cref="CorpusPlan.MeasurementWindowDays"/> by default. A caller that
    /// tests fewer passes its own, so that a window it never asks about does not stop it.
    /// </param>
    /// <param name="shiftProvable">
    /// False when the manifest could not tell which shift the store carries. The verdict is then
    /// <see cref="CorpusFreshnessVerdict.Unprovable"/> whatever the counts say.
    /// </param>
    /// <param name="recorded">
    /// What the build recorded: only an item it gives a date for is counted as still there. Null counts the whole plan.
    /// </param>
    public static CorpusFreshnessReport Evaluate(
        CorpusPlan plan,
        int itemCount,
        TimeSpan appliedShift,
        DateTime asOfUtc,
        IReadOnlyList<int>? windowDays = null,
        bool shiftProvable = true,
        CorpusManifest? recorded = null)
    {
        ArgumentNullException.ThrowIfNull(plan);
        if (itemCount < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(itemCount), "A corpus with no items has no freshness.");
        }

        DateTime asOf = DateTime.SpecifyKind(asOfUtc, DateTimeKind.Utc);
        IReadOnlyList<int> marks = (windowDays ?? CorpusPlan.MeasurementWindowDays)
            .Where(d => d > 0).Distinct().OrderBy(d => d).ToList();
        if (marks.Count == 0)
        {
            throw new ArgumentException("At least one window is needed.", nameof(windowDays));
        }

        DateTime planAnchor = DateTime.SpecifyKind(plan.Options.AnchorUtc, DateTimeKind.Utc);
        DateTime effectiveAnchor = planAnchor + appliedShift;

        var planned = new int[marks.Count];
        var live = new int[marks.Count];
        for (int ordinal = 1; ordinal <= itemCount; ordinal++)
        {
            // An undated item has no received instant, so it is in no window. Its placeholder lies outside
            // every window too, but this says it.
            CorpusItemSpec spec = plan.Describe(ordinal);
            if (spec.IsUndated)
            {
                continue;
            }

            DateTime intended = spec.ReceivedUtc;
            DateTime actual = intended + appliedShift;
            bool isThere = recorded == null
                || (recorded.Items.TryGetValue(ordinal, out CorpusManifestItem? item) && CorpusManifest.ParseUtc(item.ReceivedUtc) != null);
            for (int i = 0; i < marks.Count; i++)
            {
                // Both counts are reported: "the 7-day window held 3,180 items and now holds none" names a
                // cause, "it is empty" does not.
                if (intended > planAnchor.AddDays(-marks[i]))
                {
                    planned[i]++;
                }

                if (isThere && actual > asOf.AddDays(-marks[i]))
                {
                    live[i]++;
                }
            }
        }

        var windows = new List<CorpusWindowFreshness>(marks.Count);
        for (int i = 0; i < marks.Count; i++)
        {
            windows.Add(new CorpusWindowFreshness(marks[i], planned[i], live[i]));
        }

        CorpusFreshnessVerdict verdict;
        if (!shiftProvable)
        {
            verdict = CorpusFreshnessVerdict.Unprovable;
        }
        else if (windows[^1].StillInWindow == 0)
        {
            verdict = CorpusFreshnessVerdict.Dead;
        }
        else if (windows.Any(w => w.StillInWindow == 0))
        {
            verdict = CorpusFreshnessVerdict.WindowsEmptied;
        }
        else
        {
            verdict = CorpusFreshnessVerdict.Fresh;
        }

        return new CorpusFreshnessReport(
            planAnchor,
            (long)Math.Round(appliedShift.TotalSeconds),
            effectiveAnchor,
            asOf,
            (long)Math.Round((asOf - effectiveAnchor).TotalSeconds),
            windows,
            verdict);
    }

    /// <summary>
    /// Whether a run may proceed on this corpus, and what to print either way. The message states the
    /// consequence as a count and names the command that repairs it.
    /// </summary>
    public static (bool Proceed, string Message) Decide(CorpusFreshnessReport report)
    {
        ArgumentNullException.ThrowIfNull(report);
        CultureInfo invariant = CultureInfo.InvariantCulture;
        string anchors = $"anchor {CorpusManifest.FormatUtc(report.PlanAnchorUtc)}"
            + (report.AppliedShiftSeconds == 0
                ? " (the store carries the planned dates)"
                : $" shifted by {FormatAge(report.AppliedShift)} to {CorpusManifest.FormatUtc(report.EffectiveAnchorUtc)}")
            + $", {FormatAge(report.Age)} behind the clock";

        if (report.Verdict == CorpusFreshnessVerdict.Unprovable)
        {
            return (false, "Freshness: UNPROVABLE. The manifest is another corpus's, or does not record enough received instants to "
                + "say what shift the store already carries, so no window count here would mean anything. Refusing. Give the "
                + "manifest this corpus was built with, or rebuild the corpus: a manifest from corpus-reindex records no "
                + "received instant either. " + anchors + ".");
        }

        string counts = string.Join(", ", report.Windows.Select(w =>
            w.Days.ToString(invariant) + "d=" + w.StillInWindow.ToString("N0", invariant)
            + "/" + w.PlannedCount.ToString("N0", invariant)));

        if (report.Verdict == CorpusFreshnessVerdict.Fresh)
        {
            return (true, $"Freshness: OK - {anchors}. Windows now/at-anchor: {counts}.");
        }

        string what = report.Verdict == CorpusFreshnessVerdict.Dead
            ? "Freshness: DEAD. The newest item is older than the widest window under test, so EVERY window selects "
                + "0 items."
            : "Freshness: STALE. These windows now select 0 items: "
                + string.Join(", ", report.EmptiedWindowDays.Select(d => d.ToString(invariant) + "d")) + ".";

        return (false, what + $" Counts are now/at-anchor: {counts}. {anchors}. "
            + "A test asserting on an emptied window still PASSES - selecting nothing is a valid answer about an "
            + "empty window - which is why this is a refusal and not a warning. REBUILD the corpus: "
            + "'corpus-teardown --execute' (or delete the .pst), then 'corpus-build' with the same seed and count "
            + "and an --anchor at or near today. 20,000 items take about 13 minutes. The same seed gives the "
            + "same items, and only the anchor moves.");
    }

    /// <summary>Renders a span in days and hours, or in hours and minutes when it is under a day.</summary>
    private static string FormatAge(TimeSpan span)
    {
        CultureInfo invariant = CultureInfo.InvariantCulture;
        TimeSpan abs = span < TimeSpan.Zero ? span.Negate() : span;
        string sign = span < TimeSpan.Zero ? "-" : string.Empty;
        return abs.TotalDays >= 1
            ? sign + ((int)abs.TotalDays).ToString(invariant) + "d " + abs.Hours.ToString(invariant) + "h"
            : sign + ((int)abs.TotalHours).ToString(invariant) + "h " + abs.Minutes.ToString(invariant) + "m";
    }
}
