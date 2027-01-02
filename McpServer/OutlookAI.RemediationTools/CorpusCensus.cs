// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.RemediationTools;

/// <summary>One item a read-only scan found, reduced to what a census judges it on.</summary>
/// <param name="Ordinal">Ordinal parsed out of the subject.</param>
/// <param name="FolderId">Outlook default-folder id it was found under.</param>
public sealed record CorpusSighting(int Ordinal, int FolderId);

/// <summary>What one folder was supposed to hold and what it actually holds.</summary>
/// <param name="FolderId">Outlook default-folder id.</param>
/// <param name="Name">Readable folder name.</param>
/// <param name="Planned">How many items the plan puts here.</param>
/// <param name="Observed">How many the scan found here.</param>
public sealed record CorpusCensusFolder(int FolderId, string Name, int Planned, int Observed);

/// <summary>What a corpus in the store looks like, measured against its plan.</summary>
/// <param name="PlannedItems">Ordinals the plan covers.</param>
/// <param name="PlannedUnread">How many of those the plan wants left unread.</param>
/// <param name="Sightings">Total items found, copies included.</param>
/// <param name="DistinctOrdinals">Distinct ordinals found.</param>
/// <param name="DuplicatedOrdinals">Ordinals found more than once - one item existing twice.</param>
/// <param name="MissingOrdinals">Ordinals the plan covers that the scan did not find anywhere.</param>
/// <param name="Misplaced">Sightings in a folder the plan does not put that ordinal in.</param>
/// <param name="Folders">Per-folder planned and observed, also for a folder nothing is planned into.</param>
/// <param name="StrayOutboxPlannedUnread">Outbox sightings whose ordinal the plan wants unread.</param>
/// <param name="StrayOutboxPlannedRead">Outbox sightings whose ordinal the plan wants read.</param>
/// <param name="LegacyTagged">
/// Items found carrying <see cref="CorpusPlan.LegacySubjectTag"/>. They are not sightings, because this
/// build may not touch them. Without this count they would show only as missing ordinals, which reads as
/// a build that never happened.
/// </param>
/// <param name="ProbeItems">
/// Throwaway items of the probes, carrying <see cref="CorpusPlan.ProbeOrdinal"/>. They are not sightings
/// and are left out of every other number here: they all carry the one reserved ordinal, so counted as
/// sightings a few of them would read as a duplicated and misplaced corpus item.
/// </param>
public sealed record CorpusCensusReport(
    int PlannedItems,
    int PlannedUnread,
    int Sightings,
    int DistinctOrdinals,
    int DuplicatedOrdinals,
    int MissingOrdinals,
    int Misplaced,
    IReadOnlyList<CorpusCensusFolder> Folders,
    int StrayOutboxPlannedUnread,
    int StrayOutboxPlannedRead,
    int LegacyTagged,
    int ProbeItems)
{
    /// <summary>Items sitting in the Outbox, where the plan never puts anything.</summary>
    public int StrayOutbox => StrayOutboxPlannedUnread + StrayOutboxPlannedRead;

    /// <summary>
    /// Items sitting in Drafts that the plan puts somewhere else: where Outlook files an item it takes for an
    /// unsent message. Nothing is planned into Drafts, so every corpus item found there is a stray.
    /// </summary>
    public int StrayDrafts
        => StrayDraftSightings
            ?? Folders.Where(f => f.FolderId == CorpusCensus.DraftsFolderId).Sum(f => f.Observed);

    /// <summary>
    /// The count behind <see cref="StrayDrafts"/>, per sighting: found in Drafts, planned elsewhere. Null only
    /// on a report made by hand, where the folder's total stands in for it.
    /// </summary>
    public int? StrayDraftSightings { get; init; }
}

/// <summary>
/// Counts what is in the store and compares it with the plan.
/// <para>
/// <b>Why this exists.</b> A build can go through without an error and still leave its items where Outlook
/// chose to file them: in Drafts, where the freshness sweep does not look, or queued for delivery in the
/// Outbox, where only a profile without accounts keeps them from going out. This turns both into a number the
/// build prints and a failing exit code.
/// </para>
/// <para>
/// <b>Why the Outbox count is split.</b> The plan marks a known part of the items unread. When every stray is
/// one of those, the write of the read state is the cause; when strays are spread evenly, it is not.
/// </para>
/// </summary>
public static class CorpusCensus
{
    /// <summary>Outlook default-folder id for Drafts. Nothing is planned here.</summary>
    public const int DraftsFolderId = 16;

    /// <summary>Outlook default-folder id for the Outbox. Nothing is planned here either.</summary>
    public const int OutboxFolderId = 4;

    /// <summary>Compares a read-only scan against the plan.</summary>
    /// <param name="plan">The corpus shape: the authority on where each ordinal belongs.</param>
    /// <param name="itemCount">How many ordinals the corpus is supposed to hold.</param>
    /// <param name="sightings">
    /// Every item a scan found, one entry per copy. Probe items come in with everything else and are
    /// separated here - see <see cref="CorpusCensusReport.ProbeItems"/>.
    /// </param>
    /// <param name="legacyTagged">
    /// How many items the same scan found carrying <see cref="CorpusPlan.LegacySubjectTag"/>.
    /// </param>
    public static CorpusCensusReport Compare(
        CorpusPlan plan, int itemCount, IEnumerable<CorpusSighting> sightings, int legacyTagged = 0)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(sightings);
        if (itemCount < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(itemCount), "A corpus with no items has nothing to census.");
        }

        var plannedByFolder = new SortedDictionary<int, int>();
        var plannedFolderOf = new Dictionary<int, int>(itemCount);
        var plannedUnreadOrdinals = new HashSet<int>();
        for (int ordinal = 1; ordinal <= itemCount; ordinal++)
        {
            CorpusItemSpec spec = plan.Describe(ordinal);
            plannedFolderOf[ordinal] = spec.FolderId;
            plannedByFolder[spec.FolderId] = plannedByFolder.TryGetValue(spec.FolderId, out int n) ? n + 1 : 1;
            if (!spec.IsRead)
            {
                plannedUnreadOrdinals.Add(ordinal);
            }
        }

        var observedByFolder = new SortedDictionary<int, int>();
        var seen = new Dictionary<int, int>();
        int total = 0;
        int misplaced = 0;
        int outboxUnread = 0;
        int outboxRead = 0;
        int probeItems = 0;
        int strayDrafts = 0;
        foreach (CorpusSighting sighting in sightings)
        {
            // A probe item is not a corpus item. It is separated here and not by the caller, so that no caller
            // can forget. It is left out of the per-folder counts too: one stranded in Drafts is litter, not a
            // corpus item the freshness sweep cannot see.
            if (sighting.Ordinal == CorpusPlan.ProbeOrdinal)
            {
                probeItems++;
                continue;
            }

            total++;
            observedByFolder[sighting.FolderId] =
                observedByFolder.TryGetValue(sighting.FolderId, out int m) ? m + 1 : 1;
            seen[sighting.Ordinal] = seen.TryGetValue(sighting.Ordinal, out int c) ? c + 1 : 1;

            if (!plannedFolderOf.TryGetValue(sighting.Ordinal, out int want) || want != sighting.FolderId)
            {
                misplaced++;

                // A draft the plan wanted elsewhere.
                if (sighting.FolderId == DraftsFolderId)
                {
                    strayDrafts++;
                }
            }

            if (sighting.FolderId == OutboxFolderId)
            {
                if (plannedUnreadOrdinals.Contains(sighting.Ordinal))
                {
                    outboxUnread++;
                }
                else
                {
                    outboxRead++;
                }
            }
        }

        var folders = new List<CorpusCensusFolder>();
        foreach (int folderId in plannedByFolder.Keys.Concat(observedByFolder.Keys).Distinct().OrderBy(f => f))
        {
            folders.Add(new CorpusCensusFolder(
                folderId,
                plan.FolderLabel(folderId),
                plannedByFolder.TryGetValue(folderId, out int p) ? p : 0,
                observedByFolder.TryGetValue(folderId, out int o) ? o : 0));
        }

        int missing = 0;
        for (int ordinal = 1; ordinal <= itemCount; ordinal++)
        {
            if (!seen.ContainsKey(ordinal))
            {
                missing++;
            }
        }

        return new CorpusCensusReport(
            itemCount,
            plannedUnreadOrdinals.Count,
            total,
            seen.Count,
            seen.Values.Count(c => c > 1),
            missing,
            misplaced,
            folders,
            outboxUnread,
            outboxRead,
            legacyTagged,
            probeItems)
        {
            StrayDraftSightings = strayDrafts,
        };
    }

    /// <summary>
    /// Whether the corpus is what it claims to be, and what to print either way. Every consequence is stated as
    /// a count.
    /// </summary>
    public static (bool Clean, string Message) Decide(CorpusCensusReport report)
    {
        ArgumentNullException.ThrowIfNull(report);
        CultureInfo invariant = CultureInfo.InvariantCulture;
        var faults = new List<string>();

        // First, because it explains the faults below it: a corpus under this tag otherwise reports as "every
        // ordinal missing", which reads as a build that never ran.
        if (report.LegacyTagged > 0)
        {
            faults.Add($"{report.LegacyTagged.ToString("N0", invariant)} item(s) carry the OLD corpus tag "
                + $"'{CorpusPlan.LegacySubjectTag}' instead of '{CorpusPlan.SubjectTag}', so this store holds a "
                + "corpus built before 2026-08-25. Nothing in this build may delete or rewrite them - the delete "
                + "and rewrite predicates require the current tag - and corpus-teardown will refuse. REBUILD: "
                + "remove the .pst and build a fresh corpus, which is the supported way to deal with a stale one");
        }

        // Second, for the same reason: these are not corpus items either, and every other count in the line
        // leaves them out.
        if (report.ProbeItems > 0)
        {
            faults.Add($"{report.ProbeItems.ToString("N0", invariant)} throwaway probe item(s) were left behind - "
                + "the items the placement and date probes create and delete, whose SOFT delete leaves them sitting "
                + "in Deleted Items under an EntryID no manifest records. They are not part of the corpus and every "
                + "count in this line excludes them. The probes now purge their own residue, at the start of each "
                + "pass and after each item, so a non-zero count here means a store built before 2026-09-16, or a "
                + "probe killed mid-run; re-running corpus-probe --execute clears it");
        }

        if (report.StrayDrafts > 0)
        {
            faults.Add($"{report.StrayDrafts.ToString("N0", invariant)} item(s) are in DRAFTS, which the freshness "
                + "sweep does not cover - those items are invisible to the measurement this corpus exists for");
        }

        if (report.StrayOutbox > 0)
        {
            faults.Add($"{report.StrayOutbox.ToString("N0", invariant)} item(s) are in the OUTBOX, i.e. queued for "
                + $"delivery ({report.StrayOutboxPlannedUnread.ToString("N0", invariant)} of them ordinals the plan "
                + $"marks unread, {report.StrayOutboxPlannedRead.ToString("N0", invariant)} marked read, against "
                + $"{report.PlannedUnread.ToString("N0", invariant)} unread in the whole plan) - inert only while "
                + "the profile has no account, and real mail the moment one exists");
        }

        if (report.DuplicatedOrdinals > 0)
        {
            faults.Add($"{report.DuplicatedOrdinals.ToString("N0", invariant)} ordinal(s) exist more than once, so "
                + "the corpus holds more items than the plan describes and every per-item number measured against "
                + "it is wrong");
        }

        if (report.MissingOrdinals > 0)
        {
            faults.Add($"{report.MissingOrdinals.ToString("N0", invariant)} ordinal(s) are not in the store at all");
        }

        int misplacedElsewhere = report.Misplaced - report.StrayDrafts - report.StrayOutbox;
        if (misplacedElsewhere > 0)
        {
            faults.Add($"{misplacedElsewhere.ToString("N0", invariant)} item(s) are in a folder the plan does not "
                + "put them in");
        }

        string perFolder = string.Join(", ", report.Folders.Select(f =>
            f.Name + "=" + f.Observed.ToString("N0", invariant) + "/" + f.Planned.ToString("N0", invariant)));
        string head = $"Census: {report.Sightings.ToString("N0", invariant)} item(s) found for "
            + $"{report.PlannedItems.ToString("N0", invariant)} planned; per folder found/planned: {perFolder}.";

        return faults.Count == 0
            ? (true, head + " Every ordinal exists exactly once, in the folder the plan names.")
            : (false, head + " FAULTS: " + string.Join("; ", faults) + ".");
    }
}
