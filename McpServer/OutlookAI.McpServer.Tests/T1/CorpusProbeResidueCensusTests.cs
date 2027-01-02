// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the census says of a store that holds left-over items of the probes, and which items the tool selects to
/// delete as such.
/// <para>
/// A probe writes throwaway items whose subject carries the corpus tag, the corpus id and one reserved number,
/// <see cref="CorpusPlan.ProbeOrdinal"/>. Counted as items of the plan they would read as one item that exists many
/// times, and a good corpus would be called broken. So they have a count and a sentence of their own.
/// </para>
/// <para>
/// <see cref="ComCorpusMailbox.SelectProbeResidue"/> decides what is deleted, and is a pure function over the rows of
/// a scan so that it can be tested without a mailbox.
/// </para>
/// </summary>
public sealed class CorpusProbeResidueCensusTests
{
    // The guest's own corpus parameters, from Docs/corpus-measurement-plan.md and
    // Testbed/testbed.json: --corpus-id vm2 --seed 7777 --anchor 2026-08-19 --count 20000.
    private const string CorpusId = "vm2";
    private const int ItemCount = 20_000;
    private static readonly DateTime Anchor = new(2026, 8, 19, 0, 0, 0, DateTimeKind.Utc);

    private const int DeletedItemsFolderId = 3;
    private const int DraftsFolderId = 16;

    private static CorpusPlan Plan() => new(new CorpusPlanOptions(CorpusId, 7777, Anchor));

    /// <summary>
    /// Thirteen left-over probe items, twelve in Deleted Items, where <c>MailItem.Delete()</c> puts them, and one in
    /// Drafts that no delete reached. The store is not clean, and the message says what the thirteen are and counts
    /// them nowhere else.
    /// </summary>
    [Fact]
    public void ThirteenProbeItemsAreCountedAsLitterAndNotAsACorruptCorpus()
    {
        CorpusPlan plan = Plan();
        var sightings = new List<CorpusSighting>(ItemCount + 13);
        for (int ordinal = 1; ordinal <= ItemCount; ordinal++)
        {
            sightings.Add(new CorpusSighting(ordinal, plan.Describe(ordinal).FolderId));
        }

        for (int i = 0; i < 12; i++)
        {
            sightings.Add(new CorpusSighting(CorpusPlan.ProbeOrdinal, DeletedItemsFolderId));
        }

        sightings.Add(new CorpusSighting(CorpusPlan.ProbeOrdinal, DraftsFolderId));

        CorpusCensusReport report = CorpusCensus.Compare(plan, ItemCount, sightings);
        (bool clean, string message) = CorpusCensus.Decide(report);

        // No manifest owns these items, so the store is not clean.
        Assert.False(clean);
        Assert.Equal(
            "Census: 20,000 item(s) found for 20,000 planned; per folder found/planned: "
            + "Deleted Items=2,461/2,461, Sent Items=4,964/4,964, Inbox=10,912/10,912, "
            + "Junk Email=1,663/1,663. FAULTS: 13 throwaway probe item(s) were left behind - the items the "
            + "placement and date probes create and delete, whose SOFT delete leaves them sitting in Deleted "
            + "Items under an EntryID no manifest records. They are not part of the corpus and every count in "
            + "this line excludes them. The probes now purge their own residue, at the start of each pass and "
            + "after each item, so a non-zero count here means a store built before 2026-09-16, or a probe "
            + "killed mid-run; re-running corpus-probe --execute clears it.",
            message);

        // No number of the corpus counts one of the thirteen.
        Assert.Equal(13, report.ProbeItems);
        Assert.Equal(ItemCount, report.Sightings);
        Assert.Equal(ItemCount, report.DistinctOrdinals);
        Assert.Equal(0, report.DuplicatedOrdinals);
        Assert.Equal(0, report.Misplaced);
        Assert.Equal(0, report.StrayDrafts);
        Assert.Equal(0, report.MissingOrdinals);
    }

    /// <summary>
    /// Left-over probe items and a corpus item that was made twice give different faults. The next run of the probes
    /// clears the first. The second makes every number per item wrong; a resumed build leaves it, when the build
    /// before it ended between making an item and writing its line in the manifest.
    /// </summary>
    [Fact]
    public void ARealDoubleCreateAndProbeResidueNowRaiseDifferentFaults()
    {
        CorpusPlan plan = Plan();
        var planned = new List<CorpusSighting>(ItemCount);
        for (int ordinal = 1; ordinal <= ItemCount; ordinal++)
        {
            planned.Add(new CorpusSighting(ordinal, plan.Describe(ordinal).FolderId));
        }

        var residue = new List<CorpusSighting>(planned)
        {
            new(CorpusPlan.ProbeOrdinal, DeletedItemsFolderId),
            new(CorpusPlan.ProbeOrdinal, DeletedItemsFolderId),
        };

        // Item 7,431 twice, both in the folder that the plan gives it.
        var doubleCreated = new List<CorpusSighting>(planned)
        {
            new(7_431, plan.Describe(7_431).FolderId),
        };

        CorpusCensusReport residueReport = CorpusCensus.Compare(plan, ItemCount, residue);
        CorpusCensusReport doubleReport = CorpusCensus.Compare(plan, ItemCount, doubleCreated);

        Assert.Equal(0, residueReport.DuplicatedOrdinals);
        Assert.Equal(2, residueReport.ProbeItems);
        Assert.Equal(1, doubleReport.DuplicatedOrdinals);
        Assert.Equal(0, doubleReport.ProbeItems);

        const string duplicateFault = "1 ordinal(s) exist more than once, so the corpus holds more items than the "
            + "plan describes and every per-item number measured against it is wrong";
        const string probeFault = "2 throwaway probe item(s) were left behind";

        string residueMessage = CorpusCensus.Decide(residueReport).Message;
        string doubleMessage = CorpusCensus.Decide(doubleReport).Message;

        Assert.Contains(probeFault, residueMessage, StringComparison.Ordinal);
        Assert.DoesNotContain(duplicateFault, residueMessage, StringComparison.Ordinal);

        Assert.Contains(duplicateFault, doubleMessage, StringComparison.Ordinal);
        Assert.DoesNotContain("throwaway probe item", doubleMessage, StringComparison.Ordinal);

        // 20,000 items, one per number, against 20,001 in 20,000 numbers.
        Assert.Equal(ItemCount, residueReport.Sightings);
        Assert.Equal(ItemCount + 1, doubleReport.Sightings);
    }

    /// <summary>
    /// The subject of a probe item parses as one of this corpus, with <see cref="int.MaxValue"/> as its number. So a
    /// scan finds it.
    /// </summary>
    [Fact]
    public void AProbeSubjectParsesAsThisCorpusAndYieldsTheReservedOrdinal()
    {
        // As ComCorpusMailbox.ProbeSubject builds it.
        string subject = ProbeSubject("placement InPlaceOnly");

        Assert.Equal(CorpusSubjectKind.Current, CorpusPlan.ClassifySubject(subject, CorpusId, out int ordinal));
        Assert.Equal(CorpusPlan.ProbeOrdinal, ordinal);
        Assert.True(CorpusPlan.TryParseOrdinal(subject, CorpusId, out _));

        // So the teardown and the probes' own clean-up may delete it: the rule of the two keys needs a subject that
        // parses.
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ABCD" });
        Assert.True(CorpusSafety.MayDelete("ABCD", subject, allowlist, CorpusId));

        // The number is in no plan, so the census has no folder for it.
        Assert.True(CorpusPlan.ProbeOrdinal > ItemCount);
    }

    /// <summary>
    /// The reserved number has ten digits where the others have seven, and the subject and the filter write it alike.
    /// If one of them cut it off, a probe would not find its own item.
    /// </summary>
    [Fact]
    public void TheProbeOrdinalRendersIdenticallyInSubjectAndDaslFragment()
    {
        string rendered = CorpusPlan.ProbeOrdinal.ToString("D7", System.Globalization.CultureInfo.InvariantCulture);
        Assert.Equal("2147483647", rendered);
        Assert.Contains(
            rendered,
            CorpusPlan.DaslSubjectFragment(CorpusId, CorpusPlan.ProbeOrdinal),
            StringComparison.Ordinal);
    }

    // ------------------------------------------------------------- the residue sweep's predicate

    /// <summary>
    /// Every probe row out of a mixed scan, and no other. What is selected here is deleted, so the rows themselves
    /// are compared and not their number.
    /// </summary>
    [Fact]
    public void TheSweepSelectsEveryProbeRowAndOnlyProbeRows()
    {
        var probeInInbox = new ComCorpusMailbox.ScanRow(CorpusPlan.ProbeOrdinal, "P-INBOX", 6);
        var probeInDrafts = new ComCorpusMailbox.ScanRow(CorpusPlan.ProbeOrdinal, "P-DRAFTS", DraftsFolderId);
        var probeInDeleted = new ComCorpusMailbox.ScanRow(CorpusPlan.ProbeOrdinal, "P-DELETED", DeletedItemsFolderId);

        var rows = new List<ComCorpusMailbox.ScanRow>
        {
            new(1, "C-FIRST", 6),
            probeInInbox,
            new(7_431, "C-MIDDLE", 5),
            probeInDrafts,
            new(ItemCount, "C-LAST", 23),
            probeInDeleted,
        };

        IReadOnlyList<ComCorpusMailbox.ScanRow> selected = ComCorpusMailbox.SelectProbeResidue(rows);

        Assert.Equal(new[] { probeInInbox, probeInDrafts, probeInDeleted }, selected);
        Assert.All(selected, r => Assert.Equal(CorpusPlan.ProbeOrdinal, r.Ordinal));
    }

    /// <summary>
    /// Only the reserved number is a left-over. <c>int.MaxValue - 1</c> is here because a rule such as "greater than
    /// the plan" would select it too, and would delete a corpus item.
    /// </summary>
    [Theory]
    [InlineData(1, false)]
    [InlineData(2, false)]
    [InlineData(ItemCount - 1, false)]
    [InlineData(ItemCount, false)]
    [InlineData(ItemCount + 1, false)]
    [InlineData(int.MaxValue - 1, false)]
    [InlineData(int.MaxValue, true)]
    public void OnlyTheReservedProbeOrdinalIsResidue(int ordinal, bool expected)
    {
        var row = new ComCorpusMailbox.ScanRow(ordinal, "ENTRY-" + ordinal, 6);
        Assert.Equal(expected, ComCorpusMailbox.IsProbeResidue(row));
        Assert.Equal(expected ? 1 : 0, ComCorpusMailbox.SelectProbeResidue(new[] { row }).Count);
    }

    /// <summary>
    /// A scan without probe rows selects nothing, so the clean-up of a clean store reads it once and deletes nothing.
    /// </summary>
    [Fact]
    public void ACleanScanSelectsNothing()
    {
        CorpusPlan plan = Plan();
        var rows = new List<ComCorpusMailbox.ScanRow>();
        for (int ordinal = 1; ordinal <= 500; ordinal++)
        {
            rows.Add(new ComCorpusMailbox.ScanRow(ordinal, "E-" + ordinal, plan.Describe(ordinal).FolderId));
        }

        Assert.Empty(ComCorpusMailbox.SelectProbeResidue(rows));
        Assert.Empty(ComCorpusMailbox.SelectProbeResidue(Array.Empty<ComCorpusMailbox.ScanRow>()));
    }

    /// <summary>
    /// The clean-up makes its list of EntryIDs from the rows it has just read, so the list names probe items and no
    /// others. A corpus item is refused by the same call, although its subject parses.
    /// </summary>
    [Fact]
    public void TheSweepsAllowlistNamesOnlyTheProbeRowsItJustEnumerated()
    {
        CorpusPlan plan = Plan();
        var rows = new List<ComCorpusMailbox.ScanRow>
        {
            new(1, "C-ONE", plan.Describe(1).FolderId),
            new(CorpusPlan.ProbeOrdinal, "P-ONE", DeletedItemsFolderId),
            new(2, "C-TWO", plan.Describe(2).FolderId),
            new(CorpusPlan.ProbeOrdinal, "P-TWO", DeletedItemsFolderId),
        };

        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(
            ComCorpusMailbox.SelectProbeResidue(rows).Select(r => r.EntryId));

        Assert.Equal(new[] { "P-ONE", "P-TWO" }, allowlist.OrderBy(id => id, StringComparer.Ordinal));

        // Both keys hold for a probe item.
        Assert.True(CorpusSafety.MayDelete("P-ONE", ProbeSubject("placement InPlaceOnly"), allowlist, CorpusId));

        // A corpus item is not on the list, although its subject parses. That is what makes the clean-up safe in a
        // full store.
        string corpusSubject = plan.Describe(1).Subject;
        Assert.True(CorpusPlan.TryParseOrdinal(corpusSubject, CorpusId, out _));
        Assert.False(CorpusSafety.MayDelete("C-ONE", corpusSubject, allowlist, CorpusId));

        // An id on the list whose subject does not parse is refused: an EntryID can stand for another item by now.
        Assert.False(CorpusSafety.MayDelete("P-ONE", "Quarterly numbers", allowlist, CorpusId));
    }

    /// <summary>
    /// A probe can leave its item in another store, because Outlook files a new unsent mail in the Drafts of the
    /// profile's default store at the first save. So the clean-up
    /// (<see cref="ComCorpusMailbox.SweepProbeResidueOutsideTarget"/>) reads Drafts and Deleted Items of every other
    /// store. It selects there as in its own store: only the probe items of this corpus id, also in a store that
    /// holds a whole other corpus.
    /// </summary>
    [Fact]
    public void TheCrossStoreSweep_ReadsOnlyDraftsAndDeletedItems_AndSelectsOnlyThisCorpussProbeItems()
    {
        Assert.Equal(new[] { DraftsFolderId, DeletedItemsFolderId }, ComCorpusMailbox.CrossStoreResidueFolderIds);

        // The other store's own corpus has another id, so none of its items becomes a row. The three stranded probe
        // items do.
        const string population = "hub-unindexed";
        Assert.False(CorpusPlan.TryParseOrdinal(Plan().Describe(1).Subject, population, out _));
        Assert.Equal(CorpusSubjectKind.Current, CorpusPlan.ClassifySubject(
            CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + population + "#"
                + CorpusPlan.ProbeOrdinal.ToString("D7", System.Globalization.CultureInfo.InvariantCulture) + "] placement InPlaceOnly",
            population, out int probeOrdinal));
        Assert.Equal(CorpusPlan.ProbeOrdinal, probeOrdinal);

        var drafts = new List<ComCorpusMailbox.ScanRow>
        {
            new(CorpusPlan.ProbeOrdinal, "S-1", DraftsFolderId),
            new(CorpusPlan.ProbeOrdinal, "S-2", DraftsFolderId),
            new(CorpusPlan.ProbeOrdinal, "S-3", DraftsFolderId),

            // A corpus item that sits there is no probe item.
            new(7, "S-ITEM", DraftsFolderId),
        };

        Assert.Equal(new[] { "S-1", "S-2", "S-3" }, ComCorpusMailbox.SelectProbeResidue(drafts).Select(r => r.EntryId));
    }

    /// <summary>As <c>ComCorpusMailbox.ProbeSubject</c> builds it.</summary>
    private static string ProbeSubject(string what)
        => CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + CorpusId + "#"
            + CorpusPlan.ProbeOrdinal.ToString("D7", System.Globalization.CultureInfo.InvariantCulture)
            + "] " + what;
}
