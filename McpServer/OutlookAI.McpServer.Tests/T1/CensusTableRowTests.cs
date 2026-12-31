// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Pins the projection the tripwire census reads a mailbox through since 2026-08-20, when
/// the item-by-item walk was replaced by a bulk table read because it could not finish
/// inside the STA budget on an Exchange profile.
/// <para>
/// The projection is the whole of what the guard compares, so these cases are about the
/// three questions a firing turns on: can this row NAME an item, can it be recognised
/// somewhere else in the store afterwards, and was it the suite's own. The fourth question
/// - what the census must NOT keep - is pinned here too: a subject goes in and only a
/// boolean comes out.
/// </para>
/// <para>
/// <b>A date is read in the zone its column's spelling reports in</b> (QUESTIONS.md Q11,
/// measured 2026-10-03; the census since 2026-12-21): local wall time under the explicit name
/// <c>ReceivedTime</c>, UTC under <c>urn:schemas:httpmail:datereceived</c>. These tests name a
/// zone of their own, <see cref="ComDateValueTests.OddFixedZone"/>, and state the expected
/// instant as a literal, so they give the same answer on the build VM's UTC as anywhere else.
/// Those that read a date still carry <c>[Trait("TimeZone", "Machine")]</c>: the walk in
/// <see cref="MachineZoneReads"/> reaches the machine's zone inside
/// <c>ComDateValue.FromTableValue</c>, which reads it for a value that arrives marked Local -
/// COM never hands one over - and counts every caller, on purpose.
/// </para>
/// </summary>
public sealed class CensusTableRowTests
{
    private const int IdIndex = 0;
    private const int SubjectIndex = 1;
    private const int ReceivedIndex = 2;
    private const int SizeIndex = 3;

    /// <summary>The census's first received-time spelling, the one the test machines' tables carry.</summary>
    private const string ExplicitName = "ReceivedTime";

    /// <summary>The census's second spelling, for a store that refuses the first.</summary>
    private const string NamespaceName = "urn:schemas:httpmail:datereceived";

    /// <summary>UTC+07:13 all year: no real zone has it, so a reading in the MACHINE's zone cannot match by chance.</summary>
    private static readonly TimeZoneInfo Zone = ComDateValueTests.OddFixedZone;

    private static CensusColumnMap Map(string receivedSpelling = ExplicitName)
    {
        return new CensusColumnMap(IdIndex, SubjectIndex, ReceivedIndex, SizeIndex, 4, receivedSpelling);
    }

    private static object?[] Row(object? id, object? subject, object? received, object? size)
    {
        return new[] { id, subject, received, size };
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ACompleteRow_BecomesAnIdentifiableItem()
    {
        CensusItem? item = CensusTableRow.Project(
            Row("000102EID", "Quarterly figures", new DateTime(2026, 8, 20, 9, 30, 0, DateTimeKind.Utc), 24_576),
            Map(),
            Zone);

        Assert.NotNull(item);
        Assert.Equal("000102EID", item!.Value.Id);
        Assert.Equal("2026-08-20T09:30:00Z/24576", item.Value.Fingerprint);
        Assert.False(item.Value.Tagged);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ARowThatNamesNoItem_IsRejectedRatherThanSkipped()
    {
        // A skipped row would read exactly like an item that had been deleted, which is the
        // one wrong answer this guard must never give. The caller turns null into a
        // count-only folder instead.
        CensusColumnMap map = Map();

        Assert.Null(CensusTableRow.Project(Row(null, "s", DateTime.UtcNow, 1), map, Zone));
        Assert.Null(CensusTableRow.Project(Row(string.Empty, "s", DateTime.UtcNow, 1), map, Zone));
        Assert.Null(CensusTableRow.Project(Row(42, "s", DateTime.UtcNow, 1), map, Zone));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnUnusableColumnMap_ProjectsNothing()
    {
        // A table that cannot say when an item arrived, how big it is or whether it is the
        // suite's own cannot support the identity reading at all.
        object?[] row = Row("ID", "s", DateTime.UtcNow, 1);

        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(-1, 1, 2, 3, 4, ExplicitName), Zone));
        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(0, -1, 2, 3, 4, ExplicitName), Zone));
        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(0, 1, -1, 3, 4, null), Zone));
        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(0, 1, 2, -1, 4, ExplicitName), Zone));
        Assert.False(new CensusColumnMap(0, 1, 2, -1, 4, ExplicitName).IsUsable);
        Assert.True(Map().IsUsable);

        // Nor can one whose received column has no known spelling: its dates could be in either
        // of two zones, and the same item read in two folders could then carry two fingerprints.
        CensusColumnMap unspelt = new(0, 1, 2, 3, 4, null);
        Assert.False(unspelt.IsUsable);
        Assert.Null(CensusTableRow.Project(row, unspelt, Zone));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ARowShorterThanTheMapPromised_IsRejected()
    {
        Assert.Null(CensusTableRow.Project(new object?[] { "ID" }, Map(), Zone));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheSuitesOwnMailIsRecognisedByItsTag_CaseInsensitively()
    {
        // Attribution turns on this boolean: a tagged item leaving a mailbox the suite may
        // not write to is the suite and nothing else.
        Assert.True(Tagged("Re: " + LiveOutlookTestMailer.SubjectTag + " round trip"));
        Assert.True(Tagged(LiveOutlookTestMailer.SubjectTag.ToUpperInvariant()));
        Assert.False(Tagged("An ordinary subject"));
        Assert.False(Tagged(null));

        static bool Tagged(string? subject)
        {
            CensusItem? item = CensusTableRow.Project(
                Row("ID", subject, new DateTime(2026, 8, 20, 0, 0, 0, DateTimeKind.Utc), 1), Map(), Zone);
            Assert.NotNull(item);
            return item!.Value.Tagged;
        }
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASubjectNeverSurvivesTheProjection()
    {
        // S3/S4: the census may not carry another mailbox's content anywhere a log or a
        // failure message could reach. Only the flag leaves this method.
        const string Secret = "Salary review for A. Person";
        CensusItem? item = CensusTableRow.Project(
            Row("ID", Secret, new DateTime(2026, 8, 20, 0, 0, 0, DateTimeKind.Utc), 7), Map(), Zone);

        Assert.NotNull(item);
        Assert.DoesNotContain("Salary", item!.Value.Id, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Salary", item.Value.Fingerprint ?? string.Empty, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnItemWithNoReceivedTimeOrNoSize_IsStillCensusedButCannotBeTracedAcrossAMove()
    {
        // Drafts and report items have no received time. They keep their EntryID, so a
        // removal is still detected; what is lost is the exoneration that proves a FILING.
        CensusItem? draft = CensusTableRow.Project(Row("ID", "Draft", null, 1_024), Map(), Zone);
        Assert.NotNull(draft);
        Assert.Null(draft!.Value.Fingerprint);

        CensusItem? unsized = CensusTableRow.Project(
            Row("ID", "Mail", new DateTime(2026, 8, 20, 0, 0, 0, DateTimeKind.Utc), null), Map(), Zone);
        Assert.NotNull(unsized);
        Assert.Null(unsized!.Value.Fingerprint);
    }

    /// <summary>
    /// The reading itself, by spelling: an unspecified kind - which is all COM hands over - is
    /// local wall time under the explicit name and UTC under the namespace reference, and a
    /// value that says it is UTC is believed under either. Until 2026-12-21 the census read
    /// every value as UTC, which the first assertion fails on.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnUnspecifiedKindIsReadInTheZoneItsColumnSpellingReportsIn()
    {
        DateTime wall = new(2026, 8, 20, 9, 30, 0, DateTimeKind.Unspecified);
        DateTime utc = DateTime.SpecifyKind(wall, DateTimeKind.Utc);

        Assert.Equal("2026-08-20T02:17:00Z/10", CensusTableRow.Fingerprint(wall, 10, ExplicitName, Zone)); // 09:30 - 07:13
        Assert.Equal("2026-08-20T09:30:00Z/10", CensusTableRow.Fingerprint(wall, 10, NamespaceName, Zone));
        Assert.Equal("2026-08-20T09:30:00Z/10", CensusTableRow.Fingerprint(utc, 10, ExplicitName, Zone));
        Assert.Equal("2026-08-20T09:30:00Z/10", CensusTableRow.Fingerprint(utc, 10, NamespaceName, Zone));

        // The spelling as the table reports it back, whatever case Outlook gives it.
        Assert.Equal("2026-08-20T02:17:00Z/10", CensusTableRow.Fingerprint(wall, 10, "receivedtime", Zone));
        Assert.Equal("2026-08-20T09:30:00Z/10", CensusTableRow.Fingerprint(wall, 10, "URN:schemas:httpmail:datereceived", Zone));
    }

    /// <summary>
    /// The row Q11 measured, as a control against the reading it replaced: on the unindexed
    /// guest at UTC+2 the explicit column held 13:44:18 for an item received 11:44:18Z. Read by
    /// its spelling the fingerprint carries the item's own instant; the old reading put it two
    /// hours late.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheRowQ11Measured_CarriesTheItemsOwnInstant()
    {
        TimeZoneInfo utcPlusTwo = TimeZoneInfo.CreateCustomTimeZone("OutlookAI-Test-UTC+2", TimeSpan.FromHours(2), "UTC+2", "UTC+2");
        DateTime tableValue = new(2026, 10, 3, 13, 44, 18, DateTimeKind.Unspecified);

        CensusItem? item = CensusTableRow.Project(Row("ID", "Mail", tableValue, 2_048), Map(ExplicitName), utcPlusTwo);

        Assert.Equal("2026-10-03T11:44:18Z/2048", item!.Value.Fingerprint);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void EverySizeShapeATableCanHandBackReadsTheSame()
    {
        // A variant carrying a MAPI long is not contractually one CLR type, and a
        // fingerprint that changed shape with it would turn one item into two.
        DateTime moment = new(2026, 8, 20, 9, 30, 0, DateTimeKind.Utc);
        string expected = "2026-08-20T09:30:00Z/4096";

        Assert.Equal(expected, CensusTableRow.Fingerprint(moment, 4096, ExplicitName, Zone));
        Assert.Equal(expected, CensusTableRow.Fingerprint(moment, 4096L, ExplicitName, Zone));
        Assert.Equal(expected, CensusTableRow.Fingerprint(moment, (short)4096, ExplicitName, Zone));
        Assert.Equal(expected, CensusTableRow.Fingerprint(moment, 4096u, ExplicitName, Zone));
        Assert.Equal(expected, CensusTableRow.Fingerprint(moment, 4096d, ExplicitName, Zone));
        Assert.Equal(expected, CensusTableRow.Fingerprint(moment, "4096", ExplicitName, Zone));
        Assert.Null(CensusTableRow.Fingerprint(moment, "not a number", ExplicitName, Zone));
        Assert.Null(CensusTableRow.Fingerprint("not a date", 4096, ExplicitName, Zone));
    }

    [Fact]
    public void TheColumnSpellingsCoverBothFormsOutlookAccepts()
    {
        // One spelling has already cost this repository a shipped defect (Table.Sort). A
        // column that will not add leaves the folder counted rather than identified, so the
        // fallback spelling is what keeps the guard's identity half alive on a store that
        // only exposes the MAPI property.
        Assert.Contains("ReceivedTime", CensusTableRow.ReceivedColumnNames);
        Assert.Contains("urn:schemas:httpmail:datereceived", CensusTableRow.ReceivedColumnNames);
        Assert.Contains("Size", CensusTableRow.SizeColumnNames);
        Assert.Contains("http://schemas.microsoft.com/mapi/proptag/0x0E080003", CensusTableRow.SizeColumnNames);
        Assert.Contains("EntryID", CensusTableRow.IdColumnNames);
        Assert.Contains("Subject", CensusTableRow.SubjectColumnNames);
    }

    [Fact]
    public void TheBulkReadAsksForAPositiveNumberOfRows()
    {
        // A non-positive batch would ask the table for nothing on every pass, and every
        // folder would fall back to a count with no failure anywhere to say so.
        Assert.True(LiveOutlookTestMailer.CensusTableRowBatch > 0);
    }

    [Fact]
    public void TheColumnMapIsBuiltFromTheTablesOwnNames_FallbackSpellingIncluded()
    {
        CensusColumnMap plain = CensusTableRow.MapColumns(
            new[] { "EntryID", "Subject", "CreationTime", "ReceivedTime", "Size" });
        Assert.True(plain.IsUsable);
        Assert.Equal(0, plain.Id);
        Assert.Equal(1, plain.Subject);
        Assert.Equal(3, plain.Received);
        Assert.Equal("ReceivedTime", plain.ReceivedSpelling);
        Assert.Equal(4, plain.Size);
        Assert.Equal(5, plain.ColumnCount);

        // A store that only accepted the namespace/proptag spellings is still fully usable,
        // and the map says which spelling its dates came under.
        CensusColumnMap viaNamespace = CensusTableRow.MapColumns(
            new[]
            {
                "EntryID",
                "urn:schemas:httpmail:subject",
                "urn:schemas:httpmail:datereceived",
                "http://schemas.microsoft.com/mapi/proptag/0x0E080003",
            });
        Assert.True(viaNamespace.IsUsable);
        Assert.Equal(2, viaNamespace.Received);
        Assert.Equal("urn:schemas:httpmail:datereceived", viaNamespace.ReceivedSpelling);
        Assert.Equal(3, viaNamespace.Size);

        // A table carrying both is read through the explicit name, the object model's own.
        Assert.Equal(
            "ReceivedTime",
            CensusTableRow.MapColumns(new[] { "EntryID", "Subject", "urn:schemas:httpmail:datereceived", "ReceivedTime", "Size" })
                .ReceivedSpelling);

        // A column that never landed leaves the map unusable, which counts the folder.
        CensusColumnMap noReceived = CensusTableRow.MapColumns(new[] { "EntryID", "Subject", "Size" });
        Assert.False(noReceived.IsUsable);
        Assert.Null(noReceived.ReceivedSpelling);
        Assert.False(CensusTableRow.MapColumns(new[] { "EntryID", "Subject", "ReceivedTime" }).IsUsable);
        Assert.False(CensusTableRow.MapColumns(Array.Empty<string>()).IsUsable);

        // Outlook decides how it spells a column name back to us, and the census must not
        // lose the identity reading over a capital letter. The spelling is kept as reported.
        CensusColumnMap lower = CensusTableRow.MapColumns(new[] { "entryid", "subject", "receivedtime", "size" });
        Assert.True(lower.IsUsable);
        Assert.Equal("receivedtime", lower.ReceivedSpelling);
    }

    [Fact]
    public void ABulkReadIsAcceptedOnlyInTheExactShapeItWasAskedFor()
    {
        object?[,] block = new object?[2, 4];

        Assert.True(CensusTableRow.TryReadBlock(block, 2, 4, out Array? rows));
        Assert.NotNull(rows);

        // Its own transpose, a short block, a long block, a one-dimensional array and a
        // non-array all read as "this is not the answer I asked for".
        Assert.False(CensusTableRow.TryReadBlock(new object?[4, 2], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[1, 4], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[3, 4], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[2, 3], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[2, 5], 2, 4, out _));
        // Rank 1 with the RIGHT number of entries, so only the rank check can reject it:
        // a shape test that leans on the row count cannot tell a 1-D array from a 2-D one.
        Assert.False(CensusTableRow.TryReadBlock(new object?[2], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[4], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(null, 2, 4, out Array? none));
        Assert.Null(none);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ABlockOfRowsProjectsInOrder_AndOneBadRowAbandonsTheFolder()
    {
        DateTime moment = new(2026, 8, 20, 9, 30, 0, DateTimeKind.Utc);
        object?[,] block = new object?[2, 4];
        block[0, IdIndex] = "ID-1";
        block[0, SubjectIndex] = "One";
        block[0, ReceivedIndex] = moment;
        block[0, SizeIndex] = 10;
        block[1, IdIndex] = "ID-2";
        block[1, SubjectIndex] = LiveOutlookTestMailer.SubjectTag + " two";
        block[1, ReceivedIndex] = moment;
        block[1, SizeIndex] = 20;

        List<CensusItem> walked = new();
        HashSet<string> seen = new(StringComparer.Ordinal);
        Assert.True(CensusTableRow.ProjectRows(block, Map(), walked, seen, Zone));
        Assert.Equal(new[] { "ID-1", "ID-2" }, walked.Select(i => i.Id));
        Assert.True(walked[1].Tagged);

        // The same id twice means the table shifted under the read, so the whole folder is
        // abandoned rather than deduplicated: a list built from two moments would report
        // whichever item was not in both as removed.
        Assert.False(CensusTableRow.ProjectRows(block, Map(), walked, seen, Zone));

        object?[,] nameless = new object?[1, 4];
        Assert.False(CensusTableRow.ProjectRows(nameless, Map(), new List<CensusItem>(), new HashSet<string>(), Zone));

        // And a map that cannot read the block abandons it too, rather than throwing out of the walk.
        Assert.False(CensusTableRow.ProjectRows(
            block, new CensusColumnMap(0, 1, 2, 3, 4, null), new List<CensusItem>(), new HashSet<string>(), Zone));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ABlockWithANonZeroOrigin_IsReadFromItsOwnBounds()
    {
        // A SAFEARRAY may declare any origin, and an assumed zero would shift every row.
        Array block = Array.CreateInstance(typeof(object), new[] { 1, 4 }, new[] { 1, 1 });
        block.SetValue("ID-1", 1, 1 + IdIndex);
        block.SetValue("One", 1, 1 + SubjectIndex);
        block.SetValue(new DateTime(2026, 8, 20, 9, 30, 0, DateTimeKind.Utc), 1, 1 + ReceivedIndex);
        block.SetValue(10, 1, 1 + SizeIndex);

        List<CensusItem> walked = new();
        Assert.True(CensusTableRow.ProjectRows(block, Map(), walked, new HashSet<string>(StringComparer.Ordinal), Zone));
        Assert.Equal("ID-1", Assert.Single(walked).Id);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AFiledItemProjectedFromTwoTableReadsIsStillRecognisedAsFiled()
    {
        // End to end over the projection: the exoneration the census exists to be able to
        // prove has to survive the row format, not just the comparison logic. Outlook
        // reissues an EntryID on a move, so the arrival is matched by the fingerprint.
        DateTime moment = new(2026, 8, 20, 9, 30, 0, DateTimeKind.Utc);
        CensusItem inbox = CensusTableRow.Project(Row("ID-BEFORE", "Invoice", moment, 8_192), Map(), Zone)!.Value;
        CensusItem filed = CensusTableRow.Project(Row("ID-AFTER", "Invoice", moment, 8_192), Map(), Zone)!.Value;

        (Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> before,
            Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> after) = Filing(inbox, filed);
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, "Hub");

        Assert.False(verdict.Failed);
        Assert.Contains(verdict.Notes, n => n.Contains("filed (not loss)", StringComparison.Ordinal));
    }

    /// <summary>
    /// The same item read in one folder through the explicit name and in another through the
    /// namespace reference is ONE item to the census: 16:43:00 of wall time at UTC+07:13 and
    /// 09:30:00 UTC are the same instant. Under the old reading the two fingerprints differed
    /// by the zone's offset, the filing could not be matched, and the departure failed the run.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnItemFiledBetweenFoldersReadThroughTheTwoSpellings_IsStillRecognisedAsFiled()
    {
        CensusItem inbox = CensusTableRow.Project(
            Row("ID-BEFORE", "Invoice", new DateTime(2026, 8, 20, 16, 43, 0, DateTimeKind.Unspecified), 8_192),
            Map(ExplicitName),
            Zone)!.Value;
        CensusItem filed = CensusTableRow.Project(
            Row("ID-AFTER", "Invoice", new DateTime(2026, 8, 20, 9, 30, 0, DateTimeKind.Unspecified), 8_192),
            Map(NamespaceName),
            Zone)!.Value;

        Assert.Equal("2026-08-20T09:30:00Z/8192", inbox.Fingerprint);
        Assert.Equal(inbox.Fingerprint, filed.Fingerprint);

        (Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> before,
            Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> after) = Filing(inbox, filed);
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, "Hub");

        Assert.False(verdict.Failed);
        Assert.Contains(verdict.Notes, n => n.Contains("filed (not loss)", StringComparison.Ordinal));
    }

    /// <summary>
    /// The overload the live census calls hands the projection THIS MACHINE's zone and nothing
    /// else, read out of its compiled body. On the build VM's UTC the machine's zone and UTC give
    /// the same answer, so no behavioural test there could see an overload that passed UTC -
    /// which would read every explicit-name date one offset off on every guest east or west of
    /// Greenwich. The same check <c>ComDateValueTests.TheMachineOverload_PassesTheMachinesZone</c>
    /// makes of the product's own.
    /// </summary>
    [Fact]
    public void TheOverloadTheLiveCensusCalls_PassesTheMachinesZone()
    {
        MethodInfo machine = typeof(CensusTableRow).GetMethod(
            nameof(CensusTableRow.ProjectRows),
            new[] { typeof(Array), typeof(CensusColumnMap), typeof(List<CensusItem>), typeof(HashSet<string>) })!;

        List<MethodBase> called = IlReader.CalleesOf(machine);

        Assert.Contains(called, m => ComDateValueTests.IsMethod(m, typeof(TimeZoneInfo), "get_Local"));
        Assert.DoesNotContain(called, m => ComDateValueTests.IsMethod(m, typeof(TimeZoneInfo), "get_Utc"));
        Assert.Contains(called, m => ComDateValueTests.IsMethod(
            m,
            typeof(CensusTableRow),
            nameof(CensusTableRow.ProjectRows),
            typeof(Array),
            typeof(CensusColumnMap),
            typeof(List<CensusItem>),
            typeof(HashSet<string>),
            typeof(TimeZoneInfo)));
    }

    /// <summary>A delegate store's Inbox losing <paramref name="inbox"/> and its archive gaining <paramref name="filed"/>.</summary>
    private static (Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Before,
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> After) Filing(CensusItem inbox, CensusItem filed)
    {
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> before = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Delegate"] = new Dictionary<string, FolderCensus>(StringComparer.OrdinalIgnoreCase)
            {
                ["Inbox"] = FolderCensus.WithItems(new[] { inbox }),
                ["Archive 2026"] = FolderCensus.WithItems(Array.Empty<CensusItem>()),
            },
        };
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> after = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Delegate"] = new Dictionary<string, FolderCensus>(StringComparer.OrdinalIgnoreCase)
            {
                ["Inbox"] = FolderCensus.WithItems(Array.Empty<CensusItem>()),
                ["Archive 2026"] = FolderCensus.WithItems(new[] { filed }),
            },
        };

        return (before, after);
    }
}
