// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// One row of a folder's table, as the count guard reads a mailbox. Three things decide what the guard can say: whether the
/// row names a mail, whether that mail can be recognised in another folder afterwards, and whether it is the suite's own. Of
/// the subject only that last yes or no is kept.
/// <para>
/// A date is read in the zone that the spelling of its column asks for: local time under <c>ReceivedTime</c>, UTC under
/// <c>urn:schemas:httpmail:datereceived</c>. The tests name a zone of their own,
/// <see cref="ComDateValueTests.OddFixedZone"/>, and write the expected moment out, so the PC's zone does not matter. Those
/// that read a date carry <c>[Trait("TimeZone", "Machine")]</c> all the same: <c>ComDateValue.FromTableValue</c> reads the
/// PC's zone for a value marked Local, which COM never gives, and <see cref="MachineZoneReads"/> counts every caller of it.
/// </para>
/// </summary>
public sealed class CensusTableRowTests
{
    private const int IdIndex = 0;
    private const int SubjectIndex = 1;
    private const int ReceivedIndex = 2;
    private const int SizeIndex = 3;

    /// <summary>The spelling of the received time that the census asks for first.</summary>
    private const string ExplicitName = "ReceivedTime";

    /// <summary>The one it asks for when a store refuses the first.</summary>
    private const string NamespaceName = "urn:schemas:httpmail:datereceived";

    /// <summary>UTC+07:13 all year: no real zone has it, so a reading in the PC's own zone cannot match by chance.</summary>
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
        // A row that is skipped looks like a mail that was deleted. For null the caller only counts the folder.
        CensusColumnMap map = Map();

        Assert.Null(CensusTableRow.Project(Row(null, "s", DateTime.UtcNow, 1), map, Zone));
        Assert.Null(CensusTableRow.Project(Row(string.Empty, "s", DateTime.UtcNow, 1), map, Zone));
        Assert.Null(CensusTableRow.Project(Row(42, "s", DateTime.UtcNow, 1), map, Zone));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnUnusableColumnMap_ProjectsNothing()
    {
        // Without the arrival, the size and the subject nothing of a mail can be compared.
        object?[] row = Row("ID", "s", DateTime.UtcNow, 1);

        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(-1, 1, 2, 3, 4, ExplicitName), Zone));
        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(0, -1, 2, 3, 4, ExplicitName), Zone));
        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(0, 1, -1, 3, 4, null), Zone));
        Assert.Null(CensusTableRow.Project(row, new CensusColumnMap(0, 1, 2, -1, 4, ExplicitName), Zone));
        Assert.False(new CensusColumnMap(0, 1, 2, -1, 4, ExplicitName).IsUsable);
        Assert.True(Map().IsUsable);

        // Nor without the spelling of the received column: its dates could be in either of two zones, and the same mail in
        // two folders would look like two.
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
        // A tagged mail that leaves a mailbox the suite may not write to was moved by the suite.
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
        // Nothing of another mailbox's content may reach a log or a failure message.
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
        // Drafts and reports have no received time. They keep their EntryID, so a missing one is still seen. What cannot be
        // shown is that it was filed in another folder.
        CensusItem? draft = CensusTableRow.Project(Row("ID", "Draft", null, 1_024), Map(), Zone);
        Assert.NotNull(draft);
        Assert.Null(draft!.Value.Fingerprint);

        CensusItem? unsized = CensusTableRow.Project(
            Row("ID", "Mail", new DateTime(2026, 8, 20, 0, 0, 0, DateTimeKind.Utc), null), Map(), Zone);
        Assert.NotNull(unsized);
        Assert.Null(unsized!.Value.Fingerprint);
    }

    /// <summary>
    /// COM gives every date without a zone: it is local time under the built-in name and UTC under the namespace name. A
    /// value that says it is UTC is taken as UTC under both.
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

        // Outlook may give the spelling back in another case.
        Assert.Equal("2026-08-20T02:17:00Z/10", CensusTableRow.Fingerprint(wall, 10, "receivedtime", Zone));
        Assert.Equal("2026-08-20T09:30:00Z/10", CensusTableRow.Fingerprint(wall, 10, "URN:schemas:httpmail:datereceived", Zone));
    }

    /// <summary>
    /// The same with the values of one real row: Office LTSC 2024 on a PC at UTC+2 gave 13:44:18 under <c>ReceivedTime</c>
    /// for a mail that arrived at 11:44:18 UTC.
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
        // A size can arrive as more than one .NET type, and the same mail must not look like two because of it.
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
        // A column that the table does not take leaves the folder only counted, so each store needs one spelling that it
        // takes.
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
        // With none asked for, every folder would only be counted, and nothing would say so.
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

        // The namespace spellings alone are enough, and the map says which one the dates came under.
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

        // With both, the built-in name is the one that is read.
        Assert.Equal(
            "ReceivedTime",
            CensusTableRow.MapColumns(new[] { "EntryID", "Subject", "urn:schemas:httpmail:datereceived", "ReceivedTime", "Size" })
                .ReceivedSpelling);

        // Without one of its columns the map cannot be used, and the folder is counted.
        CensusColumnMap noReceived = CensusTableRow.MapColumns(new[] { "EntryID", "Subject", "Size" });
        Assert.False(noReceived.IsUsable);
        Assert.Null(noReceived.ReceivedSpelling);
        Assert.False(CensusTableRow.MapColumns(new[] { "EntryID", "Subject", "ReceivedTime" }).IsUsable);
        Assert.False(CensusTableRow.MapColumns(Array.Empty<string>()).IsUsable);

        // Outlook decides how it spells a name when it gives it back. The case does not matter, and the spelling is kept as
        // it came.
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

        // Rows and columns swapped, too short, too long, one dimension, and no array at all.
        Assert.False(CensusTableRow.TryReadBlock(new object?[4, 2], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[1, 4], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[3, 4], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[2, 3], 2, 4, out _));
        Assert.False(CensusTableRow.TryReadBlock(new object?[2, 5], 2, 4, out _));
        // One dimension with the right number of entries: only the check of the dimensions can refuse it.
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

        // The same id twice: the table moved while it was read. Such a list holds two moments, and a mail missing from one of
        // them would look deleted, so the folder is only counted.
        Assert.False(CensusTableRow.ProjectRows(block, Map(), walked, seen, Zone));

        object?[,] nameless = new object?[1, 4];
        Assert.False(CensusTableRow.ProjectRows(nameless, Map(), new List<CensusItem>(), new HashSet<string>(), Zone));

        // A map that cannot read the block gives up on the folder and throws nothing.
        Assert.False(CensusTableRow.ProjectRows(
            block, new CensusColumnMap(0, 1, 2, 3, 4, null), new List<CensusItem>(), new HashSet<string>(), Zone));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ABlockWithANonZeroOrigin_IsReadFromItsOwnBounds()
    {
        // An array from COM can start at another index than 0.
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
        // Outlook gives a mail a new EntryID when it is moved, so it is recognised by its arrival and size.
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
    /// The same mail, read in one folder under <c>ReceivedTime</c> and in the other under the namespace name, is one mail:
    /// 16:43 at UTC+07:13 is 09:30 UTC. Read in one zone, it would look lost in the first folder.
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
    /// The overload that the live census calls passes the PC's own zone. This reads its compiled code: on a PC at UTC, as the
    /// build VM is, an overload that passed UTC would give the same answers.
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

    /// <summary>
    /// Another store, whose Inbox loses <paramref name="inbox"/> and whose archive gains <paramref name="filed"/>.
    /// </summary>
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
