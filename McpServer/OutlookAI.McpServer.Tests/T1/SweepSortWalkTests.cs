// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the check of new mail has a folder sorted from new to old: it tries one property after another until Outlook
/// accepts one. Without the sort, the cap on mails per folder cuts an arbitrary part of the new mail. Which properties
/// there are is held by <see cref="SweepSortPropertyTests"/>; here it is the code that tries them, and the count of
/// refusals.
/// <para>
/// No Outlook is used. <c>TryOrderSweptTable</c> reaches its table through <c>dynamic</c>, so an ordinary object can
/// stand in for it. The stand-in refuses with an <see cref="ArgumentException"/>, which is what a refusal by Outlook is
/// here: .NET makes one of <c>E_INVALIDARG</c>.
/// </para>
/// </summary>
public sealed class SweepSortWalkTests
{
    private const string Arrival = "ReceivedTime";

    private const string ArrivalNamespace = "urn:schemas:httpmail:datereceived";

    private const string Submit = "SentOn";

    private const string SubmitNamespace = "urn:schemas:httpmail:date";

    // ================================================================== the ladder itself

    /// <summary>
    /// The name with a namespace stays as the last resort. Outlook refused it in every store tried, but a store that
    /// takes only that name would get no sort at all without it.
    /// </summary>
    [Theory]
    [InlineData(null, ArrivalNamespace)]
    [InlineData("inbox", ArrivalNamespace)]
    [InlineData("sent", ArrivalNamespace)]
    public void EachLadder_KeepsANamespaceSpellingAsItsLastResort(string? folderKind, string expectedLast)
    {
        IReadOnlyList<string> ladder = OutlookComSession.SweepSortProperties(folderKind);

        Assert.True(
            ladder.Count >= 2,
            "a ladder with one rung cannot fall back at all, so a store that refuses that rung gets no sort and "
            + "the 200-item cap cuts arbitrarily. Kind '"
            + (folderKind ?? "(null)") + "' has: " + string.Join(", ", ladder));
        Assert.Equal(expectedLast, ladder[ladder.Count - 1]);
    }

    // ================================================================== walking the ladder

    /// <summary>The first property that goes on the table and sorts it is the last one tried.</summary>
    [Fact]
    public void TheFirstAcceptedSpelling_EndsTheLadder()
    {
        StandInTable table = new StandInTable();

        (bool columnAdded, bool sortApplied) = Order(table, Arrival, ArrivalNamespace);

        Assert.True(columnAdded);
        Assert.True(sortApplied);
        Assert.Equal(new[] { Arrival }, table.ColumnsAdded);
        Assert.Equal(new[] { Arrival }, table.Sorted);
    }

    /// <summary>
    /// A property the table does not take is not sorted by, because that could only fail and count as a refusal. The
    /// next one is tried.
    /// </summary>
    [Fact]
    public void ASpellingTheTableWillNotCarry_IsNeverSorted_AndTheNextRungIsTried()
    {
        StandInTable table = new StandInTable(refuseColumn: new[] { Arrival });

        (bool columnAdded, bool sortApplied) = Order(table, Arrival, ArrivalNamespace);

        Assert.True(columnAdded);
        Assert.True(sortApplied);
        Assert.Equal(new[] { Arrival, ArrivalNamespace }, table.ColumnsAdded);
        Assert.Equal(new[] { ArrivalNamespace }, table.Sorted);
    }

    /// <summary>
    /// A table that takes none of them says so and is not asked to sort. That is no refusal, and
    /// <c>sweep.sortRefusedFolders</c> does not count it.
    /// </summary>
    [Fact]
    public void ATableThatCarriesNoSpelling_ReportsNoColumnAndAsksForNoSort()
    {
        StandInTable table = new StandInTable(refuseColumn: new[] { Arrival, ArrivalNamespace });

        (bool columnAdded, bool sortApplied) = Order(table, Arrival, ArrivalNamespace);

        Assert.False(columnAdded);
        Assert.False(sortApplied);
        Assert.Equal(new[] { Arrival, ArrivalNamespace }, table.ColumnsAdded);
        Assert.Empty(table.Sorted);
    }

    /// <summary>A refused sort is no end: the next property is tried.</summary>
    [Fact]
    public void ARefusedSort_FallsThroughToTheNextSpelling()
    {
        StandInTable table = new StandInTable(refuseSort: new[] { Arrival });

        (bool columnAdded, bool sortApplied) = Order(table, Arrival, ArrivalNamespace);

        Assert.True(columnAdded);
        Assert.True(sortApplied);
        Assert.Equal(new[] { Arrival, ArrivalNamespace }, table.Sorted);
    }

    /// <summary>
    /// Every property went on the table and Outlook would sort by none: that is a refusal, which the check reports.
    /// </summary>
    [Fact]
    public void ASortRefusedOnEverySpelling_ReportsTheColumnWentOnAndTheSortDidNot()
    {
        StandInTable table = new StandInTable(refuseSort: new[] { Arrival, ArrivalNamespace });

        (bool columnAdded, bool sortApplied) = Order(table, Arrival, ArrivalNamespace);

        Assert.True(columnAdded);
        Assert.False(sortApplied);
        Assert.Equal(new[] { Arrival, ArrivalNamespace }, table.Sorted);
    }

    /// <summary>
    /// In Sent Items all four are tried, in their order. A sent mail was submitted and can lack a delivery time: sorted by that it
    /// would come last, and be the first that the cap cuts off. Most have one all the same, so a store that does not take the
    /// submit time is still sorted.
    /// </summary>
    [Fact]
    public void TheSentLadder_IsWalkedToItsLastRung()
    {
        IReadOnlyList<string> ladder = OutlookComSession.SweepSortProperties("sent");
        StandInTable table = new StandInTable(refuseSort: ladder);

        (bool columnAdded, bool sortApplied) = Order(table, ladder);

        Assert.True(columnAdded);
        Assert.False(sortApplied);
        Assert.Equal(new[] { Submit, Arrival, SubmitNamespace, ArrivalNamespace }, table.Sorted);
    }

    // ================================================================== the reported counter

    /// <summary>The number of refusals reaches the answer.</summary>
    [Fact]
    public void ARefusalCount_ReachesTheSweepReport()
    {
        SweepInfo info = new SweepInfo();

        MailService.ApplySweepCounters(info, SweepResult(sortRefusedFolders: 3));

        Assert.Equal(3, info.SortRefusedFolders);
    }

    /// <summary>Without a refusal the answer leaves the field out.</summary>
    [Fact]
    public void AProfileThatRefusedNothing_OmitsTheCounterEntirely()
    {
        SweepInfo info = new SweepInfo();

        MailService.ApplySweepCounters(info, SweepResult(sortRefusedFolders: 0));

        Assert.Null(info.SortRefusedFolders);
    }

    // ================================================================== reading a row's date

    /// <summary>
    /// A row without the date column gives no date. An exception here would end the reading of the whole folder.
    /// </summary>
    [Fact]
    public void ADateColumnOutsideTheRow_ReadsAsNoDate()
    {
        Assert.Null(ReadRowDate(new object[] { "AAA" }, 1));
        Assert.Null(ReadRowDate(new object[] { "AAA" }, 5));
        Assert.Null(ReadRowDate(Array.Empty<object>(), 0));
        Assert.Null(ReadRowDate(new object[] { "AAA" }, -1));
    }

    /// <summary>
    /// A date without a kind is taken as UTC. Taken as local time it would be wrong by the PC's distance from UTC, and
    /// nothing in the value would show it.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ARowDate_IsReadThroughTheSharedTableHelper()
    {
        DateTime unspecified = new DateTime(2026, 8, 23, 18, 5, 0, DateTimeKind.Unspecified);

        DateTime? read = ReadRowDate(new object[] { "AAA", unspecified }, 1);

        Assert.NotNull(read);
        Assert.Equal(ComDateValue.FromTableValue(unspecified), read);
        Assert.Equal(DateTimeKind.Utc, read!.Value.Kind);
        Assert.Equal(unspecified.Ticks, read.Value.Ticks);
    }

    /// <summary>
    /// The name of the column says what its values are: <c>ReceivedTime</c> gives local time, the namespace gives UTC.
    /// Taken for the other, a search that goes on where it stopped would give a mail twice east of UTC and pass mails
    /// over west of it. The values are compared through the helper, so that this holds in every time zone;
    /// <c>ComDateValueTests</c> holds the readings themselves.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ARowDate_IsReadInTheZoneItsColumnSpellingReportsIn()
    {
        DateTime unspecified = new DateTime(2026, 9, 30, 13, 29, 46, DateTimeKind.Unspecified);
        object[] row = { "AAA", unspecified };

        Assert.Equal(
            ComDateValue.FromTableValue(unspecified, "ReceivedTime"),
            ReadRowDate(row, 1, "ReceivedTime"));
        Assert.Equal(
            ComDateValue.FromTableValue(unspecified),
            ReadRowDate(row, 1, "urn:schemas:httpmail:datereceived"));
        Assert.Equal(
            ComDateValue.FromItemValue(unspecified),
            ReadRowDate(row, 1, "ReceivedTime"));
    }

    // ================================================================== harness

    private static DateTime? ReadRowDate(object[] values, int dateIndex, string? dateProperty = null)
    {
        MethodInfo method =
            typeof(OutlookComSession).GetMethod("ReadRowDate", BindingFlags.NonPublic | BindingFlags.Static)
            ?? throw new InvalidOperationException(
                "OutlookComSession.ReadRowDate is gone or renamed. It turns a swept or scanned row's date column "
                + "into the UTC instant a resumed scan bounds itself by; if it moved, move this test with it.");

        return (DateTime?)method.Invoke(null, new object?[] { values, dateIndex, dateProperty });
    }

    private static ComSweepResult SweepResult(int sortRefusedFolders)
    {
        return new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 4,
            foldersSkipped: 0,
            sweptFolders: new[] { "alice@example.com/Inbox" },
            sortRefusedFolders: sortRefusedFolders);
    }

    /// <summary>
    /// Runs the product's own <c>TryOrderSweptTable</c>, which is private. A new name there fails with a message that
    /// says so.
    /// </summary>
    private static (bool ColumnAdded, bool SortApplied) Order(StandInTable table, params string[] ladder)
    {
        return Order(table, (IReadOnlyList<string>)ladder);
    }

    private static (bool ColumnAdded, bool SortApplied) Order(StandInTable table, IReadOnlyList<string> ladder)
    {
        MethodInfo method =
            typeof(OutlookComSession).GetMethod("TryOrderSweptTable", BindingFlags.NonPublic | BindingFlags.Static)
            ?? throw new InvalidOperationException(
                "OutlookComSession.TryOrderSweptTable is gone or renamed. It is the code that walks the sweep's "
                + "sort ladder; if it moved, move these tests with it rather than deleting them.");

        object?[] args = { table, ladder, false, false };
        method.Invoke(null, args);
        return ((bool)args[2]!, (bool)args[3]!);
    }

    /// <summary>
    /// Outlook's <c>Table</c>, as far as the sorting needs it. It has to be public: OutlookAI.Core binds to its members
    /// at run time and sees only public ones. A member it cannot bind to gives a <c>RuntimeBinderException</c>, which
    /// the product takes for a refusal by Outlook, so the tests would prove nothing.
    /// </summary>
    public sealed class StandInTable
    {
        private readonly HashSet<string> _refuseColumn;

        private readonly HashSet<string> _refuseSort;

        /// <summary>Creates a table that accepts, or refuses, the named spellings.</summary>
        public StandInTable(
            IReadOnlyCollection<string>? refuseColumn = null,
            IReadOnlyCollection<string>? refuseSort = null)
        {
            _refuseColumn = new HashSet<string>(refuseColumn ?? Array.Empty<string>(), StringComparer.Ordinal);
            _refuseSort = new HashSet<string>(refuseSort ?? Array.Empty<string>(), StringComparer.Ordinal);
        }

        /// <summary>Every spelling <c>Columns.Add</c> was called with, in order.</summary>
        public List<string> ColumnsAdded { get; } = new List<string>();

        /// <summary>Every spelling <c>Table.Sort</c> was called with, in order.</summary>
        public List<string> Sorted { get; } = new List<string>();

        /// <summary>The columns, made anew for each call, as Outlook does.</summary>
        public object Columns => new StandInColumns(this);

        /// <summary>Orders the table, or refuses the way Outlook refuses.</summary>
        public void Sort(string property, bool descending)
        {
            Assert.True(descending, "the sweep must always ask for NEWEST first");
            Sorted.Add(property);
            if (_refuseSort.Contains(property))
            {
                throw new ArgumentException("Table.Sort refused '" + property + "'.", nameof(property));
            }
        }

        internal void Add(string property)
        {
            ColumnsAdded.Add(property);
            if (_refuseColumn.Contains(property))
            {
                throw new ArgumentException("Columns.Add refused '" + property + "'.", nameof(property));
            }
        }
    }

    /// <summary>The columns of the stand-in. Public for the reason given at <see cref="StandInTable"/>.</summary>
    public sealed class StandInColumns
    {
        private readonly StandInTable _table;

        /// <summary>Binds this collection to the table recording the calls.</summary>
        public StandInColumns(StandInTable table) => _table = table;

        /// <summary>
        /// Puts a property on the table, or refuses it, and gives back the column, as Outlook's <c>Columns.Add</c>
        /// does. It must return something: a void result gives a <c>RuntimeBinderException</c>, which the product takes
        /// for a refusal.
        /// </summary>
        public object Add(string property)
        {
            _table.Add(property);
            return new StandInColumn(property);
        }
    }

    /// <summary>
    /// The column that <see cref="StandInColumns.Add"/> gives back. Public for the reason given at
    /// <see cref="StandInTable"/>.
    /// </summary>
    public sealed class StandInColumn
    {
        /// <summary>Names the column.</summary>
        public StandInColumn(string name) => Name = name;

        /// <summary>The property it was added for.</summary>
        public string Name { get; }
    }
}
