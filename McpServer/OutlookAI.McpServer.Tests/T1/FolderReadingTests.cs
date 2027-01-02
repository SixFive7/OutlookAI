// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A folder's table read in steps of about a second: where each step ends, where the next goes on, and what happens when a
/// reading is asked for rows it has passed.
/// </summary>
public sealed class FolderReadingTests
{
    private const long Ample = long.MaxValue;

    /// <summary>A table of so many rows, whose every call takes so many milliseconds of a step.</summary>
    private sealed class Table
    {
        private readonly int _rows;
        private readonly int _millisecondsACall;
        private readonly Func<string, bool> _wanted;

        internal Table(int rows, int millisecondsACall, Func<string, bool>? wanted = null)
        {
            _wanted = wanted ?? (_ => true);
            _rows = rows;
            _millisecondsACall = millisecondsACall;
            Reading = new FolderReading<ComFolderRow>(() => At == _rows, Next, 250);
        }

        internal FolderReading<ComFolderRow> Reading { get; }

        internal int At { get; private set; }

        internal long Clock { get; set; }

        internal ComFolderRows Step(int skip, long mostBytes = Ample)
        {
            Clock = 0;
            (List<ComFolderRow> rows, int? next) = Reading.Step(skip, mostBytes, _ => 1, () => Clock);
            Assert.True(next == null || next == At);
            return new ComFolderRows(rows, next.HasValue);
        }

        private (int Read, List<ComFolderRow> Rows) Next(int most)
        {
            Clock += _millisecondsACall;
            int count = Math.Min(most, _rows - At);
            Assert.NotEqual(0, count);
            At += count;
            return (count, Enumerable.Range(At - count, count).Select(Row).Where(row => _wanted(row.EntryId)).ToList());
        }
    }

    private static ComFolderRow Row(int nth) => new(nth.ToString(CultureInfo.InvariantCulture), "subject", null, 1, null, null);

    private static (string First, string Last, int Rows, bool More) Of(ComFolderRows page) =>
        (page.Rows[0].EntryId, page.Rows[^1].EntryId, page.Rows.Count, page.More);

    [Fact]
    public void AStepEndsAfterItsSecond_AndTheNextGoesOnFromItsLastRow_WithoutReadingAnyTwice()
    {
        Table table = new(rows: 1_100, millisecondsACall: 600);
        Assert.Equal(("0", "499", 500, true), Of(table.Step(0)));

        // The look asks for the last row once more, which shows that nothing shifted.
        Assert.True(table.Reading.GoesOnAt(499));
        Assert.Equal(("499", "999", 501, true), Of(table.Step(499)));
        Assert.Equal(("999", "1099", 101, false), Of(table.Step(999)));
    }

    [Fact]
    public void AStepEndsWhereItsAnswerWouldGrowTooLarge()
    {
        Table table = new(rows: 1_000, millisecondsACall: 1);
        Assert.Equal(("0", "249", 250, true), Of(table.Step(0, mostBytes: 100)));
        Assert.Equal(("250", "999", 750, false), Of(table.Step(250)));
    }

    [Fact]
    public void AStepThatHasRowsToPassOver_GivesNewRowsAllTheSame_HoweverLongThatTakes()
    {
        // The table this reading stood in was closed, so a new one begins at the top again. A step without new rows would leave its
        // place to another reader, and the next one would begin at the top once more, for ever.
        Table table = new(rows: 1_100, millisecondsACall: 600);
        Assert.Equal(("620", "869", 250, true), Of(table.Step(620)));
        Assert.Equal(("870", "1099", 230, false), Of(table.Step(870)));
    }

    [Fact]
    public void AReading_GoesOnOnlyWhereItsLastStepEnded()
    {
        Table table = new(rows: 1_100, millisecondsACall: 600);
        Assert.True(table.Step(0).More);
        Assert.True(table.Reading.GoesOnAt(500));
        Assert.True(table.Reading.GoesOnAt(499));
        Assert.False(table.Reading.GoesOnAt(498));
        Assert.False(table.Reading.GoesOnAt(750));
    }

    [Fact]
    public void AStepGetsOnByOneCall_HoweverLateItIs()
    {
        Table table = new(rows: 600, millisecondsACall: 5_000);
        Assert.Equal(("0", "249", 250, true), Of(table.Step(0)));
        Assert.Equal(("250", "499", 250, true), Of(table.Step(250)));
        Assert.Equal(("500", "599", 100, false), Of(table.Step(500)));
    }

    [Fact]
    public void WhatWasPassed_CannotBeReadAgainHere_AndAFolderThatShrankHasNoMoreRows()
    {
        Table table = new(rows: 300, millisecondsACall: 1);
        Assert.False(table.Step(0).More);
        Assert.False(table.Reading.GoesOnAt(0));
        Assert.False(table.Reading.GoesOnAt(298));
        Assert.True(table.Reading.GoesOnAt(299));

        ComFolderRows beyond = new Table(rows: 300, millisecondsACall: 1).Step(400);
        Assert.Equal((0, false), (beyond.Rows.Count, beyond.More));
    }

    [Fact]
    public void RowsThatAreLeftOut_CountAsPassed_AndALastRowLeftOutIsNotAskedForAgain()
    {
        // A contacts folder can hold other items, which its list leaves out.
        Table table = new(rows: 600, millisecondsACall: 5_000, wanted: id => id != "249" && id != "300");
        Assert.Equal(("0", "248", 249, true), Of(table.Step(0)));
        Assert.Equal(250, table.At);
        Assert.False(table.Reading.GoesOnAt(249));
        Assert.Equal(("250", "499", 249, true), Of(table.Step(250)));
        Assert.Equal(("500", "599", 100, false), Of(table.Step(500)));
    }
}
