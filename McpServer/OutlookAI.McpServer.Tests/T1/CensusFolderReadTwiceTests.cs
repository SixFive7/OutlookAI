// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The count guard reads the list of a mail folder a second time when the first read failed. A folder that was listed before
/// a run and only counted after it cannot show that one mail went while another came. The real
/// <see cref="LiveOutlookTestMailer.CaptureFolder"/> runs here on a stand-in for Outlook's folder and its table.
/// </summary>
public sealed class CensusFolderReadTwiceTests
{
    private static readonly string[] Ids = { "A1", "A2", "A3" };

    [Fact]
    public void AFolderWhoseListFailsOnce_IsListedAtTheSecondRead()
    {
        StandInFolder folder = new(Ids, failures: 1);
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.Zero);

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(folder, "Inbox", isVolatile: false, plan);

        Assert.True(census.HasIdentities, "the folder was only counted: " + census.CountReason);
        Assert.Equal(Ids, census.Items!.Select(i => i.Id));
        Assert.Equal(2, folder.TablesAsked);
        Assert.Equal(0, plan.FoldersDegradedToCount);
        Assert.Equal(1, plan.MeasuredFolders);
        Assert.Equal(1, plan.IdentifiedFolders);
    }

    [Fact]
    public void AMailThatArrivesDuringTheFirstRead_IsInTheSecond()
    {
        StandInFolder folder = new(Ids, failures: 0) { ArrivesDuringTheFirstRead = "A4" };

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(
            folder, "Inbox", isVolatile: false, CensusIdentityPlan.WithClock(() => TimeSpan.Zero));

        Assert.Equal(new[] { "A1", "A2", "A3", "A4" }, census.Items?.Select(i => i.Id));
    }

    [Fact]
    public void AFolderWhoseListFailsTwice_IsCounted_AndSaysWhy()
    {
        StandInFolder folder = new(Ids, failures: 2);
        CensusIdentityPlan plan = CensusIdentityPlan.WithClock(() => TimeSpan.Zero);

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(folder, "Inbox", isVolatile: false, plan);

        Assert.False(census.HasIdentities);
        Assert.Equal(3, census.Count);
        Assert.Equal(CensusCountReason.TableUnusable, census.CountReason);
        Assert.Equal(2, folder.TablesAsked);
        Assert.Equal(1, plan.FoldersDegradedToCount);
    }

    [Fact]
    public void AFolderWhoseListReads_IsReadOnce()
    {
        StandInFolder folder = new(Ids, failures: 0);

        FolderCensus census = LiveOutlookTestMailer.CaptureFolder(
            folder, "Inbox", isVolatile: false, CensusIdentityPlan.WithClock(() => TimeSpan.Zero));

        Assert.True(census.HasIdentities);
        Assert.Equal(1, folder.TablesAsked);
    }

    /// <summary>
    /// A mail folder as the count guard asks it: how many items, and a table of them that fails the first times.
    /// </summary>
    internal sealed class StandInFolder
    {
        private readonly List<string> _ids;
        private int _failures;

        public StandInFolder(IEnumerable<string> ids, int failures)
        {
            _ids = ids.ToList();
            _failures = failures;
        }

        public string? ArrivesDuringTheFirstRead { get; init; }

        public int TablesAsked { get; private set; }

        public StandInItems Items => new(_ids);

        public StandInTable GetTable()
        {
            TablesAsked++;
            if (_failures > 0)
            {
                _failures--;
                throw new COMException("The operation failed.", unchecked((int)0x80004005));
            }

            StandInTable table = new(_ids.ToList());
            if (TablesAsked == 1 && ArrivesDuringTheFirstRead != null)
            {
                _ids.Add(ArrivesDuringTheFirstRead);
            }

            return table;
        }
    }

    internal sealed class StandInItems
    {
        private readonly List<string> _ids;

        public StandInItems(List<string> ids) => _ids = ids;

        public int Count => _ids.Count;
    }

    internal sealed class StandInTable
    {
        private readonly List<string> _ids;
        private int _next;

        public StandInTable(List<string> ids) => _ids = ids;

        public StandInColumns Columns { get; } = new();

        public bool EndOfTable => _next >= _ids.Count;

        public object?[,] GetArray(int rows)
        {
            int count = Math.Min(rows, _ids.Count - _next);
            object?[,] block = new object?[count, Columns.Count];
            for (int r = 0; r < count; r++)
            {
                for (int c = 0; c < Columns.Count; c++)
                {
                    block[r, c] = Columns[c + 1].Name switch
                    {
                        "EntryID" => _ids[_next + r],
                        "Size" => 100,
                        _ => null,
                    };
                }
            }

            _next += count;
            return block;
        }
    }

    internal sealed class StandInColumns
    {
        private readonly List<string> _names = new() { "EntryID", "Subject", "CreationTime", "LastModificationTime", "MessageClass" };

        public int Count => _names.Count;

        public StandInColumn this[int index] => new(_names[index - 1]);

        public StandInColumn Add(string name)
        {
            _names.Add(name);
            return new StandInColumn(name);
        }
    }

    internal sealed record StandInColumn(string Name);
}
