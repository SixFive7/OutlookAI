// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The count behind "the run left nothing" never takes a folder of an Exchange mailbox that would not open for an empty one.
/// The real <see cref="LiveOutlookTestMailer.CountMatchingInFolder"/> runs here on a stand-in for Outlook's store.
/// </summary>
public sealed class ExchangeFolderCountTests
{
    private const int Inbox = 6;
    private const int NotFound = unchecked((int)0x8004010F);
    private const int CallFailed = unchecked((int)0x80004005);

    [Fact]
    public void AFolderThatWillNotOpen_IsNotCountedAsEmpty()
    {
        StandInStore store = new(CallFailed, CallFailed);

        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(() => Count(store));

        Assert.Contains("folder 6 ", refused.Message, StringComparison.Ordinal);
        Assert.Contains("not proven", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderThatOpensAtTheSecondRequest_IsCounted()
    {
        Assert.Equal(2, Count(new StandInStore(CallFailed)));
    }

    [Fact]
    public void AFolderTheMailboxDoesNotHave_HoldsNothing()
    {
        Assert.Equal(0, Count(new StandInStore(NotFound, NotFound)));
    }

    [Fact]
    public void AFolderThatOpens_IsCounted()
    {
        Assert.Equal(2, Count(new StandInStore()));
    }

    private static int Count(StandInStore store) =>
        LiveOutlookTestMailer.CountMatchingInFolder(new object(), store, Inbox, LiveOutlookTestMailer.TagText);

    /// <summary>A cached Exchange store whose folder answers with the failures given, then opens. Public, because the product's code asks it too.</summary>
    public sealed class StandInStore
    {
        private readonly Queue<int> _failures;

        public StandInStore(params int[] failures) => _failures = new Queue<int>(failures);

        public string StoreID => "00";

        public int ExchangeStoreType => 0;

        public StandInFolder GetDefaultFolder(int id) => _failures.TryDequeue(out int failure)
            ? throw new COMException("folder " + id, failure)
            : new StandInFolder();
    }

    /// <summary>A folder whose table holds two rows.</summary>
    public sealed class StandInFolder
    {
        public StandInTable GetTable(string filter) => new(filter.Contains(LiveOutlookTestMailer.TagText, StringComparison.Ordinal) ? 2 : 0);
    }

    public sealed class StandInTable
    {
        private int _rows;

        public StandInTable(int rows) => _rows = rows;

        public bool EndOfTable => _rows == 0;

        public object GetNextRow()
        {
            _rows--;
            return new object();
        }
    }
}
