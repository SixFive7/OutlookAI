// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which of its two ways the server asks the index by. A question that fails decides nothing: Windows Search may be
/// stopped at that moment, and if that decided, a chat would have no search until it is closed.
/// </summary>
public sealed class WorkingIndexClientTests
{
    private const string Sql = "SELECT TOP 1 System.ItemUrl FROM SystemIndex";

    [Fact]
    public void AFailedQuestion_DecidesNothing_SoTheNextOneIsAnswered()
    {
        Way usual = new(IndexProviderKind.OleDb, fails: 1), spare = new(IndexProviderKind.AdodbCom, fails: 1);
        WorkingIndexClient client = new(usual, spare);

        // The usual way's own failure is told.
        Assert.Equal("OleDb", Assert.Throws<InvalidOperationException>(() => client.ExecuteRows(Sql, 1, 60)).Message);
        Assert.Single(client.ExecuteRows(Sql, 1, 60));
        Assert.Single(client.ExecuteRows(Sql, 1, 60));

        Assert.Equal(IndexProviderKind.OleDb, client.Provider);
        Assert.Equal((3, 1), (usual.Limits.Count, spare.Limits.Count));
    }

    [Fact]
    public void WhereTheUsualWayDoesNotWork_TheSpareOneIsKept()
    {
        Way usual = new(IndexProviderKind.OleDb, fails: int.MaxValue), spare = new(IndexProviderKind.AdodbCom);
        WorkingIndexClient client = new(usual, spare);

        Assert.Single(client.ExecuteRows(Sql, 1, 60));
        Assert.Single(client.ExecuteRows(Sql, 1, 60));

        Assert.Equal(IndexProviderKind.AdodbCom, client.Provider);
        Assert.Equal((1, 2), (usual.Limits.Count, spare.Limits.Count));
    }

    [Fact]
    public void BothWaysShareTheLimitOfTheQuestion()
    {
        // outlook_health allows 4 s for a question, so the second way gets only what the first one left, in whole seconds.
        ManualTime time = new();
        Way usual = new(IndexProviderKind.OleDb, fails: int.MaxValue, whenAsked: () => time.Advance(TimeSpan.FromMilliseconds(1_100)));
        Way spare = new(IndexProviderKind.AdodbCom);
        WorkingIndexClient client = new(usual, spare, time);

        _ = Assert.Throws<InvalidOperationException>(() => client.ExecuteRows(Sql, 1, 1));
        Assert.Empty(spare.Limits);

        Assert.Single(client.ExecuteRows(Sql, 1, 4));
        Assert.Equal(3, Assert.Single(spare.Limits));
    }

    /// <summary>A way that fails its first questions.</summary>
    private sealed class Way(IndexProviderKind provider, int fails = 0, Action? whenAsked = null) : IIndexClient
    {
        internal List<int?> Limits { get; } = new();

        public IndexProviderKind Provider => provider;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Limits.Add(commandTimeoutSeconds);
            whenAsked?.Invoke();
            return Limits.Count <= fails ? throw new InvalidOperationException(provider.ToString()) : IndexRows.One("System.ItemUrl", "mapi16:");
        }
    }
}
