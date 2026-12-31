// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// By which of its two ways the server asks the index. The choice was made once, by a question of its own, and a failure of
/// that question was kept: a chat whose first search came while Windows Search was stopped had no search until it was closed.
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
        // outlook_health allows 4 s a question, and the question that chose had 60 s for the one way and 30 for the other.
        Way usual = new(IndexProviderKind.OleDb, fails: int.MaxValue, takesMs: 1_100), spare = new(IndexProviderKind.AdodbCom);
        WorkingIndexClient client = new(usual, spare);

        _ = Assert.Throws<InvalidOperationException>(() => client.ExecuteRows(Sql, 1, 1));
        Assert.Empty(spare.Limits);

        Assert.Single(client.ExecuteRows(Sql, 1, 4));
        Assert.InRange(Assert.Single(spare.Limits)!.Value, 1, 3);
    }

    /// <summary>A way that fails its first questions, after a while.</summary>
    private sealed class Way(IndexProviderKind provider, int fails = 0, int takesMs = 0) : IIndexClient
    {
        internal List<int?> Limits { get; } = new();

        public IndexProviderKind Provider => provider;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Limits.Add(commandTimeoutSeconds);
            Thread.Sleep(takesMs);
            return Limits.Count <= fails ? throw new InvalidOperationException(provider.ToString()) : IndexRows.One("System.ItemUrl", "mapi16:");
        }
    }
}
