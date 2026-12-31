// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What <see cref="TimedIndexClient"/> prints about a question to the index, and what it never prints.</summary>
public sealed class TimedIndexClientTests
{
    [Fact]
    public void ASlowQuestion_IsNamedByItsShape_WithoutTheMailboxOrTheWords()
    {
        TimedIndexClient client = new(() => new SlowIndex(TimedIndexClient.WorthNamingMs + 100));
        string sql = "SELECT TOP 5 System.ItemUrl FROM SystemIndex WHERE SCOPE='mapi16://{S-1}/someone@example.com($1)' "
            + "AND CONTAINS(*, '\"o''clock secret\"')";

        _ = client.ExecuteRows(sql, 5, 4);
        string report = client.TakeReport();

        Assert.Contains("1 question(s) to the index", report, StringComparison.Ordinal);
        Assert.Contains("of at most 4 s, 0 row(s): SELECT TOP 5 System.ItemUrl FROM SystemIndex WHERE SCOPE='*'", report, StringComparison.Ordinal);
        Assert.DoesNotContain("example.com", report, StringComparison.Ordinal);
        Assert.DoesNotContain("clock", report, StringComparison.Ordinal);
        Assert.DoesNotContain("secret", report, StringComparison.Ordinal);
        Assert.StartsWith("0 question(s)", client.TakeReport(), StringComparison.Ordinal);
    }

    [Fact]
    public void AFailedQuestion_IsCountedAndStillFails()
    {
        TimedIndexClient client = new(() => throw new InvalidOperationException("no index"));

        _ = Assert.Throws<InvalidOperationException>(() => client.ExecuteRows("SELECT 1", 1));

        Assert.Contains("1 question(s) to the index", client.TakeReport(), StringComparison.Ordinal);
    }

    private sealed class SlowIndex(int milliseconds) : IIndexClient
    {
        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Thread.Sleep(milliseconds);
            return IndexRows.None;
        }
    }
}
