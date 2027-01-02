// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Data.OleDb;
using System.Runtime.InteropServices;
using OutlookAI.Core.IndexSearch;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How a live test waits for the search index (<see cref="IndexPoll"/>): how long one question may take, which failure is
/// one lost question and which is a fault that has to reach the test, and what the run says afterwards.
/// <para>
/// On the client's own limit, <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/>, one slow question would take most
/// of a wait, and the test would say that Windows Search had not taken the mail in when it had hardly been asked.
/// </para>
/// </summary>
public sealed class IndexPollTests
{
    /// <summary>A limit at which every failure counts as having run out of it: one second less the tolerance is none.</summary>
    private const int AtOnce = 1;

    [Fact]
    public void TheLimitIsFarBelowTheClientsOwn()
    {
        Assert.Equal(15, IndexPoll.StatementTimeoutSeconds);
        Assert.True(IndexPoll.StatementTimeoutSeconds * 2 < OleDbIndexClient.DefaultCommandTimeoutSeconds);
    }

    [Fact]
    public void AQuestionThatRanForItsLimit_IsALostPoll_AndAQuickFailureIsNot()
    {
        // Longer than the limit too: the clock starts before the connection opens. One second of room for two clocks.
        TimeSpan justInside = TimeSpan.FromMilliseconds((IndexPoll.StatementTimeoutSeconds * 1000) - 1000);
        Assert.True(IndexPoll.IsExpired(TimeSpan.FromSeconds(IndexPoll.StatementTimeoutSeconds + 4)));
        Assert.True(IndexPoll.IsExpired(justInside));
        Assert.False(IndexPoll.IsExpired(justInside - TimeSpan.FromMilliseconds(1)));
        Assert.False(IndexPoll.IsExpired(TimeSpan.Zero));

        // Zero is how OLE DB says "no limit".
        Assert.False(IndexPoll.IsExpired(TimeSpan.FromHours(1), 0));
        Assert.False(IndexPoll.IsExpired(TimeSpan.FromHours(1), -5));
    }

    [Fact]
    public void AFailureThatComesAtOnce_ReachesTheTest()
    {
        // A broken statement and a stopped search service fail within a second. Swallowed, they would read as a slow
        // indexer after minutes of waiting.
        IndexPoll poll = new(new Client(_ => throw new COMException("the service does not run")));

        Assert.Throws<COMException>(() => poll.Rows("SELECT", 10));
        Assert.Throws<COMException>(() => poll.Until(() => poll.Rows("SELECT", 10) != null, seconds: 60, pauseSeconds: 0));
        Assert.Equal(0, poll.Lost);
    }

    [Fact]
    public void OnlyAnErrorOfTheProvider_CanBeALostPoll()
    {
        // Both clients: OleDbException from the one, COMException from the other.
        Assert.True(typeof(ExternalException).IsAssignableFrom(typeof(OleDbException)));
        IndexPoll poll = new(new Client(_ => IndexRows.None));

        Assert.Null(poll.Ask<string>(_ => throw new COMException("ran out of time"), AtOnce));
        Assert.Equal(1, poll.Lost);
        Assert.Throws<InvalidOperationException>(() => poll.Ask<string>(_ => throw new InvalidOperationException("a fault"), AtOnce));
        Assert.Equal(1, poll.Lost);
    }

    [Fact]
    public void EveryStatementGetsTheLimit_AndAnAnswerWithoutARowIsAnswered()
    {
        Client client = new(_ => IndexRows.None);
        IndexPoll poll = new(client);

        Assert.Empty(poll.Rows("SELECT", 10)!);

        Assert.Equal(IndexPoll.StatementTimeoutSeconds, client.Limit);
        Assert.Equal(1, poll.Answered);
    }

    [Fact]
    public void TheWaitEndsWithTheLookThatFindsIt_AndLooksOnceWhenThereIsNoTime()
    {
        IndexPoll poll = new(new Client(asked => asked == 3 ? IndexRows.Urls("mapi://a") : IndexRows.None));

        Assert.True(poll.Until(() => poll.Rows("SELECT", 10)?.Count > 0, seconds: 60, pauseSeconds: 0));
        Assert.Equal(3, poll.Answered);
        Assert.False(poll.Until(() => poll.Rows("SELECT", 10)?.Count > 0, seconds: 0, pauseSeconds: 0));
        Assert.Equal(4, poll.Answered);
    }

    [Fact]
    public void TheRunSaysHowManyQuestionsWereLost_AndThatAnIndexThatNeverAnsweredWasNotAsked()
    {
        IndexPoll poll = new(new Client(_ => IndexRows.None));
        poll.Ask<string>(_ => throw new COMException("ran out of time"), AtOnce);
        Assert.Contains("0 question(s) to the index answered, 1 ran out of their 15 s", poll.Describe(), StringComparison.Ordinal);
        Assert.Contains("the index was never asked", poll.Describe(), StringComparison.Ordinal);

        poll.Rows("SELECT", 10);
        Assert.Contains("1 question(s) to the index answered, 1 ran out", poll.Describe(), StringComparison.Ordinal);
        Assert.DoesNotContain("never asked", poll.Describe(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(4, 4)]
    [InlineData(null, OleDbIndexClient.DefaultCommandTimeoutSeconds)]
    public void TheFallbackClientAppliesTheCallersBoundToo(int? asked, int applied)
    {
        // Read back from ADO itself, on a connection nobody opened. ADO's own default is 30.
        object connection = AdodbIndexClient.CreateConnection(asked);
        try
        {
            Assert.Equal(applied, (int)((dynamic)connection).CommandTimeout);
        }
        finally
        {
            Marshal.ReleaseComObject(connection);
        }
    }

    /// <summary>An index that answers by how often it was asked, and keeps the limit it was given.</summary>
    private sealed class Client : IIndexClient
    {
        private readonly Func<int, IReadOnlyList<IReadOnlyDictionary<string, object?>>> _answer;
        private int _asked;

        public Client(Func<int, IReadOnlyList<IReadOnlyDictionary<string, object?>>> answer)
        {
            _answer = answer;
        }

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public int? Limit { get; private set; }

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Limit = commandTimeoutSeconds;
            return _answer(++_asked);
        }
    }
}
