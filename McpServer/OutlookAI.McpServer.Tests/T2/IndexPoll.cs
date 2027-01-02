// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How a live test waits until Windows Search has taken in what it just made: it asks the index again and again, and counts how
/// many questions were answered.
/// <para>
/// A question that runs out of its limit is one lost poll, like an answer without the item. Any other error fails the test: only
/// an <see cref="ExternalException"/> counts, and only when the question ran for its whole limit first, because a fault that is
/// swallowed would be reported as a slow indexer. That type is the nearest one that the two index clients share:
/// <see cref="OleDbIndexClient"/> throws <c>OleDbException</c> and <see cref="AdodbIndexClient"/> <c>COMException</c>.
/// </para>
/// </summary>
public sealed class IndexPoll
{
    /// <summary>
    /// The limit for one question, far below <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/>: a search of the product
    /// has one question and must wait for its answer, and here a lost one is followed by the next a few seconds later.
    /// </summary>
    public const int StatementTimeoutSeconds = 15;

    /// <summary>
    /// How much earlier than its limit a question may stop and still count as having run out of it. The clock here starts before
    /// the client opens its connection, so it normally shows more than the limit; this is room for two clocks that differ.
    /// </summary>
    public const int BoundToleranceMs = 1000;

    private readonly IIndexClient _client;

    public IndexPoll(IIndexClient client)
    {
        _client = client ?? throw new ArgumentNullException(nameof(client));
    }

    /// <summary>How many questions were answered, also those without a row.</summary>
    public int Answered { get; private set; }

    /// <summary>How many questions ran out of their limit.</summary>
    public int Lost { get; private set; }

    /// <summary>
    /// True when a question that failed had run out of its limit, which makes it a lost poll and no fault. The time decides,
    /// not the provider's error code: a list of codes with one too many would hide real faults.
    /// </summary>
    /// <param name="ran">How long it ran before it failed.</param>
    /// <param name="limitSeconds">The limit it was given. Zero is how OLE DB says that there is none, and then nothing runs out.</param>
    public static bool IsExpired(TimeSpan ran, int limitSeconds = StatementTimeoutSeconds)
    {
        return limitSeconds > 0 && ran.TotalMilliseconds >= ((long)limitSeconds * 1000) - BoundToleranceMs;
    }

    /// <summary>One question and its answer, or null when it ran out of its limit.</summary>
    /// <param name="question">Asks the index with the limit, in seconds, that it is given.</param>
    /// <param name="limitSeconds">The limit.</param>
    public T? Ask<T>(Func<int, T> question, int limitSeconds = StatementTimeoutSeconds)
        where T : class
    {
        ArgumentNullException.ThrowIfNull(question);
        Stopwatch ran = Stopwatch.StartNew();
        try
        {
            T answer = question(limitSeconds);
            Answered++;
            return answer;
        }
        catch (ExternalException) when (IsExpired(ran.Elapsed, limitSeconds))
        {
            Lost++;
            return null;
        }
    }

    /// <summary>The rows of one statement, or null when it ran out of its limit.</summary>
    public IReadOnlyList<IReadOnlyDictionary<string, object?>>? Rows(string sql, int top)
    {
        return Ask(limit => _client.ExecuteRows(sql, top, limit));
    }

    /// <summary>
    /// Calls <paramref name="look"/> until it says that the index has what the test waits for, or the time is up. Once at the
    /// least. True when it has it.
    /// </summary>
    /// <param name="look">Asks the index through this object.</param>
    /// <param name="seconds">How long to wait at most.</param>
    /// <param name="pauseSeconds">The pause between two looks.</param>
    public bool Until(Func<bool> look, int seconds, int pauseSeconds)
    {
        ArgumentNullException.ThrowIfNull(look);
        Stopwatch waited = Stopwatch.StartNew();
        while (!look())
        {
            if (waited.Elapsed.TotalSeconds >= seconds)
            {
                return false;
            }

            Thread.Sleep(TimeSpan.FromSeconds(pauseSeconds));
        }

        return true;
    }

    /// <summary>
    /// The counts, for the run's output and for the failure of a test that waited in vain: with lost questions the indexer had
    /// less time than the wait lasted, and with no answer at all the index was never asked.
    /// </summary>
    public string Describe()
    {
        string counts = Answered.ToString(CultureInfo.InvariantCulture) + " question(s) to the index answered, "
            + Lost.ToString(CultureInfo.InvariantCulture) + " ran out of their " + StatementTimeoutSeconds + " s (provider "
            + _client.Provider + ")";
        return Answered == 0 && Lost > 0
            ? counts + ": the index was never asked, which says nothing about the indexer. Look whether Windows Search runs and answers"
            : counts;
    }
}
