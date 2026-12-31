// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The product's own index client with a clock on it: what each question to Windows Search took, so that a
/// step that stood still says which question it was.
/// <para>
/// On 2026-12-26 a search with Outlook closed took 47 and 53 s in two whole runs, and under a second in
/// almost every other. The runs' logs show that Windows Search took the time and not which question waited.
/// </para>
/// <para>
/// A question is printed by its shape: everything between quotes goes, because that is where the mailbox
/// names, the addresses and the words searched for stand (S4).
/// </para>
/// </summary>
internal sealed class TimedIndexClient : IIndexClient
{
    /// <summary>A question at least this long is named; the shorter ones are only counted.</summary>
    internal const int WorthNamingMs = 500;

    private readonly Lazy<IIndexClient> _inner;
    private readonly object _sync = new();
    private readonly List<string> _slow = new();
    private int _asked;
    private long _totalMs;

    internal TimedIndexClient()
        : this(() => new WorkingIndexClient())
    {
    }

    internal TimedIndexClient(Func<IIndexClient> inner)
    {
        _inner = new Lazy<IIndexClient>(inner, LazyThreadSafetyMode.ExecutionAndPublication);
    }

    public IndexProviderKind Provider => _inner.Value.Provider;

    public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
    {
        Stopwatch took = Stopwatch.StartNew();
        string outcome = "failed";
        try
        {
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = _inner.Value.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
            outcome = rows.Count.ToString(CultureInfo.InvariantCulture) + " row(s)";
            return rows;
        }
        catch (Exception ex)
        {
            outcome = ex.GetType().Name + " 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
            throw;
        }
        finally
        {
            lock (_sync)
            {
                _asked++;
                _totalMs += took.ElapsedMilliseconds;
                if (took.ElapsedMilliseconds >= WorthNamingMs)
                {
                    _slow.Add($"{took.ElapsedMilliseconds} ms of at most {commandTimeoutSeconds ?? OleDbIndexClient.DefaultCommandTimeoutSeconds} s, "
                        + $"{outcome}: {ShapeOf(sql)}");
                }
            }
        }
    }

    /// <summary>What was asked since the last time this was read, and starts again.</summary>
    internal string TakeReport()
    {
        lock (_sync)
        {
            string report = $"{_asked} question(s) to the index, {_totalMs} ms in all"
                + (_slow.Count == 0 ? $", none of {WorthNamingMs} ms or more" : "; the slow ones: " + string.Join(" | ", _slow));
            _slow.Clear();
            _asked = 0;
            _totalMs = 0;
            return report;
        }
    }

    /// <summary>The statement without anything that stood between quotes.</summary>
    internal static string ShapeOf(string sql) => Regex.Replace(sql, "'[^']*'", "'*'", RegexOptions.CultureInvariant);
}
