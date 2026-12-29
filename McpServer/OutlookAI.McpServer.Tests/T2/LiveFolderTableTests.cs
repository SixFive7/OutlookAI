using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A mailbox's folders from its own table against the same folders asked of Outlook one by one (question 260): the same folders, with the
/// same numbers, in a fraction of the time. In the helper, as the server asks. Read-only. On the Exchange machine one of the mailboxes
/// is real, so the output calls them by number and names no folder of theirs.
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveFolderTableTests
{
    private const int Times = 3;

    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveFolderTableTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void TheTableOfAMailboxKeptHere_SaysWhatOutlookSays_FolderByFolder()
        => Compare(s => s.ExchangeStoreType != SpecialFolders.OlNotExchange && s.IsCachedExchange == true);

    [Fact]
    [Trait("Requires", "PstStore")]
    [Trait("Writes", "Nothing")]
    public void TheTableOfADataFile_SaysWhatOutlookSays_FolderByFolder()
        => Compare(s => s.ExchangeStoreType == SpecialFolders.OlNotExchange);

    private void Compare(Func<ComStoreDetail, bool> which) => LiveHelperProcess.Run(_output, outlook =>
    {
        ComStoreDetail[] stores = outlook.Run(s => s.GetStoreDetails()).Where(s => s.OpenFailure == null && which(s)).ToArray();
        Assert.NotEmpty(stores);
        List<string> differences = new();
        Measure(outlook, stores, "the PC quiet", differences);
        using (new AtWorkOnEveryProcessor())
        {
            Measure(outlook, stores, "every processor at work", differences);
        }

        Assert.True(differences.Count == 0, string.Join(Environment.NewLine, differences));
    });

    private void Measure(RemoteComGateway outlook, ComStoreDetail[] stores, string while_, List<string> differences)
    {
        double[] asked = new double[stores.Length];
        double[] table = new double[stores.Length];
        for (int time = 1; time <= Times; time++)
        {
            for (int i = 0; i < stores.Length; i++)
            {
                ComStoreDetail store = stores[i];
                ComFolderCounts Ask() => outlook.Run(s => s.CountFolders(
                    store.StoreId, store.ProfilePosition, null, true, MailService.FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0));
                Stopwatch clock = Stopwatch.StartNew();
                ComFolderCounts before = Ask();
                double ms = clock.Elapsed.TotalMilliseconds;
                clock.Restart();
                ComFolderCounts? one = Tables(outlook, store)[0];
                double tableMs = clock.Elapsed.TotalMilliseconds;
                ComFolderCounts after = Ask();
                Assert.True(one != null, $"mailbox {i + 1} gave no table");
                asked[i] += ms;
                table[i] += tableMs;
                bool isHub = string.Equals(store.DisplayName, _fixture.Settings.TestHubStoreDisplayName, StringComparison.OrdinalIgnoreCase);
                differences.AddRange(FolderTableComparison.Differences(before, one!, after, isHub).Select(d => $"mailbox {i + 1}, time {time}, {while_}: {d}"));
                _output.WriteLine(
                    $"{while_}, mailbox {i + 1}{(isHub ? " (the hub)" : string.Empty)}, time {time}: {before.Folders.Count} folders with {before.Folders.Sum(f => f.Items ?? 0)} items, "
                    + $"{one!.Folders.Count} in the table with {one.Folders.Sum(f => f.Items ?? 0)}; one by one {ms:F0} ms, the table {tableMs:F0} ms");
            }

            Stopwatch all = Stopwatch.StartNew();
            Assert.All(Tables(outlook, stores), Assert.NotNull);
            _output.WriteLine($"{while_}, time {time}: {stores.Length} tables in one question {all.Elapsed.TotalMilliseconds:F0} ms");
        }

        _output.WriteLine($"{while_}, on average: one by one {asked.Sum() / Times:F0} ms for all, a table each {table.Sum() / Times:F0} ms");
    }

    private static IReadOnlyList<ComFolderCounts?> Tables(RemoteComGateway outlook, params ComStoreDetail[] stores)
    {
        ComMailboxToCount[] mailboxes = stores.Select(s => new ComMailboxToCount(s.StoreId, s.RootFolderEntryId)).ToArray();
        return outlook.Run(s => s.CountMailboxes(mailboxes, MailService.FolderWalkAbsoluteCap, ServerCounts.TimeLimitMs));
    }

    /// <summary>A thread at work at normal priority for every processor, as on a PC whose owner is busy.</summary>
    private sealed class AtWorkOnEveryProcessor : IDisposable
    {
        private readonly CancellationTokenSource _end = new();
        private readonly Thread[] _threads;

        internal AtWorkOnEveryProcessor()
        {
            _threads = Enumerable.Range(0, Environment.ProcessorCount).Select(_ => new Thread(() =>
            {
                while (!_end.IsCancellationRequested)
                {
                    Thread.SpinWait(1000);
                }
            }) { IsBackground = true }).ToArray();
            Array.ForEach(_threads, t => t.Start());
        }

        public void Dispose()
        {
            _end.Cancel();
            Array.ForEach(_threads, t => t.Join());
            _end.Dispose();
        }
    }
}

/// <summary>Holds a mailbox's table against what Outlook said of the same folders right before it and right after it.</summary>
internal static class FolderTableComparison
{
    /// <summary>
    /// Each folder of which Outlook said the same before and after, and the table something else, or that is on one side alone. The folder's
    /// path stands in it only with <paramref name="mayBeNamed"/>.
    /// </summary>
    internal static IReadOnlyList<string> Differences(ComFolderCounts before, ComFolderCounts table, ComFolderCounts after, bool mayBeNamed)
    {
        Assert.True(before.AllRead && after.AllRead && table.AllRead);
        Dictionary<string, ComFolderCount> first = ById(before);
        Dictionary<string, ComFolderCount> last = ById(after);
        Dictionary<string, ComFolderCount> listed = ById(table);
        List<string> found = new();
        foreach (string id in first.Keys.Intersect(last.Keys).Where(id => Of(first[id]) == Of(last[id])))
        {
            ComFolderCount folder = first[id];
            string name = mayBeNamed ? "'" + folder.Path + "'" : "a folder";
            if (!listed.TryGetValue(id, out ComFolderCount? row))
            {
                found.Add($"{name} with {folder.Items} items is not in the table (for mail: {folder.IsMailFolder})");
            }
            else if (Of(row) != Of(folder))
            {
                found.Add(
                    $"{name}: {folder.Items} items in Outlook and {row.Items} in the table; the same path: {row.Path == folder.Path}, name: {row.Name == folder.Name}; "
                    + $"for mail {folder.IsMailFolder}/{row.IsMailFolder}, \"Sync Issues\" {folder.IsSyncIssues}/{row.IsSyncIssues}, Outbox {folder.IsOutbox}/{row.IsOutbox}");
            }
        }

        found.AddRange(listed.Where(f => !first.ContainsKey(f.Key) && !last.ContainsKey(f.Key))
            .Select(f => $"{(mayBeNamed ? "'" + f.Value.Path + "'" : "a folder")} with {f.Value.Items} items is in the table alone (for mail: {f.Value.IsMailFolder})"));
        return found;
    }

    private static Dictionary<string, ComFolderCount> ById(ComFolderCounts counts)
        => counts.Folders.ToDictionary(f => f.EntryId!, StringComparer.OrdinalIgnoreCase);

    private static (string Path, string Name, long? Items, bool ForMail, bool SyncIssues, bool Outbox) Of(ComFolderCount f)
        => (f.Path, f.Name, f.Items, f.IsMailFolder, f.IsSyncIssues, f.IsOutbox);
}
