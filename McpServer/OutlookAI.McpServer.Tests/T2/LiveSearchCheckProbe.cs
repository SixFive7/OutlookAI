using System.Diagnostics;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>TEMPORARY (stream S2, question 260): whether ADODB keeps a time limit, and what the two folder walks cost.</summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveSearchCheckProbe
{
    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSearchCheckProbe(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    public void Probe()
    {
        string counting = WsSqlBuilder.BuildFolderCounts(IndexSearchService.CurrentUserMapiRoot());
        string slow = "SELECT System.ItemUrl, System.Subject FROM SystemIndex WHERE SCOPE='" + IndexSearchService.CurrentUserMapiRoot() + "' ORDER BY System.Subject, System.ItemUrl";
        foreach ((string what, IIndexClient client, string sql, int rows, int seconds) in new (string, IIndexClient, string, int, int)[]
        {
            ("count", new AdodbIndexClient(), counting, MailService.FolderWalkAbsoluteCap, 4),
            ("count", new AdodbIndexClient(), counting, MailService.FolderWalkAbsoluteCap, 4),
            ("slow, 60 s", new AdodbIndexClient(), slow, 1, 60),
            ("slow, 1 s", new AdodbIndexClient(), slow, 1, 1),
            ("slow, 1 s", new OleDbIndexClient(), slow, 1, 1),
            ("slow, 60 s", new OleDbIndexClient(), slow, 1, 60),
        })
        {
            Stopwatch clock = Stopwatch.StartNew();
            try
            {
                _output.WriteLine($"{client.Provider} {what}: {client.ExecuteRows(sql, rows, seconds).Count} rows, {clock.ElapsedMilliseconds} ms");
            }
            catch (Exception ex)
            {
                _output.WriteLine($"{client.Provider} {what}: {clock.ElapsedMilliseconds} ms {ex.GetType().Name} 0x{ex.HResult:X8} {ex.Message}");
            }
        }

        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);
        foreach (ComStoreDetail store in session.GetStoreDetails())
        {
            for (int i = 0; i < 3; i++)
            {
                Stopwatch clock = Stopwatch.StartNew();
                ComFolderTree tree = session.ListFolders(store.StoreId, MailService.FolderWalkAbsoluteCap);
                double listed = clock.Elapsed.TotalMilliseconds;
                clock.Restart();
                ComFolderCounts counts = session.CountFolders(store.StoreId, null, true, MailService.FolderWalkAbsoluteCap);
                double counted = clock.Elapsed.TotalMilliseconds;
                bool same = tree.Folders.Select(f => (f.Path, f.EntryId, f.ItemCount)).OrderBy(f => f.EntryId, StringComparer.Ordinal)
                    .SequenceEqual(counts.Folders.Select(f => (f.Path, f.EntryId, f.Items)).OrderBy(f => f.EntryId, StringComparer.Ordinal));
                clock.Restart();
                foreach (ComFolderCount folder in counts.Folders)
                {
                    ComFolderCounts one = session.CountFolders(store.StoreId, folder.EntryId, false, 1);
                    Assert.Equal(folder.Items, one.Folders[0].Items);
                }

                _output.WriteLine($"store type {store.ExchangeStoreType}: list {tree.Folders.Count} folders {listed:F0} ms; count {counts.Folders.Count} folders {counted:F0} ms, "
                    + $"all read {counts.AllRead}, same {same}; one by one {clock.Elapsed.TotalMilliseconds:F0} ms");
            }
        }
    }
}
