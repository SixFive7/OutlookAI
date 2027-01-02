// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A mailbox's folders from its own table against the same folders asked of Outlook one by one: the same folders, with
/// the same numbers, in a fraction of the time. Asked through the helper, as the server asks, and read-only. On the
/// Exchange machine one of the mailboxes is real, so the output calls them by number and names no folder of theirs.
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveFolderTableTests
{
    private const int Times = 3;

    private readonly LiveSearchAndReadFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveFolderTableTests(LiveSearchAndReadFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void TheTableOfAMailboxKeptHere_SaysWhatOutlookSays_FolderByFolder()
        => Compare(s => s.ExchangeStoreType != StoreTypes.NotExchange && s.IsCachedExchange == true);

    [Fact]
    [Trait("Requires", "PstStore")]
    [Trait("Writes", "Nothing")]
    public void TheTableOfADataFile_SaysWhatOutlookSays_FolderByFolder()
        => Compare(s => s.ExchangeStoreType == StoreTypes.NotExchange);

    /// <summary>A mailbox that is not one of the user's own accounts opens only with all the access the account has in it.</summary>
    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void TheTableOfASharedMailbox_SaysWhatOutlookSays_FolderByFolder()
        => Compare(s => s.ExchangeStoreType == StoreTypes.DelegateMailbox);

    /// <summary>
    /// A mailbox the profile lists twice opens by one id for both of its entries. What was opened says whether it is the copy on this PC, so that a
    /// table counts only then: as the profile has it, it is, and on its server it is not.
    /// </summary>
    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void WhatWasOpened_SaysWhetherItIsTheCopyOnThisPc() => LiveHelperProcess.Run(_output, outlook =>
    {
        ComStoreDetail[] all = outlook.Run(s => s.GetStoreDetails()).ToArray();
        int[] keptEntryOf = StoreTwins.KeptEntryOf(all);
        ComStoreDetail[] kept = all.Where((s, i) => s.IsCachedExchange == true && keptEntryOf[i] < 0).ToArray();
        Assert.NotEmpty(kept);
        string profile = outlook.Run(s => s.GetProfileName());
        foreach (ComStoreDetail store in kept)
        {
            string Opened(bool onTheServer) => MapiQuestions.Ask(
                profile, new[] { new ComMailboxToCount(store.StoreId, store.RootFolderEntryId, onlyTheCopyHere: true) }, onTheServer, MapiQuestions.TimeLimitMs,
                (_, _, _, _) => "read", because => because)[0];
            _output.WriteLine($"one with {all.Count(s => string.Equals(s.StoreId, store.StoreId, StringComparison.OrdinalIgnoreCase))} entries in the profile");
            Assert.Equal(("read", "its id opened no copy on this PC"), (Opened(onTheServer: false), Opened(onTheServer: true)));
        }
    });

    private void Compare(Func<ComStoreDetail, bool> which) => LiveHelperProcess.Run(_output, outlook =>
    {
        ComStoreDetail[] stores = outlook.Run(s => s.GetStoreDetails()).Where(s => s.OpenFailure == null && which(s)).ToArray();
        Assert.NotEmpty(stores);
        string profile = outlook.Run(s => s.GetProfileName());
        for (int i = 0; i < stores.Length; i++)
        {
            _output.WriteLine($"mailbox {i + 1}: {Ids(profile, stores[i])}");
        }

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
                Assert.True(
                    one != null,
                    $"mailbox {i + 1} gave no table in {tableMs:F0} ms, {while_}; asked from the test itself: {MailboxTables.Read(outlook.Run(s => s.GetProfileName()), new[] { ToCount(store) }, false, MapiQuestions.TimeLimitMs)[0].NotReadBecause ?? "one"}");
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

    /// <summary>In how many bytes each kind of id of its folders comes: the count goes by those that are as long as Outlook's.</summary>
    private static string Ids(string profile, ComStoreDetail store) => MapiQuestions.Ask(
        profile, new[] { ToCount(store) }, onTheServer: false, MapiQuestions.TimeLimitMs,
        (mapi, mailbox, top, _) =>
        {
            MapiSpecialFolderStore folders = new(mapi, mailbox, top);
            OutlookAI.Core.Mapi.IMapiFolder folder = MapiRows.OpenToRead(mailbox, top)!;
            MapiRows.Check("GetHierarchyTable", folder.GetHierarchyTable(0x1 | MapiQuestions.Unicode, out var table));
            List<object?[]> rows = MapiRows.Read(table!, mapi, 0x0FFF0102, 0x66700102, 0x65E00102);
            Stopwatch clock = Stopwatch.StartNew();
            string opened = Lengths(rows.Select(r => folders.LastingIdOf((byte[])r[0]!)));
            string ids = $"Outlook's {top.Length} bytes; of {rows.Count} folders in the table {Lengths(rows.Select(r => r[0]))}, that lasts {Lengths(rows.Select(r => r[1]))}, "
                + $"the folder's key {Lengths(rows.Select(r => r[2]))}; by the opened folder {opened}, in {clock.ElapsedMilliseconds} ms";
            ComObjects.Release(table);
            ComObjects.Release(folder);
            return ids;
        },
        because => "not read: " + because)[0];

    private static string Lengths(IEnumerable<object?> ids) =>
        string.Join(" and ", ids.GroupBy(id => (id as byte[])?.Length).Select(g => $"{g.Count()}x {(g.Key == null ? "none" : g.Key.ToString())}"));

    private static IReadOnlyList<ComFolderCounts?> Tables(RemoteComGateway outlook, params ComStoreDetail[] stores)
    {
        ComMailboxToCount[] mailboxes = stores.Select(ToCount).ToArray();
        return outlook.Run(s => s.CountMailboxes(mailboxes, MailService.FolderWalkAbsoluteCap, MapiQuestions.TimeLimitMs));
    }

    private static ComMailboxToCount ToCount(ComStoreDetail store) =>
        new(store.StoreId, store.RootFolderEntryId, isShared: store.ExchangeStoreType == StoreTypes.DelegateMailbox);

    /// <summary>A thread at work for every processor, at the priority of the helper that is asked.</summary>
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
    /// path stands in it only with <paramref name="mayBeNamed"/>. While <paramref name="mailIsSent"/> the Outbox can hold more
    /// (<see cref="MailWentThrough"/>).
    /// </summary>
    internal static IReadOnlyList<string> Differences(
        ComFolderCounts before, ComFolderCounts table, ComFolderCounts after, bool mayBeNamed, bool mailIsSent = false)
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
            else if (Of(row) != Of(folder)
                && !(mailIsSent && MailWentThrough(folder.IsOutbox, row.Items, folder.Items) && Of(row) == Of(folder) with { Items = row.Items }))
            {
                found.Add(
                    $"{name}: {folder.Items} items in Outlook and {row.Items} in the table; the same path: {row.Path == folder.Path}, name: {row.Name == folder.Name}; "
                    + $"for mail {folder.IsMailFolder}/{row.IsMailFolder}, \"Sync Issues\" {folder.IsSyncIssues}/{row.IsSyncIssues}, Outbox {folder.IsOutbox}/{row.IsOutbox}");
            }
        }

        // Outlook does not list every folder below "Sync Issues", and a search leaves those out.
        found.AddRange(listed.Where(f => !first.ContainsKey(f.Key) && !last.ContainsKey(f.Key) && !f.Value.IsSyncIssues)
            .Select(f => $"{(mayBeNamed ? "'" + f.Value.Path + "'" : "a folder")} with {f.Value.Items} items is in the table alone (for mail: {f.Value.IsMailFolder})"));
        return found;
    }

    /// <summary>
    /// Whether a number is that of an Outbox that a mail went through between Outlook's two answers: it stays there for a fraction of a second, so
    /// Outlook can say 0 both times and the mailbox, rightly, 1 in between. That is no harm to a search, which never compares the
    /// Outbox and reads it whole when it is not empty. Fewer than Outlook said both times is wrong there too: a search would pass over a mail that waits.
    /// </summary>
    internal static bool MailWentThrough(bool isOutbox, long? items, long? outlook) => isOutbox && items > outlook;

    private static Dictionary<string, ComFolderCount> ById(ComFolderCounts counts)
        => counts.Folders.ToDictionary(f => f.EntryId!, OutlookIds.OneFolder);

    private static (string Path, string Name, long? Items, bool ForMail, bool SyncIssues, bool Outbox) Of(ComFolderCount f)
        => (f.Path, f.Name, f.Items, f.IsMailFolder, f.IsSyncIssues, f.IsOutbox);
}
