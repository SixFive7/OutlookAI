// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The search check (question 260) against a guest's real Outlook and real index: on a machine whose index is done,
/// every folder holds as many mails in the index as in Outlook. Read-only. On the Exchange machine one of the mailboxes
/// is real, so the output names no mailbox, and a folder only of the test hub.
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveSearchCheckTests
{
    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSearchCheckTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    public void EveryFolder_HoldsAsManyMailsInTheIndexAsInOutlook()
    {
        _ = _fixture.Service.ListAccounts();
        SearchCheckView check = Settled(alsoWindowsSearch: true);

        Assert.NotNull(check.Mailboxes);
        Assert.True(check.Verdict == "complete", check.Verdict + ": " + check.Message);
        Assert.Equal("done", check.WindowsSearch!.Condition);
        foreach (string indexed in _fixture.Settings.RequireIndexedStores())
        {
            MailboxCheckView mailbox = Assert.Single(check.Mailboxes!, m => string.Equals(m.Store, indexed, StringComparison.OrdinalIgnoreCase));
            Assert.True(mailbox.FoldersCompared > 0, "no folder of an indexed store was compared");
            Assert.True(mailbox.InOutlook > 0, "no mail of an indexed store was compared");
            Assert.Equal(mailbox.InOutlook, mailbox.InIndex - (mailbox.Leftover ?? 0));
        }
    }

    /// <summary>
    /// Runs on every guest, the one without an index included: there it says of every mailbox that holds mail why it
    /// cannot be judged, and never that its searches are complete.
    /// </summary>
    [Fact]
    [Trait("Requires", "PstStore")]
    [Trait("Writes", "Nothing")]
    public void AMailboxTheIndexDoesNotHold_IsNotJudged_AndTheReasonIsSaid()
    {
        _ = _fixture.Service.ListAccounts();
        SearchCheckView check = Settled();

        Assert.True(check.Mailboxes is { Count: > 0 }, check.Message);
        Dictionary<string, long> items = _fixture.Service.ListFolders().Stores.ToDictionary(s => s.StoreId!, s => s.Folders.Sum(f => (long)(f.Items ?? 0)));
        foreach (MailboxCheckView mailbox in check.Mailboxes!)
        {
            if (mailbox.InIndex > 0 || _fixture.Settings.IndexedStores.Contains(mailbox.Store, StringComparer.OrdinalIgnoreCase))
            {
                Assert.Equal("complete", mailbox.Verdict);
                Assert.Equal(mailbox.InOutlook, mailbox.InIndex - (mailbox.Leftover ?? 0));
            }
            else if (items[mailbox.StoreId!] > 0)
            {
                Assert.Equal(("cannotJudge", null), (mailbox.Verdict, mailbox.InOutlook));
                Assert.NotEmpty(mailbox.Obstacles!);
            }
            else
            {
                Assert.Equal(("complete", 0L), (mailbox.Verdict, mailbox.InOutlook));
            }
        }
    }

    /// <summary>
    /// The same on Exchange, where a mailbox also has folders nobody made and nothing else tests how the index counts
    /// them. The numbers are compared whatever the verdict is: a mailbox of which Outlook keeps one year here cannot be
    /// judged, and still holds in the index what it holds in Outlook.
    /// </summary>
    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void EveryFolderOfACachedExchangeMailbox_HoldsAsManyMailsInTheIndexAsInOutlook()
    {
        List<string?> cached = _fixture.Service.ListAccounts().Stores.Where(s => s.IsCachedExchange == true).Select(s => s.StoreId).ToList();
        SearchCheckView check = Settled();

        Assert.NotEmpty(cached);
        Assert.NotNull(check.Mailboxes);
        foreach (string? id in cached)
        {
            MailboxCheckView mailbox = Assert.Single(check.Mailboxes!, m => m.StoreId == id);
            Assert.True(mailbox.FoldersCompared > 0, "no folder of a cached mailbox was compared");
            Assert.True(
                mailbox.FoldersDiffering == null && mailbox.InOutlook == mailbox.InIndex - (mailbox.Leftover ?? 0),
                $"{mailbox.FoldersDiffering} of {mailbox.FoldersCompared} folders differ: outlook={mailbox.InOutlook} index={mailbox.InIndex} leftover={mailbox.Leftover}");
            Assert.True(mailbox.Verdict == "complete" || mailbox.Obstacles is { Count: > 0 }, mailbox.Verdict);
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    public void TheLookupPairsEveryMailOfAFullFolder()
    {
        _ = _fixture.Service.ListAccounts();
        _ = Settled();

        // The folder with the most mails of the indexed stores: the most pairs, and the most pages of the table.
        List<string> stores = _fixture.Settings.RequireIndexedStores().ToList();
        FolderView fullest = _fixture.Service.ListFolders().Stores
            .Where(store => stores.Contains(store.Store, StringComparer.OrdinalIgnoreCase))
            .SelectMany(store => store.Folders)
            .OrderByDescending(folder => folder.Items ?? 0)
            .First();

        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        MissingMailsView found = _fixture.Service.FindMissingMails(fullest.FolderId!);
        _output.WriteLine($"inOutlook={found.InOutlook} inIndex={found.InIndex} missing={found.Missing.Count} "
            + $"asTheyWere={found.IndexedAsTheyWere.Count} leftovers={found.Leftovers} ms={clock.ElapsedMilliseconds}");
        Assert.True(found.InOutlook > 0, "the fullest folder holds no mail");
        Assert.Equal(found.InOutlook, found.InIndex);
        Assert.Empty(found.Missing);
        Assert.Empty(found.IndexedAsTheyWere);
        Assert.Equal(0, found.Leftovers);
    }

    [Theory]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    [InlineData(40)]
    [InlineData(400)]
    public void MailTheIndexDoesNotShow_IsMissing_AndIsAskedForAgainByWhenItCameIn(int hidden) => LookFor(_fixture.Settings.RequireIndexedStores(), hidden);

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void MailTheIndexDoesNotShow_IsMissing_InACachedExchangeMailboxToo() => LookFor(new[] { _fixture.Settings.TestHubStoreDisplayName }, 3);

    /// <summary>
    /// Looks at the folder with the most mails while <paramref name="hidden"/> of its entries are kept from the product: those are what is missing. The
    /// index is asked a second time, about their times alone, and gives every one of them again, so none that was taken in meanwhile would be passed over.
    /// </summary>
    private void LookFor(IReadOnlyCollection<string> stores, int hidden)
    {
        HidingIndexClient index = new(hidden);
        using MailService service = LiveMailServices.CreateDefault(index);
        FolderView fullest = service.ListFolders().Stores
            .Where(store => stores.Contains(store.Store, StringComparer.OrdinalIgnoreCase))
            .SelectMany(store => store.Folders)
            .OrderByDescending(folder => folder.Items ?? 0)
            .First();

        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        MissingMailsView found = service.FindMissingMails(fullest.FolderId!);
        _output.WriteLine($"inOutlook={found.InOutlook} inIndex={found.InIndex} hidden={index.Hidden.Count} missing={found.Missing.Count} leftovers={found.Leftovers} "
            + $"ms={clock.ElapsedMilliseconds}, the lists: {string.Join(", ", index.Lists.Select(l => $"{l.Rows.Count} in {l.Ms} ms"))}");
        static string Of(string? subject, DateTime? received) => $"{subject}|{received?.Ticks / TimeSpan.TicksPerSecond}";
        Assert.Equal(
            index.Hidden.Select(e => Of(e["System.Subject"] as string, e["System.Message.DateReceived"] as DateTime?)).Order(),
            found.Missing.Select(m => Of(m.Subject, m.ReceivedUtc)).Order());
        Assert.Equal((0, found.InOutlook - index.Hidden.Count), (found.Leftovers, found.InIndex));
        Assert.Equal(2, index.Lists.Count);
        Assert.Empty(index.Hidden.Select(HidingIndexClient.UrlOf).Except(index.Lists[1].Rows.Select(HidingIndexClient.UrlOf)));
    }

    /// <summary>The product's own client, that gives the entries of a folder without some of them, always the same ones.</summary>
    private sealed class HidingIndexClient(int hidden) : IIndexClient
    {
        private readonly WorkingIndexClient _inner = new();

        internal List<IReadOnlyDictionary<string, object?>> Hidden { get; private set; } = new();

        /// <summary>The answers about a folder's entries as Windows Search gave them, and how long each took.</summary>
        internal List<(IReadOnlyList<IReadOnlyDictionary<string, object?>> Rows, long Ms)> Lists { get; } = new();

        public IndexProviderKind Provider => _inner.Provider;

        internal static string? UrlOf(IReadOnlyDictionary<string, object?> entry) => entry["System.ItemUrl"] as string;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = _inner.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
            if (!sql.Contains("System.DateModified", StringComparison.Ordinal))
            {
                return rows;
            }

            Lists.Add((rows, clock.ElapsedMilliseconds));
            if (Lists.Count == 1)
            {
                // Evenly over the folder.
                int apart = Math.Max(1, rows.Count / hidden);
                Hidden = rows.OrderBy(UrlOf, StringComparer.Ordinal).Where((_, i) => i % apart == 0).Take(hidden).ToList();
            }

            HashSet<string?> urls = Hidden.Select(UrlOf).ToHashSet();
            return rows.Where(row => !urls.Contains(UrlOf(row))).ToList();
        }
    }

    /// <summary>
    /// Every search counts the folders first, and one count that fails refuses the search. This service asks the index
    /// through a client of the test's own, as <see cref="LiveLifecycleFixture"/>'s does, where every count failed.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    public void ManySearchesInARow_AreAllAnswered_ThroughAClientOfTheTestsOwn()
    {
        const int Searches = 30;
        string store = _fixture.Settings.RequireIndexedStores()
            .First(name => !string.Equals(name, _fixture.Settings.TestHubStoreDisplayName, StringComparison.OrdinalIgnoreCase));
        TimedIndexClient index = new();
        using MailService service = LiveMailServices.CreateDefault(index);
        SearchRequest newest = new() { StoreId = LiveIds.StoreId(service, store), Top = 3, SnippetChars = 0 };

        List<string> refusals = new();
        for (int i = 0; i < Searches; i++)
        {
            try
            {
                Assert.NotEmpty(service.Search(newest).Hits);
            }
            catch (SearchRefusedException refused)
            {
                refusals.Add(refused.Refusal.Reason);
            }
        }

        _output.WriteLine($"{Searches} searches, {refusals.Count} refused; {index.TakeReport()}");
        Assert.True(refusals.Count == 0, "refused: " + string.Join(", ", refusals));
    }

    /// <summary>The check once Windows Search has caught up with what earlier tests of the run did, or the last look at it.</summary>
    /// <param name="alsoWindowsSearch">Whether it has to say itself that it is done: after a start of the machine it goes over everything once more.</param>
    private SearchCheckView Settled(bool alsoWindowsSearch = false)
    {
        SearchCheckView check;
        LiveWaitBudget budget = LiveWaitBudget.Of(TimeSpan.FromMinutes(3));
        do
        {
            check = _fixture.Service.CheckSearch();
            Report(check);
            if (check.Mailboxes == null
                || (check.Mailboxes.All(m => m.FoldersDiffering == null) && (!alsoWindowsSearch || check.WindowsSearch?.Condition == "done")))
            {
                return check;
            }

            Thread.Sleep(TimeSpan.FromSeconds(5));
        }
        while (budget.HasTimeLeft);

        return check;
    }

    private void Report(SearchCheckView check)
    {
        WindowsSearchView? windows = check.WindowsSearch;
        _output.WriteLine($"verdict={check.Verdict} ms={check.ElapsedMs} windows={windows?.Condition}/{windows?.Status} waiting={windows?.Waiting} "
            + $"stuckAfter={windows?.StuckAfterSeconds}s error={windows?.Error} message={Nameless(check.Message, check)}");
        if (check.Failure != null)
        {
            _output.WriteLine(check.Failure.ToString());
        }
        foreach (MailboxCheckView mailbox in check.Mailboxes ?? Array.Empty<MailboxCheckView>())
        {
            _output.WriteLine($"  {mailbox.Verdict}: folders={mailbox.FoldersCompared} outlook={mailbox.InOutlook} index={mailbox.InIndex} "
                + $"missing={mailbox.Missing} leftover={mailbox.Leftover} obstacles={Nameless(string.Join(" ", mailbox.Obstacles ?? Array.Empty<string>()), check)}");
            bool isHub = string.Equals(mailbox.Store, _fixture.Settings.TestHubStoreDisplayName, StringComparison.OrdinalIgnoreCase);
            foreach (FolderCheckView folder in mailbox.Folders ?? Array.Empty<FolderCheckView>())
            {
                _output.WriteLine($"    {folder.Verdict}: {(isHub ? folder.Folder : "a folder")} outlook={folder.InOutlook} index={folder.InIndex}");
            }
        }
    }

    /// <summary>The text with every mailbox's name replaced by its place in the list.</summary>
    private static string? Nameless(string? text, SearchCheckView check)
    {
        IReadOnlyList<MailboxCheckView> mailboxes = check.Mailboxes ?? Array.Empty<MailboxCheckView>();
        for (int i = 0; i < mailboxes.Count; i++)
        {
            text = text?.Replace("'" + mailboxes[i].Store + "'", "mailbox " + (i + 1), StringComparison.OrdinalIgnoreCase);
        }

        return text;
    }
}
