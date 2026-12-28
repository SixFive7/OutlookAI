using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The search check (question 260) against a guest's real Outlook and real index: on a machine whose index is done,
/// every folder holds as many mails in the index as in Outlook. Read-only. It runs on the PST guests alone, whose
/// folders and mails are generated, so its output may name a folder.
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
        SearchCheckView check = Settled();

        Assert.NotNull(check.Mailboxes);
        Assert.True(check.Verdict == "complete", check.Verdict + ": " + check.Message);
        Assert.Equal("done", check.WindowsSearch!.Condition);
        foreach (string indexed in _fixture.Settings.RequireIndexedStores())
        {
            MailboxCheckView mailbox = Assert.Single(check.Mailboxes!, m => string.Equals(m.Store, indexed, StringComparison.OrdinalIgnoreCase));
            Assert.True(mailbox.FoldersCompared > 0, "no folder of an indexed store was compared");
            Assert.True(mailbox.InOutlook > 0, "no mail of an indexed store was compared");
            Assert.Equal(mailbox.InOutlook, mailbox.InIndex);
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
                Assert.Equal(mailbox.InOutlook, mailbox.InIndex);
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

    /// <summary>The check once Windows Search has caught up with what earlier tests of the run did, or the last look at it.</summary>
    private SearchCheckView Settled()
    {
        SearchCheckView check;
        LiveWaitBudget budget = LiveWaitBudget.Of(TimeSpan.FromMinutes(3));
        do
        {
            check = _fixture.Service.CheckSearch();
            Report(check);
            if (check.Verdict == "complete" || check.Verdict == "cannotJudge")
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
            + $"patience={windows?.PatienceSeconds}s error={windows?.Error} askAgainIn={check.AskAgainInSeconds} message={check.Message}");
        if (check.Failure != null)
        {
            _output.WriteLine(check.Failure.ToString());
        }
        foreach (MailboxCheckView mailbox in check.Mailboxes ?? Array.Empty<MailboxCheckView>())
        {
            _output.WriteLine($"  {mailbox.Verdict}: folders={mailbox.FoldersCompared} outlook={mailbox.InOutlook} index={mailbox.InIndex} "
                + $"missing={mailbox.Missing} leftover={mailbox.Leftover} obstacles={string.Join(" ", mailbox.Obstacles ?? Array.Empty<string>())}");
            foreach (FolderCheckView folder in mailbox.Folders ?? Array.Empty<FolderCheckView>())
            {
                _output.WriteLine($"    {folder.Verdict}: {folder.Folder} outlook={folder.InOutlook} index={folder.InIndex}");
            }
        }
    }
}
