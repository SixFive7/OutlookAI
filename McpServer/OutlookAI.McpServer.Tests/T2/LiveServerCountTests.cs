using System.Diagnostics;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The server's own number of items per folder (question 260), asked by a session of its own while Outlook works with its copy.
/// Read-only. On the Exchange machine one of the mailboxes is real, so the output calls them by number and names no folder of theirs.
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveServerCountTests
{
    private const int TimeLimitMs = 60_000;

    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveServerCountTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// Every folder Outlook has of the test account is found on the server by its key, with a number; and a mailbox no server has
    /// says why in words instead of failing.
    /// </summary>
    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void EveryFolderOfTheMailbox_IsFoundOnItsServer_WithItsNumber()
    {
        ComStoreDetail[] kept = _fixture.VerifySession.GetStoreDetails()
            .Where(s => s.OpenFailure == null && s.ExchangeStoreType != 3 && s.IsCachedExchange == true).ToArray();
        IReadOnlyList<ComServerFolders> answers = Ask(kept);

        for (int i = 0; i < kept.Length; i++)
        {
            bool isHub = string.Equals(kept[i].DisplayName, _fixture.Settings.TestHubStoreDisplayName, StringComparison.OrdinalIgnoreCase);
            Assert.True(answers[i].NotReadBecause == null, $"mailbox {i + 1}: {answers[i].NotReadBecause}");
            Dictionary<string, ComServerFolder> there = answers[i].Folders.Where(f => f.Key != null).ToDictionary(f => f.Key!, StringComparer.OrdinalIgnoreCase);
            ComFolderCount[] here = _fixture.VerifySession.CountFolders(
                kept[i].StoreId, kept[i].ProfilePosition, null, true, MailService.FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0).Folders.ToArray();
            ComFolderCount[] unknown = here.Where(f => f.EntryId is not { Length: 92 } id || !there.ContainsKey(id.Substring(44, 44))).ToArray();
            ComFolderCount[] differ = here.Except(unknown).Where(f => there[f.EntryId!.Substring(44, 44)].Items != f.Items).ToArray();
            _output.WriteLine(
                $"mailbox {i + 1}{(isHub ? " (the test account)" : string.Empty)}: {here.Length} folders in Outlook with {here.Sum(f => f.Items ?? 0)} items, "
                + $"{answers[i].Folders.Count} on the server with {answers[i].Folders.Sum(f => f.Items ?? 0)}; not found by key {unknown.Length}, another number {differ.Length}");
            if (isHub)
            {
                _output.WriteLine("  not found: " + string.Join(", ", unknown.Select(f => f.Path)) + "; another number: "
                    + string.Join(", ", differ.Select(f => $"{f.Path} {f.Items}/{there[f.EntryId!.Substring(44, 44)].Items}")));
                Assert.NotEmpty(here);
                Assert.All(unknown, f => Assert.True(f.IsSyncIssues, f.Path + " is not on the server"));
                Assert.All(answers[i].Folders, f => Assert.NotNull(f.Items));
            }
        }
    }

    /// <summary>A data file has no server: the answer says so in words, and Outlook works on in the same process.</summary>
    [Fact]
    [Trait("Requires", "PstStore")]
    [Trait("Writes", "Nothing")]
    public void ADataFile_IsAnsweredInWords_AndOutlookWorksOn()
    {
        ComStoreDetail[] files = _fixture.VerifySession.GetStoreDetails().Where(s => s.OpenFailure == null && s.ExchangeStoreType == 3).ToArray();
        IReadOnlyList<ComServerFolders> answers = Ask(files);

        Assert.All(answers, a => _output.WriteLine($"{a.Folders.Count} folders; {a.NotReadBecause ?? "read"}"));
        Assert.Equal(files.Length, _fixture.VerifySession.GetStoreDetails().Count(s => s.OpenFailure == null && s.ExchangeStoreType == 3));
    }

    private IReadOnlyList<ComServerFolders> Ask(ComStoreDetail[] stores)
    {
        Assert.NotEmpty(stores);
        int[] before = Outlooks();
        Stopwatch clock = Stopwatch.StartNew();
        IReadOnlyList<ComServerFolders> answers =
            _fixture.VerifySession.CountFoldersOnServer(stores.Select(s => new ComServerQuestion(s.StoreId, s.RootFolderEntryId)).ToArray(), TimeLimitMs);
        _output.WriteLine($"{stores.Length} mailboxes asked in {clock.Elapsed.TotalSeconds:F1} s");
        clock.Restart();
        _ = _fixture.VerifySession.CountFoldersOnServer(stores.Select(s => new ComServerQuestion(s.StoreId, s.RootFolderEntryId)).ToArray(), TimeLimitMs);
        _output.WriteLine($"and once more in {clock.Elapsed.TotalSeconds:F1} s");
        Assert.Equal(before, Outlooks());
        Assert.Equal(stores.Length, answers.Count);
        return answers;
    }

    private static int[] Outlooks()
    {
        Process[] running = OutlookProcesses.InThisSession();
        try
        {
            return running.Select(p => p.Id).Order().ToArray();
        }
        finally
        {
            Array.ForEach(running, p => p.Dispose());
        }
    }
}
