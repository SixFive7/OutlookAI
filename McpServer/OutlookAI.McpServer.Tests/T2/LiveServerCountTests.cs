using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The server's own number of items per folder (question 260), asked as the server asks it: in the helper, by a session of its own,
/// while Outlook works with its copy. Read-only. On the Exchange machine one of the mailboxes is real, so the output calls them by
/// number and names no folder of theirs.
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveServerCountTests
{
    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveServerCountTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// Every folder Outlook has of the test account is found on the server by its key, with a number. Its Outbox and "Sync Issues",
    /// which are looked up without asking Outlook to open them, are found in it.
    /// </summary>
    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void EveryFolderOfTheMailbox_IsFoundOnItsServer_WithItsNumber() => InTheHelper(outlook =>
    {
        ComStoreDetail[] kept = outlook.Run(s => s.GetStoreDetails())
            .Where(s => s.OpenFailure == null && s.ExchangeStoreType != SpecialFolders.OlNotExchange && s.IsCachedExchange == true).ToArray();
        IReadOnlyList<ComServerFolders> answers = Ask(outlook, kept);

        for (int i = 0; i < kept.Length; i++)
        {
            bool isHub = string.Equals(kept[i].DisplayName, _fixture.Settings.TestHubStoreDisplayName, StringComparison.OrdinalIgnoreCase);
            Assert.True(answers[i].NotReadBecause == null, $"mailbox {i + 1}: {answers[i].NotReadBecause}");
            Dictionary<string, ComServerFolder> there = answers[i].Folders.Where(f => f.Key != null).ToDictionary(f => f.Key!, StringComparer.OrdinalIgnoreCase);
            ComFolderCount[] here = outlook.Run(s => s.CountFolders(
                kept[i].StoreId, kept[i].ProfilePosition, null, true, MailService.FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0)).Folders.ToArray();
            ComFolderCount[] unknown = here.Where(f => f.EntryId is not { Length: 92 } id || !there.ContainsKey(id.Substring(44, 44))).ToArray();
            ComFolderCount[] differ = here.Except(unknown).Where(f => there[f.EntryId!.Substring(44, 44)].Items != f.Items).ToArray();
            _output.WriteLine(
                $"mailbox {i + 1}{(isHub ? " (the test account)" : string.Empty)}: {here.Length} folders in Outlook with {here.Sum(f => f.Items ?? 0)} items, "
                + $"{answers[i].Folders.Count} on the server with {answers[i].Folders.Sum(f => f.Items ?? 0)}; not found by key {unknown.Length}, another number {differ.Length}; "
                + $"Outbox known {here.Count(f => f.IsOutbox)}, \"Sync Issues\" and below {here.Count(f => f.IsSyncIssues)}");
            Assert.Single(here, f => f.IsOutbox);
            if (isHub)
            {
                _output.WriteLine("  not found: " + string.Join(", ", unknown.Select(f => f.Path)) + "; another number: "
                    + string.Join(", ", differ.Select(f => $"{f.Path} {f.Items}/{there[f.EntryId!.Substring(44, 44)].Items}")));
                Assert.All(unknown, f => Assert.True(f.IsSyncIssues, f.Path + " is not on the server"));
                Assert.All(answers[i].Folders, f => Assert.NotNull(f.Items));
            }
        }
    });

    /// <summary>A data file has no server: the answer says so in words, and Outlook works on in the same process.</summary>
    [Fact]
    [Trait("Requires", "PstStore")]
    [Trait("Writes", "Nothing")]
    public void ADataFile_IsAnsweredInWords_AndOutlookWorksOn() => InTheHelper(outlook =>
    {
        ComStoreDetail[] files = outlook.Run(s => s.GetStoreDetails())
            .Where(s => s.OpenFailure == null && s.ExchangeStoreType == SpecialFolders.OlNotExchange).ToArray();
        IReadOnlyList<ComServerFolders> answers = Ask(outlook, files);

        Assert.All(answers, a => _output.WriteLine($"{a.Folders.Count} folders; {a.NotReadBecause ?? "read"}"));
        Assert.Equal(files.Length, outlook.Run(s => s.GetStoreDetails()).Count(s => s.OpenFailure == null && s.ExchangeStoreType == SpecialFolders.OlNotExchange));
    });

    private IReadOnlyList<ComServerFolders> Ask(RemoteComGateway outlook, ComStoreDetail[] stores)
    {
        Assert.NotEmpty(stores);
        ComServerQuestion[] questions = stores.Select(s => new ComServerQuestion(s.StoreId, s.RootFolderEntryId)).ToArray();
        IReadOnlyList<ComServerFolders> answers = Array.Empty<ComServerFolders>();
        for (int time = 1; time <= 2; time++)
        {
            Stopwatch clock = Stopwatch.StartNew();
            answers = outlook.Run(s => s.CountFoldersOnServer(questions, ServerCounts.TimeLimitMs));
            _output.WriteLine($"{stores.Length} mailboxes asked in {clock.Elapsed.TotalSeconds:F1} s, time {time}");
        }

        Assert.Equal(stores.Length, answers.Count);
        return answers;
    }

    /// <summary>
    /// Runs it over a helper of its own and has that one end as it ends with the server: by itself and in order, with Outlook in the
    /// process it was in. A program that switched MAPI off at its end crashed there (measured 2026-12-28).
    /// </summary>
    private void InTheHelper(Action<RemoteComGateway> work)
    {
        int[] before = Outlooks();
        Assert.NotEmpty(before); // the helper would start one
        Process helper;
        using (RemoteComGateway outlook = new())
        {
            _ = outlook.Run(s => s.GetStoreDetails());
            int process = outlook.ChildProcessId!.Value;
            helper = Process.GetProcessById(process);
            _ = helper.SafeHandle; // its exit code can be read only through a handle from before
            work(outlook);
            Assert.Equal(process, outlook.ChildProcessId);
        }

        using (helper)
        {
            Assert.True(helper.WaitForExit(30_000), "the helper did not end");
            _output.WriteLine($"the helper ended with {helper.ExitCode}");
            Assert.Equal(0, helper.ExitCode);
        }

        Assert.Equal(before, Outlooks());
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
