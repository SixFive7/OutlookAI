// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mail server's own number of items in each folder, asked as OutlookAI asks it: in the helper, by a session of its own,
/// while Outlook works with its copy. Read-only. One of the mailboxes on the Exchange machine is real, so the output calls them
/// by number and names no folder of it.
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveServerCountTests
{
    private readonly LiveSearchAndReadFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveServerCountTests(LiveSearchAndReadFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// Every folder Outlook has of the test account, but "Sync Issues" and those below it, is found on the server by its key, and
    /// the server gives a number for each of its own. The Outbox of every mailbox is known without asking Outlook to open it.
    /// </summary>
    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void EveryFolderOfTheMailbox_IsFoundOnItsServer_WithItsNumber() => LiveHelperProcess.Run(_output, outlook =>
    {
        ComStoreDetail[] kept = outlook.Run(s => s.GetStoreDetails())
            .Where(s => s.OpenFailure == null && s.ExchangeStoreType != StoreTypes.NotExchange && s.IsCachedExchange == true).ToArray();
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

    /// <summary>
    /// A data file has no server, and the same question gives the folders in the file itself. Outlook works on in the same
    /// process.
    /// </summary>
    [Fact]
    [Trait("Requires", "PstStore")]
    [Trait("Writes", "Nothing")]
    public void ADataFile_GivesTheFoldersInTheFile_AndOutlookWorksOn() => LiveHelperProcess.Run(_output, outlook =>
    {
        ComStoreDetail[] files = outlook.Run(s => s.GetStoreDetails())
            .Where(s => s.OpenFailure == null && s.ExchangeStoreType == StoreTypes.NotExchange).ToArray();
        IReadOnlyList<ComServerFolders> answers = Ask(outlook, files);

        Assert.All(answers, a => _output.WriteLine($"{a.Folders.Count} folders; {a.NotReadBecause ?? "read"}"));
        Assert.All(answers, a => Assert.True(a.NotReadBecause == null && a.Folders.Count > 0, "a data file gave no folders: " + a.NotReadBecause));
        Assert.Equal(files.Length, outlook.Run(s => s.GetStoreDetails()).Count(s => s.OpenFailure == null && s.ExchangeStoreType == StoreTypes.NotExchange));
    });

    private IReadOnlyList<ComServerFolders> Ask(RemoteComGateway outlook, ComStoreDetail[] stores)
    {
        Assert.NotEmpty(stores);
        ComMailboxToCount[] questions = stores.Select(s => new ComMailboxToCount(s.StoreId, s.RootFolderEntryId)).ToArray();
        IReadOnlyList<ComServerFolders> answers = Array.Empty<ComServerFolders>();
        for (int time = 1; time <= 2; time++)
        {
            Stopwatch clock = Stopwatch.StartNew();
            answers = outlook.Run(s => s.CountFoldersOnServer(questions, MapiQuestions.TimeLimitMs));
            _output.WriteLine($"{stores.Length} mailboxes asked in {clock.Elapsed.TotalSeconds:F1} s, time {time}");
        }

        Assert.Equal(stores.Length, answers.Count);
        return answers;
    }
}
