using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whether Outlook has fetched a mailbox that is not one of the user's own accounts, and the wait until it has: every folder of mail
/// its server has, with at least as many items. Outlook brings such a mailbox in by itself after it starts, its folders too, so for a
/// while a folder that is there on the server is not in Outlook's own tree. Read-only; it names no folder but the tests' own.
/// </summary>
internal static class LiveSharedMailboxArrival
{
    /// <summary>How long a run waits for a mailbox at most.</summary>
    private static readonly TimeSpan Longest = TimeSpan.FromMinutes(20);

    private static readonly TimeSpan Between = TimeSpan.FromSeconds(20);

    private static readonly HashSet<string> Here = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Waits, once in a run for each mailbox, and fails when mail or a folder of mail stays on the server alone.</summary>
    internal static void WaitUntilHere(ITestOutputHelper output, string store)
    {
        if (Here.Contains(store))
        {
            return;
        }

        LiveHelperProcess.Run(output, outlook =>
        {
            ComStoreDetail mailbox = Assert.Single(outlook.Run(s => s.GetStoreDetails()), s => s.OpenFailure == null && string.Equals(s.DisplayName, store, StringComparison.OrdinalIgnoreCase));
            ComMailboxToCount[] question = { new(mailbox.StoreId, mailbox.RootFolderEntryId) };
            LiveWaitBudget wait = LiveWaitBudget.Of(Longest);
            string last = string.Empty;
            while (true)
            {
                ComServerFolders server = outlook.Run(s => s.CountFoldersOnServer(question, MapiQuestions.TimeLimitMs))[0];
                IReadOnlyDictionary<string, int> tree = OutlookAsks.FolderCounts(store);
                ComServerFolder[] away = server.Folders.Where(f => f.IsMailFolder && !f.IsHidden && !tree.ContainsKey("/" + f.Path)).ToArray();
                ComServerFolder[] fewer = server.Folders.Where(f => f.IsMailFolder && !f.IsHidden && !NotSearchableFolder.Holds(f.Path)
                    && tree.TryGetValue("/" + f.Path, out int items) && items < f.Items).ToArray();
                string now = server.NotReadBecause ?? $"{server.Folders.Count} folders on the server, {tree.Count} in Outlook; of the folders of mail {away.Length} are on the server alone"
                    + $"{Names(away)}, and {fewer.Length} have fewer items in Outlook{Names(fewer)}";
                bool isHere = server.NotReadBecause == null && away.Length == 0 && fewer.Length == 0;
                if (now != last || isHere)
                {
                    output.WriteLine($"somebody else's mailbox after {wait.Elapsed.TotalSeconds:F0} s: {now}");
                    last = now;
                }

                if (isHere)
                {
                    Here.Add(store);
                    return;
                }

                Assert.True(wait.HasTimeLeft, $"Outlook did not fetch somebody else's mailbox in {Longest.TotalMinutes:F0} minutes: {now}");
                Thread.Sleep(Between);
            }
        });
    }

    private static string Names(IReadOnlyList<ComServerFolder> folders)
    {
        string own = string.Join(", ", folders.Where(f => f.Path.StartsWith(LiveOutlookTestMailer.TestFolderNamePrefix, StringComparison.Ordinal)).Select(f => $"{f.Path} with {f.Items}"));
        return own.Length == 0 ? string.Empty : " (" + own + ")";
    }
}
