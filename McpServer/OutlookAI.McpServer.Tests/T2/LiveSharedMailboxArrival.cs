// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whether Outlook has the mails and folders of a mailbox that is not one of the user's own accounts, by that mailbox's server. A folder
/// inside another can be on the server alone, not in Outlook's own tree either, for as long as Outlook runs (measured 2026-12-29). A
/// search says that, and that is what a test holds it to then. It names no folder but the tests' own.
/// </summary>
internal static class LiveSharedMailboxArrival
{
    /// <summary>How long a run waits for a mailbox, once.</summary>
    private static readonly TimeSpan Longest = TimeSpan.FromMinutes(2);

    private static readonly Dictionary<string, bool> Looked = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Whether all its mail is here. The first test of a run that asks waits for it; what came of that holds for the rest of the run, so
    /// that a mailbox that does not come costs the wait once.
    /// </summary>
    internal static bool IsHere(ITestOutputHelper output, string store)
    {
        if (!Looked.TryGetValue(store, out bool isHere))
        {
            isHere = Wait(output, store);
            Looked[store] = isHere;
        }

        output.WriteLine("somebody else's mailbox is " + (isHere ? "on this PC with all its mail" : "not on this PC with all its mail, as this run found out") + ".");
        return isHere;
    }

    private static bool Wait(ITestOutputHelper output, string store)
    {
        SharedMailboxLook look = null!;
        LiveHelperProcess.Run(output, outlook =>
        {
            LiveWaitBudget wait = LiveWaitBudget.Of(Longest);
            string last = string.Empty;
            while (true)
            {
                look = Look(outlook, store);
                if (look.Describe() != last)
                {
                    last = look.Describe();
                    output.WriteLine($"somebody else's mailbox after {wait.Elapsed.TotalSeconds:F0} s: {last}");
                }

                if (look.MailsAway == 0 || !wait.HasTimeLeft)
                {
                    return;
                }

                Thread.Sleep(TimeSpan.FromSeconds(10));
            }
        });
        return look.MailsAway == 0;
    }

    /// <summary>
    /// What a search of the mailbox answers. While its server holds mail that is not here the call is held back once with the number of
    /// those mails, and the same call again answers and says so too; else it answers at once and says nothing of the kind.
    /// </summary>
    internal static SearchOutcome Search(ITestOutputHelper output, MailService service, string store, SearchRequest request)
    {
        long missing = Look(output, store).MailsAway;
        AskedSearch first = AskedSearch.Of(service, request);
        output.WriteLine($"{missing} mails on the server alone; the search {(first.Refused == null ? "answered" : "was held back")}");
        if (missing == 0)
        {
            SearchOutcome whole = first.Answer ?? service.SearchWhenReady(request);
            Assert.Null(whole.NotOnThisPc);
            return whole;
        }

        Assert.True(first.Refused != null, "the search answered without a word of the " + missing + " mails that are on the server alone");
        Assert.Equal(nameof(MailboxObstacle.NotAllHereYet), first.Reason, ignoreCase: true);
        Assert.Contains(missing + " mail", first.Refused!.Message, StringComparison.Ordinal);
        SearchOutcome second = service.Search(request);
        Assert.Contains(missing + " mail", second.NotOnThisPc, StringComparison.Ordinal);
        return second;
    }

    /// <summary>One look at the server and at Outlook's own tree, walked folder by folder.</summary>
    internal static SharedMailboxLook Look(ITestOutputHelper output, string store)
    {
        SharedMailboxLook? look = null;
        LiveHelperProcess.Run(output, outlook => look = Look(outlook, store));
        return look!;
    }

    internal static SharedMailboxLook Look(OutlookAI.ComHost.Client.RemoteComGateway outlook, string store)
    {
        ComStoreDetail mailbox = Assert.Single(
            outlook.Run(s => s.GetStoreDetails()), s => s.OpenFailure == null && string.Equals(s.DisplayName, store, StringComparison.OrdinalIgnoreCase));
        ComServerFolders server = outlook.Run(s => s.CountFoldersOnServer(
            new[] { new ComMailboxToCount(mailbox.StoreId, mailbox.RootFolderEntryId) }, MapiQuestions.TimeLimitMs))[0];
        Assert.True(server.NotReadBecause == null, "the mailbox's server did not say what it holds: " + server.NotReadBecause);
        return new SharedMailboxLook(server.Folders, OutlookAsks.FolderCounts(store));
    }
}

/// <summary>A mailbox's folders on its server, and Outlook's own by their paths, each with the number of its items.</summary>
internal sealed record SharedMailboxLook(IReadOnlyList<ComServerFolder> Server, IReadOnlyDictionary<string, int> Tree)
{
    private IEnumerable<ComServerFolder> ForMail => Server.Where(f => f.IsMailFolder && !f.IsHidden);

    /// <summary>The folders for mail that are not in Outlook's tree.</summary>
    internal IReadOnlyList<ComServerFolder> FoldersAway => ForMail.Where(f => !Tree.ContainsKey("/" + f.Path)).ToList();

    /// <summary>How many mails the server has more than Outlook.</summary>
    internal long MailsAway => ForMail.Sum(f => Math.Max(0, (f.Items ?? 0) - Tree.GetValueOrDefault("/" + f.Path)));

    internal string Describe()
    {
        string own = string.Join(", ", FoldersAway.Where(f => f.Path.StartsWith(LiveOutlookTestMailer.TestFolderNamePrefix, StringComparison.Ordinal)).Select(f => $"{f.Path} with {f.Items}"));
        return $"{Server.Count} folders on the server ({Server.Count(f => f.Path.Contains('/'))} inside another) and {Tree.Count} in Outlook ({Tree.Keys.Count(k => k.LastIndexOf('/') > 0)}); "
            + $"for mail {FoldersAway.Count} are on the server alone, {FoldersAway.Count(f => f.Path.Contains('/'))} of them inside another{(own.Length == 0 ? string.Empty : ": " + own)}; "
            + $"{MailsAway} mails are on the server alone";
    }
}
