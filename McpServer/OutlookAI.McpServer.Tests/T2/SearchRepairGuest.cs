// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using OutlookAI.Testbed.SearchScope;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Has the guest's own service (<c>Testbed/guest/Serve-SearchServiceRequests.ps1</c>) put Windows Search into a state. One that
/// does not answer, or did not do it, fails the test with that reason: what a repair does was not seen then.
/// </summary>
internal static class SearchGuest
{
    /// <summary>What a request that was not done is answered with, by the client (<see cref="SearchServiceRequests"/>) and by the script.</summary>
    internal static readonly string[] NotDone = { "NOT SERVED", "NO ANSWER", "FAILED: ", "unknown request" };

    public static string Do(string verb)
    {
        string answer = SearchServiceRequests.Ask(verb);
        string? wrong = WhyNotDone(verb, answer);
        Assert.True(wrong == null, wrong);
        return answer;
    }

    /// <summary>What to fail with when <paramref name="answer"/> says that <paramref name="verb"/> was not done, or null.</summary>
    internal static string? WhyNotDone(string verb, string answer)
    {
        return Array.Exists(NotDone, n => answer.StartsWith(n, StringComparison.Ordinal))
            ? "the guest's service for Windows Search did not do '" + verb + "' (" + answer + "), so this says nothing about the repair"
            : null;
    }

    /// <summary>The indexer's process, or null while the service does not run.</summary>
    public static int? Indexer() => HealthReporting.TryProcessId(LiveWindowsSearch.IndexerProcessName);

    /// <summary>Has Windows Search leave out the mailbox at this place in the index, and fails when it does not say so then.</summary>
    public static string LeaveOut(string scope)
    {
        CrawlScope.SetUserRule(scope + "/", false, false, 0);
        Assert.True(CrawlScope.IncludedInCrawlScope(scope + "/")[0] == 0, "Windows Search was told to leave a mailbox out and still says it takes it in, so this says nothing about OutlookAI");
        return "the mailbox left out of Windows Search";
    }

    /// <summary>Takes that rule away; where Windows Search still leaves the mailbox out then, a rule takes it in.</summary>
    public static string TakeIn(string scope)
    {
        string removed = CatalogAsks.Code(CrawlScope.RemoveUserRule(scope + "/"));
        if (CrawlScope.IncludedInCrawlScope(scope + "/")[0] == 0)
        {
            CrawlScope.SetUserRule(scope + "/", true, true, 0);
        }

        return "the mailbox in Windows Search again: rule removed " + removed + ", taken in " + CrawlScope.IncludedInCrawlScope(scope + "/")[0];
    }

    /// <summary>
    /// What Windows' own programs say to a service that the repair did not get to stop, each with its exit code: the repair runs them where nobody can
    /// read them. It ends the service's program when that can be done.
    /// </summary>
    public static string WhyItDidNotStop(int? indexer)
    {
        string said = Path.Combine(DependentTestServices.Folder, "why-it-did-not-stop.txt");
        string end = "taskkill /f /fi \"PID eq " + indexer?.ToString(CultureInfo.InvariantCulture) + "\" /im SearchIndexer.exe";
        string[] steps =
        {
            "sc query WSearch", "sc qprotection WSearch", "tasklist /fi \"imagename eq SearchIndexer.exe\"", "net stop WSearch /y", end + " /t", end, "sc query WSearch", "net start WSearch",
        };
        ProcessStartInfo start = new(Path.Combine(Environment.SystemDirectory, "cmd.exe"))
        {
            Arguments = "/d /v:on /s /c \"(" + string.Join(" & ", steps.Select(s => "echo ^> " + s.Replace("\"", string.Empty, StringComparison.Ordinal) + " & " + s + " & echo exit code !errorlevel!"))
                + ") > \"" + said + "\" 2>&1\"",
            WorkingDirectory = Environment.SystemDirectory, UseShellExecute = true, Verb = "runas", WindowStyle = ProcessWindowStyle.Hidden,
        };
        using (Process program = Process.Start(start)!)
        {
            program.WaitForExit(TimeSpan.FromMinutes(4));
        }

        return File.Exists(said) ? Regex.Replace(File.ReadAllText(said), "\\s*[\\r\\n]+\\s*", " | ", RegexOptions.CultureInvariant) : "nothing was written";
    }
}

/// <summary>
/// What <c>Testbed/guest/Set-SearchRepairTestState.ps1</c> prepares for a run given <c>-SearchRepairs</c>: administrator rights
/// without a prompt, and two services that depend on Windows Search, of which one does not start while a file says so.
/// </summary>
internal static class DependentTestServices
{
    public const string Folder = @"C:\OutlookAI-Q5\search-repairs";

    /// <summary>Written last, so whoever finds it finds the rest.</summary>
    public const string Prepared = "prepared.txt";

    public const string RefuseToStart = "refuse-to-start.txt";

    /// <summary>Starts whenever it is asked.</summary>
    public const string Follows = "OutlookAITestFollows";

    /// <summary>Does not start while <see cref="RefuseToStart"/> is there.</summary>
    public const string Refuses = "OutlookAITestRefuses";

    public static void Require()
    {
        Assert.True(
            File.Exists(Path.Combine(Folder, Prepared)),
            "this guest was not prepared: the run was not given -SearchRepairs (Testbed/host/Invoke-LiveTierOnGuest.ps1), so this says nothing about the repair");
    }

    /// <summary>Lets <see cref="Refuses"/> start, or not.</summary>
    public static void LetStart(bool mayStart)
    {
        string file = Path.Combine(Folder, RefuseToStart);
        if (mayStart)
        {
            File.Delete(file);
        }
        else
        {
            File.WriteAllText(file, "the test that restarts Windows Search");
        }
    }

    /// <summary>Starts one and waits for it, so that there is something the restart takes down.</summary>
    public static void Start(string name)
    {
        string said = Sc("start", name);
        LiveWaitBudget budget = LiveWaitBudget.OfSeconds(30);
        while (!Runs(name))
        {
            Assert.True(budget.HasTimeLeft, "the test's own service " + name + " did not start, so this says nothing about the repair: " + said);
            Thread.Sleep(500);
        }
    }

    public static bool Runs(string name) => State(Sc("query", name)) == 4;

    /// <summary>The number of the state in what <c>sc.exe query</c> writes - 1 stopped, 4 running - or null.</summary>
    internal static int? State(string written)
    {
        Match state = Regex.Match(written, @"\bSTATE\s*:\s*(\d)\b", RegexOptions.CultureInvariant);
        return state.Success ? int.Parse(state.Groups[1].Value, CultureInfo.InvariantCulture) : null;
    }

    private static string Sc(string verb, string name)
    {
        ProcessStartInfo start = new(Path.Combine(Environment.SystemDirectory, "sc.exe")) { RedirectStandardOutput = true, UseShellExecute = false, CreateNoWindow = true };
        start.ArgumentList.Add(verb);
        start.ArgumentList.Add(name);
        using Process sc = Process.Start(start)!;
        string written = sc.StandardOutput.ReadToEnd();
        sc.WaitForExit();
        return Regex.Replace(written, "\\s+", " ", RegexOptions.CultureInvariant).Trim();
    }
}

/// <summary>The product's own way to the Windows Search service, with a note of which of its two ways it went.</summary>
internal sealed class NotedSearchService : IWindowsSearchService
{
    private readonly WindowsSearchService _service = new();

    /// <summary>What was done, in order. <see cref="Restart"/> is the one that asks for administrator rights.</summary>
    public List<string> Did { get; } = new();

    public bool StartByAsking()
    {
        bool runs = _service.StartByAsking();
        Did.Add(nameof(StartByAsking) + (runs ? string.Empty : ", and it does not run"));
        return runs;
    }

    public ServiceRestartResult Restart()
    {
        ServiceRestartResult result = _service.Restart();
        Did.Add(nameof(Restart) + " " + result.Came + (result.Detail == null ? string.Empty : " (" + result.Detail + ")"));
        return result;
    }
}

/// <summary>One search: its answer, or why there was none.</summary>
internal sealed record AskedSearch(SearchOutcome? Answer, SearchRefusedException? Refused)
{
    public string? Reason => Refused?.Refusal.Reason;

    public string Describe() => Refused == null
        ? "answered, " + Answer!.Hits.Count + " mail(s)" + (Answer.Advice is { Count: > 0 } says ? ", and says: " + string.Join(" | ", says) : string.Empty)
        : "refused, " + Refused.Refusal.Reason + ": " + LiveSearches.WithoutOthersSubjects(Refused.Message, Refused.Refusal.Mails?.Select(m => m.Subject));

    /// <summary>Asks, and again after a few seconds, for the search itself waits for what comes by itself, until it is <paramref name="enough"/> or the time is up; the last one.</summary>
    public static AskedSearch Until(MailService service, SearchRequest question, Predicate<AskedSearch> enough, TimeSpan atMost, Action<string> say)
    {
        LiveWaitBudget budget = LiveWaitBudget.Of(atMost);
        while (true)
        {
            AskedSearch asked = Of(service, question);
            say("search: " + asked.Describe());
            if (enough(asked) || !budget.HasTimeLeft)
            {
                return asked;
            }

            Thread.Sleep(TimeSpan.FromSeconds(5));
        }
    }

    /// <summary>Asks once. A question that is held back has its code from then on, so the same one asked again is the repeat.</summary>
    public static AskedSearch Of(MailService service, SearchRequest question)
    {
        try
        {
            return new AskedSearch(service.Search(question), null);
        }
        catch (SearchRefusedException refused)
        {
            question.HeldBackCode = HeldBackAnswer.Is(refused.Message) ? HeldBackAnswer.CodeIn(refused.Message) : question.HeldBackCode;
            return new AskedSearch(null, refused);
        }
    }
}

/// <summary>
/// The folder "Not searchable" at the top of the hub. The product makes it (<c>move_unreadable_mail</c>) and nothing else in the
/// suite removes it: its name carries no test prefix. A test that saw it was not there before removes it after, once empty.
/// </summary>
internal static class LiveNotSearchableFolder
{
    /// <summary>The entry id of that folder of the hub, or null. Reads only.</summary>
    public static string? Find(string hub) =>
        LiveOutlookTestMailer.FindChildFolderEntryId(hub, LiveOutlookTestMailer.ReadStoreIdentity(hub).RootFolderEntryId, NotSearchableFolder.Name);

    /// <summary>
    /// Takes this run's own mails out of it - the mailer checks each one's tag and marker - and then the folder, first into
    /// Deleted Items and then out of there. A folder that holds anything else stays, and this throws.
    /// </summary>
    public static void Remove(string hub, string folderEntryId, string marker)
    {
        LiveStoreWriteGuard.Assert(hub, StoreWriteKind.Folder, nameof(LiveNotSearchableFolder));
        foreach (string own in With<List<string>>(hub, folderEntryId, (_, folder, _, _) => OwnMails(folder, marker)))
        {
            LiveOutlookTestMailer.DeleteItemByEntryId(hub, own, marker);
        }

        for (int step = 0; step < 2; step++)
        {
            // On a data file the folder keeps its entry id under Deleted Items.
            With<int>(hub, folderEntryId, (store, folder, root, deletedItems) =>
            {
                string? refusal = Refuse((string?)folder.Name, ParentOf(folder), root, deletedItems, CountOf(folder.Items), CountOf(folder.Folders));
                return refusal == null
                    ? LiveOutlookTestMailer.RemoveEmptyTestFolder(store, folder, folderEntryId)
                    : throw new InvalidOperationException(refusal);
            });
        }
    }

    /// <summary>Why the folder is not removed, or null when it may go.</summary>
    internal static string? Refuse(string? name, string? parentEntryId, string rootEntryId, string deletedItemsEntryId, int items, int folders)
    {
        if (!string.Equals(name, NotSearchableFolder.Name, StringComparison.Ordinal))
        {
            return "Only the folder '" + NotSearchableFolder.Name + "' is removed here.";
        }

        if (!string.Equals(parentEntryId, rootEntryId, StringComparison.OrdinalIgnoreCase) && !string.Equals(parentEntryId, deletedItemsEntryId, StringComparison.OrdinalIgnoreCase))
        {
            return "The folder stands neither at the top of the hub nor in its Deleted Items, so it is not the one the repair made.";
        }

        return items == 0 && folders == 0 ? null : "The folder holds " + items + " item(s) and " + folders + " folder(s) that are not this run's, so it stays.";
    }

    private static List<string> OwnMails(dynamic folder, string marker)
    {
        List<string> own = new();
        dynamic items = folder.Items;
        try
        {
            for (int i = (int)items.Count; i >= 1; i--)
            {
                dynamic? item = null;
                try
                {
                    item = items[i];
                    if (Q149ProbeGuards.RefuseSubject((string?)item.Subject, marker) == null)
                    {
                        own.Add((string)item.EntryID);
                    }
                }
                finally
                {
                    ComObjects.Release((object?)item);
                }
            }
        }
        finally
        {
            ComObjects.Release((object?)items);
        }

        return own;
    }

    private static string? ParentOf(dynamic folder)
    {
        dynamic? parent = null;
        try
        {
            parent = folder.Parent;
            return (string?)parent?.EntryID;
        }
        finally
        {
            ComObjects.Release((object?)parent);
        }
    }

    private static int CountOf(dynamic collection)
    {
        try
        {
            return (int)collection.Count;
        }
        finally
        {
            ComObjects.Release((object?)collection);
        }
    }

    /// <summary>The hub's store, the folder with this id, and the entry ids of the hub's root and its Deleted Items.</summary>
    private static T With<T>(string hub, string folderEntryId, Func<dynamic, dynamic, string, string, T> work)
    {
        return OutlookAsks.Sta(() =>
        {
            dynamic app = OutlookAsks.Application();
            dynamic? ns = null;
            dynamic? store = null;
            dynamic? root = null;
            dynamic? deletedItems = null;
            dynamic? folder = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                store = Q149Drafts.FindStore(ns, hub) ?? throw new InvalidOperationException("The hub was not found.");
                root = store.GetRootFolder();
                deletedItems = store.GetDefaultFolder(3); // olFolderDeletedItems
                folder = ns.GetFolderFromID(folderEntryId, (string)store.StoreID);
                return (T)work(store, folder, (string)root.EntryID, (string)deletedItems.EntryID);
            }
            finally
            {
                ComObjects.Release((object?)folder);
                ComObjects.Release((object?)deletedItems);
                ComObjects.Release((object?)root);
                ComObjects.Release((object?)store);
                ComObjects.Release((object?)ns);
                ComObjects.Release((object?)app);
            }
        });
    }
}
