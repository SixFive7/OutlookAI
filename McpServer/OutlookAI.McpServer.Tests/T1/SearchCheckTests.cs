// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The search check through the service: Outlook's folder walk, the index's one count statement and Windows Search's own
/// state brought together, over a profile of two data files or an Exchange mailbox with a shared one.
/// </summary>
public sealed class SearchCheckTests
{
    private const string Mail = "alice@example.com", Archive = "Archive";

    private static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);

    internal static string DataFileId(string name) => Convert.ToHexString(TestFolders.PstStoreEntryId(@"C:\Data\" + name + ".pst"));

    /// <summary>A data file as Outlook lists it: its own name is what ties it to the index, together with the hash of its ID.</summary>
    internal static ComStoreDetail DataFile(string name) => new(name, DataFileId(name), 3, false, ownName: name);

    /// <summary>The store's place in the index: its name and the hash of its ID, as Windows Search writes it.</summary>
    internal static string PrefixOf(string name) => IndexSearchService.CurrentUserMapiRoot() + name + "($"
        + StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\Data\" + name + ".pst")).ToString("x", CultureInfo.InvariantCulture) + ")";

    /// <summary>An index of these stores that answers the count of every folder, and one folder's rows.</summary>
    private sealed class CountedIndex : StubIndexClient
    {
        private readonly string[] _prefixes;

        internal CountedIndex(params string[] prefixes) : base(prefixes, Noon) => _prefixes = prefixes;

        internal Dictionary<string, int> Folders { get; } = new();

        internal List<(string Subject, long Size)> Rows { get; } = new();

        internal string? RowsAskedOf { get; private set; }

        /// <summary>What the folders hold when new mail is left out, and the statement that asked for it.</summary>
        internal Dictionary<string, int> Older { get; } = new();

        internal string? OlderAskedBy { get; private set; }

        internal Exception? CountFailure { get; set; }

        /// <summary>How often the list of mailboxes still fails before it comes.</summary>
        internal int ListFailures { get; set; }

        internal int Counts { get; private set; }

        public override IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            if (sql.StartsWith("GROUP ON", StringComparison.Ordinal))
            {
                Counts++;
                if (CountFailure != null)
                {
                    throw CountFailure;
                }

                bool older = sql.Contains("System.Message.DateReceived", StringComparison.Ordinal);
                OlderAskedBy = older ? sql : OlderAskedBy;
                return (older ? Older : Folders).Select(f => IndexRows.Columns(("SYSTEM.ITEMFOLDERPATHDISPLAY", f.Key), (WsSqlBuilder.FolderCountColumn, f.Value))).ToList();
            }

            if (sql.Contains("DIRECTORY=", StringComparison.Ordinal))
            {
                if (ListFailures > 0)
                {
                    ListFailures--;
                    throw new TimeoutException("the index is busy");
                }

                return IndexRows.Urls(_prefixes);
            }

            if (sql.Contains("System.DateModified", StringComparison.Ordinal))
            {
                RowsAskedOf = sql;
                return Rows.Select((r, i) => IndexRows.Columns(
                    ("SYSTEM.ITEMURL", "mapi16:/row" + i), ("SYSTEM.SUBJECT", r.Subject), ("SYSTEM.SIZE", (decimal)r.Size), ("SYSTEM.MESSAGE.DATERECEIVED", Noon), ("SYSTEM.DATEMODIFIED", Noon))).ToList();
            }

            return base.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
        }
    }

    private sealed class FakeWindowsSearch : IWindowsSearch
    {
        private readonly Queue<WindowsSearchReading> _next;

        internal FakeWindowsSearch(params WindowsSearchReading[] readings) => _next = new(readings);

        internal bool? InScope { get; set; } = true;

        internal bool? Running { get; set; } = true;

        /// <summary>Until this is set, a question about a mailbox gets no answer.</summary>
        internal ManualResetEventSlim? AnswersWhen { get; set; }

        internal List<string> Asked { get; } = new();

        internal int Reads { get; private set; }

        public bool? IsRunning() => Running;

        public bool? IsDisabled() => false;

        public WindowsSearchReading Read()
        {
            Reads++;
            return _next.Count > 1 ? _next.Dequeue() : _next.Peek();
        }

        public bool? Indexes(string url)
        {
            Asked.Add(url);
            AnswersWhen?.Wait();
            return InScope;
        }

        public IReadOnlyList<bool> ReadAgain(IReadOnlyList<string> urls) => throw new InvalidOperationException("outlook_health only looks.");
    }

    private static WindowsSearchReading Idle() => new() { Status = 0, ItemsInIndex = 100 };

    private static WindowsSearchReading Busy() => new() { Status = 5, Waiting = 40, ItemsInIndex = 100 };

    /// <summary>A folder as Outlook has it. A contacts folder is not for mail, and Deleted Items is, though it can hold nothing but contacts.</summary>
    internal sealed record StandInFolder(string Path, string EntryId, long? Items, bool ForMail, bool HasMail);

    internal static StandInFolder Folder(string store, string path, long items) => new(path, TestFolders.FolderEntryId(store, path), items, true, items > 0);

    private static StandInFolder Contacts(string store, string path, long items) => Folder(store, path, items) with { ForMail = false, HasMail = false };

    private static StandInFolder DeletedContacts(string store, long items) => Folder(store, "Deleted Items", items) with { HasMail = false };

    private static IOutlookSession Session(
        IReadOnlyList<ComStoreDetail> stores, IReadOnlyDictionary<string, StandInFolder[]> folders, ComConnectionModes? connection = null,
        IReadOnlyDictionary<string, ComFolderRow[]>? rows = null, List<string?>? counted = null, List<(int? Position, int BudgetMs)>? calls = null,
        Func<string, int, ComFolderRows>? page = null)
    {
        return StandInSession.Create(stores, s =>
        {
            s.Answering(nameof(IOutlookSession.CountFolders), args =>
            {
                counted?.Add((string?)args![2]);
                calls?.Add(((int?)args![1], (int)args[6]!));
                return Count(folders[(string)args![0]!], (string?)args[2], (bool)args[3]!, (bool)args[5]!);
            });
            s.Answering(nameof(IOutlookSession.TryDescribeFolder), args => TestFolders.Describe(args, stores[0].StoreId));
            s.Answering(nameof(IOutlookSession.ReadConnectionModes), _ => connection ?? new ComConnectionModes(0, Array.Empty<ComAccountConnection>()));

            page ??= rows == null ? null : (folder, skip) => Page(rows[folder], skip);
            if (page != null)
            {
                s.Answering(nameof(IOutlookSession.ReadFolderRows), args => page((string)args![0]!, (int)args[2]!));
            }
        });
    }

    /// <summary>A folder's table two rows at a time, so a folder of three needs a second call.</summary>
    private static ComFolderRows Page(ComFolderRow[] all, int skip) => new(all.Skip(skip).Take(2).ToList(), all.Length > skip + 2);

    /// <summary>
    /// What Outlook answers to a count: a whole store, or one folder with or without what is below it, by paths from
    /// there; or, asked whether there is any mail, the folders up to the first that has one.
    /// </summary>
    internal static ComFolderCounts Count(StandInFolder[] folders, string? folderEntryId, bool below, bool untilMail)
    {
        string? top = folderEntryId == null ? null : folders.Single(f => f.EntryId == folderEntryId).Path;
        List<StandInFolder> asked = folders
            .Where(f => top == null || f.Path == top || (below && f.Path.StartsWith(top + "/", StringComparison.Ordinal)))
            .ToList();
        int first = untilMail ? asked.FindIndex(f => f.HasMail) : -1;
        return new ComFolderCounts(
            asked.Take(first < 0 ? asked.Count : first + 1)
                .Select(f => new ComFolderCount(top == null ? f.Path : f.Path[top.Length..].TrimStart('/'), f.Path.Split('/')[^1], f.EntryId, f.Items, f.ForMail))
                .ToList(),
            allRead: true, mailFound: first >= 0);
    }

    private static MailService Service(IOutlookSession session, IIndexClient index, IWindowsSearch windows, MailboxOfflinePeriods? periods = null)
    {
        OfflinePeriodNotesInMemory notes = new();
        return new(new DirectGateway(session), null, index)
        {
            WindowsSearch = windows, ReadOfflinePeriods = _ => periods,
            PeriodHistory = () => new OfflinePeriodHistory(notes, () => new[] { new ProcessStamp(4242, Noon.Ticks) }, Noon),
        };
    }

    /// <summary>The check after a difference has stood for as long as an announcement can take: a second look, that much later.</summary>
    private static SearchCheckView CheckTwice(MailService service, Func<MailService, SearchCheckView>? check = null)
    {
        DateTime now = Noon;
        service.SearchCheckClock = () => now;
        _ = (check ?? (s => s.CheckSearch()))(service);
        now += DifferenceWatch.AnnouncementTime;
        return (check ?? (s => s.CheckSearch()))(service);
    }

    private static IOutlookSession TwoDataFiles(long inbox = 7, List<string?>? counted = null) => Session(
        new[] { DataFile(Mail), DataFile(Archive) },
        new Dictionary<string, StandInFolder[]>
        {
            [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", inbox), Folder(Mail, "Inbox/Sub", 2) },
            [DataFileId(Archive)] = new[] { Folder(Archive, "Inbox", 5) },
        },
        counted: counted);

    private static CountedIndex TwoIndexedFiles() => new(PrefixOf(Mail), PrefixOf(Archive))
    {
        Folders = { ["/" + Mail + "/Inbox"] = 7, ["/" + Mail + "/Inbox/Sub"] = 2, ["/" + Archive + "/Inbox"] = 5 },
    };

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void EqualCounts_AreComplete_AndOneStatementServesBothMailboxes()
    {
        CountedIndex index = TwoIndexedFiles();
        FakeWindowsSearch windows = new(Idle());
        using MailService service = Service(TwoDataFiles(), index, windows);

        SearchCheckView check = service.CheckSearch();

        Assert.Equal("complete", check.Verdict);
        Assert.Equal(new (string, string, long?, long?)[] { (Mail, "complete", 9, 9), (Archive, "complete", 5, 5) }, check.Mailboxes!.Select(m => (m.Store, m.Verdict, m.InOutlook, m.InIndex)));
        Assert.All(check.Mailboxes!, m => Assert.Null(m.Folders));
        Assert.Equal(("done", "idle"), (check.WindowsSearch!.Condition, check.WindowsSearch.Status));
        Assert.Equal(1, index.Counts);
        Assert.Equal(new[] { PrefixOf(Mail) + "/", PrefixOf(Archive) + "/" }, windows.Asked);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMissingMail_IsUnreadable_WhenWindowsIsDone_AndItsFolderIsNamed()
    {
        using MailService service = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Idle()));

        SearchCheckView check = CheckTwice(service);

        Assert.Equal("unreadableMails", check.Verdict);
        MailboxCheckView mailbox = check.Mailboxes![0];
        Assert.Equal((1L, null, 1), (mailbox.Missing!.Value, mailbox.Leftover, mailbox.FoldersDiffering!.Value));
        FolderCheckView folder = Assert.Single(mailbox.Folders!);
        Assert.Equal(("Inbox", 8L, 7L), (folder.Folder, folder.InOutlook!.Value, folder.InIndex));
        Assert.Equal(TestFolders.FolderId(Mail, "Inbox"), Assert.Single(folder.FolderIds!));
        Assert.Equal("complete", check.Mailboxes[1].Verdict);
        Assert.Contains("1 mail(s) are not in the index", check.Message, StringComparison.Ordinal);
    }

    /// <summary>The number in the sentence is that of the mailboxes it names. What another one lacks for another reason stands in its own row.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheNumberInTheMessage_IsOfTheMailboxesItNames()
    {
        StandInFolder[] archive = { Folder(Archive, "Inbox", 5) };
        IOutlookSession session = Session(
            new[] { DataFile(Mail), DataFile(Archive) },
            new Dictionary<string, StandInFolder[]>
            {
                [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 17), Folder(Mail, "Inbox/Sub", 2) }, [DataFileId(Archive)] = archive,
            });
        using MailService service = Service(session, TwoIndexedFiles(), new FakeWindowsSearch(Idle()));
        DateTime now = Noon;
        service.SearchCheckClock = () => now;
        service.CheckSearch();
        now += DifferenceWatch.AnnouncementTime;
        archive[0] = Folder(Archive, "Inbox", 6);

        SearchCheckView check = service.CheckSearch();

        Assert.Equal(
            new (string, string, long?)[] { (Mail, "unreadableMails", 10), (Archive, "behind", 1) }, check.Mailboxes!.Select(m => (m.Store, m.Verdict, m.Missing)));
        Assert.StartsWith(
            "Outlook and the index do not hold the same mails in '" + Archive + "', and 1 mail(s) are not in the index. ", check.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheSameDifference_IsBehind_WhileWindowsWorks_AndWhileItMayNotHaveHeardOfIt()
    {
        using MailService busy = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Busy()));
        SearchCheckView check = CheckTwice(busy);
        Assert.Equal("behind", check.Verdict);
        Assert.Equal((40L, 40L, 480L), (check.WindowsSearch!.Waiting!.Value, check.WindowsSearch.SecondsWithoutProgress!.Value, check.WindowsSearch.StuckAfterSeconds!.Value));
        Assert.Null(check.Mailboxes![0].Folders);

        // Idle at the first look: Windows Search may not have heard of the mail yet. A search waits for that, and this says so and sends nobody round again.
        using MailService idle = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Idle()));
        DateTime now = Noon;
        idle.SearchCheckClock = () => now;
        SearchCheckView first = idle.CheckSearch();
        Assert.Equal(("behind", "done"), (first.Verdict, first.WindowsSearch!.Condition));
        Assert.Equal("Inbox", Assert.Single(first.Mailboxes![0].Folders!).Folder);
        Assert.EndsWith("Windows Search is idle, but it hears of a change in Outlook only after a while. A search there waits for that by itself.", first.Message, StringComparison.Ordinal);
        foreach ((double after, string verdict) in new[] { (12.5, "behind"), (39.5, "behind"), (40, "unreadableMails") })
        {
            now = Noon.AddSeconds(after);
            Assert.Equal((after, verdict), (after, idle.CheckSearch().Verdict));
        }

        // It worked at the first look, so the time it stood still starts at the second.
        using MailService justDone = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Busy(), Idle()));
        Assert.Equal("behind", CheckTwice(justDone).Verdict);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AWindowsSearchThatDoesNotSayWhatItDoes_IsAVerdictOfItsOwn_AlsoWithEqualNumbers()
    {
        // It runs and is late: no reason to call it stopped, whose cure is a restart.
        foreach (long inbox in new long[] { 7, 8 })
        {
            using MailService service = Service(
                TwoDataFiles(inbox), TwoIndexedFiles(), new FakeWindowsSearch(new WindowsSearchReading { Error = "no answer" }));
            SearchCheckView check = service.CheckSearch();
            Assert.Equal(("noAnswer", "noAnswer", "noAnswer"), (check.Verdict, check.WindowsSearch!.Condition, check.WindowsSearch.Status));
            Assert.Contains("(no answer)", check.Message, StringComparison.Ordinal);
            Assert.Equal(inbox == 8, check.Message.Contains("1 mail(s) are not in the index", StringComparison.Ordinal));
        }
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ALateAnswerOfWindowsSearch_IsWaitedForOnce_AndIsNoReasonAgainstAMailbox()
    {
        using ManualResetEventSlim end = new();
        FakeWindowsSearch windows = new(Idle()) { AnswersWhen = end };
        using MailService service = Service(TwoDataFiles(), TwoIndexedFiles(), windows);
        Assert.Equal(MailService.HealthIndexTimeoutSeconds, service.CheckIndexSeconds);
        service.CheckIndexSeconds = 1;
        SearchCheckView check = service.CheckSearch();
        end.Set();

        Assert.Equal("noAnswer", check.Verdict);
        Assert.All(check.Mailboxes!, m => Assert.Equal(("noAnswer", null), (m.Verdict, m.Obstacles)));
        Assert.Equal((1, 0), (windows.Asked.Count, windows.Reads));
        Assert.Contains("no answer within 1 seconds", check.Message, StringComparison.Ordinal);
    }

    /// <summary>A question cannot be taken back, so a service that hangs holds one thread of this server and not one for every check.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void WhileAQuestionToWindowsSearchIsOpen_NoOtherIsAsked()
    {
        using ManualResetEventSlim end = new();
        FakeWindowsSearch windows = new(Idle()) { AnswersWhen = end };
        using MailService service = Service(TwoDataFiles(), TwoIndexedFiles(), windows);
        service.CheckIndexSeconds = 1;
        for (int i = 0; i < 3; i++)
        {
            SearchCheckView check = service.CheckSearch();
            Assert.Equal(("noAnswer", 1, 0), (check.Verdict, windows.Asked.Count, windows.Reads));
            Assert.Contains("no answer within ", check.Message, StringComparison.Ordinal);
        }

        end.Set();
        Assert.True(SpinWait.SpinUntil(() => service.CheckSearch().Verdict == "complete", TimeSpan.FromSeconds(30)));
    }

    /// <summary>Searches that came together each asked before one was late. The end of one of those questions says nothing of the others.</summary>
    [Fact]
    public void OfSeveralQuestionsToWindowsSearchThatAreLate_TheLastHasToEnd_BeforeAnotherIsAsked()
    {
        LateWindowsSearchQuestions late = new();
        TaskCompletionSource one = new();
        TaskCompletionSource another = new();
        late.Keep(one.Task, Stopwatch.StartNew());
        late.Keep(another.Task, Stopwatch.StartNew());
        FakeWindowsSearch windows = new(Idle());

        one.SetResult();
        Assert.StartsWith("no answer within ", new WindowsSearchCalls(windows, late, 30).Read().Error, StringComparison.Ordinal);
        Assert.Equal(0, windows.Reads);

        another.SetResult();
        Assert.Equal((null, 1), (new WindowsSearchCalls(windows, late, 30).Read().Error, windows.Reads));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AServiceThatDoesNotRun_IsTheAnswer_AndNothingElseIsAsked()
    {
        // Asking the catalog would start it. The session refuses every question, and the index would count.
        CountedIndex index = TwoIndexedFiles();
        FakeWindowsSearch windows = new(Idle()) { Running = false };
        using MailService service = Service(StandInSession.Create(Array.Empty<ComStoreDetail>()), index, windows);
        SearchCheckView check = service.CheckSearch();

        Assert.Equal(("stopped", "stopped", "notRunning"), (check.Verdict, check.WindowsSearch!.Condition, check.WindowsSearch.Status));
        Assert.Contains("does not run", check.Message, StringComparison.Ordinal);
        Assert.Equal((0, 0, 0), (index.Counts, windows.Asked.Count, windows.Reads));
        Assert.Null(check.Failure);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void EqualNumbers_ProveNothing_WhileWindowsSearchStandsStill()
    {
        // Paused by a person: 14 mails on both sides, and which 14 the index holds nobody knows.
        WindowsSearchReading paused = new() { Status = 1, PausedReason = 9, ItemsInIndex = 100 };
        using MailService service = Service(TwoDataFiles(), TwoIndexedFiles(), new FakeWindowsSearch(paused));
        SearchCheckView check = service.CheckSearch();

        Assert.Equal("stopped", check.Verdict);
        Assert.Contains("Equal numbers say nothing", check.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("not in the index", check.Message, StringComparison.Ordinal);
        Assert.All(check.Mailboxes!, m => Assert.Equal(("stopped", null, null, null), (m.Verdict, m.Missing, m.FoldersDiffering, m.Folders)));
    }

    // ================================================================ what kind of mailbox it is

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnImapMailbox_IsNoDataFile_ThoughOutlookSaysTheSameOfBoth()
    {
        ComConnectionModes Accounts(int? type, bool allRead = true) => new(0, new[] { new ComAccountConnection(Mail, DataFileId(Mail), 0, type) }, allRead);
        SearchCheckView Check(ComConnectionModes accounts)
        {
            IOutlookSession session = Session(
                new[] { DataFile(Mail), DataFile(Archive) },
                new Dictionary<string, StandInFolder[]>
                {
                    [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 7), Folder(Mail, "Inbox/Sub", 2) }, [DataFileId(Archive)] = new[] { Folder(Archive, "Inbox", 5) },
                },
                accounts);
            using MailService service = Service(session, TwoIndexedFiles(), new FakeWindowsSearch(Idle()));
            return service.CheckSearch();
        }

        // Three months of twenty thousand mails are here, and both sides count those three months: said beside the verdict, which is
        // about the mail that is here, as a search is.
        SearchCheckView imap = Check(Accounts(1));
        Assert.Equal(new[] { "complete", "complete" }, imap.Mailboxes!.Select(m => m.Verdict));
        Assert.Null(imap.Mailboxes![0].Obstacles);
        Assert.Contains("is an IMAP or Outlook.com mailbox", imap.Mailboxes[0].NotEstablished, StringComparison.Ordinal);
        Assert.Null(imap.Mailboxes[1].NotEstablished);
        Assert.EndsWith(
            " Outlook does not say how much of '" + Mail + "' is on this PC, so what is only on the server is not counted.", imap.Message, StringComparison.Ordinal);

        SearchCheckView pop3 = Check(Accounts(2));
        Assert.Equal("complete", pop3.Verdict);
        Assert.DoesNotContain("on the server", pop3.Message, StringComparison.Ordinal);
        SearchCheckView unread = Check(Accounts(2, allRead: false));
        Assert.Equal(new[] { "complete", "cannotJudge" }, unread.Mailboxes!.Select(m => m.Verdict));
        Assert.Contains("could not be read", Assert.Single(unread.Mailboxes![1].Obstacles!), StringComparison.Ordinal);
    }

    // ================================================================ the list of mailboxes, and the time it takes

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ADataFileOpenedAMinuteAgo_IsCompared_ThoughTheListOfMailboxesIsKept()
    {
        List<ComStoreDetail> stores = new() { DataFile(Mail) };
        Dictionary<string, StandInFolder[]> folders = new()
        {
            [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 7), Folder(Mail, "Inbox/Sub", 2) }, [DataFileId(Archive)] = new[] { Folder(Archive, "Inbox", 6) },
        };
        using MailService service = Service(Session(stores, folders), TwoIndexedFiles(), new FakeWindowsSearch(Idle()));
        Assert.Equal(new[] { "complete" }, service.CheckSearch().Mailboxes!.Select(m => m.Verdict));

        stores.Add(DataFile(Archive));
        Assert.Equal(new[] { "complete", "behind" }, service.CheckSearch().Mailboxes!.Select(m => m.Verdict));
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(1, "complete")]
    [InlineData(2, "cannotJudge")]
    public void AListOfMailboxesTheIndexOwed_IsAskedForAgain_InThisCheckAndTheNext(int failures, string first)
    {
        CountedIndex index = TwoIndexedFiles();
        index.ListFailures = failures;
        using MailService service = Service(TwoDataFiles(), index, new FakeWindowsSearch(Idle()));
        SearchCheckView check = service.CheckSearch();
        Assert.Equal(first, check.Verdict);
        Assert.Equal(failures == 2, check.Message.Contains("the index is busy", StringComparison.Ordinal));
        Assert.Equal("complete", service.CheckSearch().Verdict);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheCountOfFolders_HasATimeOfItsOwnInOutlookHealth_AndNoneInASearch_AndNamesTheEntryItIsAbout()
    {
        List<(int? Position, int BudgetMs)> calls = new();
        ComStoreDetail file = new(Mail, DataFileId(Mail), 3, false, ownName: Mail, profilePosition: 4);
        Dictionary<string, StandInFolder[]> folders = new() { [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 7) } };
        CountedIndex index = new(PrefixOf(Mail)) { Folders = { ["/" + Mail + "/Inbox"] = 7 } };
        using MailService service = Service(Session(new[] { file }, folders, calls: calls), index, new FakeWindowsSearch(Idle()));

        service.CheckSearch();
        service.CheckSearch(new SearchCheckScope());
        Assert.Equal(new int?[] { 4, 4 }, calls.Select(c => c.Position));
        Assert.InRange(calls[0].BudgetMs, 1, MailService.HealthPerStoreIndexBudgetMs);
        Assert.Equal(0, calls[1].BudgetMs);
    }

    /// <summary>
    /// Outlook answers one question at a time, so one of outlook_health without a limit keeps every tool waiting behind it for
    /// minutes when Outlook does not answer. A mailbox without a table is counted folder by folder, which is a question of its own.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void EveryQuestionOfOutlookHealth_HasALimit_AndACountHasTimeToStopByItself()
    {
        SearchWorld world = new();
        SearchWorld.Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        _ = account.Holding(world, "Inbox", 5);
        world.Servers[account.Name] = new() { ["Inbox"] = 5 };
        _ = world.DataFile("Archive").Holding(world, "Inbox", 3);
        world.GivesNoTable = m => m != account;
        using MailService service = world.Service();

        _ = service.CheckSearch();

        Assert.Equal((1, 1), (world.TablesAsked, world.ServersAsked));
        Assert.Contains("Archive", world.Counted);
        Assert.Equal(0, world.Gateway!.WithoutALimit);
        Assert.All(world.Gateway.Budgets, ms => Assert.InRange(ms, MailService.HealthProbeBudgetMs, MailService.HealthProbeBudgetMs + MailService.HealthPerStoreIndexBudgetMs));
        Assert.Contains(world.Gateway.Budgets, ms => ms > MailService.HealthProbeBudgetMs);

        // A search takes the time it needs.
        _ = service.CheckSearch(new SearchCheckScope());
        Assert.True(world.Gateway.WithoutALimit > 0);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("time", "seconds outlook_health has for it were used up")]
    [InlineData("folder", "'Projects': Outlook does not open a folder in it")]
    [InlineData("folders", "more than 10,000 folders")]
    [InlineData("count", "does not say how many mails its folder 'Inbox' holds")]
    [InlineData("index", "more than 10,000 folders")]
    public void AMailboxThatIsNotCountedWhole_SaysWhy(string what, string expected)
    {
        IOutlookSession session = StandInSession.Create(new[] { DataFile(Mail) }, s =>
        {
            s.Answering(nameof(IOutlookSession.ReadConnectionModes), _ => new ComConnectionModes(0, Array.Empty<ComAccountConnection>()));
            s.Answering(nameof(IOutlookSession.CountFolders), _ => new ComFolderCounts(
                new[] { new ComFolderCount("Inbox", "Inbox", "01", what == "count" ? null : 7) },
                allRead: what is "count" or "index", mailFound: false, timeUsedUp: what == "time",
                notRead: what == "folder" ? new[] { new ComNotRead(null, "Projects", "Outlook does not open a folder in it") } : null));
        });
        CountedIndex index = new(PrefixOf(Mail)) { Folders = { ["/" + Mail + "/Inbox"] = 7 } };
        for (int i = 0; what == "index" && i < 10_000; i++)
        {
            index.Folders["/" + Mail + "/Old/" + i.ToString(CultureInfo.InvariantCulture)] = 1;
        }

        using MailService service = Service(session, index, new FakeWindowsSearch(Idle()));
        MailboxCheckView mailbox = Assert.Single(service.CheckSearch().Mailboxes!);
        Assert.Equal("cannotJudge", mailbox.Verdict);
        Assert.Contains(expected, Assert.Single(mailbox.Obstacles!), StringComparison.Ordinal);
    }

    /// <summary>A folder as the walk asks Outlook for it, without Outlook. Public, because the walk binds late.</summary>
    public sealed class WalkedFolder
    {
        private readonly string _name;
        private readonly Action? _whenRead;

        public WalkedFolder(string name, Action? whenRead = null, params WalkedFolder[] below)
        {
            _name = name;
            _whenRead = whenRead;
            Folders = new WalkedFolders(below);
        }

        public WalkedFolders Folders { get; }

        /// <summary>Its properties are asked of the folder itself.</summary>
        public WalkedFolder PropertyAccessor => this;

        /// <summary>Name, count, whether it has folders, id, container class, whether it is hidden, and its type.</summary>
        public object[] GetProperties(object[] names)
        {
            _whenRead?.Invoke();
            return new object[] { _name, 3, Folders.Count > 0, "0" + _name, "IPF.Note", false, 1 };
        }
    }

    /// <summary>Outlook's Folders, counted from 1.</summary>
    public sealed class WalkedFolders
    {
        private readonly WalkedFolder[] _folders;

        public WalkedFolders(WalkedFolder[] folders) => _folders = folders;

        public int Count => _folders.Length;

        public WalkedFolder this[int position] => _folders[position - 1];
    }

    [Fact]
    public void TheCount_EndsBetweenTwoFolders_WhenItsTimeIsUsedUp()
    {
        ManualTime time = new();
        WalkedFolder Top(string? slow = null)
        {
            Action? Reading(string name) => name == slow ? () => time.Advance(TimeSpan.FromMilliseconds(16)) : null;
            return new("top", null, new WalkedFolder("1", Reading("1"), new WalkedFolder("2", Reading("2")), new WalkedFolder("3")), new WalkedFolder("4"));
        }

        ComFolderCounts whole = OutlookComSession.CountFrom(Top(), null, true, 100, untilMail: false, timeBudgetMs: 0);
        Assert.Equal((true, false), (whole.AllRead, whole.TimeUsedUp));
        Assert.Equal(new[] { "1", "1/2", "1/3", "4" }, whole.Folders.Select(f => f.Path));

        // The folder in which the time runs out is still counted, and none after it, on either level.
        foreach ((string slow, string[] counted) in new[] { ("1", new[] { "1" }), ("2", new[] { "1", "1/2" }) })
        {
            ComFolderCounts cut = OutlookComSession.CountFrom(Top(slow), null, true, 100, untilMail: false, timeBudgetMs: 15, time: time);
            Assert.Equal((false, true), (cut.AllRead, cut.TimeUsedUp));
            Assert.Equal(counted, cut.Folders.Select(f => f.Path));
        }

        ComFolderCounts bounded = OutlookComSession.CountFrom(Top(), "0top", true, 3, untilMail: false, timeBudgetMs: 0);
        Assert.Equal((false, false), (bounded.AllRead, bounded.TimeUsedUp));
        Assert.Equal(new[] { string.Empty, "1", "1/2" }, bounded.Folders.Select(f => f.Path));
    }

    [Fact]
    public void TheCount_SaysWhichFoldersAreSyncIssues_AndTakesNothingInThemForAMail()
    {
        WalkedFolder logs = new("logs", null, new WalkedFolder("copies", null, new WalkedFolder("of a user")));
        ComFolderCounts counts = OutlookComSession.CountFrom(
            new WalkedFolder("top", null, new WalkedFolder("1"), logs, new WalkedFolder("2")), null, true, 100, untilMail: false, timeBudgetMs: 0,
            new[] { "0LOGS" });
        Assert.Equal(
            new[] { ("1", false), ("logs", true), ("logs/copies", true), ("logs/copies/of a user", true), ("2", false) },
            counts.Folders.Select(f => (f.Path, f.IsSyncIssues)));

        // Whether there is any mail: none of theirs is opened to see, or this folder would fail for want of a table.
        ComFolderCounts any = OutlookComSession.CountFrom(new WalkedFolder("top", null, logs), null, true, 100, untilMail: true, timeBudgetMs: 0, new[] { "0logs" });
        Assert.Equal((true, false, 3), (any.AllRead, any.MailFound, any.Folders.Count));
    }

    /// <summary>Somebody else's mailbox that says nothing of its own folders, as some do. Public, because Outlook's objects bind late.</summary>
    public sealed class SharedMailbox
    {
        private static readonly byte[] SyncIssues = { 0, 0, 0, 0, 7, 7 };

        /// <summary>Every kind of folder that was asked for.</summary>
        public List<int> Asked { get; } = new();

        /// <summary>A mailbox of somebody else's on Exchange.</summary>
        public int ExchangeStoreType => 1;

        /// <summary>Asked of the mailbox itself, of the Inbox and of a folder alike.</summary>
        public SharedMailbox PropertyAccessor => this;

        /// <summary>The id of "Sync Issues".</summary>
        public string EntryID => Convert.ToHexString(SyncIssues);

        /// <summary>Only the Inbox answers, with the folders it names: Conflicts, "Sync Issues" and so on.</summary>
        public object GetProperty(string name) =>
            Asked.Count > 0 && name.EndsWith("36D81102", StringComparison.Ordinal) ? new object[] { new byte[] { 0, 0, 0, 0, 1 }, SyncIssues } : throw new COMException("not found", unchecked((int)0x8004010F));

        /// <summary>A folder by its kind, which Outlook can make where it is not there.</summary>
        public object GetDefaultFolder(int kind)
        {
            Asked.Add(kind);
            return this;
        }

        /// <summary>The session's part: a folder by its id.</summary>
        public object GetFolderFromID(string id, string storeId) => id == EntryID && storeId == "S" ? this : throw new COMException("not found", unchecked((int)0x8004010F));
    }

    [Fact]
    public void SyncIssues_IsLeftOutOfASharedMailbox_ThatSaysNothingOfItsOwnFolders()
    {
        SharedMailbox shared = new();
        Assert.Equal(shared.EntryID, Assert.Single(OutlookComSession.LeftOutOfAWholeMailbox(shared, shared, "S")));
        Assert.Equal(SpecialFolders.OlFolderInbox, Assert.Single(shared.Asked));
    }

    [Fact]
    public void TheCount_SaysWhichFolderIsTheOutbox_AndTakesNothingInItForAMail()
    {
        ComFolderCounts counts = OutlookComSession.CountFrom(
            new WalkedFolder("top", null, new WalkedFolder("1"), new WalkedFolder("to send")), null, true, 100, untilMail: false, timeBudgetMs: 0,
            outboxEntryId: "0TO SEND");
        Assert.Equal(new[] { ("1", false), ("to send", true) }, counts.Folders.Select(f => (f.Path, f.IsOutbox)));

        // It is not opened to see whether a mail is there, or this folder would fail for want of a table.
        ComFolderCounts any = OutlookComSession.CountFrom(
            new WalkedFolder("top", null, new WalkedFolder("to send")), null, true, 100, untilMail: true, timeBudgetMs: 0, outboxEntryId: "0to send");
        Assert.Equal((true, false, 1), (any.AllRead, any.MailFound, any.Folders.Count));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxWindowsSearchLeavesOut_CannotBeJudged_WhateverItsNumbers()
    {
        using MailService service = Service(TwoDataFiles(), TwoIndexedFiles(), new FakeWindowsSearch(Idle()) { InScope = false });
        SearchCheckView check = service.CheckSearch();
        Assert.Equal("cannotJudge", check.Verdict);
        Assert.All(check.Mailboxes!, m => Assert.Single(m.Obstacles!));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnIndexWithoutAnyMailbox_IsSaidOfEveryMailboxThatHoldsMail()
    {
        // As on a PC whose Windows Search leaves Outlook out: the index answers, and lists no mailbox of this user.
        using MailService service = Service(TwoDataFiles(), new CountedIndex(), new FakeWindowsSearch(Idle()));
        SearchCheckView check = service.CheckSearch();

        Assert.Null(check.Failure);
        Assert.Equal("cannotJudge", check.Verdict);
        Assert.Equal(new[] { Mail, Archive }, check.Mailboxes!.Select(m => m.Store));
        Assert.All(check.Mailboxes!, m => Assert.Contains("'" + m.Store + "'", Assert.Single(m.Obstacles!), StringComparison.Ordinal));

        // Outlook was only asked whether there is any mail, so there are no numbers to show.
        Assert.All(check.Mailboxes!, m => Assert.Equal((null, null, 0), (m.InOutlook, m.InIndex, m.FoldersCompared)));
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(true)]
    [InlineData(false)]
    public void ADataFileWithoutAMail_IsComplete_ThoughTheIndexHasNeverHeardOfIt(bool inWindowsSearchScope)
    {
        // It holds contacts, and two of them were deleted: Deleted Items is a folder for mail and still holds none.
        IOutlookSession session = Session(
            new[] { DataFile(Archive) },
            new Dictionary<string, StandInFolder[]>
            {
                [DataFileId(Archive)] = new[] { DeletedContacts(Archive, 2), Contacts(Archive, "Contacts", 40), Folder(Archive, "Inbox", 0) },
            });
        using MailService service = Service(session, new CountedIndex(PrefixOf(Mail)), new FakeWindowsSearch(Idle()) { InScope = inWindowsSearchScope });
        SearchCheckView check = service.CheckSearch();

        Assert.Equal("complete", check.Verdict);
        MailboxCheckView file = Assert.Single(check.Mailboxes!);
        Assert.Equal(("complete", 0L, 0L, null), (file.Verdict, file.InOutlook, file.InIndex, file.Obstacles));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ADataFileThatWasMoved_SaysSo_BecauseTheIndexHoldsItAtItsOldPlace()
    {
        // The index's own name for a file has a hash of its place in it: the same name, another place.
        string oldPlace = IndexSearchService.CurrentUserMapiRoot() + Archive + "($" + StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\Old\Archive.pst")).ToString("x", CultureInfo.InvariantCulture) + ")";
        CountedIndex index = new(PrefixOf(Mail), oldPlace) { Folders = { ["/" + Mail + "/Inbox"] = 7, ["/" + Mail + "/Inbox/Sub"] = 2, ["/" + Archive + "/Inbox"] = 5 } };
        using MailService service = Service(TwoDataFiles(), index, new FakeWindowsSearch(Idle()));
        SearchCheckView check = service.CheckSearch();

        Assert.Equal(new[] { "complete", "cannotJudge" }, check.Mailboxes!.Select(m => m.Verdict));
        Assert.Contains("'Archive' at another place", Assert.Single(check.Mailboxes![1].Obstacles!), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AFolderForContacts_IsNotCompared_AndIsNoLeftoverInTheIndex()
    {
        IOutlookSession session = Session(
            new[] { DataFile(Mail) },
            new Dictionary<string, StandInFolder[]> { [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 7), Contacts(Mail, "Contacts", 40) } });
        CountedIndex index = new(PrefixOf(Mail)) { Folders = { ["/" + Mail + "/Inbox"] = 7, ["/" + Mail + "/Contacts"] = 35 } };
        using MailService service = Service(session, index, new FakeWindowsSearch(Idle()));

        MailboxCheckView mailbox = Assert.Single(service.CheckSearch().Mailboxes!);
        Assert.Equal(("complete", 1, 7L, 7L), (mailbox.Verdict, mailbox.FoldersCompared, mailbox.InOutlook, mailbox.InIndex));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnIndexThatFails_IsAVerdict_NotAnException()
    {
        using MailService service = Service(TwoDataFiles(), new FailingIndex(), new FakeWindowsSearch(Idle()));
        SearchCheckView check = service.CheckSearch();
        Assert.Equal("cannotJudge", check.Verdict);
        Assert.Contains("the index is broken", check.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ACountThatFails_SaysWhichStepItWas_AndKeepsTheWholeFailure()
    {
        CountedIndex index = TwoIndexedFiles();
        index.CountFailure = new NullReferenceException("Object reference not set to an instance of an object.");
        using MailService service = Service(TwoDataFiles(), index, new FakeWindowsSearch(Idle()));
        SearchCheckView check = service.CheckSearch();
        Assert.Equal("cannotJudge", check.Verdict);
        Assert.Contains("the index's count per folder", check.Message, StringComparison.Ordinal);
        Assert.Contains(nameof(NullReferenceException), check.Message, StringComparison.Ordinal);
        Assert.Same(index.CountFailure, check.Failure);
        Assert.Equal("done", check.WindowsSearch!.Condition);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxOutlookDoesNotCount_SaysWhy_AndTheOtherIsJudged()
    {
        IOutlookSession session = Session(
            new[] { DataFile(Mail), DataFile(Archive) }, new Dictionary<string, StandInFolder[]> { [DataFileId(Archive)] = new[] { Folder(Archive, "Inbox", 5) } });
        using MailService service = Service(session, TwoIndexedFiles(), new FakeWindowsSearch(Idle()));
        SearchCheckView check = service.CheckSearch();
        Assert.Equal(new[] { "cannotJudge", "complete" }, check.Mailboxes!.Select(m => m.Verdict));
        Assert.Contains(nameof(KeyNotFoundException), Assert.Single(check.Mailboxes![0].Obstacles!), StringComparison.Ordinal);
    }

    // ================================================================ what one search covers

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASearchOfOneFolder_CountsThatFolderAndNoOther()
    {
        // The Inbox misses a mail and its subfolder does not.
        List<string?> counted = new();
        SearchCheckScope scope = new() { StoreEntryId = DataFileId(Mail), FolderEntryId = TestFolders.FolderEntryId(Mail, "Inbox/Sub") };
        using MailService service = Service(TwoDataFiles(inbox: 8, counted), TwoIndexedFiles(), new FakeWindowsSearch(Idle()));

        MailboxCheckView sub = Assert.Single(service.CheckSearch(scope).Mailboxes!);
        Assert.Equal((Mail, "complete", 1, 2L), (sub.Store, sub.Verdict, sub.FoldersCompared, sub.InOutlook));

        scope.FolderEntryId = TestFolders.FolderEntryId(Mail, "Inbox");
        MailboxCheckView below = Assert.Single(service.CheckSearch(scope).Mailboxes!);
        Assert.Equal(("behind", 2, 10L), (below.Verdict, below.FoldersCompared, below.InOutlook));

        scope.IncludeSubfolders = false;
        MailboxCheckView alone = Assert.Single(service.CheckSearch(scope).Mailboxes!);
        Assert.Equal(("behind", 1, 8L), (alone.Verdict, alone.FoldersCompared, alone.InOutlook));

        // Outlook was asked for those folders alone, and the other mailbox not at all.
        Assert.Equal(new[] { TestFolders.FolderEntryId(Mail, "Inbox/Sub"), TestFolders.FolderEntryId(Mail, "Inbox"), TestFolders.FolderEntryId(Mail, "Inbox") }, counted);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASearchOfOneMailbox_LeavesTheOthersAlone_AndAnUnknownOneIsAReason()
    {
        using MailService service = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Idle()));
        MailboxCheckView archive = Assert.Single(service.CheckSearch(new SearchCheckScope { StoreEntryId = DataFileId(Archive) }).Mailboxes!);
        Assert.Equal((Archive, "complete"), (archive.Store, archive.Verdict));

        SearchCheckView unknown = service.CheckSearch(new SearchCheckScope { StoreEntryId = "AA99" });
        Assert.Equal("cannotJudge", unknown.Verdict);
        Assert.Contains("no mailbox open", unknown.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void MailTheNewMailCheckRead_MakesUpForWhatTheIndexDoesNotHoldYet()
    {
        // Eight in the Inbox, seven in the index. The check read the eighth, and one the index holds too: six are older.
        ComSweepResult sweep = new(
            new[] { Swept("Inbox", Noon), Swept("Inbox", Noon.AddMinutes(-5)) }, foldersSwept: 1, foldersSkipped: 0);
        CountedIndex index = TwoIndexedFiles();
        index.Older["/" + Mail + "/Inbox"] = 6;
        SearchCheckScope scope = new()
        {
            StoreEntryId = DataFileId(Mail),
            NewMail = NewMailRead.Of(sweep, _ => Noon.AddMinutes(-10)),
        };
        using MailService service = Service(TwoDataFiles(inbox: 8), index, new FakeWindowsSearch(Idle()));

        // The subfolder, in which the check read nothing, goes by the index's whole count.
        MailboxCheckView mailbox = Assert.Single(service.CheckSearch(scope).Mailboxes!);
        Assert.Equal(("complete", 10L, 10L), (mailbox.Verdict, mailbox.InOutlook, mailbox.InIndex));
        Assert.Contains("SCOPE='" + PrefixOf(Mail), index.OlderAskedBy, StringComparison.OrdinalIgnoreCase);

        // Nine in the Inbox: one more than both together, and that one is missing.
        using MailService another = Service(TwoDataFiles(inbox: 9), index, new FakeWindowsSearch(Idle()));
        MailboxCheckView short1 = Assert.Single(CheckTwice(another, s => s.CheckSearch(scope)).Mailboxes!);
        Assert.Equal(("unreadableMails", 1L), (short1.Verdict, short1.Missing));
    }

    /// <summary>A mail that arrived at this moment.</summary>
    private static ComMailBrief Swept(string folder, DateTime receivedUtc) => new(
        "AB", Mail, DataFileId(Mail), folder, "inbox", "Subject", null, null, receivedUtc,
        null, null, null, null,
        folderEntryId: TestFolders.FolderEntryId(Mail, folder), folderPath: folder);

    [Fact]
    public void TheNewMailCheck_IsBelievedFromWhereItReadAFolderWhole()
    {
        string inbox = TestFolders.FolderEntryId(Mail, "Inbox"), sub = TestFolders.FolderEntryId(Mail, "Sub");
        DateTime from = Noon.AddMinutes(-10);
        NewMailRead ReadAll(params ComMailBrief[] items) => NewMailRead.Of(new ComSweepResult(items, 1, 0), _ => from);
        NewMailRead ReadSome(params ComMailBrief[] items) => NewMailRead.Of(
            new ComSweepResult(items, 1, 0, foldersStoppedEarly: new[] { inbox.ToLowerInvariant() }), _ => from);

        // From two seconds after the moment it looked back to: a mail of that very second can be on either side of it.
        NewMailRead two = ReadAll(Swept("Inbox", Noon), Swept("Inbox", Noon.AddMinutes(-1)));
        DateTime border = two.BorderUtc(new[] { inbox, sub })!.Value;
        Assert.Equal((from.AddSeconds(2), DateTimeKind.Utc), (border, border.Kind));
        Assert.Equal(2, two.CountSince(new[] { inbox }, border));

        // A folder it read nothing in, alone or filed together with one it did, is left to the index.
        Assert.Null(two.BorderUtc(new[] { sub, null }));
        Assert.Null(two.CountSince(new[] { sub }, border));
        Assert.Null(two.CountSince(new[] { inbox, sub }, border));
        Assert.Null(ReadAll().BorderUtc(new[] { inbox }));

        // Mails within a second of the border move it on, one after the other, and are then the index's to hold.
        NewMailRead crowded = ReadAll(Swept("Inbox", Noon), Swept("Inbox", from.AddSeconds(2)), Swept("Inbox", from.AddSeconds(4.5)));
        DateTime moved = crowded.BorderUtc(new[] { inbox })!.Value;
        Assert.Equal(from.AddSeconds(6), moved);
        Assert.Equal(1, crowded.CountSince(new[] { inbox }, moved));

        // Stopped before its last mail, at its limit or in time, newest first: whole only after the oldest it read.
        NewMailRead capped = ReadSome(Swept("Inbox", Noon), Swept("Inbox", Noon.AddMinutes(-1)));
        Assert.Equal(1, capped.CountSince(new[] { inbox }, capped.BorderUtc(new[] { inbox })!.Value));
    }

    private sealed class FailingIndex : IIndexClient
    {
        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
            => throw new InvalidOperationException("the index is broken");
    }

    // ================================================================ Exchange

    /// <summary>The shared mailbox and the Online Archive as Outlook lists them: "not cached" of both, though the first is on this PC and in the index.</summary>
    private static readonly ComStoreDetail Mailbox = new(Mail, "AA10", 0, true, mappingSignatureHex: SearchWorld.SignatureOf("1a2b")),
        Shared = new("Sales", "AA20", 1, false), OnlineArchive = new("Online Archive", "AA30", 1, false);

    private static readonly Dictionary<string, StandInFolder[]> ExchangeFolders = new()
    {
        ["AA10"] = new[] { Folder(Mail, "Inbox", 3) },
        ["AA20"] = new[] { Folder("Sales", "Inbox", 4), Folder("Sales", "Inbox/2026", 2), Contacts("Sales", "Calendar", 9) },
        ["AA30"] = new[] { Folder("Online Archive", "Inbox", 6) },
    };

    private static IOutlookSession Exchange(int mode) => Session(
        new[] { Mailbox, Shared, OnlineArchive }, ExchangeFolders, new ComConnectionModes(mode, new[] { new ComAccountConnection(Mail, "AA10", mode) }));

    private static CountedIndex ExchangeIndex() => new(IndexSearchService.CurrentUserMapiRoot() + Mail + "($1a2b)")
    {
        Folders = { ["/" + Mail + "/Inbox"] = 3, ["/" + Mail + "/Sales/Inbox"] = 4, ["/" + Mail + "/Sales/2026"] = 2 },
    };

    private static MailboxOfflinePeriods Policy(int months, bool sharedKeptWhole = false) => new(Array.Empty<ProfileRegistryEntry>(), months, 0, sharedKeptWhole);

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnExchangeMailboxAndItsSharedOne_AreCompared_AndTheOneNotKeptHereIsRefusedByName()
    {
        using MailService service = Service(Exchange(700), ExchangeIndex(), new FakeWindowsSearch(Idle()), Policy(0));
        SearchCheckView check = service.CheckSearch();

        Assert.Equal(new[] { "complete", "complete", "cannotJudge" }, check.Mailboxes!.Select(m => m.Verdict));
        Assert.Equal((6L, 6L), (check.Mailboxes![1].InOutlook, check.Mailboxes[1].InIndex));
        Assert.Contains("'Online Archive'", Assert.Single(check.Mailboxes[2].Obstacles!), StringComparison.Ordinal);

        // What Outlook does not tell - whether it has finished downloading - is said, not guessed.
        Assert.NotNull(check.Mailboxes[0].NotEstablished);

        // The account alone: the shared mailbox's folders are filed below it in the index and are still not its own. The
        // sentence says what was compared, and names what was not.
        SearchCheckView alone = service.CheckSearch(new SearchCheckScope { StoreEntryId = "AA10" });
        MailboxCheckView account = Assert.Single(alone.Mailboxes!);
        Assert.Equal(("complete", 3L, 3L), (account.Verdict, account.InOutlook, account.InIndex));
        Assert.Contains("in Outlook on this PC", alone.Message, StringComparison.Ordinal);
        Assert.Contains("Not checked: whether Outlook has everything of '" + Mail + "' from the server.", alone.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void APop3AccountBesideExchange_SaysNothingAboutASharedMailbox()
    {
        // It has no offline period of its own, so its address is in no section: that is not "could not be read".
        ComConnectionModes connection = new(700, new[]
        {
            new ComAccountConnection(Mail, "AA10", 700, 0), new ComAccountConnection("bob@example.com", "AA90", 0, 2), new ComAccountConnection("carol@example.com", "AA91", 0),
        });
        MailboxOfflinePeriods periods = new(new[] { Section("a", Mail, 0, 0) }, null, null, sharedKeptWhole: false);
        using MailService service = Service(Session(new[] { Mailbox, Shared }, ExchangeFolders, connection), ExchangeIndex(), new FakeWindowsSearch(Idle()), periods);
        Assert.Equal(new[] { "complete", "complete" }, service.CheckSearch().Mailboxes!.Select(m => m.Verdict));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AFolderOfASharedMailbox_IsComparedWithItsNamesakes_BecauseTheIndexFilesThemTogether()
    {
        // Ten in A/2025 and three in B/2025, and the index holds ten of the thirteen under the one name it has for both.
        Dictionary<string, StandInFolder[]> folders = new(ExchangeFolders)
        {
            ["AA20"] = new[] { Folder("Sales", "Inbox", 4), Folder("Sales", "A", 0), Folder("Sales", "A/2025", 10), Folder("Sales", "B", 0), Folder("Sales", "B/2025", 3) },
        };
        CountedIndex index = new(IndexSearchService.CurrentUserMapiRoot() + Mail + "($1a2b)")
        {
            Folders = { ["/" + Mail + "/Inbox"] = 3, ["/" + Mail + "/Sales/Inbox"] = 4, ["/" + Mail + "/Sales/2025"] = 10 },
        };
        ComConnectionModes connection = new(700, new[] { new ComAccountConnection(Mail, "AA10", 700) });
        using MailService service = Service(Session(new[] { Mailbox, Shared }, folders, connection), index, new FakeWindowsSearch(Idle()), Policy(0));
        SearchCheckScope one = new() { StoreEntryId = "AA20", FolderEntryId = TestFolders.FolderEntryId("Sales", "A/2025") };

        MailboxCheckView short3 = Assert.Single(service.CheckSearch(one).Mailboxes!);
        Assert.Equal(("behind", 1, 13L, 10L, 3L), (short3.Verdict, short3.FoldersCompared, short3.InOutlook, short3.InIndex, short3.Missing));
        index.Folders["/" + Mail + "/Sales/2025"] = 13;
        Assert.Equal("complete", Assert.Single(service.CheckSearch(one).Mailboxes!).Verdict);

        // With what is below it, and nothing else of the mailbox.
        one.FolderEntryId = TestFolders.FolderEntryId("Sales", "A");
        MailboxCheckView below = Assert.Single(service.CheckSearch(one).Mailboxes!);
        Assert.Equal(("complete", 2, 13L), (below.Verdict, below.FoldersCompared, below.InOutlook));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxReadFromTheServer_AndANewOneTheIndexDoesNotHoldYet_EachSayTheirOwnReason_AndEmptyOnesNone()
    {
        ComStoreDetail[] stores =
        {
            new("bob@example.com", "AA40", 0, false), new("carol@example.com", "AA50", 0, true),
            new("dave@example.com", "AA60", 0, false), new("erin@example.com", "AA70", 0, true), OnlineArchive,
        };
        Dictionary<string, StandInFolder[]> folders = new()
        {
            ["AA40"] = new[] { Folder("bob", "Inbox", 3) }, ["AA50"] = new[] { Folder("carol", "Drafts", 0), Folder("carol", "Inbox", 5) },
            ["AA60"] = new[] { Folder("dave", "Inbox", 0) }, ["AA70"] = new[] { Folder("erin", "Inbox", 0) }, ["AA30"] = new[] { Folder("Online Archive", "Inbox", 0) },
        };
        ComConnectionModes connected = new(700, stores.Take(4).Select(s => new ComAccountConnection(s.DisplayName, s.StoreId, 700)).ToList());
        using MailService service = Service(Session(stores, folders, connected), ExchangeIndex(), new FakeWindowsSearch(Idle()), Policy(0));

        IReadOnlyList<MailboxCheckView> checkedOnes = service.CheckSearch().Mailboxes!;
        Assert.Equal(new[] { "cannotJudge", "cannotJudge", "complete", "cannotJudge", "cannotJudge" }, checkedOnes.Select(m => m.Verdict));
        Assert.Contains("'bob@example.com' is not kept on this PC", Assert.Single(checkedOnes[0].Obstacles!), StringComparison.Ordinal);
        Assert.Contains("Windows Search has not taken it into the index yet", Assert.Single(checkedOnes[1].Obstacles!), StringComparison.Ordinal);

        // The server itself says that there is nothing. Of the two that are kept here, or may be, the mail can still be on its way.
        Assert.Equal((0L, 0L, null), (checkedOnes[2].InOutlook, checkedOnes[2].InIndex, checkedOnes[2].Obstacles));
        Assert.All(checkedOnes.Skip(3), m => Assert.Contains("Outlook holds no mail of '" + m.Store + "' on this PC", Assert.Single(m.Obstacles!), StringComparison.Ordinal));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnOnlineArchive_IsAskedForMailUntilOneIsFound_AndADataFileTheIndexDoesNotHoldEachTime()
    {
        (int Calls, string Verdicts) Checks(ComStoreDetail store, params long[] mails)
        {
            List<string?> counted = new();
            Dictionary<string, StandInFolder[]> folders = new();
            using MailService service = Service(Session(new[] { store }, folders, counted: counted), ExchangeIndex(), new FakeWindowsSearch(Idle()), Policy(0));
            List<string> verdicts = new();
            foreach (long inbox in mails)
            {
                folders[store.StoreId] = new[] { Folder(store.DisplayName, "Inbox", inbox) };
                verdicts.Add(service.CheckSearch().Verdict);
            }

            return (counted.Count, string.Join(", ", verdicts));
        }

        // Its folders are read from the server, and that it holds mail does not change from one search to the next.
        Assert.Equal((2, "cannotJudge, cannotJudge, cannotJudge, cannotJudge"), Checks(OnlineArchive, 0, 6, 6, 6));

        // A data file is on this PC, so it is asked again, and emptying it helps at once.
        Assert.Equal((3, "cannotJudge, cannotJudge, complete"), Checks(DataFile(Archive), 6, 6, 0));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnEmptyFolder_IsComplete_InAnExchangeMailboxThatHasMail_AndNotInOneWithoutAny()
    {
        foreach (long inInbox in new long[] { 3, 0 })
        {
            Dictionary<string, StandInFolder[]> folders = new() { ["AA10"] = new[] { Folder(Mail, "Drafts", 0), Folder(Mail, "Inbox", inInbox) } };
            ComConnectionModes connection = new(700, new[] { new ComAccountConnection(Mail, "AA10", 700) });
            CountedIndex index = new(IndexSearchService.CurrentUserMapiRoot() + Mail + "($1a2b)") { Folders = { ["/" + Mail + "/Inbox"] = 3 } };
            using MailService service = Service(Session(new[] { Mailbox }, folders, connection), index, new FakeWindowsSearch(Idle()), Policy(0));
            SearchCheckScope drafts = new() { StoreEntryId = "AA10", FolderEntryId = TestFolders.FolderEntryId(Mail, "Drafts") };
            Assert.Equal(inInbox == 3 ? "complete" : "cannotJudge", Assert.Single(service.CheckSearch(drafts).Mailboxes!).Verdict);
        }
    }

    /// <summary>
    /// One mailbox is an account of its own and, listed first and by another name, a shared mailbox of another account. Outlook
    /// gives the two entries one StoreID and top folders of one provider. The index holds the mailbox in both places, and under
    /// the shared name 59 mails where Outlook has 3: 48 filed under no folder, and the rest in folders that are gone, but for
    /// three.
    /// </summary>
    private static MailService ListedTwice(bool ownPlaceInTheIndex, WindowsSearchReading windows)
    {
        string top = TestFolders.RootEntryId("info");
        ComStoreDetail[] stores =
        {
            new("Info", "AA80", 1, false, rootFolderEntryId: top), Mailbox,
            new("info@example.com", "AA80", 4, true, mappingSignatureHex: SearchWorld.SignatureOf("3c4d"), rootFolderEntryId: top),
        };
        Dictionary<string, StandInFolder[]> folders = new()
        {
            ["AA10"] = new[] { Folder(Mail, "Inbox", 3) },
            ["AA80"] = new[] { Folder("info", "Deleted Items", 3), Folder("info", "Inbox", 0), Contacts("info", "Calendar", 57) },
        };
        List<string> places = new() { IndexSearchService.CurrentUserMapiRoot() + Mail + "($1a2b)" };
        CountedIndex index;
        if (ownPlaceInTheIndex)
        {
            places.Add(IndexSearchService.CurrentUserMapiRoot() + "info@example.com($3c4d)");
            index = new CountedIndex(places.ToArray()) { Folders = { ["/info@example.com/Deleted Items"] = 3, ["/info@example.com/Calendar"] = 57 } };
        }
        else
        {
            index = new CountedIndex(places.ToArray());
        }

        index.Folders["/" + Mail + "/Inbox"] = 3;
        index.Folders["/" + Mail + "/Info"] = 48;
        index.Folders["/" + Mail + "/Info/Gone"] = 8;
        index.Folders["/" + Mail + "/Info/Deleted Items"] = 3;
        ComConnectionModes connected = new(700, stores.Skip(1).Select(s => new ComAccountConnection(s.DisplayName, s.StoreId, 700)).ToList());
        return Service(Session(stores, folders, connected), index, new FakeWindowsSearch(windows), Policy(0));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxOutlookListsTwice_IsJudgedOnce_AgainstItsOwnPlaceInTheIndex()
    {
        using MailService service = ListedTwice(ownPlaceInTheIndex: true, Busy());
        SearchCheckView check = service.CheckSearch();

        Assert.Equal(
            new (string, string, long?, long?, long?)[] { (Mail, "complete", 3, 3, null), ("info@example.com", "complete", 3, 3, null) },
            check.Mailboxes!.Select(m => (m.Store, m.Verdict, m.InOutlook, m.InIndex, m.Leftover)));
        Assert.Equal("complete", check.Verdict);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void WhenTheIndexHoldsItOnlyAsASharedMailbox_ThatPlaceCounts_AndLeftoversOfFoldersThatAreGoneHideNothing()
    {
        using MailService service = ListedTwice(ownPlaceInTheIndex: false, Busy());
        SearchCheckView check = service.CheckSearch();

        MailboxCheckView info = Assert.Single(check.Mailboxes!, m => m.Store == "info@example.com");

        // The 48 at the top of the mailbox are blank entries, which no mail stands behind; the 8 of a folder that is gone are left over.
        Assert.Equal(("complete", 3L, 11L, null, 8L), (info.Verdict, info.InOutlook, info.InIndex, info.Missing, info.Leftover));
        Assert.Null(info.Obstacles);
        Assert.Equal("complete", check.Verdict);
        Assert.Contains("8 entries", check.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void MoreInTheIndexThanInOutlook_IsNeverCalledBehind_HoweverBusyWindowsSearchIs()
    {
        CountedIndex index = TwoIndexedFiles();
        index.Folders["/" + Archive + "/Inbox"] = 59;
        using MailService service = Service(TwoDataFiles(), index, new FakeWindowsSearch(Busy()));
        SearchCheckView check = service.CheckSearch();

        Assert.Equal("moreInIndex", check.Verdict);
        MailboxCheckView archive = check.Mailboxes![1];
        Assert.Equal((5L, 59L, null, 54L), (archive.InOutlook, archive.InIndex, archive.Missing, archive.Leftover));
        Assert.Equal("Inbox", Assert.Single(archive.Folders!).Folder);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASharedMailboxOfWhichTheIndexHoldsOnlyTheCalendar_IsNotCalledUnreadable()
    {
        CountedIndex index = new(IndexSearchService.CurrentUserMapiRoot() + Mail + "($1a2b)")
        {
            Folders = { ["/" + Mail + "/Inbox"] = 3, ["/" + Mail + "/Sales/Calendar"] = 9 },
        };
        using MailService service = Service(Exchange(700), index, new FakeWindowsSearch(Idle()), Policy(0));
        SearchCheckScope inbox = new() { StoreEntryId = "AA20", FolderEntryId = TestFolders.FolderEntryId("Sales", "Inbox") };

        SearchCheckView check = CheckTwice(service);
        Assert.Equal(new[] { "complete", "cannotJudge", "cannotJudge" }, check.Mailboxes!.Select(m => m.Verdict));
        MailboxCheckView folder = Assert.Single(service.CheckSearch(inbox).Mailboxes!);
        Assert.All(new[] { check.Mailboxes![1], folder }, m => Assert.Contains("The index holds nothing of 'Sales'", Assert.Single(m.Obstacles!), StringComparison.Ordinal));

        // A folder the index misses of a shared mailbox it does hold is a difference like any other.
        index.Folders["/" + Mail + "/Sales/2026"] = 2;
        inbox.IncludeSubfolders = false;
        Assert.Equal("behind", Assert.Single(service.CheckSearch(inbox).Mailboxes!).Verdict);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASharedMailboxFiledUnderTwoAccounts_CannotBeToldApart()
    {
        CountedIndex index = new(IndexSearchService.CurrentUserMapiRoot() + Mail + "($1a2b)", IndexSearchService.CurrentUserMapiRoot() + "bob@example.com($3c4d)")
        {
            Folders = { ["/" + Mail + "/Sales/Inbox"] = 4, ["/bob@example.com/Sales/Inbox"] = 4 },
        };
        ComStoreDetail bob = new("bob@example.com", "AA11", 0, true, mappingSignatureHex: SearchWorld.SignatureOf("3c4d"));
        Dictionary<string, StandInFolder[]> folders = new(ExchangeFolders) { ["AA11"] = new[] { Folder("bob@example.com", "Inbox", 0) } };
        IOutlookSession twoAccounts = Session(
            new[] { Mailbox, bob, Shared }, folders,
            new ComConnectionModes(700, new[] { new ComAccountConnection(Mail, "AA10", 700), new ComAccountConnection("bob@example.com", "AA11", 700) }));
        using MailService service = Service(twoAccounts, index, new FakeWindowsSearch(Idle()), Policy(0));
        MailboxCheckView shared = Assert.Single(service.CheckSearch(new SearchCheckScope { StoreEntryId = "AA20" }).Mailboxes!);
        Assert.Contains("cannot tell the mail of 'Sales'", Assert.Single(shared.Obstacles!), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxKeptInPart_OrOfAnUnknownPeriod_CannotBeJudged()
    {
        using MailService partly = Service(Exchange(700), ExchangeIndex(), new FakeWindowsSearch(Idle()), Policy(12));
        Assert.All(partly.CheckSearch().Mailboxes!, m => Assert.Equal("cannotJudge", m.Verdict));

        using MailService unknown = Service(Exchange(700), ExchangeIndex(), new FakeWindowsSearch(Idle()), periods: null);
        Assert.All(unknown.CheckSearch().Mailboxes!, m => Assert.Equal("cannotJudge", m.Verdict));
    }

    /// <summary>
    /// The numbers of the mail that is here say whether a search finds all of it, and the report says that later mail is in neither. A shared
    /// mailbox goes by the connection of the profile.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxOutlookIsNotConnectedFor_IsComparedByWhatIsHere()
    {
        using MailService offline = Service(Exchange(200), ExchangeIndex(), new FakeWindowsSearch(Idle()), Policy(0));
        SearchCheckView check = offline.CheckSearch();
        Assert.Equal(new[] { "complete", "complete", "cannotJudge" }, check.Mailboxes!.Select(m => m.Verdict));
        Assert.EndsWith(
            " Outlook is not connected for '" + Mail + "' and 'Sales', so mail that came in later is not here and is not counted.", check.Message, StringComparison.Ordinal);
    }

    private static ProfileRegistryEntry Section(string key, string address, int months, int days) => new(key, new Dictionary<string, object?>
    {
        ["001f6641"] = Encoding.Unicode.GetBytes(address + "\0"),
        [AccountCachedMode.MonthsValueName] = AccountCachedMode.EncodeLong(months),
        [AccountCachedMode.DaysValueName] = AccountCachedMode.EncodeLong(days),
    });

    [Fact]
    public void TheOfflinePeriod_IsTheAccountsOwn_UnlessAPolicySetsOne_AndASharedMailboxFollowsEveryAccount()
    {
        ProfileRegistryEntry[] sections = { Section("a", Mail, 0, 0), Section("b", "bob@example.com", 12, 0) };
        MailboxOfflinePeriods own = new(sections, null, null, sharedKeptWhole: false);
        Assert.True(own.KeepsAllMail(Mail));
        Assert.False(own.KeepsAllMail("bob@example.com"));
        Assert.Null(own.KeepsAllMail("carol@example.com"));
        Assert.Null(own.KeepsAllMail(null));
        Assert.True(own.SharedMailboxKeepsAllMail(new[] { Mail }));
        Assert.False(own.SharedMailboxKeepsAllMail(new[] { Mail, "bob@example.com" }));
        Assert.Null(own.SharedMailboxKeepsAllMail(new[] { Mail, "carol@example.com" }));
        Assert.Null(own.SharedMailboxKeepsAllMail(Array.Empty<string?>()));

        Assert.False(new MailboxOfflinePeriods(sections, 0, 14, false).KeepsAllMail(Mail));
        Assert.True(new MailboxOfflinePeriods(sections, 12, null, true).SharedMailboxKeepsAllMail(new[] { Mail }));

        // Two sections claim the address: neither is believed.
        Assert.Null(new MailboxOfflinePeriods(new[] { sections[0], Section("c", Mail, 12, 0) }, null, null, false).KeepsAllMail(Mail));
    }

    /// <summary>An account that keeps a year of its mail: a cloud policy comes before a group policy, and the user's own setting is for accounts added later.</summary>
    [Theory]
    [InlineData(null, null, null, false)]
    [InlineData(null, null, 0, false)]
    [InlineData(0, null, null, true)]
    [InlineData(null, 0, null, true)]
    [InlineData(0, 6, null, true)]
    [InlineData(6, 0, null, false)]
    public void TheOfflinePeriod_IsTheStrongestPolicys(int? cloud, int? group, int? user, bool all)
    {
        OfficeSettingKeys keys = CachedModeSettings.Keys();
        FakeRegistry store = new();
        foreach ((string key, int? months) in new[] { (keys.CloudPolicy, cloud), (keys.GroupPolicy, group), (keys.User, user) })
        {
            if (months.HasValue)
            {
                store.Set(key, CachedModeSettings.SyncWindowSetting, months.Value);
            }
        }

        MailboxOfflinePeriods periods = MailboxOfflinePeriods.From(new[] { Section("a", Mail, 12, 0) }, store.TryReadNumber);

        Assert.Equal(all, periods.KeepsAllMail(Mail));
        Assert.Equal(cloud.HasValue || group.HasValue, periods.SetByPolicy);
    }

    // ================================================================ the lookup, and what crosses to the Outlook helper

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheLookup_ReadsTheWholeFolderPageByPage_AndNamesTheMailTheIndexMisses()
    {
        string inbox = TestFolders.FolderEntryId(Mail, "Inbox");
        ComFolderRow[] mails =
        {
            new("01", "Offer", "IPM.Note", 100, Noon, Noon), new("02", "Damaged", "IPM.Note", 300, Noon, Noon), new("03", "Minutes", "IPM.Note", 50, Noon, Noon),
        };
        CountedIndex index = TwoIndexedFiles();
        index.Rows.AddRange(new[] { ("Offer", 100L), ("Minutes", 50L) });
        using MailService service = Service(
            Session(
                new[] { DataFile(Mail) }, new Dictionary<string, StandInFolder[]> { [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 3) } },
                rows: new Dictionary<string, ComFolderRow[]> { [inbox] = mails }),
            index, new FakeWindowsSearch(Idle()));

        MissingMailsView found = service.FindMissingMails(TestFolders.FolderId(Mail, "Inbox"));

        Assert.Equal(("Inbox", Mail, 3, 2, 0), (found.Folder, found.Store, found.InOutlook, found.InIndex, found.Leftovers));
        MissingMailView missing = Assert.Single(found.Missing);
        Assert.Equal(("02", "Damaged", 300L), (missing.EntryId, missing.Subject, missing.SizeBytes!.Value));
        Assert.Contains("'/" + Mail + "/Inbox'", index.RowsAskedOf, StringComparison.Ordinal);
        Assert.Contains("SCOPE='" + PrefixOf(Mail), index.RowsAskedOf, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(1, 6)]
    [InlineData(2, 7)]
    public void AFolderThatShiftsBetweenTwoPages_IsReadAgainOnce_AndNoMailIsEverNamedForBeingReadTwice(int shifts, int calls)
    {
        // Two equal mails need two entries in the index, so a mail that was read twice would be named as missing.
        ComFolderRow Of(string id) => new(id, "Mail " + id, "IPM.Note", 100, Noon, Noon);
        ComFolderRow[] mails = { Of("1"), Of("2"), Of("3"), Of("4") };
        CountedIndex index = TwoIndexedFiles();
        index.Rows.AddRange(mails.Select(m => (m.Subject!, 100L)));
        List<int> asked = new();
        using MailService service = Service(
            Session(
                new[] { DataFile(Mail) }, new Dictionary<string, StandInFolder[]> { [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 4) } },
                page: (_, skip) =>
                {
                    // Before a later page is read, a mail has come in at the top and pushed every row one place down.
                    asked.Add(skip);
                    bool shifted = skip > 0 && asked.Count(s => s > 0) <= shifts;
                    return Page(shifted ? mails.Prepend(Of("0")).ToArray() : mails, skip);
                }),
            index, new FakeWindowsSearch(Idle()));

        MissingMailsView found = service.FindMissingMails(TestFolders.FolderId(Mail, "Inbox"));

        Assert.Empty(found.Missing);
        Assert.Equal((4, 4, 0), (found.InOutlook, found.InIndex, found.Leftovers));
        Assert.Equal((2, calls), (asked.Count(s => s == 0), asked.Count));
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(true)]
    [InlineData(false)]
    public void AMailThatGoesBetweenTwoPages_HidesNoOther_AndAFolderThatNeverStandsStillIsNotCompared(bool standsStill)
    {
        // The first mail goes once the first page was read, and every row after it moves one place up.
        ComFolderRow Of(string id) => new(id, "Mail " + id, "IPM.Note", 100, Noon, Noon);
        List<ComFolderRow> mails = Enumerable.Range(1, 12).Select(i => Of(i.ToString(System.Globalization.CultureInfo.InvariantCulture))).ToList();
        CountedIndex index = TwoIndexedFiles();
        index.Rows.AddRange(mails.Select(m => (m.Subject!, 100L)));
        int gone = 0;
        using MailService service = Service(
            Session(
                new[] { DataFile(Mail) }, new Dictionary<string, StandInFolder[]> { [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 12) } },
                page: (_, skip) =>
                {
                    if (skip > 0 && (gone == 0 || !standsStill))
                    {
                        mails.RemoveAt(0);
                        gone++;
                    }

                    return Page(mails.ToArray(), skip);
                }),
            index, new FakeWindowsSearch(Idle()));

        if (standsStill)
        {
            MissingMailsView found = service.FindMissingMails(TestFolders.FolderId(Mail, "Inbox"));
            Assert.Empty(found.Missing);
            Assert.Equal((11, "Mail 1"), (found.InOutlook, Assert.Single(found.LeftoverEntries).Subject));
        }
        else
        {
            // Read twice, and mail went each time: an entry whose mail was passed over would look like one that is left over.
            Assert.Contains("each time", Assert.Throws<InvalidOperationException>(() => service.FindMissingMails(TestFolders.FolderId(Mail, "Inbox"))).Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void WhatTheCheckReadsFromOutlook_CrossesToTheServerUnchanged()
    {
        ComConnectionModes modes = RoundTrip(new ComConnectionModes(700, new[] { new ComAccountConnection(Mail, "AA10", 400, 1), new ComAccountConnection(null, null, null) }, allRead: false));
        Assert.Equal((700, false), (modes.ProfileMode, modes.AllRead));
        Assert.Equal(
            new[] { (Mail, "AA10", (int?)400, (int?)1), (null, null, null, null) },
            modes.Accounts.Select(a => (a.SmtpAddress, a.DeliveryStoreEntryId, a.Mode, a.AccountType)));

        ComFolderRows rows = RoundTrip(new ComFolderRows(
            new[] { new ComFolderRow("01", "Offer", "IPM.Note", 5_000_000_000, Noon, null), new ComFolderRow("02", null, null, null, null, Noon) }, more: true));
        Assert.True(rows.More);
        Assert.Equal(
            new[] { ("01", "Offer", "IPM.Note", (long?)5_000_000_000, (DateTime?)Noon, (DateTime?)null), ("02", null, null, null, null, Noon) },
            rows.Rows.Select(r => (r.EntryId, r.Subject, r.MessageClass, r.Size, r.ReceivedUtc, r.ModifiedUtc)));
        Assert.Equal(DateTimeKind.Utc, rows.Rows[0].ReceivedUtc!.Value.Kind);

        ComFolderCounts counts = RoundTrip(new ComFolderCounts(new[] { new ComFolderCount("Contacts/Old", "Old", "01", null, isMailFolder: false, isSyncIssues: true, isOutbox: true) }, allRead: false, mailFound: true, timeUsedUp: true,
            notRead: new[] { new ComNotRead(null, "Projects", "it did not open") }));
        Assert.Equal((false, true, true), (counts.AllRead, counts.MailFound, counts.TimeUsedUp));
        Assert.Equal(("Projects", "it did not open"), counts.NotRead.Select(n => (n.FolderPath, n.Reason)).Single());
        ComFolderCount old = Assert.Single(counts.Folders);
        Assert.Equal(
            ("Contacts/Old", "Old", "01", null, false, true, true), (old.Path, old.Name, old.EntryId, old.Items, old.IsMailFolder, old.IsSyncIssues, old.IsOutbox));
    }

    [Fact]
    public void AFullPageOfTheLongestRows_FitsOneMessageToTheOutlookHelper()
    {
        // Every text at the table's limit, in characters that are escaped, and numbers and dates of the greatest length.
        string text = new('\u4E00', OutlookComSession.TableTextLimit);
        DateTime last = DateTime.SpecifyKind(DateTime.MaxValue, DateTimeKind.Utc);
        ComFolderRow longest = new(text, text, text, long.MinValue, last, last);
        long counted = OutlookComSession.EncodedRowByteCeiling(longest);
        int sent = JsonSerializer.SerializeToUtf8Bytes(longest, ComHostProtocol.Json).Length + 1;
        Assert.True(sent <= counted, sent + " bytes sent, " + counted + " counted");

        // A page ends after the read of the table that reaches the budget, so it is over by one such read at most.
        Assert.True(
            OutlookComSession.SweepBodyBytesBudget + (OutlookComSession.TableRowsPerCall * counted) < ComHostProtocol.MaxFrameBytes, counted + " bytes a row");
    }

    private static T RoundTrip<T>(T value) => JsonSerializer.Deserialize<T>(JsonSerializer.Serialize(value, ComHostProtocol.Json), ComHostProtocol.Json)!;
}
