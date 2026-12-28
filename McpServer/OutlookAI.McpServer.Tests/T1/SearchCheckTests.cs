using System.Globalization;
using System.Text;
using System.Text.Json;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The search check through the service (question 260): Outlook's folder walk, the index's one count statement and
/// Windows Search's own state brought together, over a profile of two data files or an Exchange mailbox with a shared one.
/// </summary>
public sealed class SearchCheckTests
{
    private const string Mail = "alice@example.com", Archive = "Archive";

    private static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);

    private static string DataFileId(string name) => Convert.ToHexString(TestFolders.PstStoreEntryId(@"C:\Data\" + name + ".pst"));

    /// <summary>A data file as Outlook lists it: its own name is what ties it to the index, together with the hash of its ID.</summary>
    private static ComStoreDetail DataFile(string name) => new(name, DataFileId(name), 3, false, ownName: name);

    /// <summary>The store's place in the index: its name and the hash of its ID, as Windows Search writes it.</summary>
    private static string PrefixOf(string name) => IndexSearchService.CurrentUserMapiRoot() + name + "($"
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
                return (older ? Older : Folders).Select(f => Columns(("SYSTEM.ITEMFOLDERPATHDISPLAY", f.Key), (WsSqlBuilder.FolderCountColumn, f.Value))).ToList();
            }

            if (sql.Contains("DIRECTORY=", StringComparison.Ordinal))
            {
                return IndexRows.Urls(_prefixes);
            }

            if (sql.Contains("System.DateModified", StringComparison.Ordinal))
            {
                RowsAskedOf = sql;
                return Rows.Select(r => Columns(
                    ("SYSTEM.SUBJECT", r.Subject), ("SYSTEM.SIZE", (decimal)r.Size), ("SYSTEM.MESSAGE.DATERECEIVED", Noon), ("SYSTEM.DATEMODIFIED", Noon))).ToList();
            }

            return base.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
        }

        private static IReadOnlyDictionary<string, object?> Columns(params (string Name, object? Value)[] columns)
            => columns.ToDictionary(c => c.Name, c => c.Value, StringComparer.OrdinalIgnoreCase);
    }

    private sealed class FakeWindowsSearch : IWindowsSearch
    {
        private readonly Queue<WindowsSearchReading> _next;

        internal FakeWindowsSearch(params WindowsSearchReading[] readings) => _next = new(readings);

        internal bool? InScope { get; set; } = true;

        internal List<string> Asked { get; } = new();

        public WindowsSearchReading Read() => _next.Count > 1 ? _next.Dequeue() : _next.Peek();

        public bool? Indexes(string url)
        {
            Asked.Add(url);
            return InScope;
        }
    }

    private static WindowsSearchReading Idle() => new() { Status = 0, ItemsInIndex = 100, Patience = TimeSpan.FromMinutes(1) };

    private static WindowsSearchReading Busy() => new() { Status = 5, Waiting = 40, ItemsInIndex = 100, Patience = TimeSpan.FromMinutes(1) };

    /// <summary>A folder as Outlook has it. A contacts folder is not for mail, and Deleted Items is, though it can hold nothing but contacts.</summary>
    private sealed record StandInFolder(string Path, string EntryId, long Items, bool ForMail, bool HasMail);

    private static StandInFolder Folder(string store, string path, long items) => new(path, TestFolders.FolderEntryId(store, path), items, true, items > 0);

    private static StandInFolder Contacts(string store, string path, long items) => Folder(store, path, items) with { ForMail = false, HasMail = false };

    private static StandInFolder DeletedContacts(string store, long items) => Folder(store, "Deleted Items", items) with { HasMail = false };

    private static IOutlookSession Session(
        IReadOnlyList<ComStoreDetail> stores, IReadOnlyDictionary<string, StandInFolder[]> folders, ComConnectionModes? connection = null,
        IReadOnlyDictionary<string, ComFolderRow[]>? rows = null, List<string?>? counted = null)
    {
        return StandInSession.Create(stores, null, s =>
        {
            s.Answering(nameof(IOutlookSession.CountFolders), args =>
            {
                counted?.Add((string?)args![1]);
                return Count(folders[(string)args![0]!], (string?)args[1], (bool)args[2]!, (bool)args[4]!);
            });
            s.Answering(nameof(IOutlookSession.TryDescribeFolder), args => TestFolders.Describe(args, stores[0].StoreId));
            if (connection != null)
            {
                s.Answering(nameof(IOutlookSession.ReadConnectionModes), _ => connection);
            }

            if (rows != null)
            {
                s.Answering(nameof(IOutlookSession.ReadFolderRows), args =>
                {
                    // One row at a time, so a folder of two needs a second call.
                    ComFolderRow[] all = rows[(string)args![0]!];
                    int skip = (int)args[2]!;
                    return new ComFolderRows(all.Skip(skip).Take(1).ToList(), all.Length > skip + 1);
                });
            }
        });
    }

    /// <summary>
    /// What Outlook answers to a count: a whole store, or one folder with or without what is below it, by paths from
    /// there; or, asked whether there is any mail, the folders up to the first that has one.
    /// </summary>
    private static ComFolderCounts Count(StandInFolder[] folders, string? folderEntryId, bool below, bool untilMail)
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
        => new(new DirectGateway(session), null, index) { WindowsSearch = windows, ReadOfflinePeriods = () => periods };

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
        Assert.Null(check.AskAgainInSeconds);
        MailboxCheckView mailbox = check.Mailboxes![0];
        Assert.Equal((1L, null, 1), (mailbox.Missing!.Value, mailbox.Leftover, mailbox.FoldersDiffering!.Value));
        FolderCheckView folder = Assert.Single(mailbox.Folders!);
        Assert.Equal(("Inbox", 8L, 7L), (folder.Folder, folder.InOutlook!.Value, folder.InIndex));
        Assert.Equal(TestFolders.FolderId(Mail, "Inbox"), Assert.Single(folder.FolderIds!));
        Assert.Equal("complete", check.Mailboxes[1].Verdict);
        Assert.Contains("1 mail(s) are not in the index", check.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheSameDifference_IsBehind_WhileWindowsWorks_AndWhileItMayNotHaveHeardOfIt()
    {
        using MailService busy = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Busy()));
        SearchCheckView check = CheckTwice(busy);
        Assert.Equal("behind", check.Verdict);
        Assert.Equal((40L, 60L), (check.WindowsSearch!.Waiting!.Value, check.WindowsSearch.PatienceSeconds!.Value));
        Assert.Null(check.Mailboxes![0].Folders);
        Assert.Null(check.AskAgainInSeconds);

        // Idle at the first look: Windows Search may not have heard of the mail yet, and the answer says when to ask again.
        using MailService idle = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Idle()));
        SearchCheckView first = idle.CheckSearch();
        Assert.Equal(("behind", "done"), (first.Verdict, first.WindowsSearch!.Condition));
        Assert.Equal((int)DifferenceWatch.AnnouncementTime.TotalSeconds, first.AskAgainInSeconds);
        Assert.Equal("Inbox", Assert.Single(first.Mailboxes![0].Folders!).Folder);

        // It worked at the first look, so the time it stood still starts at the second.
        using MailService justDone = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Busy(), Idle()));
        Assert.Equal("behind", CheckTwice(justDone).Verdict);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AWindowsSearchThatDoesNotAnswer_IsStopped_AndTheReasonIsPassedOn()
    {
        using MailService service = Service(
            TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(new WindowsSearchReading { Error = "the service is off" }));
        SearchCheckView check = service.CheckSearch();
        Assert.Equal(("stopped", "noAnswer", "noAnswer"), (check.Verdict, check.WindowsSearch!.Condition, check.WindowsSearch.Status));
        Assert.Contains("the service is off", check.Message, StringComparison.Ordinal);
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
            NewMail = NewMailRead.Of(sweep, _ => Noon.AddMinutes(-10), MailService.SweepPerFolderCap, FromTwoHoursAhead),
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

    /// <summary>A mail that arrived at this moment, as Outlook gives it: in the wall-clock time of a zone two hours ahead.</summary>
    private static ComMailBrief Swept(string folder, DateTime receivedUtc) => new(
        "AB", Mail, DataFileId(Mail), folder, "inbox", "Subject", null, null, DateTime.SpecifyKind(receivedUtc.AddHours(2), DateTimeKind.Unspecified),
        null, null, null, null,
        folderEntryId: TestFolders.FolderEntryId(Mail, folder), folderPath: folder);

    private static DateTime? FromTwoHoursAhead(DateTime? wallClock)
        => wallClock == null ? null : DateTime.SpecifyKind(wallClock.Value.AddHours(-2), DateTimeKind.Utc);

    [Fact]
    public void TheNewMailCheck_IsBelievedFromWhereItReadAFolderWhole()
    {
        string inbox = TestFolders.FolderEntryId(Mail, "Inbox"), sub = TestFolders.FolderEntryId(Mail, "Sub");
        DateTime from = Noon.AddMinutes(-10);
        NewMailRead Read(int cap, bool sorted, params ComMailBrief[] items) => NewMailRead.Of(
            new ComSweepResult(items, 1, 0, itemCappedFoldersUnsorted: sorted ? null : new[] { Mail + "/Inbox" }), _ => from, cap, FromTwoHoursAhead);

        // From two seconds after the moment it looked back to: a mail of that very second can be on either side of it.
        NewMailRead two = Read(200, true, Swept("Inbox", Noon), Swept("Inbox", Noon.AddMinutes(-1)));
        DateTime border = two.BorderUtc(new[] { inbox, sub })!.Value;
        Assert.Equal((from.AddSeconds(2), DateTimeKind.Utc), (border, border.Kind));
        Assert.Equal(2, two.CountSince(new[] { inbox }, border));

        // A folder it read nothing in, alone or filed together with one it did, is left to the index.
        Assert.Null(two.BorderUtc(new[] { sub, null }));
        Assert.Null(two.CountSince(new[] { sub }, border));
        Assert.Null(two.CountSince(new[] { inbox, sub }, border));
        Assert.Null(Read(200, true).BorderUtc(new[] { inbox }));

        // Mails within a second of the border move it on, one after the other, and are then the index's to hold.
        NewMailRead crowded = Read(200, true, Swept("Inbox", Noon), Swept("Inbox", from.AddSeconds(2)), Swept("Inbox", from.AddSeconds(4.5)));
        DateTime moved = crowded.BorderUtc(new[] { inbox })!.Value;
        Assert.Equal(from.AddSeconds(6), moved);
        Assert.Equal(1, crowded.CountSince(new[] { inbox }, moved));

        // Stopped at its limit, newest first: whole only after the oldest it read. Unsorted: whole nowhere.
        ComMailBrief[] newest = { Swept("Inbox", Noon), Swept("Inbox", Noon.AddMinutes(-1)) };
        NewMailRead capped = Read(2, true, newest);
        Assert.Equal(1, capped.CountSince(new[] { inbox }, capped.BorderUtc(new[] { inbox })!.Value));
        Assert.Null(Read(2, false, newest).BorderUtc(new[] { inbox }));
    }

    private sealed class FailingIndex : IIndexClient
    {
        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
            => throw new InvalidOperationException("the index is broken");
    }

    // ================================================================ Exchange

    /// <summary>The shared mailbox and the Online Archive as Outlook lists them: "not cached" of both, though the first is on this PC and in the index.</summary>
    private static readonly ComStoreDetail Mailbox = new(Mail, "AA10", 0, true), Shared = new("Sales", "AA20", 1, false), OnlineArchive = new("Online Archive", "AA30", 1, false);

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

    private static MailboxOfflinePeriods Policy(int months, bool sharedKeptWhole = false) => new(Array.Empty<ProfileSection>(), months, 0, sharedKeptWhole);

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

        // The account alone: the shared mailbox's folders are filed below it in the index and are still not its own.
        MailboxCheckView account = Assert.Single(service.CheckSearch(new SearchCheckScope { StoreEntryId = "AA10" }).Mailboxes!);
        Assert.Equal(("complete", 3L, 3L), (account.Verdict, account.InOutlook, account.InIndex));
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
        Assert.Equal(new[] { "cannotJudge", "cannotJudge", "complete", "complete", "complete" }, checkedOnes.Select(m => m.Verdict));
        Assert.Contains("'bob@example.com' is not kept on this PC", Assert.Single(checkedOnes[0].Obstacles!), StringComparison.Ordinal);
        Assert.Contains("Windows Search has not taken it into the index yet", Assert.Single(checkedOnes[1].Obstacles!), StringComparison.Ordinal);
        Assert.All(checkedOnes.Skip(2), m => Assert.Equal((0L, 0L, null), (m.InOutlook, m.InIndex, m.Obstacles)));
    }

    /// <summary>
    /// As on a real PC (2026-12-28): one mailbox is an account of its own and, listed first and by another name, a shared
    /// mailbox of another account. Outlook gives the two entries one StoreID and top folders of one provider. The index
    /// holds the mailbox in both places, and under the shared name 59 mails where Outlook has 3: 48 filed under no folder,
    /// and the rest in folders that are gone, but for three.
    /// </summary>
    private static MailService ListedTwice(bool ownPlaceInTheIndex, WindowsSearchReading windows)
    {
        string top = TestFolders.RootEntryId("info");
        ComStoreDetail[] stores =
        {
            new("Info", "AA80", 1, false, rootFolderEntryId: top), new(Mail, "AA10", 0, true),
            new("info@example.com", "AA80", 4, true, rootFolderEntryId: top),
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
        Assert.Equal(("complete", 3L, 59L, null, 56L), (info.Verdict, info.InOutlook, info.InIndex, info.Missing, info.Leftover));
        Assert.Null(info.Obstacles);
        Assert.Equal("complete", check.Verdict);
        Assert.Contains("56 entries", check.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void MoreInTheIndexThanInOutlook_IsNeverCalledBehind_HoweverBusyWindowsSearchIs()
    {
        CountedIndex index = TwoIndexedFiles();
        index.Folders["/" + Archive + "/Inbox"] = 59;
        using MailService service = Service(TwoDataFiles(), index, new FakeWindowsSearch(Busy()));
        SearchCheckView check = service.CheckSearch();

        Assert.Equal(("moreInIndex", null), (check.Verdict, check.AskAgainInSeconds));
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
        using MailService service = Service(Exchange(700), index, new FakeWindowsSearch(Idle()), Policy(0));
        MailboxCheckView shared = Assert.Single(service.CheckSearch(new SearchCheckScope { StoreEntryId = "AA20" }).Mailboxes!);
        Assert.Contains("cannot tell the mail of 'Sales'", Assert.Single(shared.Obstacles!), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxKeptInPart_OrNotConnected_CannotBeJudged()
    {
        using MailService partly = Service(Exchange(700), ExchangeIndex(), new FakeWindowsSearch(Idle()), Policy(12));
        Assert.All(partly.CheckSearch().Mailboxes!, m => Assert.Equal("cannotJudge", m.Verdict));

        using MailService offline = Service(Exchange(200), ExchangeIndex(), new FakeWindowsSearch(Idle()), Policy(0));
        Assert.All(offline.CheckSearch().Mailboxes!, m => Assert.Equal("cannotJudge", m.Verdict));

        using MailService unknown = Service(Exchange(700), ExchangeIndex(), new FakeWindowsSearch(Idle()), periods: null);
        Assert.All(unknown.CheckSearch().Mailboxes!, m => Assert.Equal("cannotJudge", m.Verdict));
    }

    private static ProfileSection Section(string key, string address, int months, int days) => new(key, new Dictionary<string, object?>
    {
        [AccountOfflinePeriodWriter.UnicodeValuePrefix + "6641"] = Encoding.Unicode.GetBytes(address + "\0"),
        [AccountOfflinePeriodWriter.MonthsValueName] = AccountOfflinePeriodWriter.EncodeLong(months),
        [AccountOfflinePeriodWriter.DaysValueName] = AccountOfflinePeriodWriter.EncodeLong(days),
    });

    [Fact]
    public void TheOfflinePeriod_IsTheAccountsOwn_UnlessAPolicySetsOne_AndASharedMailboxFollowsEveryAccount()
    {
        ProfileSection[] sections = { Section("a", Mail, 0, 0), Section("b", "bob@example.com", 12, 0) };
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

    [Fact]
    public void WhatTheCheckReadsFromOutlook_CrossesToTheServerUnchanged()
    {
        ComConnectionModes modes = RoundTrip(new ComConnectionModes(700, new[] { new ComAccountConnection(Mail, "AA10", 400), new ComAccountConnection(null, null, null) }));
        Assert.Equal(700, modes.ProfileMode);
        Assert.Equal(new[] { (Mail, "AA10", (int?)400), (null, null, null) }, modes.Accounts.Select(a => (a.SmtpAddress, a.DeliveryStoreEntryId, a.Mode)));

        ComFolderRows rows = RoundTrip(new ComFolderRows(
            new[] { new ComFolderRow("01", "Offer", "IPM.Note", 5_000_000_000, Noon, null), new ComFolderRow("02", null, null, null, null, Noon) }, more: true));
        Assert.True(rows.More);
        Assert.Equal(
            new[] { ("01", "Offer", "IPM.Note", (long?)5_000_000_000, (DateTime?)Noon, (DateTime?)null), ("02", null, null, null, null, Noon) },
            rows.Rows.Select(r => (r.EntryId, r.Subject, r.MessageClass, r.Size, r.ReceivedUtc, r.ModifiedUtc)));
        Assert.Equal(DateTimeKind.Utc, rows.Rows[0].ReceivedUtc!.Value.Kind);

        ComFolderCounts counts = RoundTrip(new ComFolderCounts(new[] { new ComFolderCount("Contacts/Old", "Old", "01", null, isMailFolder: false) }, allRead: false, mailFound: true));
        Assert.Equal((false, true), (counts.AllRead, counts.MailFound));
        ComFolderCount old = Assert.Single(counts.Folders);
        Assert.Equal(("Contacts/Old", "Old", "01", null, false), (old.Path, old.Name, old.EntryId, old.Items, old.IsMailFolder));
    }

    [Fact]
    public void AFullPageOfTheLongestRows_FitsOneMessageToTheOutlookHelper()
    {
        // The bound FolderRowsPerCall is derived from: every subject at the table's limit, in characters that are escaped.
        ComFolderRow longest = new(new string('A', 140), new string('\u4E00', OutlookComSession.TableTextLimit), "IPM.Note", long.MaxValue, DateTime.MaxValue, DateTime.MaxValue);
        int oneRow = JsonSerializer.SerializeToUtf8Bytes(longest, ComHostProtocol.Json).Length + 1;
        Assert.True((long)oneRow * MailService.FolderRowsPerCall < ComHostProtocol.MaxFrameBytes, oneRow + " bytes a row");
    }

    private static T RoundTrip<T>(T value) => JsonSerializer.Deserialize<T>(JsonSerializer.Serialize(value, ComHostProtocol.Json), ComHostProtocol.Json)!;
}
