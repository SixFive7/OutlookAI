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

        internal int Counts { get; private set; }

        public override IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            if (sql.StartsWith("GROUP ON", StringComparison.Ordinal))
            {
                Counts++;
                return Folders.Select(f => Columns(("SYSTEM.ITEMFOLDERPATHDISPLAY", f.Key), (WsSqlBuilder.FolderCountColumn, f.Value))).ToList();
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

    private static ComFolderInfo Folder(string store, string path, long items)
        => new(store, path, path.Split('/')[^1], items, 0, 0, TestFolders.FolderEntryId(store, path));

    private static IOutlookSession Session(
        IReadOnlyList<ComStoreDetail> stores, IReadOnlyDictionary<string, ComFolderInfo[]> folders, ComConnectionModes? connection = null,
        IReadOnlyDictionary<string, ComFolderRow[]>? rows = null)
    {
        return StandInSession.Create(stores, null, s =>
        {
            s.Answering(nameof(IOutlookSession.ListFolders), args => new ComFolderTree(folders[(string)args![0]!]));
            if (connection != null)
            {
                s.Answering(nameof(IOutlookSession.ReadConnectionModes), _ => connection);
            }

            if (rows != null)
            {
                s.Answering(nameof(IOutlookSession.TryDescribeFolder), args => TestFolders.Describe(args, stores[0].StoreId));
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

    private static MailService Service(IOutlookSession session, IIndexClient index, IWindowsSearch windows, MailboxOfflinePeriods? periods = null)
        => new(new DirectGateway(session), null, index) { WindowsSearch = windows, ReadOfflinePeriods = () => periods };

    private static IOutlookSession TwoDataFiles(long inbox = 7) => Session(
        new[] { DataFile(Mail), DataFile(Archive) },
        new Dictionary<string, ComFolderInfo[]>
        {
            [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", inbox), Folder(Mail, "Inbox/Sub", 2) },
            [DataFileId(Archive)] = new[] { Folder(Archive, "Inbox", 5) },
        });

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
        Assert.Equal(new[] { (Mail, "complete", 9L, 9L), (Archive, "complete", 5L, 5L) }, check.Mailboxes!.Select(m => (m.Store, m.Verdict, m.InOutlook, m.InIndex)));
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

        SearchCheckView check = service.CheckSearch();

        Assert.Equal("unreadableMails", check.Verdict);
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
    public void TheSameDifference_IsBehind_WhileWindowsWorks_AlsoWhenItWasDoneOnlyAfterwards()
    {
        using MailService busy = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Busy()));
        SearchCheckView check = busy.CheckSearch();
        Assert.Equal("behind", check.Verdict);
        Assert.Equal((40L, 60L), (check.WindowsSearch!.Waiting!.Value, check.WindowsSearch.PatienceSeconds!.Value));
        Assert.Null(check.Mailboxes![0].Folders);

        using MailService justDone = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Busy(), Idle()));
        Assert.Equal("behind", justDone.CheckSearch().Verdict);

        // Idle both times, and the index grew in between: not done either.
        WindowsSearchReading grown = Idle();
        grown.ItemsInIndex++;
        using MailService growing = Service(TwoDataFiles(inbox: 8), TwoIndexedFiles(), new FakeWindowsSearch(Idle(), grown));
        Assert.Equal("behind", growing.CheckSearch().Verdict);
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
    public void AnIndexThatFails_IsAVerdict_NotAnException()
    {
        using MailService service = Service(TwoDataFiles(), new FailingIndex(), new FakeWindowsSearch(Idle()));
        SearchCheckView check = service.CheckSearch();
        Assert.Equal("cannotJudge", check.Verdict);
        Assert.Contains("the index is broken", check.Message, StringComparison.Ordinal);
    }

    private sealed class FailingIndex : IIndexClient
    {
        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
            => throw new InvalidOperationException("the index is broken");
    }

    // ================================================================ Exchange

    private static readonly ComStoreDetail Mailbox = new(Mail, "AA10", 0, true), Shared = new("Sales", "AA20", 1, true), OnlineOnly = new("Online Archive", "AA30", 1, false);

    private static IOutlookSession Exchange(int mode) => Session(
        new[] { Mailbox, Shared, OnlineOnly },
        new Dictionary<string, ComFolderInfo[]>
        {
            ["AA10"] = new[] { Folder(Mail, "Inbox", 3) },
            ["AA20"] = new[] { Folder("Sales", "Inbox", 4), Folder("Sales", "Inbox/2026", 2) },
        },
        new ComConnectionModes(mode, new[] { new ComAccountConnection(Mail, "AA10", mode) }));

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
                new[] { DataFile(Mail) }, new Dictionary<string, ComFolderInfo[]> { [DataFileId(Mail)] = new[] { Folder(Mail, "Inbox", 3) } },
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
