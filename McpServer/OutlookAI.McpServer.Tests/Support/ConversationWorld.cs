using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// One conversation over a profile of data files, for the tests of <c>thread</c>. A test says where its mails stand, and
/// which of them the index has and which Outlook's own conversation gives; the counts per folder, the index's rows and
/// Outlook's conversation follow from that, so no test can claim a complete index over a mail it lacks.
/// </summary>
internal sealed class ConversationWorld : IWindowsSearch, ILeftOutMailboxes
{
    internal const string Alice = "alice@example.com", Archive = "Archive";
    internal const string Inbox = "Inbox", DeletedItems = "Deleted Items", Drafts = "Drafts";
    internal const string ConversationId = "conv-1";

    /// <summary>A raw EntryID: long enough to be taken for one, and in no hit cache.</summary>
    internal const string MailEntryId = "00000000AABBCCDDEEFF00112233445566778899AABBCCDD";

    internal static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);

    private const int OtherMailsPerFolder = 3;

    private static readonly string[] Apart = { DeletedItems, Drafts };

    private readonly string[] _stores;
    private readonly List<string> _conversationStatements = new();

    internal ConversationWorld(params string[] stores)
    {
        _stores = stores.Length == 0 ? new[] { Alice, Archive } : stores;
        InIndex = new HashSet<string>(_stores);
    }

    /// <summary>
    /// A mail of the conversation, received so many minutes after noon. The walk never gives one in Deleted Items or Drafts,
    /// whatever <c>FromOutlook</c> says: Outlook leaves those out.
    /// </summary>
    internal sealed record Member(string Store, string Folder, int Minute, bool InIndex, bool FromOutlook)
    {
        internal string Subject => "mail " + Minute;
    }

    internal List<Member> Members { get; } = new();

    /// <summary>Mails outside the conversation that Outlook has and the index does not, per mailbox and folder.</summary>
    internal Dictionary<(string Store, string Folder), int> NotInTheIndex { get; } = new();

    /// <summary>The mailboxes the index holds.</summary>
    internal HashSet<string> InIndex { get; }

    /// <summary>The mailboxes Windows Search is told to leave out.</summary>
    internal HashSet<string> ExcludedFromWindowsSearch { get; } = new();

    internal List<LeftOutMailbox> LeftOut { get; } = new();

    /// <summary>The mailbox the mail passed as id stands in.</summary>
    internal string WalkedStore { get; set; } = Alice;

    internal string? WalkedConversationId { get; set; } = ConversationId;

    internal string? NotWhole { get; set; }

    internal Exception? WalkFailure { get; set; }

    internal int Walks { get; private set; }

    /// <summary>Why the index does not count its folders; null when it does.</summary>
    internal Exception? CountFailure { get; set; }

    /// <summary>What happens before the index answers the query for the conversation, given which query it is, from 1.</summary>
    internal Action<int>? BeforeQuery { get; set; }

    internal DateTime Now { get; set; } = Noon;

    /// <summary>Every statement that asked the index for the conversation, in order.</summary>
    internal IReadOnlyList<string> ConversationStatements => _conversationStatements;

    internal ConversationWorld With(string store, string folder, int minute, bool inIndex = true, bool fromOutlook = true)
    {
        Members.Add(new Member(store, folder, minute, inIndex, fromOutlook));
        return this;
    }

    /// <summary>A mail that has come in and that the index does not have yet; whether it belongs to the conversation nobody knows.</summary>
    internal ConversationWorld WithNewMail(string store, string folder = Inbox)
    {
        NotInTheIndex[(store, folder)] = NotInTheIndex.GetValueOrDefault((store, folder)) + 1;
        return this;
    }

    internal ConversationWorld LeavingOut(string store, string reason = "leftOutOfWindowsSearch")
    {
        LeftOut.Add(new LeftOutMailbox { StoreEntryId = SearchCheckTests.DataFileId(store), Name = store, Reason = reason, SinceUtc = Noon.AddDays(-3) });
        return this;
    }

    internal MailService Service()
    {
        return new MailService(new DirectGateway(Session()), null, new Index(this))
        {
            WindowsSearch = this,
            ReadOfflinePeriods = _ => null,
            SearchCheckClock = () => Now,
            LeftOut = this,
        };
    }

    WindowsSearchReading IWindowsSearch.Read() => new() { Status = 0, ItemsInIndex = 100 };

    bool? IWindowsSearch.IsRunning() => true;

    bool? IWindowsSearch.IsDisabled() => false;

    bool? IWindowsSearch.Indexes(string url) =>
        !ExcludedFromWindowsSearch.Any(s => url.StartsWith(SearchCheckTests.PrefixOf(s), StringComparison.OrdinalIgnoreCase));

    IReadOnlyList<LeftOutMailbox> ILeftOutMailboxes.Read() => LeftOut;

    void ILeftOutMailboxes.LeaveOut(LeftOutMailbox mailbox) => throw new NotSupportedException();

    bool ILeftOutMailboxes.TakeBack(string storeEntryId) => throw new NotSupportedException();

    /// <summary>What a folder holds: a few mails outside the conversation, on both sides, and what the test put there.</summary>
    private long Count(string store, string folder, bool inIndex)
    {
        return OtherMailsPerFolder
            + Members.Count(m => m.Store == store && m.Folder == folder && (m.InIndex || !inIndex))
            + (inIndex ? 0 : NotInTheIndex.GetValueOrDefault((store, folder)));
    }

    private IEnumerable<string> FoldersOf(string store) =>
        new[] { Inbox, DeletedItems, Drafts }
            .Concat(Members.Where(m => m.Store == store).Select(m => m.Folder))
            .Concat(NotInTheIndex.Keys.Where(k => k.Store == store).Select(k => k.Folder))
            .Distinct();

    private IOutlookSession Session()
    {
        return StandInSession.Create(_stores.Select(SearchCheckTests.DataFile).ToList(), null, s =>
        {
            s.Answering(nameof(IOutlookSession.CountFolders), args =>
            {
                string store = _stores.Single(name => SearchCheckTests.DataFileId(name) == (string)args![0]!);
                return SearchCheckTests.Count(
                    FoldersOf(store).Select(f => SearchCheckTests.Folder(store, f, Count(store, f, inIndex: false))).ToArray(),
                    (string?)args![2], (bool)args[3]!, (bool)args[5]!);
            });
            s.Answering(nameof(IOutlookSession.ReadConnectionModes), _ => new ComConnectionModes(0, Array.Empty<ComAccountConnection>()));
            s.Answering(nameof(IOutlookSession.TryDescribeFolder), args =>
            {
                string store = _stores.Single(name => FoldersOf(name).Any(f => TestFolders.FolderEntryId(name, f) == (string)args![0]!));
                return TestFolders.Describe(args, SearchCheckTests.DataFileId(store));
            });
            s.Answering(nameof(IOutlookSession.TryResolveByPath), _ => new ComOpenResult(MailEntryId, null, null, 43, SearchCheckTests.DataFileId(WalkedStore)));
            s.Answering(nameof(IOutlookSession.TryGetConversationItems), args => Walk((int)args![2]!));
        });
    }

    /// <summary>Outlook's own conversation: what stands in the one mailbox, without the folders Outlook leaves out of it.</summary>
    private ComConversation Walk(int maxItems)
    {
        Walks++;
        if (WalkFailure != null)
        {
            throw WalkFailure;
        }

        List<Member> given = Members.Where(m => m.Store == WalkedStore && m.FromOutlook && !Apart.Contains(m.Folder)).OrderBy(m => m.Minute).ToList();
        return new ComConversation(
            given.TakeLast(maxItems).Select(Brief).ToList(),
            given.Count > maxItems,
            WalkedConversationId,
            SearchCheckTests.DataFileId(WalkedStore),
            WalkedStore,
            NotWhole,
            Apart.Select(f => new ComDefaultFolderInfo(TestFolders.FolderEntryId(WalkedStore, f), f)).ToList());
    }

    private static ComMailBrief Brief(Member mail)
    {
        return new ComMailBrief(
            entryId: "MEMBER" + mail.Minute,
            storeDisplayName: mail.Store,
            storeId: SearchCheckTests.DataFileId(mail.Store),
            folderName: mail.Folder,
            folderKind: null,
            subject: mail.Subject,
            senderName: "Bob",
            senderAddress: "bob@example.com",
            receivedTime: Noon.AddMinutes(mail.Minute).ToLocalTime(),
            isRead: true,
            hasAttachments: false,
            sizeBytes: 2048,
            body: null,
            messageClass: "IPM.Note",
            folderEntryId: TestFolders.FolderEntryId(mail.Store, mail.Folder),
            folderPath: mail.Folder);
    }

    /// <summary>The index over the same mails.</summary>
    private sealed class Index : StubIndexClient
    {
        private readonly ConversationWorld _world;

        internal Index(ConversationWorld world)
            : base(world.InIndex.Select(SearchCheckTests.PrefixOf).ToList(), Noon) => _world = world;

        public override IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            if (sql.StartsWith("GROUP ON", StringComparison.Ordinal))
            {
                return _world.CountFailure != null ? throw _world.CountFailure : _world.InIndex
                    .SelectMany(store => _world.FoldersOf(store).Select(folder => IndexRows.Columns(
                        ("SYSTEM.ITEMFOLDERPATHDISPLAY", "/" + store + "/" + folder),
                        (WsSqlBuilder.FolderCountColumn, (int)_world.Count(store, folder, inIndex: true)))))
                    .ToList();
            }

            if (sql.Contains("DIRECTORY=", StringComparison.Ordinal))
            {
                return IndexRows.Urls(_world.InIndex.Select(SearchCheckTests.PrefixOf).ToArray());
            }

            if (!sql.Contains("System.Message.ConversationID=", StringComparison.Ordinal))
            {
                return base.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
            }

            _world._conversationStatements.Add(sql);
            _world.BeforeQuery?.Invoke(_world._conversationStatements.Count);
            string? scope = IndexRows.ScopeOf(sql);
            return _world.Members
                .Where(m => m.InIndex && _world.InIndex.Contains(m.Store) && sql.Contains("'" + ConversationId + "'", StringComparison.Ordinal))
                .Where(m => scope == null || scope.StartsWith(SearchCheckTests.PrefixOf(m.Store), StringComparison.OrdinalIgnoreCase))
                .OrderByDescending(m => m.Minute)
                .Take(maxRows)
                .Select(m => IndexRows.Columns(
                    ("System.ItemUrl", SearchCheckTests.PrefixOf(m.Store) + "/0/" + m.Folder + "/item" + m.Minute),
                    ("System.Kind", new[] { "email" }),
                    ("System.Message.DateReceived", Noon.AddMinutes(m.Minute)),
                    ("System.Subject", m.Subject),
                    ("System.Size", 2048L),
                    ("System.Message.ConversationID", ConversationId)))
                .ToList();
        }
    }
}
