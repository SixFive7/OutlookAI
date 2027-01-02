// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// An Outlook in memory, for tests that run the real <see cref="OutlookComSession"/>: windows, accounts and mailboxes with
/// their folders and mails. It has what the session calls late bound for a draft that is sent, answered, moved or thrown
/// away, and an item without a member fails to bind, as it does in Outlook. Public, with public members, because those calls
/// are bound from another assembly.
/// </summary>
public sealed class StandInOutlook
{
    /// <summary>The one window of these tests that shows.</summary>
    internal static readonly IntPtr OnTheScreen = new(0x1234);

    /// <summary>One that does not.</summary>
    internal static readonly IntPtr Hidden = new(0x5678);

    public StandInWindows Explorers { get; } = new();

    public StandInWindows Inspectors { get; } = new();

    /// <summary>Its NameSpace.</summary>
    internal StandInProfile Profile { get; } = new();

    internal StandInMailbox AddMailbox(string name)
    {
        StandInMailbox mailbox = new(Profile, name);
        Profile.Mailboxes.Add(mailbox);
        return mailbox;
    }

    internal StandInAccount AddAccount(string? address, StandInMailbox deliversInto, string? name = null)
    {
        StandInAccount account = new(address, name ?? address, deliversInto);
        Profile.AllAccounts.Add(account);
        return account;
    }

    /// <summary>
    /// The mail in a window of its own. Outlook gives every window another object of the mail, and so does this.
    /// </summary>
    internal StandInMailItem OpenInAWindow(StandInMailItem draft)
    {
        StandInMailItem there = draft.Again();
        Inspectors.All.Add(new StandInWindow(OnTheScreen) { CurrentItem = there });
        return there;
    }

    /// <summary>The session as a connection leaves it.</summary>
    internal OutlookComSession Session()
    {
        const BindingFlags its = BindingFlags.Instance | BindingFlags.NonPublic;
        OutlookComSession session = (OutlookComSession)typeof(OutlookComSession)
            .GetConstructor(its, [typeof(PumpedStaRunner), typeof(bool)])!.Invoke([new PumpedStaRunner("T1.Sta"), false]);
        void Put(string field, object value) => typeof(OutlookComSession).GetField(field, its)!.SetValue(session, value);
        Put("_application", this);
        Put("_namespace", Profile);
        Put("_isOnScreen", (Func<IntPtr, bool>)(window => window == OnTheScreen));
        return session;
    }
}

/// <summary>The windows of one kind, counted from 1.</summary>
public sealed class StandInWindows
{
    internal List<StandInWindow> All { get; } = new();

    public int Count => All.Count;

    public object Item(int index) => All[index - 1];
}

/// <summary>A window that holds a mail, or a main window with a reply in its reading pane.</summary>
public sealed class StandInWindow : NativeWindows.IOleWindow
{
    private readonly IntPtr _handle;
    private object? _item;

    public StandInWindow(IntPtr handle) => _handle = handle;

    /// <summary>Whether it does not say which mail it holds, as with a message of Outlook's standing in front of it.</summary>
    internal bool GivesNoAnswer { get; set; }

    public object? CurrentItem
    {
        get => GivesNoAnswer ? throw FakeOutlookItem.Refusal() : _item;
        set => _item = value;
    }

    public object? ActiveInlineResponse { get; set; }

    /// <summary>What happens while its text is asked for, such as the user going to another reply.</summary>
    internal Action? Meanwhile { get; set; }

    public object? ActiveInlineResponseWordEditor
    {
        get
        {
            Meanwhile?.Invoke();
            return field;
        }

        set;
    }

    public int GetWindow(out IntPtr phwnd)
    {
        phwnd = _handle;
        return 0;
    }

    public int ContextSensitiveHelp(bool enterMode) => 0;
}

/// <summary>The NameSpace of a <see cref="StandInOutlook"/>: its accounts, and its items and folders by their ids.</summary>
public sealed class StandInProfile
{
    /// <summary>
    /// Counted over every stand-in, that for contacts too: the tests share one audit log and one folder of contact journals, in
    /// which a mail or a contact of one test is not to be that of another.
    /// </summary>
    private static int _lastId;

    internal List<StandInMailbox> Mailboxes { get; } = new();

    internal List<StandInAccount> AllAccounts { get; } = new();

    /// <summary>Whether Outlook has gone away, so that every call fails.</summary>
    internal bool Gone { get; set; }

    public StandInProfile Session => this;

    /// <summary>The mailbox whose items and folders open only when it is named with their id; null for none.</summary>
    internal StandInMailbox? HasToBeNamed { get; set; }

    /// <summary>The place of the account that Outlook refuses to give, counted from 1; null for none.</summary>
    internal int? RefusedAccount { get; set; }

    public FakeOutlookList Accounts => RefusedAccount is int at ? FakeOutlookList.Of([.. AllAccounts]).Refusing(at) : FakeOutlookList.Of([.. AllAccounts]);

    public FakeOutlookList Stores => FakeOutlookList.Of([.. Mailboxes]);

    public object GetItemFromID(string id) => GetItemFromID(id, null);

    public object GetItemFromID(string id, string? storeId)
    {
        Opened.Add(id);
        return Find(storeId, mailbox => mailbox.Folders.SelectMany(f => f.Held).FirstOrDefault(m => m.EntryID == id));
    }

    /// <summary>The ids of the items it was asked to open.</summary>
    internal List<string> Opened { get; } = new();

    public object GetStoreFromID(string storeId) => Find(storeId, mailbox => mailbox);

    public object GetFolderFromID(string id) => GetFolderFromID(id, null);

    public object GetFolderFromID(string id, string? storeId) => Find(storeId, mailbox => mailbox.Folders.FirstOrDefault(f => f.Id == id));

    /// <summary>An id of 24 bytes, in hex.</summary>
    internal string NextId() => NextNumber().ToString("X48", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>A number that no stand-in gave yet, for an id.</summary>
    internal static int NextNumber() => Interlocked.Increment(ref _lastId);

    private object Find(string? storeId, Func<StandInMailbox, object?> look)
    {
        if (Gone)
        {
            throw new COMException("The RPC server is unavailable.", unchecked((int)0x800706BA));
        }

        return Mailboxes.Where(m => storeId == null ? m != HasToBeNamed : m.StoreID == storeId).Select(look).FirstOrDefault(f => f != null)
            ?? throw new COMException("not found", unchecked((int)0x8004010F));
    }
}

/// <summary>An account, and the mailbox its mail is delivered into.</summary>
public sealed record StandInAccount(string? SmtpAddress, string? DisplayName, StandInMailbox DeliveryStore);

/// <summary>A mailbox that gives its default folders by number, as one on Exchange does.</summary>
public sealed class StandInMailbox
{
    private readonly StandInMailFolder _root;
    private readonly Dictionary<int, StandInMailFolder> _byNumber;

    internal StandInMailbox(StandInProfile profile, string name)
    {
        Profile = profile;
        DisplayName = name;
        StoreID = profile.NextId();
        _root = new StandInMailFolder(this, null, name);
        Drafts = Add("Drafts");
        Outbox = Add("Outbox");
        Inbox = Add("Inbox");
        DeletedItems = Add("Deleted Items");
        _byNumber = new()
        {
            [SpecialFolders.OlFolderDrafts] = Drafts, [SpecialFolders.OlFolderOutbox] = Outbox, [SpecialFolders.OlFolderInbox] = Inbox,
            [SpecialFolders.OlFolderDeletedItems] = DeletedItems,
        };
    }

    internal StandInProfile Profile { get; }

    internal List<StandInMailFolder> Folders { get; } = new();

    internal StandInMailFolder Drafts { get; }

    internal StandInMailFolder Outbox { get; }

    internal StandInMailFolder Inbox { get; }

    internal StandInMailFolder DeletedItems { get; }

    public string DisplayName { get; }

    public string StoreID { get; }

    public int ExchangeStoreType { get; internal set; } = StoreTypes.OwnMailbox;

    /// <summary>Default folders, by number, that are there and that it does not give.</summary>
    internal HashSet<int> DoNotOpen { get; } = new();

    public StandInProperties PropertyAccessor { get; } = new();

    public object GetRootFolder() => _root;

    /// <summary>How many times it does not say which folder its Outbox is, before it does.</summary>
    internal int OutboxDoesNotRead { get; set; }

    public object GetDefaultFolder(int number)
    {
        if (number == SpecialFolders.OlFolderOutbox && OutboxDoesNotRead > 0)
        {
            OutboxDoesNotRead--;
            throw FakeOutlookItem.Refusal();
        }

        return DoNotOpen.Contains(number)
            ? throw StandInStore.Failed()
            : _byNumber.TryGetValue(number, out StandInMailFolder? folder) ? folder : throw new COMException("not found", unchecked((int)0x8004010F));
    }

    internal StandInMailFolder Add(string name)
    {
        StandInMailFolder folder = new(this, _root, name);
        Folders.Add(folder);
        return folder;
    }
}

/// <summary>A folder for mail.</summary>
public sealed class StandInMailFolder
{
    internal StandInMailFolder(StandInMailbox store, StandInMailFolder? parent, string name)
    {
        (Store, Parent, Name, Id) = (store, parent, name, store.Profile.NextId());
        PropertyAccessor = new StandInMailFolderProperties(this);
        FolderPath = parent == null ? @"\\" + name : parent.FolderPath + @"\" + name;
    }

    /// <summary>Its mails. One that is moved here comes last.</summary>
    internal List<StandInMailItem> Held { get; } = new();

    public int Class => 2;

    public StandInMailbox Store { get; }

    public object? Parent { get; }

    public string Name { get; }

    internal string Id { get; }

    /// <summary>How many more times it says its id when that alone is asked for; null for always.</summary>
    internal int? IdAnswers { get; set; }

    public string EntryID => IdAnswers == null || IdAnswers-- > 0 ? Id : throw StandInStore.Failed();

    public string FolderPath { get; }

    public int DefaultItemType => 0;

    public FakeOutlookList Items => FakeOutlookList.Of([.. Held]);

    public StandInMailFolderProperties PropertyAccessor { get; }

    /// <summary>The mail of which its table has a row without an id.</summary>
    internal StandInMailItem? RowWithoutId { get; set; }

    public StandInMailTable GetTable() => GetTable(null);

    public StandInMailTable GetTable(string? filter) => new(Held.Select(
        m => new Dictionary<string, object?> { ["EntryID"] = m == RowWithoutId ? null : m.EntryID, ["Subject"] = m.Subject }));

    internal StandInMailItem Put(string subject = "Order 4711", params FakeOutlookRecipient[] to)
    {
        StandInMailItem mail = new(this, Store.Profile.NextId())
        {
            Subject = subject,
            Recipients = FakeOutlookList.Of(to.Length == 0 ? [new FakeOutlookRecipient("Ann", "ann@example.com")] : [.. to]),
        };
        Held.Insert(0, mail);
        return mail;
    }
}

/// <summary>A mail that was not sent yet.</summary>
public sealed class StandInMailItem
{
    /// <summary>The time Outlook gives for one that is not set.</summary>
    private static readonly DateTime NoTime = new(4501, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);

    private StandInMailFolder _folder;
    private object? _account;
    private bool _sent;
    private string _onBehalfOf = string.Empty;

    internal StandInMailItem(StandInMailFolder folder, string entryId) => (_folder, EntryID) = (folder, entryId);

    public string EntryID { get; private set; }

    public int Class { get; internal set; } = 43;

    public object Parent => _folder;

    public bool Sent
    {
        get => SentDoesNotRead-- > 0 ? throw FakeOutlookItem.Refusal() : _sent;
        set => _sent = value;
    }

    /// <summary>How many times it does not say whether it was sent, before it does.</summary>
    internal int SentDoesNotRead { get; set; }

    public bool Submitted { get; set; }

    public bool Saved { get; set; } = true;

    public string? Subject { get; set; }

    public DateTime ReceivedTime { get; internal set; } = NoTime;

    /// <summary>The conversation it is in; null where Outlook knows none.</summary>
    internal StandInConversation? Conversation { get; set; }

    public object? GetConversation() => Conversation;

    public string? Body { get; set; } = "Please confirm the order.";

    public string? HTMLBody { get; set; } = "<p>Please confirm the order.</p>";

    public FakeOutlookList Recipients { get; set; } = FakeOutlookList.Of();

    public FakeOutlookList Attachments { get; set; } = FakeOutlookList.Of();

    public FakeOutlookList ReplyRecipients { get; set; } = FakeOutlookList.Of();

    public string SentOnBehalfOfName
    {
        get => NameInFromDoesNotRead ? throw FakeOutlookItem.Refusal() : _onBehalfOf;
        set => _onBehalfOf = value;
    }

    /// <summary>Whether it does not give the name in its From.</summary>
    internal bool NameInFromDoesNotRead { get; set; }

    public DateTime DeferredDeliveryTime { get; set; } = NoTime;

    /// <summary>Whether Outlook refuses the importance and the read receipt it is given.</summary>
    internal bool RefusesOptions { get; set; }

    public bool ReadReceiptRequested
    {
        get;
        set => field = RefusesOptions ? throw FakeOutlookItem.Refusal() : value;
    }

    public bool OriginatorDeliveryReportRequested { get; set; }

    public int Importance
    {
        get;
        set => field = RefusesOptions ? throw FakeOutlookItem.Refusal() : value;
    } = 1;

    public StandInProperties PropertyAccessor { get; internal set; } = new();

    /// <summary>Whether it keeps the account it has, whatever is set, which Outlook does without an error.</summary>
    internal bool KeepsItsAccount { get; set; }

    public object? SendUsingAccount
    {
        get => AccountDoesNotRead-- > 0 ? throw FakeOutlookItem.Refusal() : _account;
        set => _account = KeepsItsAccount ? _account : value;
    }

    /// <summary>How many times it does not give its account, before it does.</summary>
    internal int AccountDoesNotRead { get; set; }

    /// <summary>What was done with it, in order.</summary>
    internal List<string> Done { get; private init; } = new();

    /// <summary>Runs in the place of sending it.</summary>
    internal Action? OnSend { get; set; }

    /// <summary>The account it had when it was sent, and the name it was sent for.</summary>
    internal (string? Account, string OnBehalfOf) SentAs { get; private set; }

    public void Send()
    {
        Done.Add(nameof(Send));
        SentAs = ((_account as StandInAccount)?.SmtpAddress, _onBehalfOf);
        OnSend?.Invoke();
        Submitted = true;
    }

    public void Save()
    {
        Done.Add(nameof(Save));
        Saved = true;
    }

    public object Reply() => Answer(nameof(Reply));

    public object ReplyAll() => Answer(nameof(ReplyAll));

    public object Forward() => Answer(nameof(Forward));

    /// <summary>To Deleted Items, where it has another id.</summary>
    public void Delete()
    {
        Done.Add(nameof(Delete));
        _ = To(_folder.Store.DeletedItems);
    }

    public object Move(StandInMailFolder target)
    {
        Done.Add(nameof(Move));
        return To(target);
    }

    /// <summary>Into another folder with the id it had, as a mail keeps it in a data file.</summary>
    internal void PutInto(StandInMailFolder folder)
    {
        _folder.Held.Remove(this);
        folder.Held.Add(this);
        _folder = folder;
    }

    /// <summary>Another object of the same mail.</summary>
    internal StandInMailItem Again() => new(_folder, EntryID)
    {
        Subject = Subject, Body = Body, HTMLBody = HTMLBody, Recipients = Recipients, Attachments = Attachments, PropertyAccessor = PropertyAccessor,
        Done = Done,
    };

    private StandInMailItem To(StandInMailFolder target)
    {
        StandInMailItem stored = _folder.Held.Single(m => m.EntryID == EntryID);
        _folder.Held.Remove(stored);
        stored._folder = target;
        stored.EntryID = target.Store.Profile.NextId();
        target.Held.Add(stored);
        return stored;
    }

    /// <summary>The tests look at which of the three was asked for, and not at what Outlook makes of it.</summary>
    private object Answer(string asked)
    {
        Done.Add(asked);
        throw FakeOutlookItem.Refusal();
    }
}
