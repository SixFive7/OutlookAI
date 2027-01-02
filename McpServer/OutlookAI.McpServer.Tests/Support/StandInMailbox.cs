// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// A mailbox in memory that answers what the live tests' helpers ask of Outlook late-bound: folders with subfolders, their
/// tables, and items that can be opened, moved and deleted. Its classes are public because the product's own late-bound calls
/// reach into them too. Like an Exchange mailbox, it gives its default folders by number.
/// </summary>
public sealed class StandInStore
{
    private int _next;

    /// <summary>A mailbox with the named folders every test here needs.</summary>
    public StandInStore(string displayName)
    {
        DisplayName = displayName;
        Session = new StandInNameSpace(this);
        Root = new StandInFolder(this, string.Empty, 0, @"\\" + displayName);
        Inbox = Root.Add("Inbox", 0);
        DeletedItems = Root.Add("Deleted Items", 0);
        Calendar = Root.Add("Calendar", 1);
        Contacts = Root.Add("Contacts", 2);
    }

    public string DisplayName { get; }

    public string StoreID => "store of " + DisplayName;

    public int ExchangeStoreType { get; set; }

    public StandInNameSpace Session { get; }

    public StandInFolder Root { get; }

    public StandInFolder Inbox { get; }

    public StandInFolder DeletedItems { get; }

    public StandInFolder Calendar { get; }

    public StandInFolder Contacts { get; }

    public StandInProperties PropertyAccessor { get; } = new();

    public StandInFolder GetRootFolder() => Root;

    /// <summary>Default folders that are there and do not open.</summary>
    internal HashSet<int> DoNotOpen { get; } = new();

    /// <summary>The default folders asked for by number, which a data file makes when it lacks them.</summary>
    internal List<int> AskedFor { get; } = new();

    public StandInFolder GetDefaultFolder(int id)
    {
        AskedFor.Add(id);
        if (DoNotOpen.Contains(id))
        {
            throw Failed();
        }

        return id switch
        {
            3 => DeletedItems,
            6 => Inbox,
            9 => Calendar,
            10 => Contacts,
            _ => throw NotFound(),
        };
    }

    /// <summary>An id of 24 bytes, in hex.</summary>
    internal string NextId() => (++_next).ToString("X48", System.Globalization.CultureInfo.InvariantCulture);

    internal static COMException NotFound() => new("not found", unchecked((int)0x8004010F));

    internal static COMException Failed() => new("The operation failed.", unchecked((int)0x80004005));
}

/// <summary>The NameSpace of a <see cref="StandInStore"/>: opens its items and folders by their ids.</summary>
public sealed class StandInNameSpace
{
    private readonly StandInStore _store;

    internal StandInNameSpace(StandInStore store) => _store = store;

    /// <summary>Whether it opens nothing, as an Outlook that went away does not.</summary>
    internal bool Breaks { get; set; }

    public StandInItem GetItemFromID(string id, string storeId)
    {
        return Breaks ? throw StandInStore.Failed() : storeId == _store.StoreID && _store.Root.Find(id) is { } item ? item : throw StandInStore.NotFound();
    }

    public StandInFolder GetFolderFromID(string id, string storeId)
    {
        return Breaks ? throw StandInStore.Failed() : storeId == _store.StoreID && _store.Root.FindFolder(id) is { } folder ? folder : throw StandInStore.NotFound();
    }
}

/// <summary>One folder of a <see cref="StandInStore"/>.</summary>
public sealed class StandInFolder
{
    private readonly int _itemType;
    private readonly string _path;
    private readonly StandInList<StandInFolder> _folders = new(new List<StandInFolder>());

    internal StandInFolder(StandInStore store, string name, int itemType, string path)
    {
        Store = store;
        Name = name;
        _itemType = itemType;
        EntryID = store.NextId();
        _path = path;
    }

    internal StandInStore Store { get; }

    /// <summary>The folder it stands in; null for the root, and once it is gone for good.</summary>
    public StandInFolder? Parent { get; internal set; }

    /// <summary>The items it holds, to change between two readings.</summary>
    internal List<StandInItem> Held { get; } = new();

    /// <summary>How many times its table fails before it answers.</summary>
    internal int TableFailures { get; set; }

    /// <summary>How many times its table was asked for.</summary>
    internal int TablesAsked { get; private set; }

    /// <summary>What happens right after its table was given for the first time, such as a mail that arrives.</summary>
    internal Action? AfterTheFirstTable { get; set; }

    /// <summary>A column its table does not take.</summary>
    internal string? RefusedColumn { get; set; }

    /// <summary>Rows the table leaves out, as one that is not whole does.</summary>
    internal int RowsLeftOut { get; set; }

    /// <summary>Whether it does not say what it holds.</summary>
    internal bool TypeFails { get; set; }

    /// <summary>Whether it does not give the folders in it.</summary>
    internal bool FoldersFail { get; set; }

    /// <summary>Whether it does not say where it stands.</summary>
    internal bool PathFails { get; set; }

    public string Name { get; internal set; }

    public string EntryID { get; }

    public string FolderPath => PathFails ? throw StandInStore.Failed() : _path;

    public int DefaultItemType => TypeFails ? throw StandInStore.Failed() : _itemType;

    public StandInList<StandInFolder> Folders => FoldersFail ? throw StandInStore.Failed() : _folders;

    public StandInList<StandInItem> Items => new(Held);

    public StandInProperties PropertyAccessor { get; } = new();

    /// <summary>To Deleted Items with all it holds, and from there for good. It keeps its id, as in a data file.</summary>
    public void Delete()
    {
        Parent!.Folders.All.Remove(this);
        Parent = Parent == Store.DeletedItems ? null : Store.DeletedItems;
        Parent?.Folders.All.Add(this);
    }

    /// <summary>The rows whose subject has the text of a filter <c>LIKE '%text%'</c> in it.</summary>
    public StandInTable GetTable(string filter)
    {
        string text = filter.Split("LIKE '%")[1].Split("%'")[0];
        StandInTable table = GetTable();
        table.Keep(item => item.Subject?.Contains(text, StringComparison.OrdinalIgnoreCase) == true);
        return table;
    }

    public StandInTable GetTable()
    {
        TablesAsked++;
        if (TableFailures > 0)
        {
            TableFailures--;
            throw StandInStore.Failed();
        }

        StandInTable table = new(Held.Skip(RowsLeftOut).ToList(), RefusedColumn);
        AfterTheFirstTable?.Invoke();
        AfterTheFirstTable = null;
        return table;
    }

    internal StandInFolder Add(string name, int itemType)
    {
        StandInFolder child = new(Store, name, itemType, _path + "\\" + name) { Parent = this };
        Folders.All.Add(child);
        return child;
    }

    /// <summary>A contact, unless <paramref name="messageClass"/> says otherwise.</summary>
    internal StandInItem Put(string? subject, string messageClass = "IPM.Contact", string? fullName = null, string? company = null, string? body = null)
    {
        StandInItem item = new(this, Store.NextId())
        {
            Subject = subject,
            MessageClass = messageClass,
            FullName = fullName,
            CompanyName = company,
            Body = body,
        };
        Held.Add(item);
        return item;
    }

    internal StandInItem? Find(string id)
    {
        return Held.FirstOrDefault(i => i.EntryID == id)
            ?? _folders.All.Select(f => f.Find(id)).FirstOrDefault(i => i != null);
    }

    internal StandInFolder? FindFolder(string id)
    {
        return EntryID == id ? this : _folders.All.Select(f => f.FindFolder(id)).FirstOrDefault(f => f != null);
    }
}

/// <summary>One contact, contact group, appointment or mail.</summary>
public sealed class StandInItem
{
    private StandInFolder? _folder;
    private string _entryId;

    internal StandInItem(StandInFolder folder, string entryId)
    {
        _folder = folder;
        _entryId = entryId;
    }

    /// <summary>Another one after every move, and after a delete to Deleted Items, as in an Exchange mailbox.</summary>
    public string EntryID
    {
        get => IdDoesNotRead-- > 0 ? throw StandInStore.Failed() : _entryId;
        private set => _entryId = value;
    }

    /// <summary>How many times it does not give its id, before it does.</summary>
    internal int IdDoesNotRead { get; set; }

    public string? Subject { get; set; }

    public string? MessageClass { get; set; }

    public string? FullName { get; set; }

    public string? CompanyName { get; set; }

    public string? Body { get; set; }

    internal DateTime LastChange { get; set; } = new(2026, 12, 28, 9, 0, 0, DateTimeKind.Unspecified);

    internal int Size { get; set; } = 100;

    /// <summary>The folder it is in now, null once it is gone for good.</summary>
    internal StandInFolder? Folder => _folder;

    /// <summary>The same, as Outlook calls it.</summary>
    public object? Parent => _folder;

    /// <summary>What a move of it does in the place of moving it, given the folder it should go to.</summary>
    internal Func<StandInFolder, StandInItem>? MovedAs { get; set; }

    /// <summary>How many times it was moved, or should have been.</summary>
    internal int Moves { get; private set; }

    /// <summary>Whether a delete of it fails.</summary>
    internal bool DeleteFails { get; set; }

    /// <summary>To Deleted Items, and from there for good.</summary>
    public void Delete()
    {
        if (DeleteFails)
        {
            throw StandInStore.Failed();
        }

        StandInStore store = _folder!.Store;
        StandInFolder? target = _folder == store.DeletedItems ? null : store.DeletedItems;
        _folder.Held.Remove(this);
        target?.Held.Add(this);
        _folder = target;
        EntryID = store.NextId();
    }

    public StandInItem Move(StandInFolder target)
    {
        Moves++;
        if (MovedAs != null)
        {
            return MovedAs(target);
        }

        EntryID = target.Store.NextId();
        return Put(target);
    }

    /// <summary>Into another folder, and it keeps its id, as it can in a data file.</summary>
    internal StandInItem Put(StandInFolder target)
    {
        _folder!.Held.Remove(this);
        target.Held.Add(this);
        _folder = target;
        return this;
    }
}

/// <summary>A collection numbered from 1. A null in it stands for one that does not open.</summary>
public sealed class StandInList<T>
{
    internal StandInList(List<T> all) => All = all;

    internal List<T> All { get; }

    public int Count => All.Count;

    public T this[int position] => All[position - 1] ?? throw StandInStore.Failed();

    /// <summary>Takes one out for good.</summary>
    public void Remove(int position) => All.RemoveAt(position - 1);
}

/// <summary>MAPI properties by their names; one that is not there is not found.</summary>
public sealed class StandInProperties
{
    internal Dictionary<string, object> All { get; } = new(StringComparer.Ordinal);

    public object GetProperty(string name) => All.TryGetValue(name, out object? value) ? value : throw StandInStore.NotFound();
}

/// <summary>A folder's table, with the columns Outlook gives it until others are asked for.</summary>
public sealed class StandInTable
{
    private const string Proptag = "http://schemas.microsoft.com/mapi/proptag/";
    private readonly List<StandInItem> _rows;
    private int _next;

    internal StandInTable(List<StandInItem> rows, string? refusedColumn)
    {
        _rows = rows;
        Columns = new StandInColumns(refusedColumn);
    }

    public StandInColumns Columns { get; }

    public bool EndOfTable => _next >= _rows.Count;

    internal void Keep(Predicate<StandInItem> wanted) => _rows.RemoveAll(item => !wanted(item));

    public StandInRow GetNextRow() => new(this, _rows[_next++]);

    public object?[,] GetArray(int rows)
    {
        int count = Math.Min(rows, _rows.Count - _next);
        object?[,] block = new object?[count, Columns.Count];
        for (int r = 0; r < count; r++)
        {
            for (int c = 0; c < Columns.Count; c++)
            {
                block[r, c] = Value(_rows[_next + r], Columns[c + 1].Name);
            }
        }

        _next += count;
        return block;
    }

    internal static object? Value(StandInItem item, string column) => column switch
    {
        "EntryID" => item.EntryID,
        "Subject" => item.Subject,
        "MessageClass" => item.MessageClass,
        "Size" => item.Size,
        Proptag + "0x30080040" => item.LastChange,
        "FullName" or Proptag + "0x3001001F" => item.FullName,
        "CompanyName" or Proptag + "0x3A16001F" => item.CompanyName,
        "Body" or Proptag + "0x1000001F" => item.Body,
        _ => null,
    };
}

/// <summary>One row of a <see cref="StandInTable"/>, with the columns the table has when it is read.</summary>
public sealed class StandInRow
{
    private readonly StandInTable _table;
    private readonly StandInItem _item;

    internal StandInRow(StandInTable table, StandInItem item) => (_table, _item) = (table, item);

    public object? this[string column] => StandInTable.Value(_item, column);

    public object?[] GetValues() => Enumerable.Range(1, _table.Columns.Count).Select(c => this[_table.Columns[c].Name]).ToArray();
}

/// <summary>The columns of a <see cref="StandInTable"/>.</summary>
public sealed class StandInColumns
{
    private readonly List<string> _names = new() { "EntryID", "Subject", "CreationTime", "LastModificationTime", "MessageClass" };
    private readonly string? _refused;

    internal StandInColumns(string? refused) => _refused = refused;

    public int Count => _names.Count;

    public StandInColumn this[int position] => new(_names[position - 1]);

    public void RemoveAll() => _names.Clear();

    public StandInColumn Add(string name)
    {
        if (name == _refused)
        {
            throw new ArgumentException("the table does not take this column", nameof(name));
        }

        _names.Add(name);
        return new StandInColumn(name);
    }
}

/// <summary>One column.</summary>
public sealed record StandInColumn(string Name);
