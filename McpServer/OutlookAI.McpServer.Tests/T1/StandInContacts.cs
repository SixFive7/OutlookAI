using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook's contacts, folders and mailboxes as <c>OutlookComSession.ContactWork</c> asks for them, without Outlook. Only what
/// that code calls is here, under Outlook's own names, and every type is public, because the calls bind late.
/// </summary>
public static partial class StandInContacts
{
    private const string Tag = "http://schemas.microsoft.com/mapi/proptag/0x";

    /// <summary>When an item last changed.</summary>
    public const string LastChange = Tag + "30080040";

    /// <summary>Whether an attachment is the picture.</summary>
    public const string IsPhoto = Tag + "7FFF000B";

    /// <summary>The ordinary address of the first e-mail address.</summary>
    public const string Ordinary1 = "http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/8084001F";

    /// <summary>When every contact here last changed, until it is saved.</summary>
    public static readonly DateTime Noon = new(2026, 1, 2, 12, 0, 0, DateTimeKind.Utc);

    /// <summary>What Outlook answers for something that is not there.</summary>
    public static COMException NotFound() => new("not found", unchecked((int)0x8004010F));

    /// <summary>What Outlook answers when it fails.</summary>
    public static COMException Failed() => new("failed", unchecked((int)0x80004005));

    /// <summary>What a call gives when Outlook is no longer there.</summary>
    public static COMException NoOutlook() => new("gone", unchecked((int)0x800706BA));

    /// <summary>Outlook's lists, counted from 1; a null in one does not open.</summary>
    public sealed class ListOf<T>
        where T : class
    {
        private readonly List<T?> _all;

        /// <summary>Creates the list.</summary>
        public ListOf(params T?[] all) => _all = all.ToList();

        /// <summary>How many.</summary>
        public int Count => _all.Count;

        /// <summary>One of them.</summary>
        public T this[int position] => _all[position - 1] ?? throw Failed();
    }

    /// <summary>The properties of an object by their MAPI names.</summary>
    public sealed class MapiProperties
    {
        private readonly List<string>? _written;

        /// <summary>Creates them; a write is noted in the list.</summary>
        public MapiProperties(List<string>? written = null) => _written = written;

        /// <summary>The values.</summary>
        public Dictionary<string, object> Values { get; } = new();

        /// <summary>Gets one.</summary>
        public object GetProperty(string name) => Values.TryGetValue(name, out object? value) ? value : throw NotFound();

        /// <summary>Sets one.</summary>
        public void SetProperty(string name, object value)
        {
            Values[name] = value;
            _written?.Add(name[(name.LastIndexOfAny(new[] { '/', '#' }) + 1)..]);
        }
    }

    /// <summary>A mailbox or a data file.</summary>
    public sealed class Mailbox
    {
        private readonly Folder? _deletedItems;

        /// <summary>Creates a mailbox with these folders; the one called Deleted Items is that one.</summary>
        public Mailbox(string id, int type, params Folder?[] folders)
        {
            StoreID = id;
            ExchangeStoreType = type;
            _deletedItems = folders.FirstOrDefault(f => f?.Name == "Deleted Items");
            Top = new Folder("top of " + id, id, "IPF.Note", folders);
            Top.PutIn(this, null);
            PropertyAccessor.Values[Tag + "35DF0003"] = _deletedItems == null ? 0 : 8;
        }

        /// <summary>Its top folder.</summary>
        public Folder Top { get; }

        /// <summary>Its id.</summary>
        public string StoreID { get; }

        /// <summary>Its name.</summary>
        public string DisplayName => StoreID + " mailbox";

        /// <summary>What it is.</summary>
        public int ExchangeStoreType { get; }

        /// <summary>Its properties.</summary>
        public MapiProperties PropertyAccessor { get; } = new();

        /// <summary>Its top folder.</summary>
        public Folder GetRootFolder() => Top;

        /// <summary>A special folder; one that is not there would be made here, which no test allows.</summary>
        public Folder GetDefaultFolder(int kind)
        {
            return kind == 3 && _deletedItems != null ? _deletedItems : throw new InvalidOperationException("this call would have made a folder");
        }
    }

    /// <summary>A folder. It is its own property accessor.</summary>
    public sealed class Folder
    {
        private readonly Folder?[] _below;

        /// <summary>Creates a folder with these below it; a null does not open.</summary>
        public Folder(string id, string name, string? kind = "IPF.Contact", params Folder?[] below)
        {
            EntryID = id;
            Name = name;
            Kind = kind;
            _below = below;
            Folders = new ListOf<Folder>(below);
            Items = new NewItems(this);
        }

        /// <summary>Its id.</summary>
        public string EntryID { get; }

        /// <summary>Its name.</summary>
        public string Name { get; }

        /// <summary>Its container class.</summary>
        public string? Kind { get; }

        /// <summary>Whether Outlook hides it.</summary>
        public bool Hidden { get; init; }

        /// <summary>Whether it is a search folder.</summary>
        public bool IsSearch { get; init; }

        /// <summary>Whether it is only what a cached mailbox opens for an id no folder has.</summary>
        public bool IsNoFolder { get; init; }

        /// <summary>Whether it gives none of its properties.</summary>
        public bool Fails { get; init; }

        /// <summary>Its mailbox.</summary>
        public Mailbox? Store { get; private set; }

        /// <summary>The id of its mailbox.</summary>
        public string? StoreID => Store?.StoreID;

        /// <summary>The folder it is in.</summary>
        public object? Parent { get; private set; }

        /// <summary>The folders below it.</summary>
        public ListOf<Folder> Folders { get; }

        /// <summary>What it holds.</summary>
        public NewItems Items { get; }

        /// <summary>Its table.</summary>
        public Table? Rows { get; init; }

        /// <summary>Its properties.</summary>
        public Folder PropertyAccessor => this;

        /// <summary>Its table.</summary>
        public Table GetTable() => Rows!.FromTheTop();

        /// <summary>The ids of the contacts, or of the groups, that are in it.</summary>
        public Table GetTable(string filter)
        {
            int kind = filter.Contains("'IPM.DistList%'", StringComparison.Ordinal) ? 69 : 40;
            string[] ids = Holds!(this).Where(c => c.Class == kind).Select(c => c.EntryID).ToArray();
            return new Table(ids.Length, (row, _) => ids[row]);
        }

        /// <summary>Finds the contacts in a folder.</summary>
        public Func<Folder, IEnumerable<Contact>>? Holds { get; set; }

        /// <summary>The properties of a walk: name, count, whether it has folders, id, container class, whether it is hidden, type.</summary>
        public object?[] GetProperties(object[] names)
        {
            return Fails ? throw Failed() : new object?[] { Name, 3, _below.Length > 0, EntryID, Kind, Hidden, IsSearch ? 2 : 1 };
        }

        /// <summary>Its record key, the one property asked for alone.</summary>
        public object GetProperty(string name) => IsNoFolder ? throw NotFound() : name;

        /// <summary>Puts it and all below it in a mailbox.</summary>
        public void PutIn(Mailbox store, object? parent)
        {
            Store = store;
            Parent = parent;
            foreach (Folder? folder in _below)
            {
                folder?.PutIn(store, this);
            }
        }

        /// <summary>Every folder from here down.</summary>
        public IEnumerable<Folder> All() => _below.OfType<Folder>().SelectMany(f => f.All()).Prepend(this);
    }

    /// <summary>A folder's items, asked only to make a new one.</summary>
    public sealed class NewItems
    {
        private readonly Folder _folder;

        /// <summary>Creates the list.</summary>
        public NewItems(Folder folder) => _folder = folder;

        /// <summary>What was made last.</summary>
        public Contact? Made { get; private set; }

        /// <summary>What a new contact is like before anything is set.</summary>
        public Func<Contact> New { get; set; } = () => new Contact("new");

        /// <summary>Makes a contact (2) or a group (7), not saved.</summary>
        public Contact Add(int type)
        {
            Made = New();
            Made.Class = type == 7 ? 69 : 40;
            Made.Parent = _folder;
            return Made;
        }
    }

    /// <summary>A folder's table, whose columns are the ones asked for.</summary>
    public sealed class Table
    {
        private readonly int _rows;
        private readonly Func<int, string, object?> _cell;
        private int _next;

        /// <summary>Creates a table of this many rows, each cell by its row and the name of its column.</summary>
        public Table(int rows, Func<int, string, object?> cell)
        {
            _rows = rows;
            _cell = cell;
        }

        /// <summary>The columns.</summary>
        public TableColumns Columns { get; } = new();

        /// <summary>Whether every row was read.</summary>
        public bool EndOfTable => _next >= _rows;

        /// <summary>Back to the first row.</summary>
        public Table FromTheTop()
        {
            _next = 0;
            return this;
        }

        /// <summary>The next rows, by columns.</summary>
        public object GetArray(int most)
        {
            object?[,] page = new object?[Math.Min(most, _rows - _next), Columns.Names.Count];
            for (int r = 0; r < page.GetLength(0); r++, _next++)
            {
                for (int c = 0; c < page.GetLength(1); c++)
                {
                    page[r, c] = _cell(_next, Columns.Names[c]);
                }
            }

            return page;
        }
    }

    /// <summary>A table's columns.</summary>
    public sealed class TableColumns
    {
        /// <summary>Their names.</summary>
        public List<string> Names { get; } = new();

        /// <summary>Takes them all away.</summary>
        public void RemoveAll() => Names.Clear();

        /// <summary>Adds one.</summary>
        public object Add(string name)
        {
            Names.Add(name);
            return name;
        }
    }

    /// <summary>An attachment, a field a person added, or a member of a group.</summary>
    public sealed class Part
    {
        /// <summary>The attachment's name.</summary>
        public string? FileName { get; init; }

        /// <summary>The attachment's size.</summary>
        public int Size { get; init; } = 1;

        /// <summary>The field's or the member's name.</summary>
        public string? Name { get; init; }

        /// <summary>The field's value.</summary>
        public object? Value { get; init; }

        /// <summary>The member's address.</summary>
        public string? Address { get; init; }

        /// <summary>The attachment's or the member's properties.</summary>
        public MapiProperties PropertyAccessor { get; } = new();

        /// <summary>Whether Outlook takes the address.</summary>
        public bool Resolve() => !Address!.StartsWith("nobody", StringComparison.Ordinal);

        /// <summary>Saves the attachment.</summary>
        public void SaveAsFile(string path) => File.WriteAllText(path, FileName);
    }

    /// <summary>
    /// A contact, and a group when <see cref="Class"/> says so. It has a few fields of every kind; asking for another of a contact's
    /// properties fails, as Outlook can (<c>StandInContactFields.cs</c>). <see cref="Written"/> is what was done to it, in order.
    /// </summary>
    public sealed partial class Contact : IContactNotes
    {
        private readonly Dictionary<string, object?> _fields = new();
        private string? _savedAddress;

        /// <summary>Creates a contact.</summary>
        public Contact(string id)
        {
            EntryID = id;
            PropertyAccessor = new MapiProperties(Written);
            PropertyAccessor.Values[LastChange] = DateTime.SpecifyKind(Noon, DateTimeKind.Unspecified);
        }

        /// <summary>What was done to it.</summary>
        public List<string> Written { get; } = new();

        /// <summary>The field Outlook refuses to set.</summary>
        public string? Refused { get; init; }

        /// <summary>Whether saving fails.</summary>
        public bool SaveFails { get; init; }

        /// <summary>Whether Outlook has gone when its fields are read.</summary>
        public bool Gone { get; init; }

        /// <summary>What it is: 40 is a contact, 69 a group.</summary>
        public int Class { get; set; } = 40;

        /// <summary>Its id.</summary>
        public string EntryID { get; }

        /// <summary>The folder it is in.</summary>
        public object? Parent { get; set; }

        /// <summary>Its properties by MAPI name.</summary>
        public MapiProperties PropertyAccessor { get; }

        /// <summary>Whether it has no edits that are not saved.</summary>
        public bool Saved { get; set; } = true;

        /// <summary>Whether it has a reminder.</summary>
        public bool ReminderSet { get; set; }

        /// <summary>Whether it has a picture.</summary>
        public bool HasPicture { get; set; }

        /// <summary>Its attachments.</summary>
        public ListOf<Part> Attachments { get; set; } = new();

        /// <summary>The fields a person added.</summary>
        public ListOf<Part> UserProperties { get; set; } = new();

        /// <summary>The members of the group.</summary>
        public List<Part> Members { get; } = new();

        /// <summary>How many members.</summary>
        public int MemberCount => Members.Count;

        /// <summary>Its fields: a name, texts, dates, choices, a yes or no, the lists as text, and a group's name.</summary>
        public string? FullName { get => Get<string>(); set => Set(value); }

        /// <summary>A text.</summary>
        public string? FirstName { get => Get<string>(); set => Set(value); }

        /// <summary>A text.</summary>
        public string? Email1Address { get => Get<string>(); set => Set(value); }

        /// <summary>A text.</summary>
        public string? Email1DisplayName { get => Get<string>(); set => Set(value); }

        /// <summary>A text.</summary>
        public string? Email2DisplayName { get => Get<string>(); set => Set(value); }

        /// <summary>A text.</summary>
        public string? Email3DisplayName { get => Get<string>(); set => Set(value); }

        /// <summary>A text.</summary>
        public string? MobileTelephoneNumber { get => Get<string>(); set => Set(value); }

        /// <summary>A date.</summary>
        public DateTime Birthday { get => (DateTime)(Value() ?? new DateTime(4501, 1, 1)); set => Set(value); }

        /// <summary>A choice.</summary>
        public int Gender { get => (int)(Value() ?? 0); set => Set(value); }

        /// <summary>A yes or no.</summary>
        public bool Journal { get => (bool)(Value() ?? false); set => Set(value); }

        /// <summary>A list as text, which is cut at each comma.</summary>
        public string? Children
        {
            get => throw Failed();
            set
            {
                Set(value);
                PropertyAccessor.Values[Tag + "3A58101F"] = value!.Split(", ");
            }
        }

        /// <summary>A list as text, which the product only empties.</summary>
        public string? Categories { get => throw Failed(); set => Set(value); }

        /// <summary>The notes.</summary>
        public string? Body { get => Get<string>(); set => Set(value); }

        /// <summary>The notes with their formatting, which Outlook gives a late-bound call and takes only through its interface.</summary>
        public object? RTFBody => _fields.TryGetValue(nameof(RTFBody), out object? notes) ? notes
            : string.IsNullOrEmpty(Body) ? null : Encoding.ASCII.GetBytes(@"{\rtf1\ansi " + Body + "}");

        object? IContactNotes.RTFBody { get => throw Failed(); set => Set(value, nameof(RTFBody)); }

        /// <summary>Gives it these notes.</summary>
        public Contact WithNotes(object? rtf)
        {
            _fields[nameof(RTFBody)] = rtf;
            return this;
        }

        /// <summary>The group's name.</summary>
        public string? DLName { get => Get<string>(); set => Set(value); }

        /// <summary>Takes a picture.</summary>
        public void AddPicture(string path) => Written.Add("AddPicture " + path);

        /// <summary>Loses its picture.</summary>
        public void RemovePicture() => Written.Add("RemovePicture");

        /// <summary>One member.</summary>
        public Part GetMember(int position) => Members[position - 1];

        /// <summary>Takes a member.</summary>
        public void AddMember(object member)
        {
            Members.Add((Part)member);
            Written.Add("+" + ((Part)member).Address);
        }

        /// <summary>Loses a member.</summary>
        public void RemoveMember(object member)
        {
            Members.Remove((Part)member);
            Written.Add("-" + ((Part)member).Address);
        }

        /// <summary>
        /// Saves it, a minute later than the last time. With a new address the name shown with it becomes Outlook's own.
        /// </summary>
        public void Save()
        {
            if (SaveFails)
            {
                throw Failed();
            }

            if (Email1Address != _savedAddress && !string.IsNullOrEmpty(Email1Address))
            {
                _fields[nameof(Email1DisplayName)] = FullName + " (" + Email1Address + ")";
            }

            _savedAddress = Email1Address;
            PropertyAccessor.Values[LastChange] = ((DateTime)PropertyAccessor.Values[LastChange]).AddMinutes(1);
            Written.Add("Save");
        }

        /// <summary>Saves it to a file.</summary>
        public void SaveAs(string path, int type) => File.WriteAllText(path, FullName);

        /// <summary>Moves it, which gives it another id, and gives what is there then.</summary>
        public Contact Move(object target)
        {
            Written.Add("Move " + ((Folder)target).EntryID);
            Contact moved = new(EntryID + " moved") { Class = Class, FullName = FullName, Parent = target };
            moved.Written.Clear();
            Moved?.Invoke(moved);
            return moved;
        }

        /// <summary>Told of the contact a move gives.</summary>
        public Action<Contact>? Moved { get; set; }

        /// <summary>Deletes it, which Outlook does without giving anything back.</summary>
        public void Delete()
        {
            Written.Add("Delete");
            Deleted!(this);
        }

        /// <summary>Told that it is deleted.</summary>
        public Action<Contact>? Deleted { get; set; }

        private T? Get<T>([CallerMemberName] string name = "")
            where T : class
            => (T?)Value(name);

        private object? Value([CallerMemberName] string name = "") => Gone ? throw NoOutlook() : _fields.GetValueOrDefault(name);

        private void Set(object? value, [CallerMemberName] string name = "")
        {
            if (name == Refused)
            {
                throw Failed();
            }

            _fields[name] = value;
            Written.Add(name);
        }
    }

    /// <summary>A window and what it shows.</summary>
    public sealed class Window
    {
        /// <summary>The item.</summary>
        public object? CurrentItem { get; init; }
    }

    /// <summary>Outlook itself, both its application and its session.</summary>
    public sealed class Outlook
    {
        private readonly Mailbox[] _mailboxes;
        private readonly Dictionary<string, Contact> _contacts = new();

        /// <summary>Creates an Outlook with these mailboxes.</summary>
        public Outlook(params Mailbox[] mailboxes)
        {
            _mailboxes = mailboxes;
            foreach (Folder folder in mailboxes.SelectMany(m => m.Top.All()))
            {
                folder.Holds = here => _contacts.Values.Where(c => c.Parent == here);
            }
        }

        /// <summary>The user's own mailbox.</summary>
        public Mailbox DefaultStore => _mailboxes[0];

        /// <summary>The folder deleted contacts go to; null for the Deleted Items of their own mailbox, where they keep their id.</summary>
        public string? DeletesInto { get; init; }

        /// <summary>The mailboxes, which a folder id is tried against when it opens without one; none here.</summary>
        public ListOf<Mailbox> Stores { get; } = new();

        /// <summary>The open windows.</summary>
        public ListOf<Window> Inspectors { get; set; } = new();

        /// <summary>The folder a contact made of a file goes to; null for the one asked for.</summary>
        public string? MakesInto { get; init; }

        /// <summary>The file a contact was made of.</summary>
        public string? OpenedFile { get; private set; }

        /// <summary>Puts a contact in a folder.</summary>
        public Contact Put(Contact contact, string folderId)
        {
            contact.Parent = GetFolderFromID(folderId);
            contact.Written.Clear();
            Keep(contact);
            return contact;
        }

        /// <summary>Lets a contact be opened by its id, and what a move of it gives.</summary>
        public void Keep(Contact contact)
        {
            _contacts[contact.EntryID] = contact;
            contact.Moved = Keep;
            contact.Deleted = Bin;
        }

        private void Bin(Contact contact)
        {
            if (DeletesInto == null)
            {
                contact.Parent = ((Folder)contact.Parent!).Store!.GetDefaultFolder(3);
                return;
            }

            _contacts.Remove(contact.EntryID);
            Keep(new Contact(contact.EntryID + " deleted") { Class = contact.Class, FullName = contact.FullName, Parent = GetFolderFromID(DeletesInto) });
        }

        /// <summary>Opens an item.</summary>
        public object GetItemFromID(string id) => _contacts.TryGetValue(id, out Contact? contact) ? contact : throw NotFound();

        /// <summary>Opens an item.</summary>
        public object GetItemFromID(string id, string storeId) => GetItemFromID(id);

        /// <summary>Opens a folder.</summary>
        public Folder GetFolderFromID(string id) => _mailboxes.SelectMany(m => m.Top.All()).FirstOrDefault(f => f.EntryID == id) ?? throw NotFound();

        /// <summary>Opens a folder.</summary>
        public Folder GetFolderFromID(string id, string storeId) => GetFolderFromID(id);

        /// <summary>Makes a recipient of <c>name &lt;address&gt;</c>.</summary>
        public Part CreateRecipient(string text)
        {
            string[] parts = text.TrimEnd('>').Split('<');
            return new Part { Name = parts[0].Trim(), Address = parts[^1] };
        }

        /// <summary>Makes a contact of a file of one, not saved.</summary>
        public object CreateItemFromTemplate(string path, object folder)
        {
            OpenedFile = path;
            Contact made = new("made of a file") { FullName = File.ReadAllText(path), Email1Address = "jane@example.com", Email1DisplayName = "Jane at work", Parent = MakesInto == null ? folder : GetFolderFromID(MakesInto) };
            Keep(made);
            return made;
        }
    }
}
