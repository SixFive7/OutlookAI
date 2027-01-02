// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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

    /// <summary>The id of the appointment Outlook made of a birthday, and of an anniversary, on the contact.</summary>
    public static readonly (string Field, string Link)[] Days =
    {
        ("Birthday", "http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/804D0102"),
        ("Anniversary", "http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/804E0102"),
    };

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

        public ListOf(params T?[] all) => _all = all.ToList();

        public int Count => _all.Count;

        public T this[int position] => _all[position - 1] ?? throw Failed();
    }

    /// <summary>The properties of an object by their MAPI names.</summary>
    public sealed class MapiProperties
    {
        private readonly List<string>? _written;

        /// <summary>Creates them; a write is noted in the list.</summary>
        public MapiProperties(List<string>? written = null) => _written = written;

        public Dictionary<string, object> Values { get; } = new();

        /// <summary>The one that Outlook fails to read.</summary>
        public string? Unreadable { get; set; }

        public object GetProperty(string name) => name == Unreadable ? throw Failed() : Values.TryGetValue(name, out object? value) ? value : throw NotFound();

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

        public Folder Top { get; }

        public string StoreID { get; }

        public string DisplayName => StoreID + " mailbox";

        public int ExchangeStoreType { get; }

        public MapiProperties PropertyAccessor { get; } = new();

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

        public string EntryID { get; }

        public string Name { get; }

        /// <summary>Its container class.</summary>
        public string? Kind { get; }

        /// <summary>What Outlook makes in it: a contact, an appointment, and a mail anywhere else.</summary>
        public int DefaultItemType => Kind switch { "IPF.Contact" => 2, "IPF.Appointment" => 1, _ => 0 };

        public bool Hidden { get; init; }

        public bool IsSearch { get; init; }

        /// <summary>Whether it is only what a cached mailbox opens for an id no folder has.</summary>
        public bool IsNoFolder { get; init; }

        /// <summary>Whether it gives none of its properties.</summary>
        public bool Fails { get; init; }

        public Mailbox? Store { get; private set; }

        public string? StoreID => Store?.StoreID;

        public object? Parent { get; private set; }

        public ListOf<Folder> Folders { get; }

        public NewItems Items { get; }

        public Table? Rows { get; set; }

        /// <summary>How many items it says it holds; null for three.</summary>
        public int? Held { get; set; }

        /// <summary>Whether it does not say how many items it holds.</summary>
        public bool CountFails { get; set; }

        public Folder PropertyAccessor => this;

        /// <summary>A table of its own for every call, each at the top.</summary>
        public Table GetTable() => Rows!.Anew();

        /// <summary>The ids of the contacts, or of the groups, that are in it.</summary>
        public Table GetTable(string filter)
        {
            int kind = filter.Contains("'IPM.DistList%'", StringComparison.Ordinal) ? 69 : 40;
            string[] ids = Holds!(this).Where(c => c.Class == kind).Select(c => c.EntryID).ToArray();
            return new Table(ids.Length, (row, _) => ids[row]);
        }

        public Func<Folder, IEnumerable<Contact>>? Holds { get; set; }

        /// <summary>The properties of a walk: name, count, whether it has folders, id, container class, whether it is hidden, type.</summary>
        public object?[] GetProperties(object[] names)
        {
            return Fails ? throw Failed() : new object?[] { Name, CountFails ? null : Held ?? 3, _below.Length > 0, EntryID, Kind, Hidden, IsSearch ? 2 : 1 };
        }

        /// <summary>Its record key, the one property asked for alone.</summary>
        public object GetProperty(string name) => IsNoFolder ? throw NotFound() : name;

        public void PutIn(Mailbox store, object? parent)
        {
            Store = store;
            Parent = parent;
            foreach (Folder? folder in _below)
            {
                folder?.PutIn(store, this);
            }
        }

        public IEnumerable<Folder> All() => _below.OfType<Folder>().SelectMany(f => f.All()).Prepend(this);
    }

    /// <summary>A folder's items, asked only to make a new one.</summary>
    public sealed class NewItems
    {
        private readonly Folder _folder;

        public NewItems(Folder folder) => _folder = folder;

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

        public TableColumns Columns { get; } = new();

        public bool EndOfTable => _next >= _rows;

        public Table Anew() => new(_rows, _cell);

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
        public List<string> Names { get; } = new();

        public void RemoveAll() => Names.Clear();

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
        private readonly Dictionary<string, object?> _savedDays = new();
        private readonly string _id;
        private string? _savedAddress;
        private bool _saved = true;

        public Contact(string id)
        {
            _id = id;
            PropertyAccessor = new MapiProperties(Written);
            PropertyAccessor.Values[LastChange] = DateTime.SpecifyKind(Noon, DateTimeKind.Unspecified);
        }

        public List<string> Written { get; } = new();

        /// <summary>The field Outlook refuses to set.</summary>
        public string? Refused { get; init; }

        public bool SaveFails { get; init; }

        /// <summary>After how many saves the next one fails, and leaves its days as they were saved; null when none does.</summary>
        public int? SavesBeforeItFails { get; set; }

        /// <summary>Whether Outlook has gone when its fields are read.</summary>
        public bool Gone { get; init; }

        /// <summary>What it is: 40 is a contact, 69 a group.</summary>
        public int Class { get; set; } = 40;

        public string EntryID => GivesNoId ? throw Failed() : _id;

        /// <summary>Whether Outlook fails to give its id.</summary>
        public bool GivesNoId { get; init; }

        public object? Parent { get; set; }

        public MapiProperties PropertyAccessor { get; }

        /// <summary>Whether it has no edits that are not saved: none it was given, and none made since.</summary>
        public bool Saved { get => _saved && (Written.Count == 0 || Written[^1] == "Save"); set => _saved = value; }

        public bool ReminderSet { get; set; }

        public bool HasPicture { get; set; }

        public ListOf<Part> Attachments { get; set; } = new();

        /// <summary>The fields a person added.</summary>
        public ListOf<Part> UserProperties { get; set; } = new();

        public List<Part> Members { get; } = new();

        public int MemberCount => Members.Count;

        public string? FullName { get => Get<string>(); set => Set(value); }

        public string? FirstName { get => Get<string>(); set => Set(value); }

        public string? Email1Address { get => Get<string>(); set => Set(value); }

        public string? Email1DisplayName { get => Get<string>(); set => Set(value); }

        public string? Email2DisplayName { get => Get<string>(); set => Set(value); }

        public string? Email3DisplayName { get => Get<string>(); set => Set(value); }

        public string? MobileTelephoneNumber { get => Get<string>(); set => Set(value); }

        /// <summary>A date that is not filled in is 1 January 4501, as in Outlook.</summary>
        public DateTime Birthday { get => (DateTime)(Value() ?? new DateTime(4501, 1, 1)); set => Set(value); }

        public DateTime Anniversary { get => (DateTime)(Value() ?? new DateTime(4501, 1, 1)); set => Set(value); }

        public int Gender { get => (int)(Value() ?? 0); set => Set(value); }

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

        public string? Body { get => Get<string>(); set => Set(value); }

        /// <summary>The notes with their formatting, which Outlook gives a late-bound call and takes only through its interface.</summary>
        public object? RTFBody => _fields.TryGetValue(nameof(RTFBody), out object? notes) ? notes
            : string.IsNullOrEmpty(Body) ? null : Encoding.ASCII.GetBytes(@"{\rtf1\ansi " + Body + "}");

        object? IContactNotes.RTFBody { get => throw Failed(); set => Set(value, nameof(RTFBody)); }

        public Contact WithNotes(object? rtf)
        {
            _fields[nameof(RTFBody)] = rtf;
            return this;
        }

        /// <summary>The group's name.</summary>
        public string? DLName { get => Get<string>(); set => Set(value); }

        public void AddPicture(string path) => Written.Add("AddPicture " + path);

        public void RemovePicture() => Written.Add("RemovePicture");

        public Part GetMember(int position) => Members[position - 1];

        public void AddMember(object member)
        {
            Members.Add((Part)member);
            Written.Add("+" + ((Part)member).Address);
        }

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
            if (SaveFails || Written.Count(w => w == "Save") == SavesBeforeItFails)
            {
                foreach ((string field, _) in Days)
                {
                    _fields[field] = _savedDays.GetValueOrDefault(field);
                }

                throw Failed();
            }

            foreach ((string field, _) in Days)
            {
                _savedDays[field] = _fields.GetValueOrDefault(field);
            }

            if (Email1Address != _savedAddress && !string.IsNullOrEmpty(Email1Address))
            {
                _fields[nameof(Email1DisplayName)] = FullName + " (" + Email1Address + ")";
            }

            _savedAddress = Email1Address;
            PropertyAccessor.Values[LastChange] = ((DateTime)PropertyAccessor.Values[LastChange]).AddMinutes(1);
            Written.Add("Save");
            Dated?.Invoke(this, false);
        }

        /// <summary>Told that it was saved, or, with a yes, that it is about to be moved: what Outlook then does with its days.</summary>
        public Action<Contact, bool>? Dated { get; set; }

        /// <summary>One of its days; null when it is not filled in.</summary>
        public DateTime? DayOf(string field) => _fields.GetValueOrDefault(field) is DateTime { Year: < 4500 } day ? day : null;

        private Contact WithDaysOf(Contact other)
        {
            foreach ((string field, string link) in Days)
            {
                _fields[field] = _savedDays[field] = other._fields.GetValueOrDefault(field);
                if (other.PropertyAccessor.Values.TryGetValue(link, out object? id))
                {
                    PropertyAccessor.Values[link] = id;
                }
            }

            return this;
        }

        public void SaveAs(string path, int type) => File.WriteAllText(path, FullName);

        /// <summary>What a move or a delete of it does before it fails, given the folder it goes to, or null for a delete; null when it does not fail.</summary>
        public Action<Folder?>? LeavesBadly { get; set; }

        /// <summary>Moves it, which gives it another id, and gives what is there then.</summary>
        public Contact Move(object target)
        {
            Written.Add("Move " + ((Folder)target).EntryID);
            if (LeavesBadly != null)
            {
                LeavesBadly((Folder)target);
                throw Failed();
            }

            Dated?.Invoke(this, true);
            Contact moved = new Contact(EntryID + " moved") { Class = Class, FullName = FullName, Parent = target, SavesBeforeItFails = SavesBeforeItFails }.WithDaysOf(this);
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
            if (LeavesBadly != null)
            {
                LeavesBadly(null);
                throw Failed();
            }

            Deleted!(this);
        }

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

    /// <summary>The appointment Outlook made of a birthday or an anniversary.</summary>
    public sealed class Day
    {
        public Day(byte id, Folder calendar, bool fromTheStart)
        {
            Id = new[] { id };
            Parent = calendar;
            FromTheStart = fromTheStart;
        }

        /// <summary>Whether the contact had this day when it was saved for the first time.</summary>
        public bool FromTheStart { get; }

        /// <summary>Its id, as the contact holds it.</summary>
        public byte[] Id { get; }

        public Folder Parent { get; set; }

        /// <summary>Deletes it, to Deleted Items.</summary>
        public void Delete() => Parent = Parent.Store!.GetDefaultFolder(3);
    }

    /// <summary>A window and what it shows.</summary>
    public sealed class Window
    {
        private readonly object? _item;

        public object? CurrentItem { get => GivesNoItem ? throw Failed() : _item; init => _item = value; }

        /// <summary>Whether Outlook fails to give what it shows.</summary>
        public bool GivesNoItem { get; init; }
    }

    /// <summary>Outlook itself, both its application and its session.</summary>
    public sealed class Outlook
    {
        private readonly Mailbox[] _mailboxes;
        private readonly Dictionary<string, Contact> _contacts = new();

        public Outlook(params Mailbox[] mailboxes)
        {
            _mailboxes = mailboxes;
            foreach (Folder folder in mailboxes.SelectMany(m => m.Top.All()))
            {
                folder.Holds = here => _contacts.Values.Where(c => c.Parent == here);
            }
        }

        public Mailbox DefaultStore => _mailboxes[0];

        /// <summary>The folder deleted contacts go to; null for the Deleted Items of their own mailbox, where they keep their id.</summary>
        public string? DeletesInto { get; init; }

        /// <summary>The mailboxes, which a folder id is tried against when it opens without one; none here.</summary>
        public ListOf<Mailbox> Stores { get; } = new();

        public ListOf<Window> Inspectors { get; set; } = new();

        /// <summary>The folder a contact made of a file goes to; null for the one asked for.</summary>
        public string? MakesInto { get; init; }

        /// <summary>What else a contact made of a file holds.</summary>
        public Action<Contact>? FillsIn { get; set; }

        /// <summary>The file a contact was made of.</summary>
        public string? OpenedFile { get; private set; }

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
            contact.Dated = KeepDays;
        }

        /// <summary>The appointments Outlook made of its contacts' days.</summary>
        public List<Day> Appointments { get; } = new();

        public int DaysIn(string folderId) => Appointments.Count(a => a.Parent.EntryID == folderId);

        /// <summary>
        /// What Outlook 16.0.0.17932 does with the days of a contact. A day that is filled in goes into the calendar of the contact's
        /// mailbox, and one that is emptied out of its calendar. When that is another mailbox's, Outlook finds only a day the contact
        /// had from the start: of any other it leaves the appointment there, and makes one more in the mailbox the contact is moved
        /// out of.
        /// </summary>
        private void KeepDays(Contact contact, bool leaves)
        {
            Folder? calendar = ((Folder)contact.Parent!).Store?.Top.All().FirstOrDefault(f => f.DefaultItemType == 1);
            foreach ((string field, string link) in calendar == null ? Array.Empty<(string, string)>() : Days)
            {
                Dictionary<string, object> held = contact.PropertyAccessor.Values;
                Day? made = held.TryGetValue(link, out object? id) ? Appointments.FirstOrDefault(a => a.Id == id) : null;
                bool found = made != null && (made.FromTheStart || made.Parent.Store == calendar!.Store);
                if (contact.DayOf(field) == null)
                {
                    if (found)
                    {
                        made!.Delete();
                    }

                    held.Remove(link);
                }
                else if (leaves ? made != null && !found : !held.ContainsKey(link))
                {
                    Appointments.Add(new Day((byte)(Appointments.Count + 1), calendar!, contact.Written.Count(w => w == "Save") == 1));
                    held[link] = Appointments[^1].Id;
                }
            }
        }

        /// <summary>Lets a contact be gone, so that its id opens nothing.</summary>
        public void Lose(Contact contact) => _contacts.Remove(contact.EntryID);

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

        /// <summary>How Outlook fails to open any item; null when it opens them.</summary>
        public Exception? OpensNothing { get; set; }

        public object GetItemFromID(string id)
        {
            return OpensNothing != null ? throw OpensNothing : _contacts.TryGetValue(id, out Contact? contact) ? contact : Appointments.FirstOrDefault(a => Convert.ToHexString(a.Id) == id) ?? throw NotFound();
        }

        public object GetItemFromID(string id, string storeId) => GetItemFromID(id);

        public Folder GetFolderFromID(string id) => _mailboxes.SelectMany(m => m.Top.All()).FirstOrDefault(f => f.EntryID == id) ?? throw NotFound();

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
            FillsIn?.Invoke(made);
            Keep(made);
            return made;
        }
    }
}
