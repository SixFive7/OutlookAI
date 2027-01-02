// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.McpServer.Tests.T1;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Contacts folders in memory behind <see cref="IOutlookSession"/>, for the tests of the contact tools. It keeps the rules of
/// the contract: a contact that is moved gets another entry id, every write moves the time of the last change, and a write is
/// refused when that time is not the one expected or does not read. Any call can be made to fail, before or after it did its work.
/// </summary>
internal sealed class FakeContacts
{
    private readonly List<ComContactFolder> _folders = new();
    private readonly Dictionary<string, Contact> _copies = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _calls = new(StringComparer.Ordinal);
    private DateTime _now = new(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc);
    private int _nextId;

    /// <summary>The contacts there are, wherever they are.</summary>
    internal List<Contact> All { get; } = new();

    /// <summary>What the list of folders says it could not read.</summary>
    internal List<ComNotRead> NotRead { get; } = new();

    /// <summary>How many rows one page of a folder's table has.</summary>
    internal int RowsPerPage { get; set; } = 1000;

    /// <summary>What Outlook makes of a contact's values when it saves it.</summary>
    internal Action<Dictionary<string, string>>? OnSave { get; set; }

    /// <summary>What Outlook makes of the other values when one field, by this name, is set.</summary>
    internal Action<string, Dictionary<string, string>>? OnSet { get; set; }

    /// <summary>The fields each change was given, in order.</summary>
    internal List<IReadOnlyDictionary<string, string>> Given { get; } = new();

    /// <summary>The names of the contacts whose birthday was deleted with them.</summary>
    internal List<string> DeletedWithDays { get; } = new();

    /// <summary>What goes wrong at the given call of a member, from 1.</summary>
    internal Func<string, int, Fault?>? Fails { get; set; }

    /// <summary>The members that were called, in order.</summary>
    internal List<string> Calls { get; } = new();

    internal IOutlookSession Session => ForwardingSession.Create(Handle);

    /// <summary>Adds a folder and gives it back.</summary>
    internal ComContactFolder AddFolder(string store = "Work", string path = "Contacts", bool shared = false, bool hidden = false, bool forContacts = true)
    {
        ComContactFolder folder = new(
            TestFolders.FolderEntryId(store, path), path, StoreEntryId(store), store, shared, hidden, null, forContacts);
        _folders.Add(folder);
        return folder;
    }

    /// <summary>Adds a contact with these fields, given as name and value in turn.</summary>
    internal Contact Add(ComContactFolder folder, params string[] fields)
    {
        Contact contact = new() { EntryId = NewEntryId(folder.StoreDisplayName!), Folder = folder, Modified = Tick() };
        for (int i = 0; i < fields.Length; i += 2)
        {
            contact.Values[fields[i]] = fields[i + 1];
        }

        contact.IsGroup = contact.Values.ContainsKey(ContactFields.GroupName);
        All.Add(contact);
        return contact;
    }

    /// <summary>Does what a person does in Outlook meanwhile.</summary>
    internal void Touch(Contact contact, string field, string value)
    {
        contact.Values[field] = value;
        contact.Modified = Tick();
    }

    /// <summary>Moves a contact as a person does in Outlook, which gives it another id.</summary>
    internal void Drag(Contact contact, ComContactFolder target)
    {
        contact.Folder = target;
        contact.EntryId = NewEntryId(target.StoreDisplayName!);
        contact.Modified = Tick();
    }

    /// <summary>The names in a folder, in order; those in the Deleted Items of a mailbox when <paramref name="path"/> is null.</summary>
    internal string NamesIn(string store = "Work", string? path = "Contacts")
    {
        return string.Join(", ", All
            .Where(c => c.Folder.StoreDisplayName == store && c.Folder.Path == (path ?? "Deleted Items"))
            .Select(c => c.Values.TryGetValue("FullName", out string? name) ? name : c.Values.GetValueOrDefault(ContactFields.GroupName, "?"))
            .Order(StringComparer.Ordinal));
    }

    internal static string StoreEntryId(string store) => "store-" + store;

    private object? Handle(MethodInfo member, object?[]? args)
    {
        Calls.Add(member.Name);
        int nth = _calls[member.Name] = _calls.GetValueOrDefault(member.Name) + 1;
        Fault? fault = Fails?.Invoke(member.Name, nth);
        if (fault != null && !fault.AfterTheWork)
        {
            return Fail(member, args, fault);
        }

        object? result = Answer(member, args!);
        return fault != null ? Fail(member, args, fault) : result;
    }

    private static object? Fail(MethodInfo member, object?[]? args, Fault fault)
    {
        ProxyArgs.SetOut(member, args, "error", fault.Error);
        return fault.Exception != null ? throw fault.Exception : null;
    }

    private object? Answer(MethodInfo member, object?[] args)
    {
        switch (member.Name)
        {
            case nameof(IOutlookSession.GetStoreDetails):
                return TestFolders.WithRoots(_folders.Select(f => f.StoreDisplayName!).Distinct()
                    .Select(store => new ComStoreDetail(store, StoreEntryId(store), 0, true)));

            case nameof(IOutlookSession.ListContactFolders):
                return new ComContactFolders(
                    _folders.Where(f => !f.Hidden && (args[0] == null || f.StoreEntryId == (string?)args[0])).ToList(), NotRead);

            case nameof(IOutlookSession.TryDescribeContactFolder):
                ComContactFolder? described = FolderOf((string)args[0]!);
                ProxyArgs.SetOut(member, args, "error", described == null ? "FolderNotFound" : null);
                return described;

            case nameof(IOutlookSession.ReadContactRows):
                return Rows((string)args[0]!, (int)args[2]!);

            case nameof(IOutlookSession.TryReadContact):
                Contact? read = Find(args[0], args[1]);
                ProxyArgs.SetOut(member, args, "error", read == null ? "ItemNotFound" : null);
                return read?.Snapshot();

            case nameof(IOutlookSession.TryCopyContact):
                return Copy(member, args);

            case nameof(IOutlookSession.TryCreateContact):
                return Create(member, args, (string)args[0]!, contact => Set(contact, (IReadOnlyDictionary<string, string>)args[1]!));

            case nameof(IOutlookSession.TryRestoreContact):
                return Create(member, args, (string)args[1]!, contact => contact.TakeFrom(_copies[(string)args[0]!]));

            case nameof(IOutlookSession.TryChangeContact):
                return Write(member, args, contact =>
                {
                    Set(contact, (IReadOnlyDictionary<string, string>)args[3]!);
                    return null;
                });

            case nameof(IOutlookSession.TryMoveContact):
                return Write(member, args, contact =>
                {
                    string? refused = Move(contact, (string?)args[3]);
                    if ((bool)args[6]!)
                    {
                        DeletedWithDays.Add(contact.Values["FullName"]);
                    }

                    ProxyArgs.SetOut(member, args, "savedEntryId", refused == null ? contact.EntryId : null);
                    return refused;
                });

            default:
                throw new NotSupportedException("These contacts do not answer " + member.Name + ".");
        }
    }

    private ComContactRows Rows(string folderEntryId, int skip)
    {
        List<Contact> all = All.Where(c => c.Folder.EntryId == folderEntryId).ToList();
        List<ComContactRow> page = all.Skip(skip).Take(RowsPerPage)
            .Select(c => new ComContactRow(
                c.EntryId, c.IsGroup, c.Modified,
                c.Values.Where(v => ContactFields.Find(v.Key)!.Listed).ToDictionary(v => v.Key, v => v.Value)))
            .ToList();
        return new ComContactRows(page, skip + page.Count < all.Count ? skip + page.Count : null);
    }

    private ComContactCopy? Copy(MethodInfo member, object?[] args)
    {
        Contact? contact = Find(args[0], args[1]);
        ProxyArgs.SetOut(member, args, "error", contact == null ? "ItemNotFound" : null);
        if (contact == null)
        {
            return null;
        }

        Contact copy = new();
        copy.TakeFrom(contact);
        string file = Path.Combine((string)args[2]!, (string)args[3]!);
        foreach (string ending in new[] { ".msg", ".rtf", ".jpg" })
        {
            _copies[file + ending] = copy;
        }

        return new ComContactCopy(file + ".msg", contact.Values.ContainsKey("Body") ? file + ".rtf" : null, contact.HasPhoto ? file + ".jpg" : null);
    }

    private ComContact? Create(MethodInfo member, object?[] args, string folderEntryId, Action<Contact> fill)
    {
        ComContactFolder? folder = FolderOf(folderEntryId);
        if (folder == null)
        {
            ProxyArgs.SetOut(member, args, "error", "FolderNotFound");
            return null;
        }

        Contact contact = new() { EntryId = NewEntryId(folder.StoreDisplayName!), Folder = folder, Modified = Tick() };
        fill(contact);
        contact.IsGroup = contact.Values.ContainsKey(ContactFields.GroupName);
        All.Add(contact);
        ProxyArgs.SetOut(member, args, "savedEntryId", contact.EntryId);
        ProxyArgs.SetOut(member, args, "error", null);
        return contact.Snapshot();
    }

    private ComContact? Write(MethodInfo member, object?[] args, Func<Contact, string?> write)
    {
        Contact? contact = Find(args[0], args[1]);
        string? error = contact == null ? "ItemNotFound"
            : contact.Modified == null ? "LastChangeUnreadable"
            : (DateTime?)args[2] != contact.Modified ? "ChangedSince"
            : write(contact);
        ProxyArgs.SetOut(member, args, "error", error);
        return error == null ? contact!.Snapshot() : null;
    }

    private string? Move(Contact contact, string? targetEntryId)
    {
        string store = contact.Folder.StoreDisplayName!;
        ComContactFolder? target = targetEntryId != null
            ? FolderOf(targetEntryId)
            : new ComContactFolder(
                TestFolders.FolderEntryId(store, "Deleted Items"), "Deleted Items", contact.Folder.StoreEntryId, store, contact.Folder.Shared, false, null,
                forContacts: false, deletedItems: true);
        if (target == null || target.EntryId == contact.Folder.EntryId)
        {
            return target == null ? "FolderNotFound" : "AlreadyInTargetFolder";
        }

        Drag(contact, target);
        return null;
    }

    private void Set(Contact contact, IReadOnlyDictionary<string, string> values)
    {
        Given.Add(values);
        foreach (string name in ContactFields.All.Select(f => f.Name).Append(ContactFields.NotesFile).Append(ContactFields.Photo).Where(values.ContainsKey))
        {
            string value = values[name];
            if (name == ContactFields.Photo)
            {
                contact.PhotoBytes = value.Length == 0 ? null : _copies.TryGetValue(value, out Contact? copy) ? copy.PhotoBytes : 1000 + value.Length;
            }
            else if (name == ContactFields.NotesFile)
            {
                contact.Values["Body"] = _copies[value].Values["Body"];
                contact.FormattedNotes = _copies[value].FormattedNotes;
            }
            else if (value.Length == 0)
            {
                contact.Values.Remove(name);
            }
            else
            {
                contact.Values[name] = value;
            }

            if (name == "Body")
            {
                contact.FormattedNotes = null;
            }

            OnSet?.Invoke(name, contact.Values);
        }

        OnSave?.Invoke(contact.Values);
        contact.Modified = Tick();
    }

    private Contact? Find(object? entryId, object? storeId)
    {
        return All.FirstOrDefault(c => string.Equals(c.EntryId, (string?)entryId, StringComparison.OrdinalIgnoreCase)
            && (storeId == null || (string?)storeId == c.Folder.StoreEntryId));
    }

    private ComContactFolder? FolderOf(string entryId)
    {
        return _folders.FirstOrDefault(f => string.Equals(f.EntryId, entryId, StringComparison.OrdinalIgnoreCase));
    }

    private string NewEntryId(string store)
    {
        return "00000000" + Convert.ToHexString(TestFolders.Uid(store)) + (++_nextId).ToString("X8", CultureInfo.InvariantCulture);
    }

    private DateTime Tick() => _now = _now.AddSeconds(1);

    /// <summary>What goes wrong with a call: its error, or an exception; and whether it had done its work by then.</summary>
    internal sealed record Fault(string? Error = null, Exception? Exception = null, bool AfterTheWork = false);

    /// <summary>One contact.</summary>
    internal sealed class Contact
    {
        public string EntryId { get; set; } = string.Empty;

        public ComContactFolder Folder { get; set; } = null!;

        /// <summary>When it was last changed; null when Outlook does not say.</summary>
        public DateTime? Modified { get; set; }

        public bool IsGroup { get; set; }

        /// <summary>The size of its picture; null when it has none.</summary>
        public int? PhotoBytes { get; set; }

        public bool HasPhoto
        {
            get => PhotoBytes != null;
            set => PhotoBytes = value ? 2048 : null;
        }

        /// <summary>The hash of its notes with their formatting; null for plain ones.</summary>
        public string? FormattedNotes { get; set; }

        public Dictionary<string, string> Values { get; private set; } = new(StringComparer.Ordinal);

        public Dictionary<string, string> OwnFields { get; private set; } = new(StringComparer.Ordinal);

        /// <summary>The fields Outlook does not give, whatever is in them.</summary>
        public List<string> Unread { get; } = new();

        /// <summary>Everything in it, to compare.</summary>
        public string Text => string.Join("; ", Values.Concat(OwnFields).OrderBy(v => v.Key, StringComparer.Ordinal).Select(v => v.Key + "=" + v.Value))
            + (HasPhoto ? "; a picture" : string.Empty);

        public void TakeFrom(Contact other)
        {
            Values = new Dictionary<string, string>(other.Values, StringComparer.Ordinal);
            OwnFields = new Dictionary<string, string>(other.OwnFields, StringComparer.Ordinal);
            PhotoBytes = other.PhotoBytes;
            FormattedNotes = other.FormattedNotes;
            IsGroup = other.IsGroup;
        }

        public ComContact Snapshot()
        {
            return new ComContact(
                EntryId, Folder, IsGroup, Modified, Values.Where(v => !Unread.Contains(v.Key)).ToDictionary(v => v.Key, v => v.Value),
                OwnFields.Count == 0 ? null : new Dictionary<string, string>(OwnFields),
                HasPhoto ? new[] { new ComAttachmentInfo(1, "ContactPicture.jpg", PhotoBytes!.Value) } : Array.Empty<ComAttachmentInfo>(),
                HasPhoto ? 1 : null, Unread.ToList(), FormattedNotes);
        }
    }
}
