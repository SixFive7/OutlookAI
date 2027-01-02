// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The rules a test contact is made and touched under, with no Outlook in them, so that T1 proves each one
/// (<c>T1/LiveContactRulesTests</c>): where the tag goes, what is refused, and how a field's value reads as text.
/// </summary>
internal static class LiveContactRules
{
    /// <summary>What Outlook gives for a date nobody filled in.</summary>
    internal static readonly DateTime NoDate = new(4501, 1, 1);

    private static readonly string[] NameFields = { "FullName", "FirstName", "MiddleName", "LastName", "Title", "Suffix", "NickName" };

    /// <summary>The tag and the run's marker, as they stand in one field of every contact a test makes.</summary>
    internal static string TagAndMarker(string marker) => LiveOutlookTestMailer.SubjectTag + " " + marker;

    /// <summary>
    /// The field that carries the tag, and its value: a group's name; a contact's name suffix, which Outlook takes into the
    /// subject and the title of a birthday while the first and the last name stay ordinary; the company of a contact without
    /// a name; and the notes of a contact with neither. What the field held stays before the tag.
    /// </summary>
    internal static (string Field, string Value) TagFor(IReadOnlyDictionary<string, string> values, string marker)
    {
        string field = values.ContainsKey(ContactFields.GroupName)
            ? ContactFields.GroupName
            : NameFields.Any(f => values.TryGetValue(f, out string? name) && name.Length > 0)
                ? "Suffix"
                : values.TryGetValue("CompanyName", out string? company) && company.Length > 0 ? "CompanyName" : "Body";
        return (field, WithTag(values.TryGetValue(field, out string? own) ? own : null, marker));
    }

    /// <summary><paramref name="own"/> with the tag and the marker behind it; as it is when it carries both already.</summary>
    internal static string WithTag(string? own, string marker)
    {
        return CarriesTag(own, marker) ? own! : string.IsNullOrEmpty(own) ? TagAndMarker(marker) : own + " " + TagAndMarker(marker);
    }

    /// <summary>Whether a text carries the tag and this run's marker, both ordinally: the test before every change, move and delete.</summary>
    internal static bool CarriesTag(string? text, string marker) => LedgerPurgePlan.CarriesTagAndARecordedMarker(text, new[] { marker });

    /// <summary>
    /// Why these values may not be written on this machine, or null: on the Exchange machine no contact gets a birthday or an
    /// anniversary, because the calendar that receives the appointment may be the real mailbox's.
    /// </summary>
    internal static string? RefusalFor(LiveMachineProfile profile, bool hasDate)
    {
        return hasDate && profile != LiveMachineProfile.Portable
            ? "REFUSING a test contact with a birthday or an anniversary on this machine: Outlook makes an appointment of it, "
                + "and it is not known that it stays out of the real mailbox's calendar."
            : null;
    }

    /// <summary>
    /// A field's value as the text <see cref="ContactFields"/> describes; null when it is empty. Two stay as Outlook gives them:
    /// a list, because what stands between its parts is one of the things measured, and a moment, in the machine's time.
    /// </summary>
    internal static string? ToText(ContactField field, object? value)
    {
        ArgumentNullException.ThrowIfNull(field);
        switch (field.Kind)
        {
            case ContactFieldKind.Date:
                return value is DateTime day && day.Year < NoDate.Year ? day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : null;
            case ContactFieldKind.Moment:
                return value is DateTime moment && moment.Year < NoDate.Year ? moment.ToString("s", CultureInfo.InvariantCulture) : null;
            case ContactFieldKind.YesNo:
                return value is true ? "true" : null;
            case ContactFieldKind.Choice:
                int at = Convert.ToInt32(value, CultureInfo.InvariantCulture);
                string word = at >= 0 && at < field.Choices.Count ? field.Choices[at] : at.ToString(CultureInfo.InvariantCulture);
                return word == field.Unchosen ? null : word;
            default:
                string? text = value as string;
                return string.IsNullOrEmpty(text) ? null : text;
        }
    }

    /// <summary>The value to set for a field's text; an empty text gives what empties the field.</summary>
    internal static object FromText(ContactField field, string text)
    {
        ArgumentNullException.ThrowIfNull(field);
        ArgumentNullException.ThrowIfNull(text);
        switch (field.Kind)
        {
            case ContactFieldKind.Date:
            case ContactFieldKind.Moment:
                return text.Length == 0 ? NoDate : DateTime.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.None);
            case ContactFieldKind.YesNo:
                return text == "true";
            case ContactFieldKind.Choice:
                string word = text.Length == 0 ? field.Unchosen! : text;
                int at = field.Choices.ToList().IndexOf(word);
                return at >= 0 ? at : throw new ArgumentException("'" + word + "' is not a choice of " + field.Name + ".", nameof(text));
            default:
                return text;
        }
    }

    /// <summary>The fields in which two readings differ, each with both values.</summary>
    internal static IReadOnlyList<string> Differences(IReadOnlyDictionary<string, string> before, IReadOnlyDictionary<string, string> after)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(after);
        return before.Keys.Union(after.Keys)
            .Select(name => (Name: name, Was: before.GetValueOrDefault(name), Is: after.GetValueOrDefault(name)))
            .Where(d => !string.Equals(d.Was, d.Is, StringComparison.Ordinal))
            .Select(d => d.Name + ": " + Quoted(d.Was) + " -> " + Quoted(d.Is))
            .ToList();
    }

    private static string Quoted(string? text) => text == null ? "empty" : "'" + text + "'";
}

/// <summary>One attachment of a test contact.</summary>
/// <param name="Index">Its place, from 1.</param>
/// <param name="FileName">Its file name.</param>
/// <param name="Size">Its size as Outlook says it.</param>
/// <param name="Type"><c>Attachment.Type</c>: 1 is a file.</param>
/// <param name="IsPhoto">Whether it is marked as the contact's picture (0x7FFF); null when the property is not there.</param>
/// <param name="Hidden">Whether it is marked hidden (0x7FFE); null when the property is not there.</param>
internal sealed record TestContactAttachment(int Index, string? FileName, int Size, int Type, bool? IsPhoto, bool? Hidden);

/// <summary>One contact or contact group as Outlook gave it, every field by its own name.</summary>
/// <param name="EntryId">Its entry id.</param>
/// <param name="Subject">Its subject, which carries the tag.</param>
/// <param name="MarkUtc">When it last changed, UTC, from its MAPI property.</param>
/// <param name="Values">Every filled field of <see cref="ContactFields"/>, as text.</param>
/// <param name="Unread">The fields Outlook refused, each with its answer.</param>
/// <param name="Attachments">Its attachments.</param>
internal sealed record TestContactReading(
    string EntryId,
    string? Subject,
    DateTime? MarkUtc,
    IReadOnlyDictionary<string, string> Values,
    IReadOnlyList<string> Unread,
    IReadOnlyList<TestContactAttachment> Attachments);

/// <summary>An item of this run that a folder's table shows.</summary>
/// <param name="Store">The display name of its store.</param>
/// <param name="Folder">The path of its folder within that store.</param>
/// <param name="EntryId">Its entry id.</param>
/// <param name="Subject">Its subject.</param>
/// <param name="MessageClass">Its message class.</param>
internal sealed record TestContactItem(string Store, string Folder, string EntryId, string Subject, string MessageClass);

/// <summary>What the folders of one kind hold: this run's items, and how many items each folder has in all.</summary>
/// <param name="Items">This run's items.</param>
/// <param name="Totals">How many items each folder holds, by what its store is (<see cref="LiveContacts.Describe"/>) and its path there.</param>
internal sealed record TestContactCensus(IReadOnlyList<TestContactItem> Items, IReadOnlyDictionary<string, int> Totals);

/// <summary>COM references of one stretch of work, released together, the last one first.</summary>
internal sealed class ComScope : IDisposable
{
    private readonly Stack<object> _held = new();

    /// <summary>Holds <paramref name="comObject"/> until the scope ends. Outlook giving nothing is a failure here.</summary>
    internal dynamic Keep(object? comObject)
    {
        object given = comObject ?? throw new InvalidOperationException("Outlook gave nothing where an object was expected.");
        _held.Push(given);
        return given;
    }

    /// <summary>Releases everything held.</summary>
    public void Dispose()
    {
        while (_held.Count > 0)
        {
            LiveOutlookTestMailer.Release(_held.Pop());
        }
    }
}

/// <summary>
/// For tests only: makes, reads, changes, moves and removes the contacts and contact groups of a live run, late-bound and
/// through the session of <see cref="LiveOutlookTestMailer"/>. The tests hold the contact tools against what this reads, so
/// nothing here asks the tools.
/// <para>
/// Every contact carries the tag and the run's marker before it is first saved (<see cref="LiveContactRules.TagFor"/>),
/// every write asks <see cref="LiveStoreWriteGuard"/> for <see cref="StoreWriteKind.Contact"/>, a change, a move and a
/// delete look at the item's own subject first, and every entry id an item is made or met under goes into the ledger.
/// </para>
/// </summary>
internal sealed class LiveContacts
{
    internal const int CalendarFolder = 9;
    internal const int ContactsFolder = 10;
    internal const int DeletedItemsFolder = 3;

    internal const string AddressProperties = "http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/";
    internal const string CommonProperties = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/";
    internal const string TagProperties = "http://schemas.microsoft.com/mapi/proptag/0x";

    /// <summary>When an item last changed, UTC.</summary>
    internal const string LastChange = TagProperties + "30080040";

    /// <summary>The entry id of the appointment a birthday was made into, on the contact.</summary>
    internal const string BirthdayLink = AddressProperties + "804D0102";

    /// <summary>The same for the anniversary.</summary>
    internal const string AnniversaryLink = AddressProperties + "804E0102";

    /// <summary>Whether an attachment is the contact's picture.</summary>
    internal const string AttachmentIsPhoto = TagProperties + "7FFF000B";

    /// <summary>Whether an attachment is hidden.</summary>
    internal const string AttachmentHidden = TagProperties + "7FFE000B";

    private const int ContactItem = 2;
    private const int GroupItem = 7;
    private const int CalendarItems = 1;
    private const int ContactItems = 2;
    private const int Discard = 1;
    private const int UnicodeMessageFile = 9;

    /// <summary>What the clean-up is doing, for the message when Outlook does not come back from it.</summary>
    private static volatile string _doing = string.Empty;

    private readonly LiveTestSettings _settings;
    private string? _defaultStore;

    private LiveContacts(LiveTestSettings settings, string marker, object app, object session)
    {
        _settings = settings;
        Marker = marker;
        App = app;
        Session = session;
    }

    /// <summary>Outlook's Application.</summary>
    internal dynamic App { get; }

    /// <summary>Its NameSpace.</summary>
    internal dynamic Session { get; }

    /// <summary>The same contacts for a thread that has an Outlook session of its own.</summary>
    internal LiveContacts Through(object session) => new(_settings, Marker, App, session);

    /// <summary>The marker of this run's contacts.</summary>
    internal string Marker { get; }

    /// <summary>The test mailbox.</summary>
    internal string Hub => _settings.TestHubStoreDisplayName;

    /// <summary>Runs <paramref name="work"/> with Outlook on a thread of its own, as every operation of the mailer runs.</summary>
    internal static T Run<T>(LiveTestSettings settings, string marker, Func<LiveContacts, T> work, TimeSpan? budget = null)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(work);
        if (string.IsNullOrWhiteSpace(marker) || marker.Length < ArtifactLedger.MinimumMarkerLength)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(marker));
        }

        _doing = "work of the test";
        try
        {
            return LiveOutlookTestMailer.RunSta(
                () =>
                {
                    using ComScope com = new();
                    dynamic app = com.Keep(LiveOutlookTestMailer.CreateOutlookApplication());
                    dynamic session = com.Keep(app.GetNamespace("MAPI"));
                    return work(new LiveContacts(settings, marker, (object)app, (object)session));
                },
                budget);
        }
        catch (TimeoutException ex)
        {
            throw new TimeoutException(
                ex.Message + " It was at: " + _doing + "." + UserVisibleWindows.List("then", UserVisibleWindows.Take(), ComposeSurface.CountUserVisibleWindows()), ex);
        }
    }

    // ------------------------------------------------------------------ stores and folders

    /// <summary>The names of the profile's stores, in its order.</summary>
    internal IReadOnlyList<string> StoreNames()
    {
        List<string> names = new();
        EachStore((name, _) => names.Add(name));
        return names;
    }

    /// <summary>The stores a test may write contacts in: the hub first, then any other the allowlist grants.</summary>
    internal IReadOnlyList<string> WritableStores()
    {
        return StoreNames()
            .Where(s => LiveStoreWriteGuard.Allowlist.IsAllowed(s, StoreWriteKind.Contact))
            .OrderBy(s => LiveStoreWriteGuard.Allowlist.IsHub(s) ? 0 : 1)
            .ToList();
    }

    /// <summary>What a store is, for a result: never its name.</summary>
    internal string Describe(string store)
    {
        string kind = LiveStoreWriteGuard.Allowlist.IsHub(store)
            ? "hub"
            : LiveStoreWriteGuard.Allowlist.IsBystander(store) ? "bystander" : "other store";
        _defaultStore ??= DefaultStoreName();
        return string.Equals(store, _defaultStore, StringComparison.OrdinalIgnoreCase) ? kind + ", the profile's default store" : kind;
    }

    /// <summary>
    /// The entry id of a store's own Contacts, Calendar or Deleted Items, or null when it has none. Outlook is never asked for a
    /// folder in a way that makes one (<see cref="CorpusDefaultFolders"/>).
    /// </summary>
    internal string? DefaultFolderId(string store, int folder)
    {
        using ComScope com = new();
        dynamic opened = com.Keep(FindStore(store));
        ComSpecialFolderStore special = new((object)opened, (object)Session, (string)opened.StoreID);
        if (CorpusDefaultFolders.Resolve(special, folder, out object? found) != OutlookComSession.DefaultFolderResolution.Resolved)
        {
            return null;
        }

        return (string)com.Keep(found).EntryID;
    }

    /// <summary>
    /// Makes a contacts folder below the store's Contacts, under a name the test-folder cleanup removes, and gives its entry id.
    /// </summary>
    internal string MakeFolder(string store, string label)
    {
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Folder, "make a contacts folder");
        string parent = DefaultFolderId(store, ContactsFolder) ?? throw new InvalidOperationException("The store has no Contacts folder.");
        using ComScope com = new();
        dynamic children = com.Keep(com.Keep(Folder(store, parent)).Folders);
        return (string)com.Keep(children.Add(LiveOutlookTestMailer.TestFolderNamePrefix + " " + Marker + " " + label, ContactsFolder)).EntryID;
    }

    /// <summary>Opens a folder by its entry id; the caller releases it.</summary>
    internal object Folder(string store, string folderId) => Session.GetFolderFromID(folderId, StoreId(store));

    /// <summary>
    /// This run's items of the given classes in every calendar (<paramref name="kind"/> 1) or contacts folder (2) of every store,
    /// folders below others included, and in every Deleted Items; and how many items each of those folders holds in all. Reads
    /// tables, opens no item.
    /// </summary>
    private TestContactCensus Census(int kind, params string[] classes)
    {
        List<TestContactItem> items = new();
        Dictionary<string, int> totals = new(StringComparer.Ordinal);
        EachStore((name, store) =>
        {
            using ComScope com = new();
            string? deleted = DefaultFolderId(name, DeletedItemsFolder);
            Walk(com.Keep(((dynamic)store).GetRootFolder()));

            void Walk(dynamic folder)
            {
                using ComScope below = new();
                dynamic children = below.Keep(folder.Folders);
                int count = (int)children.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic child = below.Keep(children[i]);
                    bool isDeletedItems = string.Equals((string)child.EntryID, deleted, StringComparison.OrdinalIgnoreCase);
                    if (isDeletedItems || (int)child.DefaultItemType == kind)
                    {
                        string path = WithinStore((string)child.FolderPath);
                        string place = Describe(name) + " " + path;
                        dynamic held = below.Keep(child.Items);
                        totals[place] = totals.GetValueOrDefault(place) + (int)held.Count;
                        items.AddRange(Rows((object)child, name, path)
                            .Where(i => classes.Any(c => i.MessageClass.StartsWith(c, StringComparison.OrdinalIgnoreCase))));
                    }

                    Walk(child);
                }
            }
        });
        foreach (TestContactItem item in items)
        {
            Remember(item.Store, item.EntryId, "census");
        }

        return new TestContactCensus(items, totals);
    }

    /// <summary>How many items a folder holds, whatever they are called.</summary>
    internal int Holds(string store, string folderId)
    {
        using ComScope com = new();
        return (int)com.Keep(com.Keep(Folder(store, folderId)).Items).Count;
    }

    /// <summary>This run's appointments: the birthdays and anniversaries Outlook made of its contacts.</summary>
    internal TestContactCensus Appointments() => Census(CalendarItems, "IPM.Appointment");

    /// <summary>This run's contacts and contact groups.</summary>
    internal TestContactCensus Contacts() => Census(ContactItems, "IPM.Contact", "IPM.DistList");

    // ------------------------------------------------------------------ writing

    /// <summary>
    /// Makes a contact, or a group when the values have <c>DLName</c>, in a folder of a store - its Contacts when none is named -
    /// and gives its entry id. The fields are set in the order of <see cref="ContactFields.All"/>, then the tag.
    /// <paramref name="beforeSave"/> gets the item with everything set and not saved, <paramref name="afterSave"/> the same item
    /// right after.
    /// </summary>
    internal string Create(
        string store,
        IReadOnlyDictionary<string, string> values,
        string? folderId = null,
        Action<object>? beforeSave = null,
        Action<object>? afterSave = null)
    {
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Contact, "create a contact");
        folderId ??= DefaultFolderId(store, ContactsFolder) ?? throw new InvalidOperationException("The store has no Contacts folder.");
        using ComScope com = new();
        dynamic items = com.Keep(com.Keep(Folder(store, folderId)).Items);
        dynamic item = com.Keep(items.Add(values.ContainsKey(ContactFields.GroupName) ? GroupItem : ContactItem));
        Set((object)item, values);
        (string field, string tagged) = LiveContactRules.TagFor(values, Marker);
        SetProperty((object)item, field, tagged);
        beforeSave?.Invoke((object)item);
        return SaveOwn(store, (object)item, afterSave);
    }

    /// <summary>
    /// A contact with these fields set, handed to <paramref name="read"/> and thrown away: it is never saved, so it needs no tag.
    /// </summary>
    internal T Unsaved<T>(IReadOnlyDictionary<string, string> values, Func<object, T> read)
    {
        ArgumentNullException.ThrowIfNull(read);
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Contact, "fill in a contact");
        string folderId = DefaultFolderId(Hub, ContactsFolder) ?? throw new InvalidOperationException("The store has no Contacts folder.");
        using ComScope com = new();
        dynamic items = com.Keep(com.Keep(Folder(Hub, folderId)).Items);
        dynamic item = com.Keep(items.Add(values.ContainsKey(ContactFields.GroupName) ? GroupItem : ContactItem));
        try
        {
            Set((object)item, values);
            return read((object)item);
        }
        finally
        {
            item.Close(Discard);
        }
    }

    /// <summary>
    /// Opens one of this run's contacts, hands it to <paramref name="change"/>, saves it and gives its entry id. When the change
    /// took the tag away - a full name set anew does - it is put back before the save.
    /// </summary>
    internal string Change(string store, string entryId, Action<object> change, Action<object>? afterSave = null)
    {
        ArgumentNullException.ThrowIfNull(change);
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Contact, "change a contact");
        using ComScope com = new();
        dynamic item = com.Keep(OpenOwn(store, entryId));
        change((object)item);
        return SaveOwn(store, (object)item, afterSave);
    }

    /// <summary>
    /// Does <paramref name="work"/> while one of this run's contacts is open in a window, as a person has it: with
    /// <paramref name="edit"/> typed into it and not saved, or as it is. The window closes with the edit thrown away.
    /// </summary>
    internal T WhileOpen<T>(string store, string entryId, Action<object>? edit, Func<T> work)
    {
        ArgumentNullException.ThrowIfNull(work);
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Contact, "open a contact in a window");
        using ComScope com = new();
        dynamic item = com.Keep(OpenOwn(store, entryId));
        item.Display(false);
        try
        {
            edit?.Invoke((object)item);
            return work();
        }
        finally
        {
            item.Close(Discard);
        }
    }

    /// <summary>Removes an empty contacts folder of this run for good: from its place, then from Deleted Items.</summary>
    internal void RemoveFolder(string store, string folderId)
    {
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Folder, "remove a contacts folder");
        using ComScope com = new();
        dynamic folder = com.Keep(Folder(store, folderId));
        string name = (string)folder.Name;
        if (!name.StartsWith(LiveOutlookTestMailer.TestFolderNamePrefix + " " + Marker, StringComparison.Ordinal) || (int)com.Keep(folder.Items).Count != 0)
        {
            throw new InvalidOperationException("Refusing to remove the folder: it is not one of this run, or it is not empty (S3).");
        }

        folder.Delete();
        com.Keep(com.Keep(com.Keep(Folder(store, DefaultFolderId(store, DeletedItemsFolder)!)).Folders)[name]).Delete();
    }

    /// <summary>
    /// Moves one of this run's contacts, or a birthday of one, to a folder of a store the test may write in, and gives the entry
    /// id it has there. To Deleted Items it is deleted: of a contact that is moved there Outlook makes a mail besides.
    /// </summary>
    internal string Move(string store, string entryId, string targetStore, string targetFolderId)
    {
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Contact, "move a contact");
        LiveStoreWriteGuard.Assert(targetStore, StoreWriteKind.Contact, "move a contact");
        using ComScope com = new();
        dynamic item = com.Keep(OpenOwn(store, entryId));
        if (string.Equals(targetFolderId, DefaultFolderId(store, DeletedItemsFolder), StringComparison.OrdinalIgnoreCase))
        {
            List<TestContactItem> before = OwnItems();
            item.Delete();
            return Remember(store, OwnItems().Except(before).Single().EntryId, "delete");
        }

        dynamic target = com.Keep(Folder(targetStore, targetFolderId));
        return Remember(targetStore, (string)com.Keep(item.Move(target)).EntryID, "move");
    }

    /// <summary>Moves one to the Deleted Items of its own store.</summary>
    internal string MoveToDeletedItems(string store, string entryId)
    {
        return Move(store, entryId, store, DefaultFolderId(store, DeletedItemsFolder) ?? throw new InvalidOperationException("The store has no Deleted Items."));
    }

    /// <summary>Writes one of this run's contacts to a .msg file, with Unicode text.</summary>
    internal void SaveToFile(string store, string entryId, string path)
    {
        using ComScope com = new();
        com.Keep(OpenOwn(store, entryId)).SaveAs(path, UnicodeMessageFile);
    }

    /// <summary>
    /// Makes a contact again in a folder from the .msg file Outlook made of one of this run's contacts, as of a template, and
    /// gives its entry id. <paramref name="opened"/> gets the item before it is saved.
    /// </summary>
    internal string PutBackFromFile(string path, string store, string folderId, Action<object>? opened = null)
    {
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Contact, "put a contact back from a file");
        using ComScope com = new();
        dynamic item = com.Keep(App.CreateItemFromTemplate(path, com.Keep(Folder(store, folderId))));
        RequireOwn((object)item);
        opened?.Invoke((object)item);
        item.Save();
        return Remember(store, (string)item.EntryID, "put back from a file");
    }

    /// <summary>Outlook's own copy of a contact beside it (<c>Copy</c>), and its entry id.</summary>
    internal string Copy(string store, string entryId)
    {
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Contact, "copy a contact");
        using ComScope com = new();
        return Remember(store, (string)com.Keep(com.Keep(OpenOwn(store, entryId)).Copy()).EntryID, "copy");
    }

    /// <summary>Sets the fields in the order of <see cref="ContactFields.All"/>, each by its own name; an empty text empties one.</summary>
    internal void Set(object item, IReadOnlyDictionary<string, string> values)
    {
        foreach (ContactField field in ContactFields.All.Where(f => values.ContainsKey(f.Name)))
        {
            if (field.Name == ContactFields.Members)
            {
                foreach (string member in values[field.Name].Split(ContactFields.ListSeparator, StringSplitOptions.RemoveEmptyEntries))
                {
                    AddMember(item, member);
                }
            }
            else
            {
                SetProperty(item, field.Name, LiveContactRules.FromText(field, values[field.Name]));
            }
        }

        if (values.TryGetValue(ContactFields.Photo, out string? picture))
        {
            ((dynamic)item).AddPicture(picture);
        }
    }

    /// <summary>Adds a member to a group: a recipient made of <paramref name="member"/>, an address with or without a name.</summary>
    internal void AddMember(object group, string member)
    {
        using ComScope com = new();
        ((dynamic)group).AddMember(com.Keep(Recipient(member)));
    }

    /// <summary>A recipient made of an address with or without a name, resolved; the caller releases it.</summary>
    internal object Recipient(string member)
    {
        dynamic recipient = Session.CreateRecipient(member);
        recipient.Resolve();
        return recipient;
    }

    /// <summary>
    /// This run's one contact with an e-mail address as Outlook's address book has it, which is what a person adds to a group. The
    /// caller releases it.
    /// </summary>
    internal object FromTheAddressBook()
    {
        using ComScope com = new();
        dynamic lists = com.Keep(Session.AddressLists);
        for (int n = 1; n <= (int)lists.Count; n++)
        {
            using ComScope held = new();
            dynamic entries = held.Keep(held.Keep(lists[n]).AddressEntries);
            int count = (int)entries.Count;
            for (int e = 1; e <= count; e++)
            {
                using ComScope one = new();
                dynamic entry = one.Keep(entries[e]);
                if (((string?)entry.Name)?.Contains(Marker, StringComparison.Ordinal) == true)
                {
                    return Session.GetRecipientFromID((string)entry.ID);
                }
            }
        }

        throw new InvalidOperationException("Outlook's address book does not have this run's contact.");
    }

    // ------------------------------------------------------------------ reading

    /// <summary>Opens an item by its entry id; the caller releases it.</summary>
    internal object Open(string store, string entryId) => Session.GetItemFromID(entryId, StoreId(store));

    /// <summary>Opens an item and hands it to <paramref name="read"/>.</summary>
    internal T With<T>(string store, string entryId, Func<object, T> read)
    {
        ArgumentNullException.ThrowIfNull(read);
        using ComScope com = new();
        return read((object)com.Keep(Open(store, entryId)));
    }

    /// <summary>Whether the entry id still opens an item.</summary>
    internal bool Opens(string store, string entryId)
    {
        try
        {
            return With(store, entryId, _ => true);
        }
        catch (Exception ex) when (ComObjects.IsCallFailure(ex))
        {
            return false;
        }
    }

    /// <summary>One contact or group, opened by its entry id and read whole.</summary>
    internal TestContactReading Read(string store, string entryId) => With(store, entryId, ReadItem);

    /// <summary>Every field of an open contact or group.</summary>
    internal TestContactReading ReadItem(object item)
    {
        bool group = ((string?)GetProperty(item, "MessageClass") ?? string.Empty).StartsWith("IPM.DistList", StringComparison.OrdinalIgnoreCase);
        Dictionary<string, string> values = new(StringComparer.Ordinal);
        List<string> unread = new();
        foreach (ContactField field in ContactFields.All.Where(f => group ? f.OnGroup : f.OnContact))
        {
            try
            {
                string? text = field.Name == ContactFields.Members
                    ? string.Join(ContactFields.ListSeparator, Members(item))
                    : LiveContactRules.ToText(field, GetProperty(item, field.Name));
                if (!string.IsNullOrEmpty(text))
                {
                    values[field.Name] = text;
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                unread.Add(field.Name + ": " + ComObjects.DescribeFailure(ex));
            }
        }

        return new TestContactReading(
            (string?)GetProperty(item, "EntryID") ?? string.Empty,
            (string?)GetProperty(item, "Subject"),
            MapiProperty(item, LastChange) as DateTime?,
            values,
            unread,
            Attachments(item));
    }

    /// <summary>A table of this run's items in a folder, with these columns; the scope holds it.</summary>
    internal dynamic Table(ComScope com, object folder, params string[] columns)
    {
        dynamic table = com.Keep(((dynamic)folder).GetTable("@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + Marker + "%'"));
        dynamic held = com.Keep(table.Columns);
        held.RemoveAll();
        foreach (string column in columns)
        {
            com.Keep(held.Add(column));
        }

        return table;
    }

    /// <summary>The rows of such a table, read one by one.</summary>
    internal List<object?[]> ReadTable(object folder, params string[] columns)
    {
        using ComScope com = new();
        List<object?[]> rows = new();
        dynamic table = Table(com, folder, columns);
        while (!(bool)table.EndOfTable)
        {
            rows.Add((object?[])com.Keep(table.GetNextRow()).GetValues());
        }

        return rows;
    }

    /// <summary>A group's members, each as its name and its address.</summary>
    internal static IReadOnlyList<string> Members(object group)
    {
        List<string> members = new();
        int count = (int)((dynamic)group).MemberCount;
        for (int i = 1; i <= count; i++)
        {
            using ComScope com = new();
            dynamic member = com.Keep(((dynamic)group).GetMember(i));
            members.Add((string?)member.Name + " <" + (string?)member.Address + ">");
        }

        return members;
    }

    /// <summary>An item's attachments.</summary>
    internal static IReadOnlyList<TestContactAttachment> Attachments(object item)
    {
        using ComScope com = new();
        List<TestContactAttachment> attachments = new();
        dynamic all = com.Keep(((dynamic)item).Attachments);
        int count = (int)all.Count;
        for (int i = 1; i <= count; i++)
        {
            dynamic one = com.Keep(all[i]);
            attachments.Add(new TestContactAttachment(
                i,
                (string?)one.FileName,
                (int)one.Size,
                (int)one.Type,
                MapiProperty((object)one, AttachmentIsPhoto) as bool?,
                MapiProperty((object)one, AttachmentHidden) as bool?));
        }

        return attachments;
    }

    /// <summary>
    /// The appointment one of the contact's two links names, as this run's item, or null when the contact has no link or it opens
    /// nothing. It is looked for in every store, because the link holds no store.
    /// </summary>
    internal TestContactItem? LinkedAppointment(object contact, string link)
    {
        if (LinkId(contact, link) is not string id)
        {
            return null;
        }

        TestContactItem? found = null;
        EachStore((name, store) =>
        {
            if (found != null)
            {
                return;
            }

            using ComScope com = new();
            try
            {
                dynamic appointment = com.Keep(Session.GetItemFromID(id, (string)((dynamic)store).StoreID));
                dynamic folder = com.Keep(appointment.Parent);
                found = new TestContactItem(name, WithinStore((string)folder.FolderPath), (string)appointment.EntryID, (string?)appointment.Subject ?? string.Empty, (string)appointment.MessageClass);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }
        });
        return found;
    }

    /// <summary>The entry id one of the contact's two links holds, or null.</summary>
    internal static string? LinkId(object contact, string link) => HexOf(MapiProperty(contact, link));

    /// <summary>A binary property as Outlook gives it, in hexadecimal; null when it is not there or empty.</summary>
    internal static string? HexOf(object? value)
    {
        byte[]? id = value switch
        {
            byte[] bytes => bytes,
            object[] cells => cells.OfType<byte>().ToArray(),
            _ => null,
        };
        return id is { Length: > 0 } ? Hex.Upper(id) : null;
    }

    /// <summary>A property by its object-model name.</summary>
    internal static object? GetProperty(object item, string name) => Invoke(item, name, BindingFlags.GetProperty, null);

    /// <summary>Sets a property by its object-model name.</summary>
    internal static void SetProperty(object item, string name, object? value) => Invoke(item, name, BindingFlags.SetProperty, new[] { value });

    /// <summary>A property by its MAPI address, or null when the item does not have it.</summary>
    internal static object? MapiProperty(object item, string address)
    {
        using ComScope com = new();
        dynamic accessor = com.Keep(((dynamic)item).PropertyAccessor);
        try
        {
            return (object?)accessor.GetProperty(address);
        }
        catch (Exception ex) when (ComObjects.IsCallFailure(ex))
        {
            return null;
        }
    }

    /// <summary>Sets a property by its MAPI address.</summary>
    internal static void SetMapiProperty(object item, string address, object value)
    {
        using ComScope com = new();
        com.Keep(((dynamic)item).PropertyAccessor).SetProperty(address, value);
    }

    // ------------------------------------------------------------------ removing

    /// <summary>
    /// Removes everything of this run's contacts for good: each contact, group and birthday the folders show, by its entry id and
    /// its tag through <see cref="LiveOutlookTestMailer.DeleteItemByEntryId"/>, then from Deleted Items, then the contacts folders
    /// made. What lies in such a folder goes to Contacts first: an item deleted in place can make the folder undeletable
    /// (<see cref="LiveOutlookTestMailer.DeleteTestFolders"/>). Gives how many are still there. A birthday in a store no test may
    /// write in is left, and counted.
    /// </summary>
    internal static int RemoveAll(LiveTestSettings settings, string marker)
    {
        ArgumentNullException.ThrowIfNull(settings);
        int left = Run(settings, marker, contacts => contacts.RemoveItems());
        foreach (string store in Run(settings, marker, contacts => contacts.WritableStores()))
        {
            if (LiveStoreWriteGuard.Allowlist.IsAllowed(store, StoreWriteKind.Folder))
            {
                _ = LiveOutlookTestMailer.DeleteTestFolders(store);
            }
        }

        return left;
    }

    /// <summary>What <see cref="RemoveAll"/> does with the items; the folders stay.</summary>
    internal int RemoveItems()
    {
        _doing = "looking for what this run made";
        List<TestContactItem> left = OwnItems();
        for (int pass = 0; pass < 4 && left.Count > 0; pass++)
        {
            foreach (TestContactItem item in left.Where(i => LiveStoreWriteGuard.Allowlist.IsAllowed(i.Store, StoreWriteKind.Contact)))
            {
                _doing = "pass " + (pass + 1) + ", deleting an " + item.MessageClass + " from '" + item.Folder + "'";
                string entryId = item.Folder.Contains(LiveOutlookTestMailer.TestFolderNamePrefix, StringComparison.Ordinal)
                    ? Move(item.Store, item.EntryId, item.Store, DefaultFolderId(item.Store, ContactsFolder)!)
                    : item.EntryId;
                _ = LiveOutlookTestMailer.DeleteItemByEntryId(item.Store, entryId, Marker);
            }

            _doing = "looking again after pass " + (pass + 1);
            left = OwnItems();
        }

        return left.Count;
    }

    private List<TestContactItem> OwnItems() => Contacts().Items.Concat(Appointments().Items).DistinctBy(i => i.EntryId).ToList();

    /// <summary>
    /// Gives a birthday whose title lacks the tag the tag and the marker, so that the cleanup may take it: only the appointment
    /// the link of one of this run's own contacts names, and only in a store a test may write in.
    /// </summary>
    internal bool TagLinkedAppointment(object contact, string link)
    {
        RequireOwn(contact);
        if (LinkedAppointment(contact, link) is not TestContactItem appointment || LiveContactRules.CarriesTag(appointment.Subject, Marker))
        {
            return false;
        }

        LiveStoreWriteGuard.Assert(appointment.Store, StoreWriteKind.Contact, "tag a birthday");
        using ComScope com = new();
        dynamic opened = com.Keep(Open(appointment.Store, appointment.EntryId));
        opened.Subject = LiveContactRules.WithTag(appointment.Subject, Marker);
        opened.Save();
        Remember(appointment.Store, (string)opened.EntryID, "tag a birthday");
        return true;
    }

    // ------------------------------------------------------------------ the parts

    private object OpenOwn(string store, string entryId)
    {
        object item = Open(store, entryId);
        try
        {
            RequireOwn(item);
            return item;
        }
        catch
        {
            LiveOutlookTestMailer.Release(item);
            throw;
        }
    }

    private void RequireOwn(object item)
    {
        if (!LiveContactRules.CarriesTag((string?)GetProperty(item, "Subject"), Marker))
        {
            throw new InvalidOperationException("Refusing to touch the item: its subject does not carry both the test tag and this run's marker (S3).");
        }
    }

    /// <summary>Saves an item with the tag in place, and makes sure its subject carries it: every net selects by the subject.</summary>
    private string SaveOwn(string store, object item, Action<object>? afterSave)
    {
        bool group = GetProperty(item, "MessageClass") is string kind && kind.StartsWith("IPM.DistList", StringComparison.OrdinalIgnoreCase);
        if (!group)
        {
            bool hasDate = new[] { "Birthday", "Anniversary" }.Any(f => GetProperty(item, f) is DateTime day && day.Year < LiveContactRules.NoDate.Year);
            if (LiveContactRules.RefusalFor(_settings.MachineProfile, hasDate) is string refusal)
            {
                throw new InvalidOperationException(refusal);
            }
        }

        string[] places = group ? new[] { ContactFields.GroupName } : new[] { "Suffix", "CompanyName", "Body" };
        if (!places.Any(p => LiveContactRules.CarriesTag((string?)GetProperty(item, p), Marker)))
        {
            SetProperty(item, places[0], LiveContactRules.WithTag((string?)GetProperty(item, places[0]), Marker));
        }

        ((dynamic)item).Save();
        string entryId = Remember(store, (string?)GetProperty(item, "EntryID"), "save");
        afterSave?.Invoke(item);
        if (!LiveContactRules.CarriesTag((string?)GetProperty(item, "Subject"), Marker))
        {
            SubjectsSet++;
            SetProperty(item, "Subject", LiveContactRules.WithTag((string?)GetProperty(item, "Subject"), Marker));
            ((dynamic)item).Save();
        }

        return entryId;
    }

    /// <summary>How often the subject Outlook made of a contact lacked the tag, and was given it.</summary>
    internal int SubjectsSet { get; private set; }

    private string Remember(string store, string? entryId, string via)
    {
        LiveArtifactLedger.Record(store, entryId, Marker, "LiveContacts: " + via);
        return entryId ?? string.Empty;
    }

    private List<TestContactItem> Rows(object folder, string store, string path)
    {
        return ReadTable(folder, "EntryID", "Subject", "MessageClass")
            .Select(v => new TestContactItem(store, path, (string)v[0]!, v[1] as string ?? string.Empty, v[2] as string ?? string.Empty))
            .Where(i => LiveContactRules.CarriesTag(i.Subject, Marker))
            .ToList();
    }

    /// <summary>The path of a folder below its store: Outlook writes the store's name first, and that is not to be printed.</summary>
    private static string WithinStore(string folderPath)
    {
        string path = folderPath.TrimStart('\\');
        int end = path.IndexOf('\\', StringComparison.Ordinal);
        return end < 0 ? string.Empty : path[(end + 1)..];
    }

    /// <summary>
    /// Every store of the profile, each mailbox once: on the Exchange machine the hub stands there twice, and the second entry
    /// (<see cref="LiveMailboxIdentity"/>) would show each of its contacts again, in a store nothing may be written through.
    /// </summary>
    private void EachStore(Action<string, object> look)
    {
        IReadOnlyList<MailboxStoreEntry> second = LiveMailboxIdentity.Current?.HubAliases ?? Array.Empty<MailboxStoreEntry>();
        using ComScope com = new();
        foreach (StoreSlot slot in StoreWalker.Walk((object)com.Keep(Session.Stores)))
        {
            if (slot.Opened
                && (string)((dynamic)slot.Store!).DisplayName is string name
                && !second.Any(s => string.Equals(s.DisplayName, name, StringComparison.OrdinalIgnoreCase)))
            {
                look(name, slot.Store!);
            }
        }
    }

    private object FindStore(string store)
    {
        using ComScope com = new();
        return LiveOutlookTestMailer.FindStore((object)com.Keep(Session.Stores), store) ?? throw new InvalidOperationException("The store is not in the profile.");
    }

    /// <summary>Outlook's own id of a store.</summary>
    internal string StoreId(string store)
    {
        using ComScope com = new();
        return (string)com.Keep(FindStore(store)).StoreID;
    }

    private string DefaultStoreName()
    {
        using ComScope com = new();
        return (string)com.Keep(Session.DefaultStore).DisplayName;
    }

    /// <summary>A late-bound call by name, with Outlook's own failure instead of the wrapper reflection puts around it.</summary>
    private static object? Invoke(object item, string name, BindingFlags kind, object?[]? arguments)
    {
        try
        {
            return item.GetType().InvokeMember(name, kind, null, item, arguments, CultureInfo.InvariantCulture);
        }
        catch (TargetInvocationException ex) when (ex.InnerException != null)
        {
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
            throw;
        }
    }
}
