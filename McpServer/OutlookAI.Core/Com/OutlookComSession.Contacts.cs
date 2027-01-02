// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Contacts;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    // What the contact tools ask of Outlook: the nine operations, and the work of those that only read. The work of
    // those that write is in OutlookComSession.ContactWrites.cs.
    public sealed partial class OutlookComSession
    {
        /// <inheritdoc />
        public ComContactFolders ListContactFolders(string? storeEntryId)
        {
            return OnContacts(work =>
            {
                object stores = ((dynamic)_namespace!).Stores;
                try
                {
                    using HeldStores held = HoldStoreEntries(stores);
                    return work.ListFolders(held.Entries, held.Objects, held.KeptEntryOf, TryReadConnectionMode(_namespace!), storeEntryId);
                }
                finally
                {
                    Release(stores);
                }
            });
        }

        /// <inheritdoc />
        public ComContactFolder? TryDescribeContactFolder(string folderEntryId, out string? error)
        {
            Require(folderEntryId, nameof(folderEntryId));
            return OnContacts((ContactWork work, out string? failure) => work.DescribeFolder(folderEntryId, out failure), out error);
        }

        /// <inheritdoc />
        public ComContactRows ReadContactRows(string folderEntryId, string? storeEntryId, int skipRows)
        {
            Require(folderEntryId, nameof(folderEntryId));
            if (skipRows < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(skipRows));
            }

            return OnContacts(work => work.ReadRows(folderEntryId, storeEntryId, skipRows));
        }

        /// <inheritdoc />
        public ComContact? TryReadContact(string entryIdHex, string? storeId, out string? error)
        {
            Require(entryIdHex, nameof(entryIdHex));
            return OnContacts((ContactWork work, out string? failure) => work.Read(entryIdHex, storeId, out failure), out error);
        }

        /// <inheritdoc />
        public ComContactCopy? TryCopyContact(string entryIdHex, string? storeId, string directory, string name, out string? error)
        {
            Require(entryIdHex, nameof(entryIdHex));
            return OnContacts((ContactWork work, out string? failure) => work.Copy(entryIdHex, storeId, directory, name, out failure), out error);
        }

        /// <inheritdoc />
        public ComContact? TryCreateContact(string folderEntryId, IReadOnlyDictionary<string, string> values, out string? savedEntryId, out string? error)
        {
            Require(folderEntryId, nameof(folderEntryId));
            return OnContacts(
                (ContactWork work, out string? saved, out string? failure) => work.Create(folderEntryId, values, out saved, out failure),
                out savedEntryId, out error);
        }

        /// <inheritdoc />
        public ComContact? TryChangeContact(
            string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, IReadOnlyDictionary<string, string> values, out string? error)
        {
            Require(entryIdHex, nameof(entryIdHex));
            return OnContacts(
                (ContactWork work, out string? failure) => work.Change(entryIdHex, storeId, expectedModifiedUtc, values, out failure), out error);
        }

        /// <inheritdoc />
        public ComContact? TryMoveContact(
            string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, string? targetFolderEntryId, out string? savedEntryId, out string? error,
            bool withDays = false)
        {
            Require(entryIdHex, nameof(entryIdHex));
            return OnContacts(
                (ContactWork work, out string? saved, out string? failure) =>
                    work.Move(entryIdHex, storeId, expectedModifiedUtc, targetFolderEntryId, out saved, out failure, withDays),
                out savedEntryId, out error);
        }

        /// <inheritdoc />
        public ComContact? TryRestoreContact(string messageFile, string folderEntryId, out string? savedEntryId, out string? error)
        {
            Require(folderEntryId, nameof(folderEntryId));
            return OnContacts(
                (ContactWork work, out string? saved, out string? failure) => work.Restore(messageFile, folderEntryId, out saved, out failure),
                out savedEntryId, out error);
        }

        /// <summary>One operation that says in <paramref name="error"/> why it gives nothing.</summary>
        private delegate T? ContactCall<T>(ContactWork work, out string? error)
            where T : class;

        /// <summary>One operation that puts a contact somewhere, and gives the id it has there as soon as it has one.</summary>
        private delegate ComContact? ContactPut(ContactWork work, out string? savedEntryId, out string? error);

        private ComContact? OnContacts(ContactPut call, out string? savedEntryId, out string? error)
        {
            string? saved = null;
            ComContact? put = OnContacts((ContactWork work, out string? failure) => call(work, out saved, out failure), out error);
            savedEntryId = saved;
            return put;
        }

        private T? OnContacts<T>(ContactCall<T> call, out string? error)
            where T : class
        {
            string? failure = null;
            T? given = OnContacts(work => call(work, out failure));
            error = failure;
            return given;
        }

        private T OnContacts<T>(Func<ContactWork, T> call)
        {
            EnsureNotDisposed();
            return _runner.Run(() => call(new ContactWork(_namespace!, _application!, DeliversInto, _folderTable)));
        }

        /// <summary>STA-side: whether an account of the profile delivers its mail into this store.</summary>
        private bool DeliversInto(string? storeId, string? storeDisplayName)
        {
            List<object> delivering = FindAccountsByDeliveryStore(storeId, storeDisplayName, out _);
            delivering.ForEach(Release);
            return delivering.Count > 0;
        }

        private static void Require(string id, string parameter)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("An entry id is required.", parameter);
            }
        }

        /// <summary>
        /// Whether two entry ids, of folders, items or mailboxes, are of one thing. Outlook has two for a folder of a shared
        /// mailbox, and gives the one or the other (<see cref="OutlookIds.OneFolder"/>).
        /// </summary>
        internal static bool SameId(string? one, string? other)
        {
            return one != null && OutlookIds.OneFolder.Equals(one, other);
        }

        /// <summary>
        /// STA-side: the contact operations over Outlook's <c>NameSpace</c> and <c>Application</c>, without the session around
        /// them, so that T1 can hand them stand-ins.
        /// </summary>
        internal sealed partial class ContactWork
        {
            /// <summary><c>OlObjectClass</c> of a contact and of a contact group.</summary>
            internal const int OlContact = 40;
            internal const int OlDistributionList = 69;

            private const string AddressProperty = "http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/";
            private const string CommonProperty = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/";

            /// <summary>PR_ATTACHMENT_CONTACTPHOTO: the attachment is the contact's picture.</summary>
            private const string IsPhotoProperty = "http://schemas.microsoft.com/mapi/proptag/0x7FFF000B";

            private static readonly string[] Contacts = { "IPM.Contact" };
            private static readonly string[] Groups = { "IPM.DistList" };

            /// <summary>
            /// The fields read by their MAPI name on a contact: Outlook's own property gives a list as one text, cut and joined with
            /// whatever Windows separates lists with, and a reminder in the PC's own time.
            /// </summary>
            private static readonly Dictionary<string, string> MapiNames = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["Children"] = "http://schemas.microsoft.com/mapi/proptag/0x3A58101F",
                ["Companies"] = CommonProperty + "8539101F",
                ["Categories"] = "urn:schemas-microsoft-com:office:office#Keywords",
                ["ReminderTime"] = CommonProperty + "85020040",
            };

            /// <summary>Where the ordinary address of an Exchange colleague stands, beside the internal one in the field itself.</summary>
            private static readonly Dictionary<string, string> OrdinaryAddresses = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["Email1Address"] = AddressProperty + "8084001F",
                ["Email2Address"] = AddressProperty + "8094001F",
                ["Email3Address"] = AddressProperty + "80A4001F",
            };

            private static readonly ContactField[] ListedFields = ContactFields.All.Where(f => f.Listed).ToArray();

            /// <summary>
            /// The columns of <see cref="ReadRows"/>, in the order <see cref="RowsOf"/> reads them. Outlook refuses a
            /// column for a group's name by its own name, so that one goes by its MAPI name.
            /// </summary>
            internal static readonly string[] RowColumns = new[] { "EntryID", "MessageClass", LastChangeColumn }
                .Concat(ListedFields.Select(f => f.Name == ContactFields.GroupName ? AddressProperty + "8053001F" : f.Name))
                .Concat(OrdinaryAddresses.Values)
                .ToArray();

            private readonly object _session;
            private readonly object _application;
            private readonly Func<string?, string?, bool> _deliversInto;
            private readonly FolderTable _table;

            /// <summary>Creates the work.</summary>
            /// <param name="session">Outlook's <c>NameSpace</c>.</param>
            /// <param name="application">Outlook's <c>Application</c>.</param>
            /// <param name="deliversInto">Whether an account of the profile delivers into the store of this id and name.</param>
            /// <param name="table">The folder table the session keeps open between two pages; null for one of its own.</param>
            internal ContactWork(object session, object application, Func<string?, string?, bool> deliversInto, FolderTable? table = null)
            {
                _table = table ?? new FolderTable();
                _session = session;
                _application = application;
                _deliversInto = deliversInto;
            }

            // -------------------------------------------------------------- folders

            /// <summary>The contacts folders of these stores, in their order, or of the one with this id.</summary>
            /// <param name="entries">What is known of each store.</param>
            /// <param name="opened">The stores themselves; null for one that did not open.</param>
            /// <param name="keptEntryOf"><see cref="StoreTwins.KeptEntryOf"/>: the second view of a mailbox is left out.</param>
            internal ComContactFolders ListFolders(
                IReadOnlyList<ComStoreDetail> entries, IReadOnlyList<object?> opened, int[] keptEntryOf, int? connectionMode, string? storeEntryId)
            {
                FolderList list = new FolderList();
                bool found = false;
                for (int k = 0; k < entries.Count; k++)
                {
                    ComStoreDetail entry = entries[k];
                    if (keptEntryOf[k] >= 0 || (storeEntryId != null && !SameId(entry.StoreId, storeEntryId)))
                    {
                        continue;
                    }

                    found = true;
                    list.Store = entry;
                    list.Shared = false;
                    if (entry.OpenFailure != null)
                    {
                        list.AddNotRead(StoreOpenFailures.Describe(entry.OpenFailure));
                    }
                    else if (entry.ExchangeStoreType == StoreTypes.PublicFolders)
                    {
                        list.AddNotRead("public folders are read only when their folder is given by id");
                    }
                    else if (!ReadsTopFolder(entry.ExchangeStoreType, entry.IsCachedExchange, connectionMode))
                    {
                        list.AddNotRead("Outlook has no connection to its server and keeps no copy of it on this PC");
                    }
                    else
                    {
                        list.Shared = IsShared(entry.ExchangeStoreType, entry.StoreId, entry.DisplayName);
                        AddFoldersOf(opened[k]!, list);
                    }
                }

                if (!found && storeEntryId != null)
                {
                    list.Store = null;
                    list.AddNotRead(NoMailboxWithThisId);
                }

                return new ComContactFolders(list.Folders, list.NotRead);
            }

            /// <summary>The folders found so far, and what they are found in.</summary>
            private sealed class FolderList
            {
                internal List<ComContactFolder> Folders { get; } = new List<ComContactFolder>();

                internal List<ComNotRead> NotRead { get; } = new List<ComNotRead>();

                internal ComStoreDetail? Store { get; set; }

                internal string? StoreEntryId => string.IsNullOrEmpty(Store?.StoreId) ? null : Store!.StoreId;

                internal bool Shared { get; set; }

                internal string? DeletedItems { get; set; }

                /// <summary>Adds the whole mailbox as not read.</summary>
                internal void AddNotRead(string reason) => NotRead.Add(new ComNotRead(Store?.DisplayName, null, reason));
            }

            private void AddFoldersOf(object store, FolderList list)
            {
                object? top = null;
                try
                {
                    DefaultFolderResolution deletedItems =
                        SpecialFolderGuards.DeletedItems(new ComSpecialFolderStore(store, _session, list.StoreEntryId), out string? entryId);
                    list.DeletedItems = entryId;
                    if (deletedItems == DefaultFolderResolution.Unreadable)
                    {
                        list.AddNotRead("Outlook does not say which folder is its Deleted Items, so a deleted contacts folder can be in this list");
                    }

                    top = ((dynamic)store).GetRootFolder();
                    FolderWalk walk = new FolderWalk(folder => AddFolder(folder, list), mailbox: list.Store?.DisplayName);
                    walk.Below(top!);
                    list.NotRead.AddRange(walk.NotRead);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    list.AddNotRead(StoreOpenFailures.Describe(DescribeComFailure(ex)));
                }
                finally
                {
                    Release(top);
                }
            }

            /// <summary>
            /// Adds a folder that holds contacts, and says whether the folders below it are read: not below one Outlook hides, a
            /// search folder and Deleted Items.
            /// </summary>
            private static bool AddFolder(WalkedFolder folder, FolderList list)
            {
                FolderFacts facts = folder.Facts;
                if (facts.Hidden || facts.IsSearchFolder || SameId(facts.EntryId, list.DeletedItems))
                {
                    return false;
                }

                if (facts.IsContactsFolder)
                {
                    list.Folders.Add(new ComContactFolder(
                        facts.EntryId ?? throw new COMException("Outlook gives no id for the folder."),
                        folder.Path, list.StoreEntryId, list.Store!.DisplayName, list.Shared, hidden: false, facts.Items));
                }

                return true;
            }

            /// <summary>
            /// Whether a mailbox is somebody else's, a shared one or public folders. A mailbox that is neither the user's own nor a
            /// data file is one of the user's as well when an account of the profile delivers into it.
            /// </summary>
            private bool IsShared(int? storeType, string? storeId, string? storeDisplayName)
            {
                switch (storeType)
                {
                    case StoreTypes.OwnMailbox:
                    case StoreTypes.NotExchange:
                        return false;
                    case StoreTypes.DelegateMailbox:
                    case StoreTypes.PublicFolders:
                        return true;
                    default:
                        return !_deliversInto(storeId, storeDisplayName);
                }
            }

            /// <summary>Describes the contacts folder with this id.</summary>
            internal ComContactFolder? DescribeFolder(string folderEntryId, out string? error)
            {
                object? folder = null;
                try
                {
                    folder = OpenContactsFolder(folderEntryId, ContactErrorTokens.NotAContactsFolder, out FolderFacts? facts, out error);
                    return folder == null ? null : Describe(folder, facts!);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    error = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(folder);
                }
            }

            /// <summary>The contacts folder with this id, the caller's to release; null with why not.</summary>
            private object? OpenContactsFolder(string folderEntryId, string otherKind, out FolderFacts? facts, out string? error)
            {
                facts = null;
                object? folder = OpenFolderByEntryId(_session, folderEntryId, null);
                try
                {
                    // An id no folder has can open as an empty stand-in (DescribeFolderObject).
                    if (folder == null || FolderHasRecordKey(folder) == false)
                    {
                        error = ContactErrorTokens.FolderNotFound;
                        return null;
                    }

                    facts = ReadFolderFacts(folder);
                    if (!facts.IsContactsFolder)
                    {
                        error = otherKind;
                        return null;
                    }

                    error = null;
                    object given = folder;
                    folder = null;
                    return given;
                }
                finally
                {
                    Release(folder);
                }
            }

            /// <summary>Any folder a contact is in, Deleted Items too.</summary>
            private ComContactFolder Describe(object folder, FolderFacts facts)
            {
                object? store = null;
                try
                {
                    store = ((dynamic)folder).Store;
                    object own = store!;
                    string? storeId = TryGetString(() => (string?)((dynamic)own).StoreID);
                    string? storeName = TryGetString(() => (string?)((dynamic)own).DisplayName);
                    int? storeType = ComObjects.TryGetValue(() => (int)((dynamic)own).ExchangeStoreType);
                    TryReadRootFolder(own, out _, out string? topEntryId);
                    string entryId = facts.EntryId ?? throw new COMException("Outlook gives no id for the folder.");
                    (List<string> names, _, _) = ReadPathSegments(folder, entryId, topEntryId);
                    string? deletedItems = null;
                    if (!facts.IsContactsFolder)
                    {
                        SpecialFolderGuards.DeletedItems(new ComSpecialFolderStore(own, _session, storeId), out deletedItems);
                    }

                    return new ComContactFolder(
                        entryId, string.Join("/", names), storeId, storeName, IsShared(storeType, storeId, storeName), facts.Hidden, facts.Items,
                        facts.IsContactsFolder, SameId(entryId, deletedItems));
                }
                finally
                {
                    Release(store);
                }
            }

            // -------------------------------------------------------------- rows

            /// <summary>One page of a contacts folder's table.</summary>
            internal ComContactRows ReadRows(string folderEntryId, string? storeEntryId, int skipRows)
            {
                (List<ComContactRow> rows, int? next) = _table.Read(
                    _session, folderEntryId, storeEntryId, RowColumns, skipRows, RowsOf, EncodedRowByteCeiling);
                return new ComContactRows(rows, next);
            }

            /// <summary>
            /// The contacts and the groups of a page of the table, rows by columns. A row without its id, or that does not say what
            /// it is, comes with an empty id and no values, so that it can be counted as not read.
            /// </summary>
            internal static List<ComContactRow> RowsOf(Array page)
            {
                List<ComContactRow> rows = new List<ComContactRow>(page.GetLength(0));
                int first = page.GetLowerBound(1);
                for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
                {
                    object? Cell(string column) => page.GetValue(r, first + Array.IndexOf(RowColumns, column));

                    string? entryId = IdText(page.GetValue(r, first));
                    string? messageClass = page.GetValue(r, first + 1) as string;
                    bool isGroup = IsOneOf(Groups, messageClass);
                    if (messageClass != null && !isGroup && !IsOneOf(Contacts, messageClass))
                    {
                        continue;
                    }

                    Dictionary<string, string> values = new Dictionary<string, string>(StringComparer.Ordinal);
                    if (messageClass == null || entryId == null)
                    {
                        rows.Add(new ComContactRow(string.Empty, isGroup, null, values));
                        continue;
                    }

                    for (int i = 0; i < ListedFields.Length; i++)
                    {
                        ContactField field = ListedFields[i];
                        object? value = page.GetValue(r, first + 3 + i);
                        if (OrdinaryAddresses.TryGetValue(field.Name, out string? ordinary))
                        {
                            value = OrdinaryAddress(value, Cell(ordinary));
                        }

                        string? text = Has(isGroup, field) ? ContactFieldText.Of(field, value) : null;
                        if (text != null)
                        {
                            values.Add(field.Name, text);
                        }
                    }

                    rows.Add(new ComContactRow(entryId, isGroup, Mark(page.GetValue(r, first + 2)), values));
                }

                return rows;
            }

            /// <summary>The most bytes a row takes in an answer of the Outlook helper.</summary>
            internal static long EncodedRowByteCeiling(ComContactRow row)
            {
                return RowBytesBesideTheTexts + EncodedBodyByteCeiling(row.EntryId)
                    + row.Values.Sum(v => ValueBytesBesideTheTexts + EncodedBodyByteCeiling(v.Key) + EncodedBodyByteCeiling(v.Value));
            }

            /// <summary>The quotes, the colon and the comma around a value and its name.</summary>
            private const int ValueBytesBesideTheTexts = 6;

            private static bool Has(bool isGroup, ContactField field) => isGroup ? field.OnGroup : field.OnContact;

            /// <summary>
            /// The last change as a mark that two readings can be compared by. It goes to the thousandth of a second,
            /// which is what the table and the contact both give.
            /// </summary>
            private static DateTime? Mark(object? value)
            {
                DateTime? moment = ComDateValue.FromTableValue(value);
                return moment?.AddTicks((TimeSpan.TicksPerMillisecond / 2) - ((moment.Value.Ticks + (TimeSpan.TicksPerMillisecond / 2)) % TimeSpan.TicksPerMillisecond));
            }

            /// <summary>The address of a field, or for an Exchange colleague, whose field holds Outlook's internal one, the ordinary one.</summary>
            private static object? OrdinaryAddress(object? address, object? ordinary)
            {
                return address is string given && given.StartsWith("/o=", StringComparison.OrdinalIgnoreCase)
                    && ordinary is string text && text.IndexOf('@') > 0
                    ? text
                    : address;
            }

            // -------------------------------------------------------------- one contact

            /// <summary>Reads the contact with this id.</summary>
            internal ComContact? Read(string entryId, string? storeId, out string? error)
            {
                object? item = null;
                try
                {
                    error = OpenContact(entryId, storeId, out item, out bool isGroup);
                    return error == null ? ReadOpen(item!, isGroup) : null;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    error = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(item);
                }
            }

            /// <summary>
            /// Opens the contact with this id, or says why not. What was opened comes back either way, for the caller to release.
            /// It is not found only when Outlook says so: any other failure is thrown, because an undo makes a contact that is gone
            /// again, and one that only did not open would then be there twice.
            /// </summary>
            private string? OpenContact(string entryId, string? storeId, out object? item, out bool isGroup)
            {
                item = null;
                isGroup = false;
                try
                {
                    item = OpenItem(_session, entryId, storeId);
                }
                catch (Exception ex) when (SaysItIsGone(ex)
                    || (storeId == null && IsRefusal(ex) && !ComObjects.IsBusy(ex) && ex is not UnauthorizedAccessException))
                {
                    // Without a mailbox the id is tried in each of them next, and the one it is in answers for itself.
                    return ContactErrorTokens.ItemNotFound;
                }

                return IsContact(item, out isGroup) ? null : ContactErrorTokens.NotAContact;
            }

            /// <summary>Whether a mailbox answers that it has no item with this id: not found, deleted, or an id it never gave.</summary>
            private static bool SaysItIsGone(Exception ex)
            {
                const int ObjectDeleted = unchecked((int)0x8004010A); // MAPI_E_OBJECT_DELETED
                const int InvalidEntryId = unchecked((int)0x80040107); // MAPI_E_INVALID_ENTRYID
                const int UnknownEntryId = unchecked((int)0x80040201); // MAPI_E_UNKNOWN_ENTRYID
                return ex is COMException
                    && (ex.HResult == SpecialFolders.MapiENotFound || ex.HResult == ObjectDeleted || ex.HResult == InvalidEntryId || ex.HResult == UnknownEntryId);
            }

            private static bool IsContact(object item, out bool isGroup)
            {
                int? kind = ComObjects.TryGetValue(() => (int)((dynamic)item).Class);
                isGroup = kind == OlDistributionList;
                return isGroup || kind == OlContact;
            }

            private ComContact ReadOpen(object item, bool isGroup)
            {
                List<string> unread = new List<string>();
                Dictionary<string, string> values = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (ContactField field in ContactFields.All.Where(f => Has(isGroup, f)))
                {
                    ReadPart(field.Name, unread, () => Keep(values, field.Name, ReadField(item, field)));
                }

                IReadOnlyList<ComAttachmentInfo> attachments = SnapshotAttachments(item, out bool allAttachments);
                if (!allAttachments)
                {
                    unread.Add("Attachments");
                }

                int? photo = null;
                ReadPart(ContactFields.Photo, unread, () => Release(OpenPhoto(item, out photo)));
                string? formatted = null;
                ReadPart("RTFBody", unread, () => formatted = HashOfFormatting(ReadFormattedNotes(item)));
                return new ComContact(
                    (string)((dynamic)item).EntryID,
                    TryReadFolderOf(item),
                    isGroup,
                    Mark(ComSpecialFolderStore.ReadProperty(item, LastChangeColumn).Value),
                    values,
                    ReadOwnFields(item, unread),
                    attachments,
                    photo,
                    unread,
                    formatted);
            }

            /// <summary>The hash of notes that have formatting, which RTF says in ASCII alone; null for plain ones and for none.</summary>
            private static string? HashOfFormatting(byte[]? notes)
            {
                return notes != null && SignatureRtf.HasFormatting(Encoding.ASCII.GetString(notes)) ? Hex.Sha256Lower(notes) : null;
            }

            private static void Keep(Dictionary<string, string> values, string name, string? text)
            {
                if (text != null)
                {
                    values[name] = text;
                }
            }

            /// <summary>Reads one part of a contact, whose name goes to <paramref name="unread"/> when Outlook refuses it.</summary>
            private static void ReadPart(string name, List<string> unread, Action read)
            {
                try
                {
                    read();
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    unread.Add(name);
                }
            }

            /// <summary>One field as text; null when it is not filled. Throws when Outlook refuses it.</summary>
            private static string? ReadField(object item, ContactField field)
            {
                if (field.Name == ContactFields.Members)
                {
                    return ContactFieldText.OfList(MembersOf(item).Select(MemberText));
                }

                // A contact without a reminder can still hold the time of one that was taken off.
                if (field.Kind == ContactFieldKind.Moment && !(bool)((dynamic)item).ReminderSet)
                {
                    return null;
                }

                object? value = MapiNames.TryGetValue(field.Name, out string? mapiName)
                    ? ReadByMapiName(item, mapiName)
                    : InvokeByName(item, field.Name, BindingFlags.GetProperty);
                if (OrdinaryAddresses.TryGetValue(field.Name, out string? ordinary) && value is string address && address.Length > 0)
                {
                    value = OrdinaryAddress(value, ComSpecialFolderStore.ReadProperty(item, ordinary).Value);
                }

                return ContactFieldText.Of(field, value);
            }

            /// <summary>A property by its MAPI name; null when the item does not have it.</summary>
            private static object? ReadByMapiName(object item, string mapiName)
            {
                PropertyRead read = ComSpecialFolderStore.ReadProperty(item, mapiName);
                return read.Status != PropertyReadStatus.Failed ? read.Value : throw new COMException("Outlook does not give this property.");
            }

            /// <summary>The members of a group, all of them.</summary>
            private static List<ComRecipientInfo> MembersOf(object group)
            {
                List<ComRecipientInfo> members = new List<ComRecipientInfo>();
                int count = (int)((dynamic)group).MemberCount;
                for (int i = 1; i <= count; i++)
                {
                    object? member = null;
                    try
                    {
                        member = ((dynamic)group).GetMember(i);
                        ComRecipientInfo read = MailRecipients.ReadOne(member!);
                        members.Add(MemberKey(read).Length > 0 ? read : throw new COMException("Outlook gives neither the name nor the address of a member."));
                    }
                    finally
                    {
                        Release(member);
                    }
                }

                return members;
            }

            /// <summary>A member as text: its name with its address in angle brackets, or the one of the two it has.</summary>
            private static string MemberText(ComRecipientInfo member)
            {
                string key = MemberKey(member);
                return string.IsNullOrWhiteSpace(member.Name) || string.Equals(member.Name, key, StringComparison.OrdinalIgnoreCase)
                    ? key
                    : member.Name!.Trim() + " <" + key + ">";
            }

            /// <summary>What a member is known by: its address, or its name when it has none, as a group within the group.</summary>
            private static string MemberKey(ComRecipientInfo member)
            {
                return ((string.IsNullOrWhiteSpace(member.Address) ? member.Name : member.Address) ?? string.Empty).Trim();
            }

            /// <summary>The attachment that is the contact's picture, the caller's to release, and its place; null when there is none.</summary>
            private static object? OpenPhoto(object item, out int? index)
            {
                index = null;
                object? attachments = null;
                try
                {
                    attachments = ((dynamic)item).Attachments;
                    int count = ((dynamic)attachments!).Count;
                    for (int i = 1; i <= count; i++)
                    {
                        object? attachment = ((dynamic)attachments!)[i];
                        if (ComSpecialFolderStore.ReadProperty(attachment!, IsPhotoProperty).Value is bool isPhoto && isPhoto)
                        {
                            index = i;
                            return attachment;
                        }

                        Release(attachment);
                    }

                    return null;
                }
                finally
                {
                    Release(attachments);
                }
            }

            /// <summary>The fields a person or a program added; null when there are none.</summary>
            private static IReadOnlyDictionary<string, string>? ReadOwnFields(object item, List<string> unread)
            {
                Dictionary<string, string> values = new Dictionary<string, string>(StringComparer.Ordinal);
                ReadPart("UserProperties", unread, () =>
                {
                    object? fields = null;
                    try
                    {
                        fields = ((dynamic)item).UserProperties;
                        int count = ((dynamic)fields!).Count;
                        for (int i = 1; i <= count; i++)
                        {
                            object? field = null;
                            try
                            {
                                field = ((dynamic)fields!)[i];
                                object own = field!;
                                string name = (string)((dynamic)own).Name;
                                ReadPart(name, unread, () => Keep(values, name, ContactFieldText.OfOwn((object?)((dynamic)own).Value)));
                            }
                            finally
                            {
                                Release(field);
                            }
                        }
                    }
                    finally
                    {
                        Release(fields);
                    }
                });
                return values.Count == 0 ? null : values;
            }

            /// <summary>The folder the item is in; null when that does not read.</summary>
            private ComContactFolder? TryReadFolderOf(object item)
            {
                object? folder = null;
                try
                {
                    folder = ((dynamic)item).Parent;
                    return Describe(folder!, ReadFolderFacts(folder!));
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    return null;
                }
                finally
                {
                    Release(folder);
                }
            }
        }
    }
}
