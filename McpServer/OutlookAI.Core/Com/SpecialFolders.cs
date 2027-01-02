// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    public enum PropertyReadStatus
    {
        /// <summary>The property is there and <see cref="PropertyRead.Value"/> holds it.</summary>
        Found = 0,

        /// <summary>The object does not carry the property (<c>MAPI_E_NOT_FOUND</c>).</summary>
        NotFound = 1,

        /// <summary>The read failed for any other reason, so nothing is known about the property.</summary>
        Failed = 2,
    }

    /// <summary>One property of a store or a folder, and whether it was there and read.</summary>
    public readonly struct PropertyRead
    {
        private PropertyRead(PropertyReadStatus status, object? value)
        {
            Status = status;
            Value = value;
        }

        public PropertyReadStatus Status { get; }

        /// <summary>The value, when <see cref="Status"/> is <see cref="PropertyReadStatus.Found"/>.</summary>
        public object? Value { get; }

        public static PropertyRead Found(object? value) => new PropertyRead(PropertyReadStatus.Found, value);

        public static PropertyRead Missing() => new PropertyRead(PropertyReadStatus.NotFound, null);

        public static PropertyRead Failure() => new PropertyRead(PropertyReadStatus.Failed, null);
    }

    /// <summary>What the check of an Archive folder reads of one folder. Each is null when it would not read.</summary>
    public sealed class SpecialFolderFacts
    {
        public SpecialFolderFacts(string? entryId, string? name, string? folderPath, string? storeId, int? defaultItemType)
        {
            EntryId = entryId;
            Name = name;
            FolderPath = folderPath;
            StoreId = storeId;
            DefaultItemType = defaultItemType;
        }

        public string? EntryId { get; }

        public string? Name { get; }

        /// <summary><c>Folder.FolderPath</c> (<c>\\Store\A\B</c>).</summary>
        public string? FolderPath { get; }

        /// <summary>The id of the store the folder is in.</summary>
        public string? StoreId { get; }

        /// <summary>0 for a folder of mail.</summary>
        public int? DefaultItemType { get; }
    }

    /// <summary>Where a resolved special folder came from.</summary>
    public enum SpecialFolderSource
    {
        /// <summary>Nowhere: nothing was found.</summary>
        None = 0,

        /// <summary><c>Store.GetDefaultFolder</c>.</summary>
        DefaultFolderCall = 1,

        /// <summary>An entry id on the store's Inbox (MS-OXOSFLD 2.2.3 and 2.2.4).</summary>
        InboxDesignation = 2,

        /// <summary>An entry id on the store object.</summary>
        StoreDesignation = 3,

        /// <summary>
        /// A block of the Inbox's <c>PR_ADDITIONAL_REN_ENTRYIDS_EX</c> (<see cref="SpecialFolders.ArchivePersistId"/>).
        /// </summary>
        InboxPersistData = 4,

        /// <summary>
        /// An entry id on the store's true root folder. There Outlook notes the Drafts folder it makes in a data file without an
        /// Inbox.
        /// </summary>
        RootDesignation = 5,
    }

    /// <summary>
    /// What the lookup of a special folder asks of one store. The answers come from the object model
    /// (<see cref="ComSpecialFolderStore"/>), from Extended MAPI, or from a test's stand-in; every decision is made in
    /// <see cref="SpecialFolders"/>.
    /// </summary>
    public interface ISpecialFolderStore
    {
        /// <summary><c>Store.ExchangeStoreType</c> (<c>OlExchangeStoreType</c>), or null when it would not read.</summary>
        int? ExchangeStoreType { get; }

        /// <summary>A property of the store object.</summary>
        PropertyRead ReadStoreProperty(string schemaName);

        PropertyRead ReadFolderProperty(object folder, string schemaName);

        /// <summary>
        /// A property of the folder <c>Store.GetRootFolder</c> gives: the top of the folders a person sees, and not the store's
        /// true root above it.
        /// </summary>
        PropertyRead ReadRootFolderProperty(string schemaName);

        /// <summary>
        /// <c>Store.GetDefaultFolder</c>, which makes the folder on a store that does not have it. Throws what the call throws.
        /// </summary>
        object? GetDefaultFolder(int olDefaultFolderId);

        /// <summary>Opens a folder by its entry id, which never makes one.</summary>
        PropertyReadStatus OpenFolder(string entryIdHex, out object? folder);

        /// <summary>
        /// The <c>EntryID</c> of every folder directly below the store's root, or null when not every one of them read.
        /// </summary>
        IReadOnlyList<string>? ListRootChildEntryIds();

        /// <summary><c>Folder.EntryID</c>, or null when it would not read.</summary>
        string? EntryIdOf(object folder);

        /// <summary><c>Folder.Parent</c>, or null when it would not read; the caller releases it. Above the store's root stands the session, which has no EntryID.</summary>
        object? ParentOf(object folder);

        /// <summary>The <c>EntryID</c> of the folder <c>Store.GetRootFolder</c> hands out, at which a walk up its folders ends; null when it would not read.</summary>
        string? RootEntryId { get; }

        /// <summary>Whether what <see cref="ParentOf"/> gave is the session, and the folder it was asked for the store's root; false when it does not say.</summary>
        bool IsSession(object parent);

        /// <summary>What the check of an Archive folder reads of a folder.</summary>
        SpecialFolderFacts Describe(object folder);

        /// <summary>Releases a COM object this store handed out.</summary>
        void Release(object? comObject);
    }

    /// <summary>
    /// Looks up a store's special folders without having Outlook make one.
    /// <para>
    /// <c>Store.GetDefaultFolder</c> is documented to return null for a folder the store does not have. On a POP3 data file
    /// (Office LTSC 2024) it made the folder: 39 an <c>Archive</c>, 23 a <c>Junk Email</c>. MS-OXOSFLD 3.1.4 asks that of a mail
    /// program. So it is called only where the folder is known to be there.
    /// </para>
    /// <para>
    /// On an Exchange store the server keeps them, so they are there; only the Sync Issues folders are Outlook's own
    /// (<see cref="SyncIssuesEntryIds"/>). Any other store - a data file, an IMAP or a POP3 account - is asked first:
    /// </para>
    /// <list type="bullet">
    /// <item><description>
    /// Inbox, Outbox, Deleted Items and Sent Items: a bit of the store's <c>PR_VALID_FOLDER_MASK</c> each. When it is set,
    /// <c>GetDefaultFolder</c> gives the folder that is there.
    /// </description></item>
    /// <item><description>
    /// Drafts and Archive: an entry id on the Inbox (MS-OXOSFLD 2.2.3), on the store object or on the store's true root folder.
    /// </description></item>
    /// <item><description>
    /// Junk Email and the Sync Issues folders: <c>PR_ADDITIONAL_REN_ENTRYIDS</c> on the Inbox, a list of entry ids with a fixed
    /// place for each folder (MS-OXOSFLD 2.2.4).
    /// </description></item>
    /// </list>
    /// <para>
    /// A folder by its entry id is opened with <c>GetFolderFromID</c>, which makes nothing. Not noted anywhere is absent. What
    /// could not be read is unreadable and never absent: a folder whose mail is missing from an answer would otherwise go
    /// unmentioned.
    /// </para>
    /// </summary>
    public static class SpecialFolders
    {
        public const int OlFolderDeletedItems = 3;

        public const int OlFolderOutbox = 4;

        public const int OlFolderSentMail = 5;

        public const int OlFolderInbox = 6;

        public const int OlFolderDrafts = 16;

        public const int OlFolderConflicts = 19;

        public const int OlFolderSyncIssues = 20;

        public const int OlFolderLocalFailures = 21;

        public const int OlFolderServerFailures = 22;

        public const int OlFolderJunk = 23;

        /// <summary>PR_VALID_FOLDER_MASK, a number on the store object.</summary>
        public const string ValidFolderMaskSchema = "http://schemas.microsoft.com/mapi/proptag/0x35DF0003";

        /// <summary>PR_IPM_DRAFTS_ENTRYID, one binary entry id.</summary>
        public const string DraftsEntryIdSchema = "http://schemas.microsoft.com/mapi/proptag/0x36D70102";

        /// <summary>PR_ADDITIONAL_REN_ENTRYIDS, a list of binary entry ids.</summary>
        public const string AdditionalRenEntryIdsSchema = "http://schemas.microsoft.com/mapi/proptag/0x36D81102";

        /// <summary>PR_ADDITIONAL_REN_ENTRYIDS_EX, one binary value made of blocks (MS-OXOSFLD 2.2.4.1).</summary>
        public const string AdditionalRenEntryIdsExSchema = "http://schemas.microsoft.com/mapi/proptag/0x36D90102";

        /// <summary>
        /// The id of the block in which Outlook notes the Archive folder of a data file, in the Inbox's
        /// <c>PR_ADDITIONAL_REN_ENTRYIDS_EX</c>. MS-OXOSFLD does not list it. Seen with Office LTSC 2024: after
        /// <c>GetDefaultFolder(39)</c> had made an Archive folder in a POP3 data file, the entry id in this block was that
        /// folder's, and <c>PR_IPM_ARCHIVE_ENTRYID</c> was on neither the Inbox nor the store.
        /// </summary>
        public const int ArchivePersistId = 0x800F;

        /// <summary>The id of the element of a block that holds its entry id (MS-OXOSFLD 2.2.4.1.1).</summary>
        public const int PersistElementEntryId = 0x0001;

        /// <summary>
        /// PR_PARENT_ENTRYID. On the folder <c>Store.GetRootFolder</c> gives, it names the store's true root folder, which the
        /// object model gives in no other way.
        /// </summary>
        public const string ParentEntryIdSchema = "http://schemas.microsoft.com/mapi/proptag/0x0E090102";

        /// <summary>The bits of PR_VALID_FOLDER_MASK, from MAPIDefS.h.</summary>
        public const int FolderIpmInboxValid = 0x00000002;

        public const int FolderIpmOutboxValid = 0x00000004;

        public const int FolderIpmWastebasketValid = 0x00000008;

        public const int FolderIpmSentmailValid = 0x00000010;

        /// <summary>MAPI_E_NOT_FOUND: there is no such property, or no folder with that entry id.</summary>
        public const int MapiENotFound = unchecked((int)0x8004010F);

        /// <summary>
        /// False also when the type did not read: the lookup for other stores never makes a folder, so it is the safe one.
        /// </summary>
        public static bool IsExchangeStore(int? exchangeStoreType)
        {
            return exchangeStoreType.HasValue && exchangeStoreType.Value != StoreTypes.NotExchange;
        }

        /// <summary>The bit that says the folder is there, or null for a folder without one.</summary>
        public static int? ValidFolderBit(int olDefaultFolderId)
        {
            switch (olDefaultFolderId)
            {
                case OlFolderInbox:
                    return FolderIpmInboxValid;
                case OlFolderOutbox:
                    return FolderIpmOutboxValid;
                case OlFolderDeletedItems:
                    return FolderIpmWastebasketValid;
                case OlFolderSentMail:
                    return FolderIpmSentmailValid;
                default:
                    return null;
            }
        }

        /// <summary>The folder's place in PR_ADDITIONAL_REN_ENTRYIDS, or null for one that is not in it.</summary>
        public static int? AdditionalRenIndex(int olDefaultFolderId)
        {
            switch (olDefaultFolderId)
            {
                case OlFolderConflicts:
                    return 0;
                case OlFolderSyncIssues:
                    return 1;
                case OlFolderLocalFailures:
                    return 2;
                case OlFolderServerFailures:
                    return 3;
                case OlFolderJunk:
                    return 4;
                default:
                    return null;
            }
        }

        /// <summary>The property of the Inbox that names the folder, or null when none does.</summary>
        public static string? DesignationSchema(int olDefaultFolderId)
        {
            if (olDefaultFolderId == OlFolderDrafts)
            {
                return DraftsEntryIdSchema;
            }

            if (olDefaultFolderId == ArchiveFolderResolution.OlFolderArchive)
            {
                return ArchiveFolderResolution.ArchiveEntryIdPropertySchema;
            }

            return AdditionalRenIndex(olDefaultFolderId).HasValue ? AdditionalRenEntryIdsSchema : null;
        }

        public static bool IsMapiNotFound(Exception? failure)
        {
            return failure is COMException com && com.HResult == MapiENotFound;
        }

        /// <summary>Reads a PR_VALID_FOLDER_MASK value, a number of any size.</summary>
        public static bool TryReadMask(object? value, out int mask)
        {
            switch (value)
            {
                case int i:
                    mask = i;
                    return true;
                case uint u:
                    mask = unchecked((int)u);
                    return true;
                case short s:
                    mask = s;
                    return true;
                case ushort us:
                    mask = us;
                    return true;
                case byte b:
                    mask = b;
                    return true;
                case long l when l >= int.MinValue && l <= uint.MaxValue:
                    mask = unchecked((int)l);
                    return true;
                default:
                    mask = 0;
                    return false;
            }
        }

        /// <summary>Reads the one entry id of a property that holds one.</summary>
        public static DesignatedEntryId ReadEntryId(object? value)
        {
            switch (value)
            {
                case null:
                    return DesignatedEntryId.None;
                case byte[] bytes:
                    return bytes.Length < 4 ? DesignatedEntryId.None : DesignatedEntryId.Of(Hex.Upper(bytes));
                case string text:
                    string? hex = ArchiveFolderResolution.TryReadEntryIdHex(text);
                    return hex == null ? DesignatedEntryId.Unrecognised : DesignatedEntryId.Of(hex);
                case IEnumerable:
                    string? first = ArchiveFolderResolution.TryReadEntryIdHex(value);
                    return first == null ? DesignatedEntryId.None : DesignatedEntryId.Of(first);
                default:
                    return DesignatedEntryId.Unrecognised;
            }
        }

        /// <summary>
        /// Reads the entry id at <paramref name="index"/> of PR_ADDITIONAL_REN_ENTRYIDS, an array of byte arrays. An empty place,
        /// or one past the end, names no folder. A single byte array is not this property: reading it by place would take a byte
        /// for a folder.
        /// </summary>
        public static DesignatedEntryId ReadEntryIdAt(object? value, int index)
        {
            if (index < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(index));
            }

            if (value == null)
            {
                return DesignatedEntryId.None;
            }

            if (value is byte[] || !(value is Array array) || array.Rank != 1)
            {
                return DesignatedEntryId.Unrecognised;
            }

            if (index >= array.Length)
            {
                return DesignatedEntryId.None;
            }

            object? slot = array.GetValue(array.GetLowerBound(0) + index);
            switch (slot)
            {
                case null:
                    return DesignatedEntryId.None;
                case byte[] bytes:
                    return bytes.Length < 4 ? DesignatedEntryId.None : DesignatedEntryId.Of(Hex.Upper(bytes));
                default:
                    return DesignatedEntryId.Unrecognised;
            }
        }

        /// <summary>
        /// Reads the entry id in one block of PR_ADDITIONAL_REN_ENTRYIDS_EX (MS-OXOSFLD 2.2.4.1). A block is an id and a length
        /// of two bytes each, the low byte first, and then its elements, which are built the same way; an id of zero ends either.
        /// When the block or its entry id is not there, it names no folder. A value whose lengths run past its end is
        /// unrecognised, because the block may be in the part that is missing.
        /// </summary>
        public static DesignatedEntryId ReadPersistDataEntryId(object? value, int persistId)
        {
            if (value == null)
            {
                return DesignatedEntryId.None;
            }

            if (!(value is byte[] blob))
            {
                return DesignatedEntryId.Unrecognised;
            }

            int offset = 0;
            while (offset + 4 <= blob.Length)
            {
                int id = blob[offset] | (blob[offset + 1] << 8);
                int size = blob[offset + 2] | (blob[offset + 3] << 8);
                if (id == 0)
                {
                    return DesignatedEntryId.None;
                }

                int dataStart = offset + 4;
                if (dataStart + size > blob.Length)
                {
                    return DesignatedEntryId.Unrecognised;
                }

                if (id == persistId)
                {
                    int element = dataStart;
                    while (element + 4 <= dataStart + size)
                    {
                        int elementId = blob[element] | (blob[element + 1] << 8);
                        int elementSize = blob[element + 2] | (blob[element + 3] << 8);
                        if (elementId == 0)
                        {
                            break;
                        }

                        if (element + 4 + elementSize > dataStart + size)
                        {
                            return DesignatedEntryId.Unrecognised;
                        }

                        if (elementId == PersistElementEntryId)
                        {
                            if (elementSize < 4)
                            {
                                return DesignatedEntryId.None;
                            }

                            byte[] entryId = new byte[elementSize];
                            Array.Copy(blob, element + 4, entryId, 0, elementSize);
                            return DesignatedEntryId.Of(Hex.Upper(entryId));
                        }

                        element += 4 + elementSize;
                    }

                    return DesignatedEntryId.None;
                }

                offset = dataStart + size;
            }

            return offset == blob.Length ? DesignatedEntryId.None : DesignatedEntryId.Unrecognised;
        }

        /// <summary>
        /// Looks up one special folder without making it. <paramref name="folder"/> is set only when it is
        /// <see cref="OutlookComSession.DefaultFolderResolution.Resolved"/>, and the caller releases it.
        /// </summary>
        public static OutlookComSession.DefaultFolderResolution Resolve(
            ISpecialFolderStore store,
            int olDefaultFolderId,
            out object? folder,
            out SpecialFolderSource source)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            folder = null;
            source = SpecialFolderSource.None;

            if (IsExchangeStore(store.ExchangeStoreType))
            {
                // The server keeps these folders, so this makes none.
                OutlookComSession.DefaultFolderResolution asBefore = CallDefaultFolder(store, olDefaultFolderId, out folder);
                if (asBefore == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    source = SpecialFolderSource.DefaultFolderCall;
                    return asBefore;
                }

                if (olDefaultFolderId == ArchiveFolderResolution.OlFolderArchive
                    && OpenDesignated(store, store.ReadStoreProperty(ArchiveFolderResolution.ArchiveEntryIdPropertySchema), null, out folder)
                        == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    source = SpecialFolderSource.StoreDesignation;
                    return OutlookComSession.DefaultFolderResolution.Resolved;
                }

                return asBefore;
            }

            int? bit = ValidFolderBit(olDefaultFolderId);
            if (bit.HasValue)
            {
                OutlookComSession.DefaultFolderResolution proven = ResolveByValidMask(store, olDefaultFolderId, bit.Value, out folder);
                if (proven == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    source = SpecialFolderSource.DefaultFolderCall;
                }

                return proven;
            }

            string? schema = DesignationSchema(olDefaultFolderId);
            if (schema == null)
            {
                // Nothing says where this folder is noted, and asking Outlook for it could make it.
                return OutlookComSession.DefaultFolderResolution.Unreadable;
            }

            return ResolveByDesignation(store, olDefaultFolderId, schema, out folder, out source);
        }

        /// <summary>
        /// The entry ids of the folder in which Outlook keeps its sync logs and conflict copies, "Sync Issues", and of the three that
        /// stand below it, for a mailbox that names one of those and not the first, or one that stands elsewhere. Empty when it has none
        /// or does not say. They are read off the Inbox, on an Exchange store too: Outlook makes these folders itself, once it has
        /// something to put in them, so asking for one by its kind can make it, in a shared mailbox for everyone who uses it.
        /// </summary>
        /// <param name="store">The mailbox.</param>
        /// <param name="isExchange">
        /// Whether it is one on an Exchange server though the store does not call itself one. Such a mailbox has an Inbox, whether it says so or not.
        /// </param>
        public static IReadOnlyCollection<string> SyncIssuesEntryIds(ISpecialFolderStore store, bool isExchange = false)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            List<string> found = new List<string>();
            object? inbox;
            OutlookComSession.DefaultFolderResolution opened = isExchange || IsExchangeStore(store.ExchangeStoreType)
                ? CallDefaultFolder(store, OlFolderInbox, out inbox)
                : ResolveByValidMask(store, OlFolderInbox, FolderIpmInboxValid, out inbox);
            if (opened != OutlookComSession.DefaultFolderResolution.Resolved)
            {
                return found;
            }

            try
            {
                PropertyRead designations = store.ReadFolderProperty(inbox!, AdditionalRenEntryIdsSchema);
                foreach (int kind in new[] { OlFolderSyncIssues, OlFolderConflicts, OlFolderLocalFailures, OlFolderServerFailures })
                {
                    if (OpenDesignated(store, designations, AdditionalRenIndex(kind), out object? folder) != OutlookComSession.DefaultFolderResolution.Resolved)
                    {
                        continue;
                    }

                    string? entryId;
                    try
                    {
                        entryId = store.EntryIdOf(folder!);
                    }
                    finally
                    {
                        store.Release(folder);
                    }

                    if (!string.IsNullOrEmpty(entryId))
                    {
                        found.Add(entryId!);
                    }
                }
            }
            finally
            {
                store.Release(inbox);
            }

            return found;
        }

        /// <summary>
        /// <c>Store.GetDefaultFolder</c> without knowing that the folder is there, so Outlook may make it. Only for mail that is
        /// to be moved into the folder; the caller reports what was made (<see cref="ArchiveFolderResolution.ResolveForMove"/>).
        /// </summary>
        public static OutlookComSession.DefaultFolderResolution GetDefaultFolderMayCreate(
            ISpecialFolderStore store,
            int olDefaultFolderId,
            out object? folder)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            return CallDefaultFolder(store, olDefaultFolderId, out folder);
        }

        /// <summary>Opens the folder that PR_IPM_ARCHIVE_ENTRYID on the store object names.</summary>
        public static OutlookComSession.DefaultFolderResolution OpenStoreArchiveDesignation(
            ISpecialFolderStore store,
            out object? folder)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            return OpenDesignated(store, store.ReadStoreProperty(ArchiveFolderResolution.ArchiveEntryIdPropertySchema), null, out folder);
        }

        /// <summary>
        /// <c>Store.GetDefaultFolder</c>, its answer as a resolution. It can make the folder: call it on an Exchange store, or
        /// after <see cref="ResolveByValidMask"/> has shown that the folder is there.
        /// </summary>
        private static OutlookComSession.DefaultFolderResolution CallDefaultFolder(
            ISpecialFolderStore store,
            int olDefaultFolderId,
            out object? folder)
        {
            folder = null;
            object? resolved = null;
            Exception? failure = null;
            try
            {
                resolved = store.GetDefaultFolder(olDefaultFolderId);
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                failure = ex;
            }

            OutlookComSession.DefaultFolderResolution resolution = OutlookComSession.ClassifyDefaultFolder(resolved, failure);
            if (resolution == OutlookComSession.DefaultFolderResolution.Resolved)
            {
                folder = resolved;
            }

            return resolution;
        }

        private static OutlookComSession.DefaultFolderResolution ResolveByValidMask(
            ISpecialFolderStore store,
            int olDefaultFolderId,
            int bit,
            out object? folder)
        {
            folder = null;
            PropertyRead mask = store.ReadStoreProperty(ValidFolderMaskSchema);
            if (mask.Status != PropertyReadStatus.Found || !TryReadMask(mask.Value, out int bits))
            {
                // A store that does not say which folders it has may not be asked for one: that could make it.
                return OutlookComSession.DefaultFolderResolution.Unreadable;
            }

            if ((bits & bit) == 0)
            {
                return OutlookComSession.DefaultFolderResolution.Absent;
            }

            return CallDefaultFolder(store, olDefaultFolderId, out folder);
        }

        private static OutlookComSession.DefaultFolderResolution ResolveByDesignation(
            ISpecialFolderStore store,
            int olDefaultFolderId,
            string schema,
            out object? folder,
            out SpecialFolderSource source)
        {
            folder = null;
            source = SpecialFolderSource.None;
            int? index = AdditionalRenIndex(olDefaultFolderId);

            OutlookComSession.DefaultFolderResolution persisted = OutlookComSession.DefaultFolderResolution.Absent;
            OutlookComSession.DefaultFolderResolution primary =
                ResolveByValidMask(store, OlFolderInbox, FolderIpmInboxValid, out object? inbox);
            if (primary == OutlookComSession.DefaultFolderResolution.Resolved)
            {
                try
                {
                    primary = OpenDesignated(store, store.ReadFolderProperty(inbox!, schema), index, out folder);

                    // The Archive folder Outlook makes in a data file is noted in this property only.
                    if (primary != OutlookComSession.DefaultFolderResolution.Resolved
                        && olDefaultFolderId == ArchiveFolderResolution.OlFolderArchive)
                    {
                        persisted = OpenPersistDataDesignated(
                            store, store.ReadFolderProperty(inbox!, AdditionalRenEntryIdsExSchema), ArchivePersistId, out folder);
                    }
                }
                finally
                {
                    store.Release(inbox);
                }

                if (primary == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    source = SpecialFolderSource.InboxDesignation;
                    return primary;
                }

                if (persisted == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    source = SpecialFolderSource.InboxPersistData;
                    return persisted;
                }
            }

            // No hit on the Inbox, or no Inbox. A single entry id can also be on the store object, and on the store's true root
            // folder: the Drafts folder that Office LTSC 2024 makes for a reply in a data file without an Inbox is noted there
            // and nowhere else. When it is not there either, the Inbox's answer stands.
            OutlookComSession.DefaultFolderResolution onStore = OutlookComSession.DefaultFolderResolution.Absent;
            OutlookComSession.DefaultFolderResolution rooted = OutlookComSession.DefaultFolderResolution.Absent;
            if (!index.HasValue)
            {
                onStore = OpenDesignated(store, store.ReadStoreProperty(schema), null, out folder);
                if (onStore == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    source = SpecialFolderSource.StoreDesignation;
                    return OutlookComSession.DefaultFolderResolution.Resolved;
                }

                rooted = OpenRootDesignated(store, schema, out folder);
                if (rooted == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    source = SpecialFolderSource.RootDesignation;
                    return OutlookComSession.DefaultFolderResolution.Resolved;
                }
            }

            // A value that did not read proves nothing, so it is not absent.
            return persisted == OutlookComSession.DefaultFolderResolution.Unreadable
                    || onStore == OutlookComSession.DefaultFolderResolution.Unreadable
                    || rooted == OutlookComSession.DefaultFolderResolution.Unreadable
                ? OutlookComSession.DefaultFolderResolution.Unreadable
                : primary;
        }

        /// <summary>
        /// Opens the folder that the store's true root folder names under <paramref name="schema"/>. That root is opened by the
        /// PR_PARENT_ENTRYID of the folder <c>Store.GetRootFolder</c> gives. Absent when there is no parent; unreadable when a
        /// read fails or the parent does not open.
        /// </summary>
        private static OutlookComSession.DefaultFolderResolution OpenRootDesignated(
            ISpecialFolderStore store,
            string schema,
            out object? folder)
        {
            folder = null;
            PropertyRead parent = store.ReadRootFolderProperty(ParentEntryIdSchema);
            if (parent.Status == PropertyReadStatus.NotFound)
            {
                return OutlookComSession.DefaultFolderResolution.Absent;
            }

            string? rootEntryId = parent.Status == PropertyReadStatus.Found
                ? ArchiveFolderResolution.TryReadEntryIdHex(parent.Value)
                : null;
            if (rootEntryId == null)
            {
                return OutlookComSession.DefaultFolderResolution.Unreadable;
            }

            object? root = null;
            try
            {
                if (store.OpenFolder(rootEntryId, out root) != PropertyReadStatus.Found || root == null)
                {
                    return OutlookComSession.DefaultFolderResolution.Unreadable;
                }

                return OpenDesignated(store, store.ReadFolderProperty(root, schema), null, out folder);
            }
            finally
            {
                store.Release(root);
            }
        }

        /// <summary>As <see cref="OpenDesignated"/>, for a block of PR_ADDITIONAL_REN_ENTRYIDS_EX.</summary>
        private static OutlookComSession.DefaultFolderResolution OpenPersistDataDesignated(
            ISpecialFolderStore store,
            PropertyRead designation,
            int persistId,
            out object? folder)
        {
            folder = null;
            return Unread(designation)
                ?? OpenEntryId(store, ReadPersistDataEntryId(designation.Value, persistId), out folder);
        }

        /// <summary>
        /// Opens the folder a property names: the entry id at <paramref name="index"/> of a list, or the only one when
        /// <paramref name="index"/> is null. Absent when the property is not there, names none, or names a folder that is gone
        /// (MAPI_E_NOT_FOUND); unreadable after any other failure. Makes nothing. <paramref name="folder"/> is set only when it
        /// resolves, and the caller releases it.
        /// </summary>
        public static OutlookComSession.DefaultFolderResolution OpenDesignated(
            ISpecialFolderStore store,
            PropertyRead designation,
            int? index,
            out object? folder)
        {
            folder = null;
            OutlookComSession.DefaultFolderResolution? unread = Unread(designation);
            if (unread != null)
            {
                return unread.Value;
            }

            DesignatedEntryId entryId = index.HasValue
                ? ReadEntryIdAt(designation.Value, index.Value)
                : ReadEntryId(designation.Value);
            return OpenEntryId(store, entryId, out folder);
        }

        /// <summary>The answer when there is no value to read an entry id from; null when there is one.</summary>
        private static OutlookComSession.DefaultFolderResolution? Unread(PropertyRead designation)
        {
            if (designation.Status == PropertyReadStatus.NotFound)
            {
                return OutlookComSession.DefaultFolderResolution.Absent;
            }

            return designation.Status != PropertyReadStatus.Found
                ? OutlookComSession.DefaultFolderResolution.Unreadable
                : null;
        }

        private static OutlookComSession.DefaultFolderResolution OpenEntryId(
            ISpecialFolderStore store,
            DesignatedEntryId entryId,
            out object? folder)
        {
            folder = null;
            if (entryId.Kind == DesignatedEntryIdKind.None)
            {
                return OutlookComSession.DefaultFolderResolution.Absent;
            }

            if (entryId.Kind != DesignatedEntryIdKind.EntryId)
            {
                return OutlookComSession.DefaultFolderResolution.Unreadable;
            }

            PropertyReadStatus opened = store.OpenFolder(entryId.Hex!, out object? candidate);
            if (opened == PropertyReadStatus.Found && candidate != null)
            {
                folder = candidate;
                return OutlookComSession.DefaultFolderResolution.Resolved;
            }

            store.Release(candidate);
            return opened == PropertyReadStatus.Failed
                ? OutlookComSession.DefaultFolderResolution.Unreadable
                : OutlookComSession.DefaultFolderResolution.Absent;
        }
    }

    public enum DesignatedEntryIdKind
    {
        /// <summary>No folder is designated (no value, an empty slot, or an index past the end).</summary>
        None = 0,

        EntryId = 1,

        /// <summary>A value this property cannot have, from which nothing may be concluded.</summary>
        Unrecognised = 2,
    }

    /// <summary>What a property that names a folder held.</summary>
    public readonly struct DesignatedEntryId
    {
        private DesignatedEntryId(DesignatedEntryIdKind kind, string? hex)
        {
            Kind = kind;
            Hex = hex;
        }

        public static DesignatedEntryId None => new DesignatedEntryId(DesignatedEntryIdKind.None, null);

        public static DesignatedEntryId Unrecognised => new DesignatedEntryId(DesignatedEntryIdKind.Unrecognised, null);

        public DesignatedEntryIdKind Kind { get; }

        /// <summary>
        /// The entry id as upper-case hex; null unless <see cref="Kind"/> is <see cref="DesignatedEntryIdKind.EntryId"/>.
        /// </summary>
        public string? Hex { get; }

        public static DesignatedEntryId Of(string hex) => new DesignatedEntryId(DesignatedEntryIdKind.EntryId, hex);
    }

    /// <summary>
    /// <see cref="ISpecialFolderStore"/> over one <c>Store</c> of the object model and its <c>NameSpace</c>, both of which the
    /// caller keeps and releases. Only for the thread that owns them.
    /// </summary>
    public sealed class ComSpecialFolderStore : ISpecialFolderStore
    {
        private readonly object _store;
        private readonly object _session;
        private readonly string? _storeId;
        private bool _exchangeStoreTypeRead;
        private int? _exchangeStoreType;

        /// <summary>
        /// Wraps one store. <paramref name="storeId"/> scopes <c>GetFolderFromID</c>; null or empty uses the one-argument form.
        /// <paramref name="provenOnly"/> has an Exchange store looked up as every other store is: a folder is asked for only once the
        /// store itself has shown that it is there, so that nothing is made.
        /// </summary>
        public ComSpecialFolderStore(object store, object session, string? storeId, bool provenOnly = false)
        {
            _store = store ?? throw new ArgumentNullException(nameof(store));
            _session = session ?? throw new ArgumentNullException(nameof(session));
            _storeId = storeId;
            _exchangeStoreTypeRead = provenOnly;
            _exchangeStoreType = provenOnly ? StoreTypes.NotExchange : (int?)null;
        }

        /// <inheritdoc />
        public int? ExchangeStoreType
        {
            get
            {
                if (!_exchangeStoreTypeRead)
                {
                    _exchangeStoreTypeRead = true;
                    _exchangeStoreType = ComObjects.TryGetValue(() => (int)((dynamic)_store).ExchangeStoreType);
                }

                return _exchangeStoreType;
            }
        }

        /// <inheritdoc />
        public PropertyRead ReadStoreProperty(string schemaName)
        {
            return ReadProperty(_store, schemaName);
        }

        /// <inheritdoc />
        public PropertyRead ReadFolderProperty(object folder, string schemaName)
        {
            return ReadProperty(folder, schemaName);
        }

        /// <inheritdoc />
        public PropertyRead ReadRootFolderProperty(string schemaName)
        {
            object? root = null;
            try
            {
                root = ((dynamic)_store).GetRootFolder();
                return root == null ? PropertyRead.Failure() : ReadProperty(root, schemaName);
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                return PropertyRead.Failure();
            }
            finally
            {
                OutlookComSession.Release(root);
            }
        }

        /// <inheritdoc />
        public object? GetDefaultFolder(int olDefaultFolderId)
        {
            return ((dynamic)_store).GetDefaultFolder(olDefaultFolderId);
        }

        /// <inheritdoc />
        public PropertyReadStatus OpenFolder(string entryIdHex, out object? folder)
        {
            folder = null;
            try
            {
                dynamic ns = _session;
                folder = string.IsNullOrEmpty(_storeId)
                    ? (object?)ns.GetFolderFromID(entryIdHex)
                    : (object?)ns.GetFolderFromID(entryIdHex, _storeId);
                return folder == null ? PropertyReadStatus.NotFound : PropertyReadStatus.Found;
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                return SpecialFolders.IsMapiNotFound(ex) ? PropertyReadStatus.NotFound : PropertyReadStatus.Failed;
            }
        }

        /// <inheritdoc />
        public IReadOnlyList<string>? ListRootChildEntryIds()
        {
            object? root = null;
            object? folders = null;
            try
            {
                root = ((dynamic)_store).GetRootFolder();
                folders = ((dynamic)root!).Folders;
                int count = (int)((dynamic)folders!).Count;
                List<string> ids = new List<string>(count);
                for (int i = 1; i <= count; i++)
                {
                    object? child = null;
                    try
                    {
                        child = ((dynamic)folders!)[i];
                        string? id = (string?)((dynamic)child!).EntryID;
                        if (string.IsNullOrEmpty(id))
                        {
                            // This child could be the folder the list is made for.
                            return null;
                        }

                        ids.Add(id!);
                    }
                    finally
                    {
                        OutlookComSession.Release(child);
                    }
                }

                return ids;
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                return null;
            }
            finally
            {
                OutlookComSession.Release(folders);
                OutlookComSession.Release(root);
            }
        }

        /// <inheritdoc />
        public string? EntryIdOf(object folder) => ComObjects.TryGetString(() => (string?)((dynamic)folder).EntryID);

        /// <inheritdoc />
        public object? ParentOf(object folder)
        {
            return ComObjects.TryRead(() => (object?)((dynamic)folder).Parent, out object? parent) ? parent : null;
        }

        /// <inheritdoc />
        public string? RootEntryId
        {
            get
            {
                OutlookComSession.TryReadRootFolder(_store, out _, out string? entryId);
                return entryId;
            }
        }

        /// <inheritdoc />
        public bool IsSession(object parent)
        {
            const int OlNamespace = 1; // OlObjectClass; a folder is 2
            return ComObjects.TryGetValue(() => (int)((dynamic)parent).Class) == OlNamespace;
        }

        /// <inheritdoc />
        public SpecialFolderFacts Describe(object folder)
        {
            dynamic f = folder;
            string? entryId = EntryIdOf(folder);
            string? name = ComObjects.TryGetString(() => (string?)f.Name);
            string? folderPath = ComObjects.TryGetString(() => (string?)f.FolderPath);
            string? storeId = null;
            object? owner = null;
            try
            {
                owner = f.Store;
                storeId = owner == null ? null : (string?)((dynamic)owner).StoreID;
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                storeId = null;
            }
            finally
            {
                OutlookComSession.Release(owner);
            }

            int? itemType = ComObjects.TryGetValue(() => (int)f.DefaultItemType);
            return new SpecialFolderFacts(entryId, name, folderPath, storeId, itemType);
        }

        /// <inheritdoc />
        public void Release(object? comObject)
        {
            OutlookComSession.Release(comObject);
        }

        /// <summary>One property of a store, a folder or an item, by its MAPI name.</summary>
        internal static PropertyRead ReadProperty(object owner, string schemaName)
        {
            try
            {
                return PropertyRead.Found(ComObjects.GetProperty(owner, schemaName));
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                return SpecialFolders.IsMapiNotFound(ex) ? PropertyRead.Missing() : PropertyRead.Failure();
            }
        }
    }
}
