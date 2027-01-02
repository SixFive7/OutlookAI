// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// A mailbox opened through MAPI, for <see cref="SpecialFolders"/>, so that which folder is its Outbox, its Drafts or its
    /// "Sync Issues" is decided in one place, whichever way the mailbox was opened. It only reads. It says that it is no Exchange
    /// mailbox, and so the lookup goes by what the mailbox itself shows, as with <see cref="ComSpecialFolderStore"/> when it may
    /// only use what is proven.
    /// </summary>
    internal sealed class MapiSpecialFolderStore : ISpecialFolderStore
    {
        /// <summary>Where a mailbox names the folders its valid-folder mask speaks of, the Inbox aside (MAPITags.h).</summary>
        private static readonly IReadOnlyDictionary<int, uint> NamedByTheStore = new Dictionary<int, uint>
        {
            [SpecialFolders.OlFolderOutbox] = 0x35E20102, // PR_IPM_OUTBOX_ENTRYID
            [SpecialFolders.OlFolderDeletedItems] = 0x35E30102, // PR_IPM_WASTEBASKET_ENTRYID
            [SpecialFolders.OlFolderSentMail] = 0x35E40102, // PR_IPM_SENTMAIL_ENTRYID
        };

        private const uint OwnEntryId = 0x0FFF0102; // PR_ENTRYID
        private const string ByTag = "http://schemas.microsoft.com/mapi/proptag/0x";

        private readonly OutlookMapiLibrary _mapi;
        private readonly IMapiStore _store;
        private readonly byte[] _top;
        private byte[]? _inbox;

        /// <param name="mapi">The library the mailbox was opened with.</param>
        /// <param name="store">The mailbox, which stays the caller's.</param>
        /// <param name="top">The id of its top folder, as Outlook gives it.</param>
        internal MapiSpecialFolderStore(OutlookMapiLibrary mapi, IMapiStore store, byte[] top)
        {
            _mapi = mapi;
            _store = store;
            _top = top;
        }

        /// <inheritdoc />
        public int? ExchangeStoreType => StoreTypes.NotExchange;

        /// <inheritdoc />
        public string? RootEntryId => Hex.Upper(_top);

        /// <inheritdoc />
        public PropertyRead ReadStoreProperty(string schemaName) => Read(_store.GetProps, schemaName);

        /// <inheritdoc />
        public PropertyRead ReadFolderProperty(object folder, string schemaName) => Read(((IMapiFolder)folder).GetProps, schemaName);

        /// <inheritdoc />
        public PropertyRead ReadRootFolderProperty(string schemaName)
        {
            if (OpenFolder(RootEntryId!, out object? top) != PropertyReadStatus.Found)
            {
                return PropertyRead.Failure();
            }

            try
            {
                return ReadFolderProperty(top!, schemaName);
            }
            finally
            {
                Release(top);
            }
        }

        /// <summary>The folder the mailbox names, null when it names none. MAPI makes no folder here, unlike Outlook.</summary>
        public object? GetDefaultFolder(int olDefaultFolderId)
        {
            byte[]? id = olDefaultFolderId == SpecialFolders.OlFolderInbox
                ? _inbox ??= Inbox()
                : MapiRows.PropertyOf(_store.GetProps, _mapi, NamedByTheStore[olDefaultFolderId]).Value as byte[];
            return id is { Length: > 0 } ? Open(id) : null;
        }

        /// <inheritdoc />
        public PropertyReadStatus OpenFolder(string entryIdHex, out object? folder)
        {
            folder = null;
            try
            {
                folder = Open(Convert(entryIdHex));
                return PropertyReadStatus.Found;
            }
            catch (MapiCallException ex)
            {
                return SpecialFolders.IsMapiNotFound(ex) ? PropertyReadStatus.NotFound : PropertyReadStatus.Failed;
            }
        }

        /// <summary>The folder's id in the form of Outlook, null when it is not known.</summary>
        public string? EntryIdOf(object folder) => MailboxTables.OutlooksId(_top, OwnIdOf(folder));

        /// <summary>The id a folder has of itself, once it is opened by one from a table; null when it does not open.</summary>
        internal byte[]? LastingIdOf(byte[] id)
        {
            object? folder = null;
            try
            {
                folder = Open(id);
                return OwnIdOf(folder);
            }
            catch (MapiCallException)
            {
                return null;
            }
            finally
            {
                Release(folder);
            }
        }

        private byte[]? OwnIdOf(object folder) => MapiRows.PropertyOf(((IMapiFolder)folder).GetProps, _mapi, OwnEntryId).Value as byte[];

        /// <summary>Not asked of a mailbox opened this way: only the guards of a move ask for it.</summary>
        public IReadOnlyList<string>? ListRootChildEntryIds() => throw new NotSupportedException();

        /// <summary>Not asked of a mailbox opened this way: only the guards of a move ask for it.</summary>
        public object? ParentOf(object folder) => throw new NotSupportedException();

        /// <summary>Not asked of a mailbox opened this way: only the guards of a move ask for it.</summary>
        public bool IsSession(object parent) => throw new NotSupportedException();

        /// <summary>Not asked of a mailbox opened this way: only the lookup of the Archive folder asks for it.</summary>
        public SpecialFolderFacts Describe(object folder) => throw new NotSupportedException();

        /// <inheritdoc />
        public void Release(object? comObject) => ComObjects.Release(comObject);

        /// <summary>
        /// The folder in which new mail arrives, which is what Outlook calls the Inbox; null when the mailbox has none. The copy
        /// of a shared mailbox asks its server for it each time, and three default folders are found through it, so it is asked
        /// once.
        /// </summary>
        private byte[]? Inbox()
        {
            MapiRows.Check("GetReceiveFolder", _store.GetReceiveFolder("IPM.Note", MapiQuestions.Unicode, out uint length, out IntPtr id, IntPtr.Zero));
            return MapiRows.TakeBytes(id, length, _mapi);
        }

        private object Open(byte[] id) => MapiRows.OpenToRead(_store, id)!;

        private static byte[] Convert(string hex) => Hex.TryDecode(hex, out byte[] id) ? id : throw new ArgumentException("No entry id.", nameof(hex));

        private PropertyRead Read(MapiRows.GetPropsCall ask, string schemaName) => MapiRows.PropertyOf(ask, _mapi, TagOf(schemaName));

        /// <summary>The property a name of the schema for tags means. Internal for T1.</summary>
        internal static uint TagOf(string schemaName)
        {
            return schemaName.StartsWith(ByTag, StringComparison.Ordinal)
                ? uint.Parse(schemaName.Substring(ByTag.Length), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture)
                : throw new ArgumentException("Not a property by its tag.", nameof(schemaName));
        }
    }
}
