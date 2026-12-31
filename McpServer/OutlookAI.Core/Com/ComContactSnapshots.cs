// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.Com
{
    /// <summary>The contacts folders of the profile, or of one mailbox (COM-free data).</summary>
    public sealed class ComContactFolders
    {
        /// <summary>Creates the list.</summary>
        public ComContactFolders(IReadOnlyList<ComContactFolder> folders, IReadOnlyList<ComNotRead> notRead)
        {
            Folders = folders ?? Array.Empty<ComContactFolder>();
            NotRead = notRead ?? Array.Empty<ComNotRead>();
        }

        /// <summary>The folders, each before the folders below it.</summary>
        public IReadOnlyList<ComContactFolder> Folders { get; }

        /// <summary>What could not be read, so that a contact that is not found is not called missing.</summary>
        public IReadOnlyList<ComNotRead> NotRead { get; }
    }

    /// <summary>One contacts folder.</summary>
    public sealed class ComContactFolder
    {
        /// <summary>Creates a folder.</summary>
        public ComContactFolder(
            string entryId, string path, string? storeEntryId, string? storeDisplayName, bool shared, bool hidden, long? items,
            bool forContacts = true, bool deletedItems = false)
        {
            EntryId = entryId;
            Path = path;
            StoreEntryId = storeEntryId;
            StoreDisplayName = storeDisplayName;
            Shared = shared;
            Hidden = hidden;
            Items = items;
            ForContacts = forContacts;
            DeletedItems = deletedItems;
        }

        /// <summary>The folder's entry id.</summary>
        public string EntryId { get; }

        /// <summary>Its path below the top of its mailbox.</summary>
        public string Path { get; }

        /// <summary><c>Store.StoreID</c> of its mailbox.</summary>
        public string? StoreEntryId { get; }

        /// <summary>The mailbox's display name.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>Whether the mailbox is another person's, a shared one or public folders: written only when a call names it.</summary>
        public bool Shared { get; }

        /// <summary>Whether Outlook keeps the folder for itself (remembered addresses, a cache): read when it is asked for by id, never written.</summary>
        public bool Hidden { get; }

        /// <summary>How many items it holds; null when Outlook does not say.</summary>
        public long? Items { get; }

        /// <summary>Whether it is a contacts folder. A contact can also be in a folder of mail, where Outlook takes none back.</summary>
        public bool ForContacts { get; }

        /// <summary>Whether it is the Deleted Items of its mailbox.</summary>
        public bool DeletedItems { get; }
    }

    /// <summary>A mailbox or a folder that could not be read, and why.</summary>
    public sealed class ComNotRead
    {
        /// <summary>Creates an entry.</summary>
        public ComNotRead(string? storeDisplayName, string? folderPath, string reason)
        {
            StoreDisplayName = storeDisplayName;
            FolderPath = folderPath;
            Reason = reason;
        }

        /// <summary>The mailbox.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>The folder; null when it is the whole mailbox.</summary>
        public string? FolderPath { get; }

        /// <summary>Why, in words a person understands.</summary>
        public string Reason { get; }

        /// <summary>What did not open in one mailbox, for a sentence: each folder with its reason, and past three only how many more.</summary>
        internal static string Join(IReadOnlyList<ComNotRead> notRead)
        {
            const int Named = 3;
            return string.Join("; ", notRead.Take(Named).Select(n => (string.IsNullOrEmpty(n.FolderPath) ? string.Empty : "'" + n.FolderPath + "': ") + n.Reason))
                + (notRead.Count > Named ? "; and " + (notRead.Count - Named).ToString(CultureInfo.InvariantCulture) + " more" : string.Empty);
        }
    }

    /// <summary>One page of the contacts in a folder, read from the folder's table: no contact is opened.</summary>
    public sealed class ComContactRows
    {
        /// <summary>Creates a page.</summary>
        public ComContactRows(IReadOnlyList<ComContactRow> rows, int? nextSkipRows)
        {
            Rows = rows ?? Array.Empty<ComContactRow>();
            NextSkipRows = nextSkipRows;
        }

        /// <summary>The contacts and contact groups, in the table's own order. Any other kind of item is left out.</summary>
        public IReadOnlyList<ComContactRow> Rows { get; }

        /// <summary>
        /// What the next page passes over, which counts the rows left out of <see cref="Rows"/> too; null when this page is the
        /// last one.
        /// </summary>
        public int? NextSkipRows { get; }
    }

    /// <summary>One contact as the folder's table shows it.</summary>
    public sealed class ComContactRow
    {
        /// <summary>Creates a row.</summary>
        public ComContactRow(string entryId, bool isGroup, DateTime? modifiedUtc, IReadOnlyDictionary<string, string> values)
        {
            EntryId = entryId;
            IsGroup = isGroup;
            ModifiedUtc = modifiedUtc;
            Values = values;
        }

        /// <summary>The contact's entry id.</summary>
        public string EntryId { get; }

        /// <summary>Whether it is a contact group.</summary>
        public bool IsGroup { get; }

        /// <summary>When it last changed, UTC: the same value <see cref="ComContact.ModifiedUtc"/> gives.</summary>
        public DateTime? ModifiedUtc { get; }

        /// <summary>The filled ones of the fields a list shows (<c>ContactField.Listed</c>), each cut off by Outlook at <see cref="OutlookComSession.TableTextLimit"/> characters.</summary>
        public IReadOnlyDictionary<string, string> Values { get; }
    }

    /// <summary>One contact or contact group, whole (COM-free data).</summary>
    public sealed class ComContact
    {
        /// <summary>Creates a contact.</summary>
        public ComContact(
            string entryId,
            ComContactFolder? folder,
            bool isGroup,
            DateTime? modifiedUtc,
            IReadOnlyDictionary<string, string> values,
            IReadOnlyDictionary<string, string>? ownFields,
            IReadOnlyList<ComAttachmentInfo> attachments,
            int? photoIndex,
            IReadOnlyList<string> unread,
            string? formattedNotes = null)
        {
            EntryId = entryId;
            Folder = folder;
            IsGroup = isGroup;
            ModifiedUtc = modifiedUtc;
            Values = values;
            OwnFields = ownFields;
            Attachments = attachments ?? Array.Empty<ComAttachmentInfo>();
            PhotoIndex = photoIndex;
            Unread = unread ?? Array.Empty<string>();
            FormattedNotes = formattedNotes;
        }

        /// <summary>Its entry id, which a move changes.</summary>
        public string EntryId { get; }

        /// <summary>The folder it is in, Deleted Items included; null when that does not read.</summary>
        public ComContactFolder? Folder { get; }

        /// <summary>Whether it is a contact group.</summary>
        public bool IsGroup { get; }

        /// <summary>When it last changed, UTC: what a change has to match.</summary>
        public DateTime? ModifiedUtc { get; }

        /// <summary>Every filled field, by the name and in the text form of <c>ContactFields</c>.</summary>
        public IReadOnlyDictionary<string, string> Values { get; }

        /// <summary>The fields a person or a program added (<c>UserProperties</c>); null when there are none.</summary>
        public IReadOnlyDictionary<string, string>? OwnFields { get; }

        /// <summary>Its attachments, the picture among them.</summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>Which attachment is the picture; null when there is none.</summary>
        public int? PhotoIndex { get; }

        /// <summary>The fields Outlook did not give.</summary>
        public IReadOnlyList<string> Unread { get; }

        /// <summary>The hash of the notes with their formatting; null when the notes are plain text, or there are none.</summary>
        public string? FormattedNotes { get; }
    }

    /// <summary>The files a contact was copied to before it is changed.</summary>
    public sealed class ComContactCopy
    {
        /// <summary>Creates the list.</summary>
        public ComContactCopy(string messageFile, string? notesFile, string? photoFile)
        {
            MessageFile = messageFile;
            NotesFile = notesFile;
            PhotoFile = photoFile;
        }

        /// <summary>Outlook's own file of the whole contact (.msg).</summary>
        public string MessageFile { get; }

        /// <summary>The notes with their formatting (.rtf); null when there are none.</summary>
        public string? NotesFile { get; }

        /// <summary>The picture; null when there is none.</summary>
        public string? PhotoFile { get; }
    }
}
