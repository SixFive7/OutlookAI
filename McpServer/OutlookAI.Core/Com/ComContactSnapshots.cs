// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.Com
{
    /// <summary>The contacts folders of the profile, or of one mailbox (COM-free data).</summary>
    public sealed class ComContactFolders(IReadOnlyList<ComContactFolder> folders, IReadOnlyList<ComNotRead> notRead)
    {
        /// <summary>The folders, each before the folders below it.</summary>
        public IReadOnlyList<ComContactFolder> Folders { get; } = folders ?? Array.Empty<ComContactFolder>();

        /// <summary>What could not be read, so that a contact that is not found is not called missing.</summary>
        public IReadOnlyList<ComNotRead> NotRead { get; } = notRead ?? Array.Empty<ComNotRead>();
    }

    /// <summary>One contacts folder.</summary>
    public sealed class ComContactFolder(
        string entryId, string path, string? storeEntryId, string? storeDisplayName, bool shared, bool hidden, long? items,
        bool forContacts = true, bool deletedItems = false)
    {
        public string EntryId { get; } = entryId;

        /// <summary>Its path below the top of its mailbox.</summary>
        public string Path { get; } = path;

        /// <summary><c>Store.StoreID</c> of its mailbox.</summary>
        public string? StoreEntryId { get; } = storeEntryId;

        public string? StoreDisplayName { get; } = storeDisplayName;

        /// <summary>Whether the mailbox is another person's, a shared one or public folders: written only when a call names it.</summary>
        public bool Shared { get; } = shared;

        /// <summary>Whether Outlook keeps the folder for itself (remembered addresses, a cache): read when it is asked for by id, never written.</summary>
        public bool Hidden { get; } = hidden;

        /// <summary>How many items it holds; null when Outlook does not say.</summary>
        public long? Items { get; } = items;

        /// <summary>Whether it is a contacts folder. A contact can also be in a folder of mail, where Outlook takes none back.</summary>
        public bool ForContacts { get; } = forContacts;

        /// <summary>Whether it is the Deleted Items of its mailbox.</summary>
        public bool DeletedItems { get; } = deletedItems;
    }

    /// <summary>A mailbox or a folder that could not be read, and why.</summary>
    public sealed class ComNotRead(string? storeDisplayName, string? folderPath, string reason)
    {
        public string? StoreDisplayName { get; } = storeDisplayName;

        /// <summary>The folder; null when it is the whole mailbox.</summary>
        public string? FolderPath { get; } = folderPath;

        /// <summary>Why, in words a person understands.</summary>
        public string Reason { get; } = reason;

        /// <summary>What did not open in one mailbox, for a sentence: each folder with its reason, and past three only how many more.</summary>
        internal static string Join(IReadOnlyList<ComNotRead> notRead)
        {
            const int Named = 3;
            return string.Join("; ", notRead.Take(Named).Select(n => (string.IsNullOrEmpty(n.FolderPath) ? string.Empty : "'" + n.FolderPath + "': ") + n.Reason))
                + (notRead.Count > Named ? "; and " + (notRead.Count - Named).ToString(CultureInfo.InvariantCulture) + " more" : string.Empty);
        }
    }

    /// <summary>One page of the contacts in a folder, read from the folder's table without opening a contact.</summary>
    public sealed class ComContactRows(IReadOnlyList<ComContactRow> rows, int? nextSkipRows)
    {
        /// <summary>The contacts and contact groups, in the table's own order. Any other kind of item is left out.</summary>
        public IReadOnlyList<ComContactRow> Rows { get; } = rows ?? Array.Empty<ComContactRow>();

        /// <summary>
        /// What the next page passes over, the rows left out of <see cref="Rows"/> counted too; null when this page is the last
        /// one.
        /// </summary>
        public int? NextSkipRows { get; } = nextSkipRows;
    }

    /// <summary>One contact as the folder's table shows it.</summary>
    public sealed class ComContactRow(string entryId, bool isGroup, DateTime? modifiedUtc, IReadOnlyDictionary<string, string> values)
    {
        /// <summary>Empty for a row that did not give its id, or did not say what it is; that one has no values either.</summary>
        public string EntryId { get; } = entryId;

        public bool IsGroup { get; } = isGroup;

        /// <summary>When it last changed, UTC: the same value <see cref="ComContact.ModifiedUtc"/> gives.</summary>
        public DateTime? ModifiedUtc { get; } = modifiedUtc;

        /// <summary>The filled ones of the fields a list shows (<c>ContactField.Listed</c>), each cut off by Outlook at <see cref="OutlookComSession.TableTextLimit"/> characters.</summary>
        public IReadOnlyDictionary<string, string> Values { get; } = values;
    }

    /// <summary>One contact or contact group, whole (COM-free data).</summary>
    public sealed class ComContact(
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
        /// <summary>Its entry id, which a move changes.</summary>
        public string EntryId { get; } = entryId;

        /// <summary>The folder it is in, Deleted Items included; null when that does not read.</summary>
        public ComContactFolder? Folder { get; } = folder;

        public bool IsGroup { get; } = isGroup;

        /// <summary>When it last changed, UTC: what a change has to match.</summary>
        public DateTime? ModifiedUtc { get; } = modifiedUtc;

        /// <summary>Every filled field, by the name and in the text form of <c>ContactFields</c>.</summary>
        public IReadOnlyDictionary<string, string> Values { get; } = values;

        /// <summary>The fields a person or a program added (<c>UserProperties</c>); null when there are none.</summary>
        public IReadOnlyDictionary<string, string>? OwnFields { get; } = ownFields;

        /// <summary>Its attachments, the picture among them.</summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; } = attachments ?? Array.Empty<ComAttachmentInfo>();

        /// <summary>Which attachment is the picture; null when there is none.</summary>
        public int? PhotoIndex { get; } = photoIndex;

        /// <summary>The fields Outlook did not give.</summary>
        public IReadOnlyList<string> Unread { get; } = unread ?? Array.Empty<string>();

        /// <summary>The hash of the notes with their formatting; null when the notes are plain text, or there are none.</summary>
        public string? FormattedNotes { get; } = formattedNotes;
    }

    /// <summary>The files a contact was copied to before it is changed.</summary>
    public sealed class ComContactCopy(string messageFile, string? notesFile, string? photoFile)
    {
        /// <summary>Outlook's own file of the whole contact (.msg).</summary>
        public string MessageFile { get; } = messageFile;

        /// <summary>The notes with their formatting (.rtf); null when there are none.</summary>
        public string? NotesFile { get; } = notesFile;

        public string? PhotoFile { get; } = photoFile;
    }
}
