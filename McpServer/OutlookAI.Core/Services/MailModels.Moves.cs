// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// What move_mail and archive_mail answer.

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What became of one mail of a move_mail or archive_mail call. A move gives the mail a new EntryID, and move_mail
    /// with <see cref="NewEntryId"/> and <see cref="FromFolderId"/> undoes it.
    /// </summary>
    public sealed class MoveItemView
    {
        /// <summary>The id as it was given.</summary>
        public string Id { get; set; } = string.Empty;

        /// <summary>
        /// True when the mail moved and the audit log has its line. False does not mean that it stayed:
        /// <see cref="Outcome"/> says.
        /// </summary>
        public bool Ok { get; set; }

        /// <summary>
        /// What went wrong; null when nothing did. Whether the mail moved is in <see cref="Outcome"/>.
        /// </summary>
        public string? Error { get; set; }

        /// <summary>
        /// What happened to the mail when <see cref="Ok"/> is false: <c>unchanged</c> (it is where it was),
        /// <c>applied</c> (it moved, and only its line in the audit log or its new EntryID is missing) or <c>unknown</c> (find the mail before
        /// doing anything else). Null when <see cref="Ok"/> is true.
        /// </summary>
        public string? Outcome { get; set; }

        /// <summary>Whether it is known to have moved, with its line in the audit log or without.</summary>
        internal bool HasMoved => Ok || Outcome == Com.MutationOutcome.Applied;

        public string? Store { get; set; }

        public string? StoreId { get; set; }

        /// <summary>The path of the folder it was in, for reading.</summary>
        public string? FromFolder { get; set; }

        /// <summary>The ID of that folder. move_mail puts the mail back with this as folder_id.</summary>
        public string? FromFolderId { get; set; }

        /// <summary>The path of the folder it is in now, for reading.</summary>
        public string? ToFolder { get; set; }

        /// <summary>The ID of that folder.</summary>
        public string? ToFolderId { get; set; }

        /// <summary>The EntryID it had, which opens nothing after a move.</summary>
        public string? OldEntryId { get; set; }

        /// <summary>The EntryID it has now.</summary>
        public string? NewEntryId { get; set; }
    }

    /// <summary>What move_mail answers.</summary>
    public sealed class MoveMailOutcome
    {
        /// <summary>How many ids were given.</summary>
        public int Requested { get; set; }

        /// <summary>How many mails moved.</summary>
        public int Moved { get; set; }

        /// <summary>How many of the others there are; each says why.</summary>
        public int Failed { get; set; }

        /// <summary>The names of the target folder, joined by '/', for reading.</summary>
        public string TargetFolder { get; set; } = string.Empty;

        public string? TargetFolderId { get; set; }

        /// <summary>The mailbox of that folder, which every mail had to be in.</summary>
        public string? TargetStore { get; set; }

        public string? TargetStoreId { get; set; }

        /// <summary>What became of each mail, in the order of the ids.</summary>
        public IReadOnlyList<MoveItemView> Items { get; set; } = Array.Empty<MoveItemView>();

        /// <summary>What to know about the new EntryIDs and how to undo a move; null when nothing moved.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>The Archive folder of one mailbox, in archive_mail.</summary>
    public sealed class ArchiveFolderView
    {
        public string Store { get; set; } = string.Empty;

        public string? StoreId { get; set; }

        /// <summary>Its path in the mailbox, in the language of the mailbox.</summary>
        public string Folder { get; set; } = string.Empty;

        public string? FolderId { get; set; }

        /// <summary>
        /// How it was found ("outlookDefaultFolder", "storeArchiveProperty", "inboxArchiveProperty",
        /// "inboxAdditionalRenEntryIdsEx" or "rootArchiveProperty").
        /// </summary>
        public string Via { get; set; } = string.Empty;
    }

    /// <summary>What archive_mail answers.</summary>
    public sealed class ArchiveMailOutcome
    {
        /// <summary>How many ids were given.</summary>
        public int Requested { get; set; }

        /// <summary>How many mails were archived.</summary>
        public int Archived { get; set; }

        /// <summary>How many of the others there are; each says why.</summary>
        public int Failed { get; set; }

        /// <summary>The Archive folder of each mailbox a mail was in.</summary>
        public IReadOnlyList<ArchiveFolderView>? ArchiveFolders { get; set; }

        /// <summary>
        /// The Archive folders this call made, as <c>mailbox/path</c>; null for none. A mailbox without one, such as a
        /// POP account or a data file, gets one when mail is archived in it. They are named whether the mail then moved
        /// or not, because this server cannot delete a folder.
        /// </summary>
        public IReadOnlyList<string>? CreatedFolders { get; set; }

        /// <summary>What became of each mail, in the order of the ids.</summary>
        public IReadOnlyList<MoveItemView> Items { get; set; } = Array.Empty<MoveItemView>();

        /// <summary>What to know about the new EntryIDs and how to undo a move; null when nothing moved.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }
}
