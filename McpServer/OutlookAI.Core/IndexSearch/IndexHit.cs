// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// One hit of the Windows index: what it holds of a mail or of an attachment. The text is read through Outlook;
    /// <see cref="AutoSummary"/> is only enough to choose by.
    /// </summary>
    public sealed class IndexHit
    {
        /// <summary>System.ItemUrl: the item's address in the index.</summary>
        public string ItemUrl { get; internal set; } = string.Empty;

        /// <summary>System.Kind: <c>email</c> for a mail, and for an attachment the kind of the file, such as <c>document</c>.</summary>
        public IReadOnlyList<string> Kinds { get; internal set; } = Array.Empty<string>();

        /// <summary>System.Subject; an attachment may have none.</summary>
        public string? Subject { get; internal set; }

        /// <summary>System.Message.FromAddress.</summary>
        public string? FromAddress { get; internal set; }

        /// <summary>System.Message.FromName.</summary>
        public string? FromName { get; internal set; }

        /// <summary>System.Message.ToAddress values.</summary>
        public IReadOnlyList<string> ToAddresses { get; internal set; } = Array.Empty<string>();

        /// <summary>System.Message.DateReceived. Windows Search gives it in UTC, and it is marked so here.</summary>
        public DateTime? DateReceivedUtc { get; internal set; }

        /// <summary>System.ItemPathDisplay: "/StoreDisplayName/Folder/.../ItemName".</summary>
        public string? ItemPathDisplay { get; internal set; }

        /// <summary>System.ItemNameDisplay: the subject of a mail, the file name of an attachment.</summary>
        public string? ItemNameDisplay { get; internal set; }

        /// <summary>System.Search.AutoSummary: the beginning of the text, about 1 KB, when the index has it.</summary>
        public string? AutoSummary { get; internal set; }

        /// <summary>System.Size in bytes.</summary>
        public long? SizeBytes { get; internal set; }

        /// <summary>System.IsRead.</summary>
        public bool? IsRead { get; internal set; }

        /// <summary>System.Message.HasAttachments.</summary>
        public bool? HasAttachments { get; internal set; }

        /// <summary>System.Message.ConversationID, as text or as the hex of its bytes.</summary>
        public string? ConversationId { get; internal set; }

        // ---- What follows is read out of ItemUrl. ----

        /// <summary>
        /// The MAPI EntryID for Namespace.GetItemFromID, 48 hex characters; for an attachment its mail's. Null when the address does not hold one:
        /// the mail is then looked for by <see cref="ItemPathDisplay"/>.
        /// </summary>
        public string? EntryIdHex { get; internal set; }

        /// <summary>The store's id inside the EntryID, 32 hex characters, the same for every item of a store.</summary>
        public string? StoreUidHex { get; internal set; }

        /// <summary>The name of the store.</summary>
        public string? StoreDisplayName { get; internal set; }

        /// <summary>
        /// The entry id of the Outlook store the hit is of: the one its <see cref="StorePrefix"/> belongs to, and for a shared mailbox the one
        /// with its name. Null when nothing ties the hit to one store. Two stores can have one name, and never one id.
        /// </summary>
        public string? StoreEntryId { get; internal set; }

        /// <summary>The id the tools give that store; null when <see cref="StoreEntryId"/> is.</summary>
        public string? StoreId { get; internal set; }

        /// <summary>The address of the whole store, to search in.</summary>
        public string? StorePrefix { get; internal set; }

        /// <summary>The kind of store in the address: 0 a store of its own, 1 a shared mailbox, 2 public-folder favorites.</summary>
        public int? StoreType { get; internal set; }

        /// <summary>The folder's path below the store.</summary>
        public IReadOnlyList<string> FolderSegments { get; internal set; } = Array.Empty<string>();

        /// <summary>True when this is the row of an attachment.</summary>
        public bool IsAttachmentHit { get; internal set; }

        /// <summary>The attachment's file name; null for a mail.</summary>
        public string? AttachmentFileName { get; internal set; }

        /// <summary>The address of the attachment's mail; null for a mail.</summary>
        public string? ParentItemUrl { get; internal set; }

        internal IndexHit()
        {
        }
    }
}
