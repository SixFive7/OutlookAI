// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    /// <summary>One mail's conversation as Outlook itself gives it, and what of it Outlook did not give (COM-free data).</summary>
    public sealed class ComConversation
    {
        /// <summary>Outlook gave no conversation for the mail, so <see cref="Members"/> is that mail alone.</summary>
        public const string NoConversation = "NoConversation";

        /// <summary>A member Outlook listed did not open.</summary>
        public const string MemberNotOpened = "MemberNotOpened";

        /// <summary>Whether the mailbox has one of <see cref="FoldersApart"/> could not be read.</summary>
        public const string FolderNotRead = "FolderNotRead";

        /// <summary>Why no mail of a mailbox is opened when its Outbox did not read: that can be where it waits.</summary>
        public const string OutboxNotRead =
            "the Outbox did not read, and a mail that waits there may not be opened: pass its conversation_id, or the id of another mail of the conversation";

        public ComConversation(
            IReadOnlyList<ComMailBrief> members,
            bool more,
            string? conversationId,
            string? storeEntryId,
            string? storeDisplayName,
            string? notWhole = null,
            IReadOnlyList<ComDefaultFolderInfo>? foldersApart = null)
        {
            Members = members ?? Array.Empty<ComMailBrief>();
            More = more;
            ConversationId = conversationId;
            StoreEntryId = storeEntryId;
            StoreDisplayName = storeDisplayName;
            NotWhole = notWhole;
            FoldersApart = foldersApart ?? Array.Empty<ComDefaultFolderInfo>();
        }

        /// <summary>The newest members, as many as were asked for, oldest first.</summary>
        public IReadOnlyList<ComMailBrief> Members { get; }

        /// <summary>Whether there are more, all of them older than these.</summary>
        public bool More { get; }

        /// <summary><c>ConversationID</c> of the mail that was asked about; null when Outlook gives none.</summary>
        public string? ConversationId { get; }

        /// <summary><c>Store.StoreID</c> of the mailbox that mail stands in; null when it would not read.</summary>
        public string? StoreEntryId { get; }

        /// <summary>That mailbox's name.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>
        /// Why <see cref="Members"/> can lack one that stands in that mailbox outside <see cref="FoldersApart"/>; null when
        /// it cannot.
        /// </summary>
        public string? NotWhole { get; }

        /// <summary>
        /// The folders of that mailbox whose mail Outlook leaves out of a conversation, or may leave out, and the Outbox, whose
        /// mail is not opened.
        /// </summary>
        public IReadOnlyList<ComDefaultFolderInfo> FoldersApart { get; }
    }
}
