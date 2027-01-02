// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// What read, save_attachment, thread and open_in_outlook answer.

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>One recipient in an answer.</summary>
    public sealed class RecipientView
    {
        /// <summary>"to", "cc" or "bcc"; "unknown" when Outlook did not say which.</summary>
        public string Kind { get; set; } = "to";

        public string? Name { get; set; }

        /// <summary>The SMTP address, where Outlook gives one.</summary>
        public string? Address { get; set; }
    }

    /// <summary>One attachment in an answer.</summary>
    public sealed class AttachmentView
    {
        /// <summary>The number for save_attachment, from 1.</summary>
        public int Index { get; set; }

        public string? FileName { get; set; }

        public long? SizeBytes { get; set; }
    }

    /// <summary>What read answers.</summary>
    public sealed class ReadOutcome
    {
        /// <summary>The id of the hit, when one was asked for.</summary>
        public string? Id { get; set; }

        /// <summary>The EntryID of the mail, which read and save_attachment take too.</summary>
        public string EntryId { get; set; } = string.Empty;

        public string? Store { get; set; }

        public string? StoreId { get; set; }

        /// <summary>
        /// The names of the folder from the top of its mailbox down, joined by <c>/</c> (<c>Inbox/Projects</c>), for
        /// reading; <see cref="FolderId"/> is its address.
        /// </summary>
        public string? Folder { get; set; }

        /// <summary>The ID of the folder, for a search in it or to move mail back into it.</summary>
        public string? FolderId { get; set; }

        public string? Subject { get; set; }

        /// <summary>Who it is from: its From, as in a hit of search.</summary>
        public string? FromName { get; set; }

        public string? FromAddress { get; set; }

        /// <summary>
        /// Who sent it for them, as a name and an address: its Sender, when that is somebody else. Outlook shows such a mail
        /// as from this one on behalf of the other. Null for an ordinary mail.
        /// </summary>
        public string? SentBy { get; set; }

        public DateTime? ReceivedUtc { get; set; }

        public DateTime? SentUtc { get; set; }

        /// <summary>The recipients, at most <see cref="MailService.RecipientsCap"/>.</summary>
        public IReadOnlyList<RecipientView> Recipients { get; set; } = Array.Empty<RecipientView>();

        /// <summary>
        /// True when <see cref="Recipients"/> is not complete: there were more than the cap, or Outlook did not give
        /// all. Null otherwise.
        /// </summary>
        public bool? RecipientsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? RecipientsTotal { get; set; }

        /// <summary>
        /// The text, from <see cref="BodyOffset"/> on, at most the number of characters that was asked.
        /// </summary>
        public string Body { get; set; } = string.Empty;

        /// <summary>
        /// Where in the whole text <see cref="Body"/> begins; null when it is the whole text. To go on, read with
        /// body_offset = bodyOffset + the length of body while bodyTruncated is true.
        /// </summary>
        public int? BodyOffset { get; set; }

        /// <summary>The length of the whole text.</summary>
        public long BodyTotalChars { get; set; }

        /// <summary>True when more text comes after <see cref="Body"/>.</summary>
        public bool BodyTruncated { get; set; }

        /// <summary>
        /// "text" (from Outlook), "html-converted", "none" for a mail without text, or "unreadable" when Outlook did
        /// not give it.
        /// </summary>
        public string BodyOrigin { get; set; } = "text";

        /// <summary>
        /// The HTML of the mail as Outlook has it, from its beginning, only with include_html. It shows formatting, the
        /// place of the signature and where a quoted mail begins. Null where Outlook gave none (<see cref="Advice"/>).
        /// </summary>
        public string? BodyHtml { get; set; }

        /// <summary>The length of the whole HTML.</summary>
        public long? BodyHtmlTotalChars { get; set; }

        /// <summary>True when <see cref="BodyHtml"/> was cut.</summary>
        public bool? BodyHtmlTruncated { get; set; }

        public long? SizeBytes { get; set; }

        public bool? IsRead { get; set; }

        /// <summary>The conversation, for thread.</summary>
        public string? ConversationId { get; set; }

        /// <summary>The Message-ID. Unlike the EntryID it stays the same when the mail moves.</summary>
        public string? InternetMessageId { get; set; }

        /// <summary>The headers from the transport, only with include_headers.</summary>
        public string? Headers { get; set; }

        /// <summary>True when <see cref="Headers"/> was cut.</summary>
        public bool? HeadersTruncated { get; set; }

        /// <summary>
        /// The attachments, at most <see cref="MailService.AttachmentsCap"/>. Those that are left out can be saved too,
        /// by their number.
        /// </summary>
        public IReadOnlyList<AttachmentView> Attachments { get; set; } = Array.Empty<AttachmentView>();

        /// <summary>
        /// True when <see cref="Attachments"/> is not complete: there were more than the cap, or Outlook did not give
        /// all. Null otherwise.
        /// </summary>
        public bool? AttachmentsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? AttachmentsTotal { get; set; }

        /// <summary>What to do instead, when this is no mail but a contact, or which text of it Outlook did not give.</summary>
        public string? Advice { get; set; }

        /// <summary>
        /// How the mail was found ("cached", "entryId", "urlSegments", "delegateLeafName", "itemPathDisplay" or
        /// "directEntryId").
        /// </summary>
        public string? LocatedVia { get; set; }

        /// <summary>How long finding it took; null when it was known.</summary>
        public long? LocateMs { get; set; }
    }

    /// <summary>What save_attachment answers.</summary>
    public sealed class SaveAttachmentOutcome
    {
        public string? Id { get; set; }

        /// <summary>The EntryID of the mail.</summary>
        public string EntryId { get; set; } = string.Empty;

        public int AttachmentIndex { get; set; }

        /// <summary>
        /// The name of the file: without what Windows does not allow, and with a number when the name was taken.
        /// </summary>
        public string FileName { get; set; } = string.Empty;

        /// <summary>The full path of the file.</summary>
        public string SavedPath { get; set; } = string.Empty;

        public long SizeBytes { get; set; }
    }

    /// <summary>
    /// What Outlook's own view of the conversation gave. It needs a mail to start from, because Outlook cannot look up
    /// a conversation by its id. The answer is complete without it too.
    /// </summary>
    public sealed class ThreadLiveInfo
    {
        /// <summary>Whether Outlook gave the conversation.</summary>
        public bool Performed { get; set; }

        /// <summary>
        /// Why it did not, such as <c>NoAnchorItem</c> when only <c>conversation_id</c> was given, or why it is not all
        /// of the conversation in that mailbox (<see cref="Com.ComConversation.NotWhole"/>). One word, never anything
        /// of a mail.
        /// </summary>
        public string? Error { get; set; }

        /// <summary>The mailbox Outlook read, which is the one of the mail that was given as <c>id</c>.</summary>
        public string? AnchorStore { get; set; }

        /// <summary>The mails it gave.</summary>
        public int MembersWalked { get; set; }

        /// <summary>Those of them that the index did not give.</summary>
        public int MembersAdded { get; set; }

        /// <summary>How long it took, with finding the mail.</summary>
        public long ElapsedMs { get; set; }
    }

    /// <summary>
    /// What thread answers: every mail of the conversation in the mailboxes that were read. When one could be missing,
    /// it is refused (<see cref="SearchCheck.SearchRefusedException"/>).
    /// </summary>
    public sealed class ThreadOutcome
    {
        /// <summary>See <see cref="SearchOutcome.NotOnThisPc"/>.</summary>
        public string? NotOnThisPc { get; set; }

        public string? ConversationId { get; set; }

        /// <summary>
        /// "index" when the index gave any of the mails, "com" when only Outlook's conversation did. The <c>source</c>
        /// of each hit says where it came from.
        /// </summary>
        public string Source { get; set; } = "index";

        /// <summary>The mails, the oldest first, each once.</summary>
        public IReadOnlyList<HitSummary> Hits { get; set; } = Array.Empty<HitSummary>();

        /// <summary>True when the conversation has more mails than <c>top</c>; the oldest are left out.</summary>
        public bool Truncated { get; set; }

        /// <summary>
        /// The mailbox of <c>store_id</c>, when only that one was looked up in the index. A mail in another one is then
        /// here only when Outlook's conversation gave it. Null when every mailbox was read.
        /// </summary>
        public string? ScopeStore { get; set; }

        /// <summary>The mailboxes the user left out of searches, which this answer would have covered; null when there are none.</summary>
        public IReadOnlyList<NotSearchedMailbox>? NotSearched { get; set; }

        /// <summary>What Outlook's own view of the conversation gave. It is always there.</summary>
        public ThreadLiveInfo? Live { get; set; }

        /// <summary>What the caller has to know about the mailboxes that were read; null when there is nothing to say.</summary>
        public IReadOnlyList<string>? Advice { get; set; }

        public long ElapsedMs { get; set; }
    }

    /// <summary>What open_in_outlook answers.</summary>
    public sealed class OpenInOutlookOutcome
    {
        /// <summary>The id of the hit, when one was asked for.</summary>
        public string? Id { get; set; }

        /// <summary>The EntryID of the mail that is open in a window of Outlook now.</summary>
        public string EntryId { get; set; } = string.Empty;

        public string? Subject { get; set; }

        /// <summary>Always true: a failure is an error.</summary>
        public bool Displayed { get; set; }
    }
}
