// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.Services
{
    /// <summary>What one search asks for, as the tool gets it.</summary>
    public sealed class SearchRequest
    {
        /// <summary>The words searched for, read as Outlook's own search box reads them (<see cref="SearchWords"/>). Optional.</summary>
        public string? Query { get; set; }

        /// <summary>
        /// Where the words of <see cref="Query"/> are looked for: everywhere Outlook's search box looks, in the subject
        /// alone, or in the text alone. It is the same in the index and in Outlook.
        /// </summary>
        public SearchIn SearchIn { get; set; } = SearchInValues.Default;

        /// <summary>
        /// For tests: answers from the index alone, without the check of recent mail. It is refused more often, because
        /// a mail that just came in counts as missing. The search tool has no such argument.
        /// </summary>
        public bool IndexOnly { get; set; }

        /// <summary>
        /// The mailbox to search, by its ID (<see cref="OutlookAI.Core.Mapi.OutlookIds"/>), as list_accounts,
        /// list_folders and find_folder give it. Never a name.
        /// </summary>
        public string? StoreId { get; set; }

        /// <summary>
        /// The folder to search, by its ID, as list_folders and find_folder give it. It names its mailbox too; a
        /// <see cref="StoreId"/> beside it has to agree. Never a name or a path.
        /// </summary>
        public string? FolderId { get; set; }

        /// <summary>
        /// The name of the mailbox that is searched. The search sets it, from <see cref="StoreId"/> or
        /// <see cref="FolderId"/>.
        /// </summary>
        internal string? ScopeStoreName { get; set; }

        /// <summary>The entry id of that mailbox, where Outlook gave one.</summary>
        internal string? ScopeStoreEntryId { get; set; }

        /// <summary>The names of the folder that is searched, joined by '/', for reading. The search sets it.</summary>
        internal string? ScopeFolderPath { get; set; }

        /// <summary>
        /// The entry id of the folder that is searched, which the check of recent mail opens. The search sets it.
        /// </summary>
        internal string? ScopeFolderEntryId { get; set; }

        /// <summary>The code the answer gave that held this search back (<see cref="HeldBackOnce"/>).</summary>
        public string? HeldBackCode { get; set; }

        /// <summary>What says that a later call is the same search - set by search and thread.</summary>
        internal string? HeldBackAs { get; set; }

        /// <summary>This call as <see cref="HeldBackOnce"/> sees it, over all its looks - set by search and thread.</summary>
        internal HeldBackOnce.Attempt Attempt { get; set; } = null!;

        /// <summary>True when another folder has the same path. The search sets it.</summary>
        internal bool ScopeFolderPathShared { get; set; }

        /// <summary>
        /// Whether what is below <see cref="FolderId"/> is searched too, in the index and in Outlook. Without a folder
        /// it says nothing: a mailbox is always searched whole.
        /// <para>
        /// The index files all folders of a delegate mailbox side by side, so there they are found by name. When that
        /// list cannot be made or is too long, the whole mailbox is asked and the answer says so.
        /// </para>
        /// </summary>
        public bool IncludeSubfolders { get; set; } = true;

        /// <summary>The sender: words of a name or an address, read as those of <see cref="Query"/>.</summary>
        public string? From { get; set; }

        /// <summary>
        /// The recipient, in To, Cc or Bcc: words of a name or an address, read as those of <see cref="Query"/>.
        /// </summary>
        public string? To { get; set; }

        /// <summary>Only mail received at this time or later.</summary>
        public DateTime? AfterUtc { get; set; }

        /// <summary>Only mail received before this time.</summary>
        public DateTime? BeforeUtc { get; set; }

        public bool? UnreadOnly { get; set; }

        public bool? HasAttachments { get; set; }

        /// <summary>
        /// Whether the text of attachments is searched too, of every kind: documents, pictures, mails, invitations,
        /// media.
        /// </summary>
        public bool IncludeAttachmentHits { get; set; } = true;

        public int Top { get; set; } = MailService.SearchTopDefault;

        /// <summary>How many characters of each mail are given; 0 for none.</summary>
        public int SnippetChars { get; set; } = MailService.SnippetCharsDefault;
    }

    /// <summary>One mail that was found, short enough to choose from.</summary>
    public sealed class HitSummary
    {
        /// <summary>
        /// The id for read, save_attachment and thread ("h1", "h2", ...). It is known as long as this server runs.
        /// </summary>
        public string Id { get; set; } = string.Empty;

        /// <summary>
        /// "index", "live" (the check of recent mail) or "com" (the conversation, for thread). The last two come from
        /// Outlook.
        /// </summary>
        public string Source { get; set; } = "index";

        public string? Subject { get; set; }

        public string? FromName { get; set; }

        public string? FromAddress { get; set; }

        public DateTime? ReceivedUtc { get; set; }

        /// <summary>The name of the mailbox; for a shared mailbox its own, not that of its owner.</summary>
        public string? Store { get; set; }

        /// <summary>The ID of the mailbox, from the entry id of the mail; null when that holds none.</summary>
        public string? StoreId { get; set; }

        /// <summary>
        /// The names of the folder from the top of its mailbox down, joined by '/', for reading; <see cref="FolderId"/>
        /// is its address. For a hit of the index in a shared mailbox it is the folder's own name alone, because the
        /// index has no more.
        /// </summary>
        public string? Folder { get; set; }

        /// <summary>
        /// The ID of the folder, for a hit from Outlook. The index knows a folder by its names only; read gives its ID.
        /// </summary>
        public string? FolderId { get; set; }

        /// <summary>The kind of folder, such as "inbox" or "sent", for a hit of the check of recent mail.</summary>
        public string? FolderKind { get; set; }

        /// <summary>The beginning of the text.</summary>
        public string? Snippet { get; set; }

        public long? SizeBytes { get; set; }

        public bool? IsRead { get; set; }

        public bool? HasAttachments { get; set; }

        /// <summary>True when this hit is an attachment-CONTENT match; read resolves the mail it is in.</summary>
        public bool IsAttachmentHit { get; set; }

        /// <summary>The name of the attachment that was found.</summary>
        public string? AttachmentFileName { get; set; }

        /// <summary>The conversation, for thread.</summary>
        public string? ConversationId { get; set; }

        /// <summary>
        /// What this is when it is no ordinary mail; null for ordinary mail. Bounces, receipts, meeting requests and
        /// posts are found with the mail, and have to be told from it.
        /// <para>
        /// For a hit from Outlook it is the real class, such as <c>REPORT.IPM.Note.NDR</c>. For one from the index it
        /// is <c>kind:</c> and the kind that Windows gave it, such as <c>kind:calendar</c>, because the index does not
        /// open the item. <see cref="OutlookAI.Core.Mapi.MailItemAdmission"/> makes both.
        /// </para>
        /// </summary>
        public string? ItemClass { get; set; }
    }

    /// <summary>
    /// What a search read from Outlook itself: the mail that came in since the index last took something in. It never
    /// says that something is missing, because an answer is complete and anything else is refused
    /// (<see cref="SearchCheck.SearchRefusedException"/>).
    /// </summary>
    public sealed class SweepInfo
    {
        /// <summary>Whether it ran; <see cref="Error"/> says why it did not.</summary>
        public bool Performed { get; set; }

        /// <summary>
        /// From when on it read: the earliest start. Without a mailbox named each has a start of its own, from its own
        /// newest mail in the index.
        /// </summary>
        public DateTime? GapStartUtc { get; set; }

        /// <summary>Which folders it read, as a sentence (<see cref="MailService.DescribeSweepScope"/>).</summary>
        public string? Scope { get; set; }

        /// <summary>
        /// The same as one word: <c>default_folders</c> (Inbox, Sent Items, Deleted Items, Junk Email, Outbox and
        /// Drafts, without what is below them), <c>folder</c> or <c>folder_only</c>
        /// (<see cref="MailService.ClassifySweepScope"/>). Null when it did not run. Recent mail in any other folder
        /// makes the numbers differ, and the search is refused until the index has it.
        /// </summary>
        public string? ScopeShape { get; set; }

        public int FoldersSwept { get; set; }

        /// <summary>The folders it read, as <c>mailbox/path</c>, when they are not too many to list.</summary>
        public IReadOnlyList<string>? Folders { get; set; }

        /// <summary>
        /// True when <see cref="Folders"/> is missing because there were more than
        /// <see cref="MailService.SweptFolderListCap"/>.
        /// </summary>
        public bool? FolderListOmitted { get; set; }

        /// <summary>
        /// Folders it did not read: Outlook did not open them, or the time or the number of folders ran out first.
        /// </summary>
        public int FoldersSkipped { get; set; }

        /// <summary>
        /// Default folders that a mailbox does not have, such as Junk Email in a data file. With those read and those
        /// skipped they add up to the folders of <see cref="Scope"/>. Null when all exist.
        /// </summary>
        public int? FoldersAbsent { get; set; }

        /// <summary>Folders Outlook opened and gave no list of the mail in.</summary>
        public int FoldersFailed { get; set; }

        /// <summary>Mails that Outlook listed and did not open.</summary>
        public int RowsUnreadable { get; set; }

        /// <summary>Mails it read, before the words and filters of the search.</summary>
        public int ItemsSeen { get; set; }

        /// <summary>
        /// The folders with more new mail than one check reads (<see cref="MailService.SweepPerFolderCap"/>), as
        /// <c>mailbox/path</c>; null when none. This and the next two are for measurements
        /// (<c>Docs/measurement-gate.md</c>): whether a mail is missing is told by the numbers of mails, and the search
        /// is refused then.
        /// </summary>
        public IReadOnlyList<string>? ItemCappedFolders { get; set; }

        /// <summary>Folders Outlook would not sort by date; null when it sorted them all.</summary>
        public int? SortRefusedFolders { get; set; }

        /// <summary>
        /// Mails whose text was cut (<see cref="Com.OutlookComSession.SweepBodyCharsCap"/>,
        /// <see cref="Com.OutlookComSession.SweepBodyBytesBudget"/>); null when none was. One in the Outbox does not
        /// count: Outlook gives only its beginning.
        /// </summary>
        public int? ItemsBodyCapped { get; set; }

        /// <summary>Mails it read that the index gave too.</summary>
        public int Duplicates { get; set; }

        public long ElapsedMs { get; set; }

        /// <summary>Why it could not run, without anything of a mail.</summary>
        public string? Error { get; set; }
    }

    /// <summary>Where a search in a folder was done; also for a mailbox that the index has no place for.</summary>
    public sealed class SearchScopeInfo
    {
        public string? Store { get; set; }

        public string? StoreId { get; set; }

        /// <summary>The names of the folder, joined by '/', for reading.</summary>
        public string? Folder { get; set; }

        /// <summary>The ID of the folder, as it was asked.</summary>
        public string? FolderId { get; set; }

        /// <summary>
        /// How the folder was found in the index: <c>index</c>, by its ID alone, as for a data file, or <c>outlook</c>,
        /// by its names as Outlook gave them. Null when no folder was named.
        /// </summary>
        public string? FolderFoundVia { get; set; }

        /// <summary>
        /// True when another folder of the mailbox has the same path, else null. The index files both under one path;
        /// the hits are those of this folder alone, by Outlook's own list of its mail.
        /// </summary>
        public bool? PathShared { get; set; }

        public bool IncludeSubfolders { get; set; }

        /// <summary>
        /// What was asked of the index: <c>folder</c> (the folder and what is below it), <c>folder_only</c>,
        /// <c>delegate_folders</c> (a shared mailbox, by the names of its folders), <c>delegate_store_widened</c> (more
        /// names than one query takes, so the whole shared mailbox was asked, and only what stands in the folder is a
        /// hit), <c>store</c>, or <c>store_not_indexed</c> (the index has no place for this mailbox, and it holds no
        /// mail).
        /// </summary>
        public string Shape { get; set; } = string.Empty;

        /// <summary>How many names of folders were asked for, in a shared mailbox.</summary>
        public int? FolderNamesMatched { get; set; }
    }

    /// <summary>What the index gave this search.</summary>
    public sealed class IndexTierInfo
    {
        /// <summary>
        /// Places in the index, as <c>name($hash)</c>, that carry the name of a mailbox here and were left out of a
        /// search in all mailboxes, because that mailbox is tied to another place. Windows Search keeps such a copy
        /// when a data file is moved or made anew, and a mailbox of another profile with that name looks the same.
        /// outlook_health names the mailbox of each. Null when there are none. At most
        /// <see cref="MailService.SweptFolderListCap"/>.
        /// </summary>
        public IReadOnlyList<string>? StoreCopiesLeftOut { get; set; }

        /// <summary>The rows the index gave, hits or not.</summary>
        public int RowsScanned { get; set; }

        /// <summary>
        /// The rows that are no hits (<see cref="SearchCheck.SearchedPlaces"/>): an attachment when none were asked
        /// for, mail that is gone from Outlook, or a place that is not searched.
        /// </summary>
        public int RowsDropped { get; set; }
    }

    /// <summary>What search answers.</summary>
    public sealed class SearchOutcome
    {
        /// <summary>
        /// Of which mailboxes mail can be on the server alone and so was not searched, as a sentence for the user; null
        /// when there are none. It comes first, so that nobody reads the hits without it.
        /// </summary>
        public string? NotOnThisPc { get; set; }

        /// <summary>The hits, the newest first.</summary>
        public IReadOnlyList<HitSummary> Hits { get; set; } = Array.Empty<HitSummary>();

        /// <summary>
        /// True when there are more matches than <c>top</c>. One row more than asked is read, so this is certain.
        /// </summary>
        public bool Truncated { get; set; }

        /// <summary>
        /// The mailboxes that the user left out of searches and that this one would have covered; null when there are
        /// none. To be told with the result.
        /// </summary>
        public IReadOnlyList<NotSearchedMailbox>? NotSearched { get; set; }

        public long IndexElapsedMs { get; set; }

        /// <summary>What was read from Outlook.</summary>
        public SweepInfo? Sweep { get; set; }

        /// <summary>What the index gave.</summary>
        public IndexTierInfo? Index { get; set; }

        /// <summary>Where a search in a folder was done.</summary>
        public SearchScopeInfo? Scope { get; set; }

        /// <summary>What the caller has to know about this answer, in sentences for the user; null when there is nothing to say.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>One recipient in an answer.</summary>
    public sealed class RecipientView
    {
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

        public string? FromName { get; set; }

        public string? FromAddress { get; set; }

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
        /// Where in the whole text <see cref="Body"/> begins; null for the beginning. To go on, read with body_offset =
        /// bodyOffset + the length of body while bodyTruncated is true.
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

    /// <summary>
    /// One mailbox in outlook_health's report on the index. There is a row for each mailbox that the index knows and
    /// for each that Outlook has, so that one the index lacks is seen.
    /// </summary>
    public sealed class StoreStaleness
    {
        /// <summary>The ID of the mailbox; null when Outlook did not list it.</summary>
        public string? StoreId { get; set; }

        public string Store { get; set; } = string.Empty;

        /// <summary>
        /// The newest mail the index has of it; null when it has none (<see cref="InLocalIndex"/>) or could not be
        /// asked.
        /// </summary>
        public DateTime? NewestIndexedUtc { get; set; }

        /// <summary>
        /// Whether the index holds anything of it. False means that a search over it is refused while it holds mail.
        /// Null when it was not looked up, or when the index may hold its mail without saying so: it is
        /// <c>ambiguous</c>, or its hash could not be read while a place of its name belongs to nobody.
        /// </summary>
        public bool? InLocalIndex { get; set; }

        /// <summary>
        /// How the mailbox was tied to its place in the index. <c>nameAndHash</c>: the place has its name and its hash,
        /// which is certain. <c>none</c>: no place has both; one with the same name alone is never taken.
        /// <c>ambiguous</c>: another mailbox of the profile has the same name and hash, so the index cannot tell their
        /// mail apart (<see cref="MatchNote"/>). <c>delegateFolder</c>: a shared mailbox, which is looked for below the
        /// account that opened it. <c>secondView</c>: another entry of a mailbox that has a row of its own. Null when
        /// the list came from the index alone, because Outlook does not run.
        /// </summary>
        public string? MatchedBy { get; set; }

        /// <summary>
        /// For <c>nameAndHash</c>, what the hash in the index was made of: <c>entryId</c> for every mailbox that is not
        /// on Exchange, and <c>profileMappingSignature</c>, <c>mappingSignature</c> or <c>entryIdAndPath</c> for one
        /// that is.
        /// </summary>
        public string? MatchedInput { get; set; }

        /// <summary>
        /// The place in the index, as <c>name($hash)</c>; for <c>ambiguous</c> the one it shares. For a data file the
        /// name there is that of its own root folder, which can differ from the name in the profile
        /// (<see cref="Store"/>).
        /// </summary>
        public string? IndexStore { get; set; }

        /// <summary>
        /// Why it was not tied, when there is something to say. For <c>ambiguous</c>, the other mailbox. For
        /// <c>none</c>, a place that has its hash under another name, as after renaming, or its name with another hash,
        /// and what of the mailbox could not be read.
        /// </summary>
        public string? MatchNote { get; set; }

        /// <summary>
        /// Other places in the index, as <c>name($hash)</c>, that carry the name of <see cref="IndexStore"/> and belong
        /// to no mailbox of this profile: what Windows Search keeps of a data file that was moved or made anew, or a
        /// mailbox of another profile. Searches leave them out. Null when there are none.
        /// </summary>
        public IReadOnlyList<string>? StoreCopies { get; set; }
    }

    /// <summary>One account of list_accounts.</summary>
    public sealed class AccountView
    {
        public string? SmtpAddress { get; set; }

        public string? DisplayName { get; set; }

        /// <summary>The mailbox its new mail comes in.</summary>
        public string? DeliveryStore { get; set; }

        /// <summary>The ID of that mailbox, for store_id.</summary>
        public string? DeliveryStoreId { get; set; }
    }

    /// <summary>One mailbox of list_accounts.</summary>
    public sealed class StoreView
    {
        /// <summary>
        /// The ID of the mailbox, which every store_id argument takes. Names are for reading: two mailboxes can have
        /// one.
        /// </summary>
        public string? StoreId { get; set; }

        /// <summary>
        /// The ID of the top of its folders. As parent_id of create_folder it makes a folder at the top. Null when
        /// Outlook did not give it.
        /// </summary>
        public string? RootFolderId { get; set; }

        /// <summary>The name of the mailbox, for reading.</summary>
        public string DisplayName { get; set; } = string.Empty;

        /// <summary>
        /// True when <see cref="DisplayName"/> is a label (<c>Com.StoreNaming</c>), because Outlook did not give the
        /// real name. Null otherwise.
        /// </summary>
        public bool? NameUnreadable { get; set; }

        /// <summary>True for the mailbox of somebody else.</summary>
        public bool IsDelegate { get; set; }

        /// <summary>
        /// What Outlook says of Cached Exchange Mode. Of a shared mailbox it says false also when its mail is on this
        /// PC.
        /// </summary>
        public bool? IsCachedExchange { get; set; }

        /// <summary>What kind of store it is, one of <see cref="Com.StoreTypes"/>.</summary>
        public int? ExchangeStoreType { get; set; }

        /// <summary>
        /// True for a mailbox that Outlook reads from the server and does not keep on this PC, such as an online
        /// archive. Local search does not see it. Never true for a data file.
        /// </summary>
        public bool OnlineOnly { get; set; }

        /// <summary>
        /// The name of the mailbox this is a second view of. Exchange adds an entry for a mailbox to an account with
        /// full access to it, and the profile then has that mailbox twice. Both have its one storeId, and list_folders,
        /// find_folder and search cover it once, by its own entry. Null for that entry.
        /// </summary>
        public string? SecondViewOf { get; set; }

        /// <summary>
        /// False when the index holds nothing of it, so that search cannot cover it: it is <see cref="OnlineOnly"/>, it
        /// has no mail, or Windows Search has not taken it in.
        /// </summary>
        public bool LocallySearchable { get; set; }

        /// <summary>Whether the index holds anything of it; null when that is not known.</summary>
        public bool? InLocalIndex { get; set; }

        /// <summary>Set when the user left this mailbox out of searches.</summary>
        public LeftOutOfSearchesView? LeftOutOfSearches { get; set; }

        /// <summary>
        /// Why the mailbox did not open, in words; null when it did. It has a label for a name (nameUnreadable) and no
        /// storeId, nothing in it can be searched or opened, and the other fields say nothing of it.
        /// </summary>
        public string? OpenFailure { get; set; }

        /// <summary>
        /// The account whose own mailbox this is, where that can be told and it did not open; null otherwise.
        /// </summary>
        public string? MailboxOfAccount { get; set; }
    }

    /// <summary>One mailbox that did not open, in outlook_health.</summary>
    public sealed class StoreNotOpenedView
    {
        /// <summary>Its place in Outlook's list, from 1, which is the order of the profile.</summary>
        public int? Position { get; set; }

        /// <summary>Its label; a mailbox that does not open gives no name.</summary>
        public string Store { get; set; } = string.Empty;

        /// <summary>What Outlook said, such as <c>COMException 0x80040111</c>.</summary>
        public string Failure { get; set; } = string.Empty;

        /// <summary>What that means, in words.</summary>
        public string Reason { get; set; } = string.Empty;

        /// <summary>The account whose own mailbox it is, when that can be told.</summary>
        public string? MailboxOfAccount { get; set; }
    }

    /// <summary>What list_accounts answers.</summary>
    public sealed class AccountsOutcome
    {
        public IReadOnlyList<AccountView> Accounts { get; set; } = Array.Empty<AccountView>();

        /// <summary>Every mailbox that is open: those of the accounts, shared ones and data files.</summary>
        public IReadOnlyList<StoreView> Stores { get; set; } = Array.Empty<StoreView>();
    }

    /// <summary>One signature of list_signatures.</summary>
    public sealed class SignatureView
    {
        /// <summary>Its name, for the <c>signature</c> argument of the draft tools.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>Its first lines, which show its language and purpose.</summary>
        public string? Excerpt { get; set; }

        /// <summary>The formats it has: html, rtf, text. A mail in a format it lacks gets no signature.</summary>
        public IReadOnlyList<string> Formats { get; set; } = Array.Empty<string>();

        /// <summary>How many pictures it has; null for none.</summary>
        public int? Pictures { get; set; }

        /// <summary>
        /// For Outlook's copy of a roaming signature, "Name (address)": the account it belongs to, the only one that
        /// can use it while roaming is possible. Null for a signature of this PC.
        /// </summary>
        public string? Account { get; set; }

        /// <summary>
        /// True for a copy of a signature that is kept in a mailbox. Outlook manages it, so OutlookAI does not change
        /// it.
        /// </summary>
        public bool? ManagedInMailbox { get; set; }

        /// <summary>Where it is a default.</summary>
        public IReadOnlyList<SignatureDefaultUseView>? DefaultFor { get; set; }
    }

    /// <summary>One place where a signature is a default.</summary>
    public sealed class SignatureDefaultUseView
    {
        public string Profile { get; set; } = string.Empty;

        public string Account { get; set; } = string.Empty;

        /// <summary>new or reply.</summary>
        public string Scope { get; set; } = string.Empty;
    }

    /// <summary>One account of a profile in list_signatures, with its default signatures.</summary>
    public sealed class SignatureAccountView
    {
        /// <summary>Its address, for default_for.account.</summary>
        public string Account { get; set; } = string.Empty;

        /// <summary>pop3, imap or exchange.</summary>
        public string? Kind { get; set; }

        /// <summary>
        /// Its name in the profile, when that is not the address, as for an Exchange account that was added by an
        /// alias.
        /// </summary>
        public string? AccountName { get; set; }

        /// <summary>Its own default for a new mail in this profile; null for none.</summary>
        public string? NewMessage { get; set; }

        /// <summary>Its own default for a reply or forward in this profile; null for none.</summary>
        public string? ReplyForward { get; set; }

        /// <summary>What a new mail from this account gets when no signature is given; null for none.</summary>
        public string? EffectiveNewMessage { get; set; }

        /// <summary>What a reply or forward from this account gets when no signature is given; null for none.</summary>
        public string? EffectiveReplyForward { get; set; }

        /// <summary>
        /// Where those two come from: account, or the policy that turns signatures off (cloudPolicy or groupPolicy). A
        /// default set by a policy is never used, because Outlook does not use one either.
        /// </summary>
        public string? DefaultsFrom { get; set; }

        /// <summary>False when manage_signature refuses to change this account's defaults; <see cref="DefaultsLocked"/> says why.</summary>
        public bool DefaultsEditable { get; set; }

        /// <summary>Why the defaults cannot be changed here, when they cannot.</summary>
        public string? DefaultsLocked { get; set; }
    }

    /// <summary>One Outlook profile in list_signatures.</summary>
    public sealed class SignatureProfileView
    {
        /// <summary>Its name, for default_for.profile.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>True for the profile Outlook starts with when nothing else is said.</summary>
        public bool? Default { get; set; }

        /// <summary>True for the profile that Outlook has open now, whose defaults the draft tools use.</summary>
        public bool? Running { get; set; }

        public IReadOnlyList<SignatureAccountView> Accounts { get; set; } = Array.Empty<SignatureAccountView>();
    }

    /// <summary>The folder of the signatures, in list_signatures.</summary>
    public sealed class SignatureFolderView
    {
        public string Path { get; set; } = string.Empty;

        /// <summary>registry (Outlook's own value Common\General\Signatures) or default.</summary>
        public string Source { get; set; } = "default";

        /// <summary>False when there is no such folder yet, because no signature was ever made.</summary>
        public bool Exists { get; set; }
    }

    /// <summary>What the administrator set for signatures, in list_signatures.</summary>
    public sealed class SignaturePolicyView
    {
        /// <summary>True when a policy turns signatures off.</summary>
        public bool? SignaturesDisabled { get; set; }

        /// <summary>cloudPolicy or groupPolicy, for <see cref="SignaturesDisabled"/>.</summary>
        public string? DisabledBy { get; set; }

        /// <summary>The signature set for new mail of every account.</summary>
        public string? NewMessage { get; set; }

        /// <summary>cloudPolicy, groupPolicy or preference.</summary>
        public string? NewMessageFrom { get; set; }

        /// <summary>The signature set for replies and forwards of every account.</summary>
        public string? ReplyForward { get; set; }

        /// <summary>cloudPolicy, groupPolicy or preference.</summary>
        public string? ReplyForwardFrom { get; set; }
    }

    /// <summary>Whether signatures roam on this PC, in list_signatures.</summary>
    public sealed class SignatureRoamingView
    {
        /// <summary>off, possible or unknown, which counts as possible.</summary>
        public string State { get; set; } = "unknown";

        public string Reason { get; set; } = string.Empty;
    }

    /// <summary>One picture file of a signature, in list_signatures with a name.</summary>
    public sealed class SignaturePictureView
    {
        /// <summary>Its name in the folder, for the <c>pictures</c> argument.</summary>
        public string File { get; set; } = string.Empty;

        public string Path { get; set; } = string.Empty;

        public long Bytes { get; set; }

        /// <summary>Such as image/png.</summary>
        public string ContentType { get; set; } = string.Empty;

        /// <summary>In pixels, where the file says so.</summary>
        public int? Width { get; set; }

        /// <summary>In pixels, where the file says so.</summary>
        public int? Height { get; set; }

        /// <summary>True when the HTML shows it.</summary>
        public bool ReferencedByHtml { get; set; }
    }

    /// <summary>One picture in the RTF of a signature, in list_signatures with a name.</summary>
    public sealed class SignatureRtfPictureView
    {
        /// <summary>N in <c>[[picture:N]]</c>.</summary>
        public int Number { get; set; }

        /// <summary>png, jpeg, emf, wmf, bitmap or unknown.</summary>
        public string Kind { get; set; } = string.Empty;

        public int Bytes { get; set; }

        /// <summary>As shown, in pixels at 96 dpi, where the RTF says so.</summary>
        public int? Width { get; set; }

        /// <summary>As shown, in pixels at 96 dpi, where the RTF says so.</summary>
        public int? Height { get; set; }

        /// <summary>Of its bytes, which equals that of a picture file when they are the same picture.</summary>
        public string Sha256 { get; set; } = string.Empty;
    }

    /// <summary>One signature in full, in list_signatures with a name.</summary>
    public sealed class SignatureDetailView
    {
        public string Name { get; set; } = string.Empty;

        /// <summary>The formats it has.</summary>
        public IReadOnlyList<string> Formats { get; set; } = Array.Empty<string>();

        /// <summary>
        /// The source of the .htm file as text. Pictures are referenced as <see cref="PictureReference"/>&lt;file&gt;.
        /// </summary>
        public string? Html { get; set; }

        /// <summary>The encoding of the .htm file, which a change keeps.</summary>
        public string? HtmlEncoding { get; set; }

        /// <summary>
        /// The source of the .rtf file, with <c>[[picture:N]]</c> for each picture in it. Sent back as body_rtf, each
        /// of these that is still in it becomes the same picture again.
        /// </summary>
        public string? Rtf { get; set; }

        /// <summary>The text of the .txt file.</summary>
        public string? Text { get; set; }

        /// <summary>The encoding of the .txt file, which a change keeps.</summary>
        public string? TextEncoding { get; set; }

        /// <summary>
        /// How the HTML refers to a picture of this signature: its folder, such as <c>Name_files/</c>, URL-encoded.
        /// </summary>
        public string PictureReference { get; set; } = string.Empty;

        /// <summary>The pictures in its folder.</summary>
        public IReadOnlyList<SignaturePictureView>? Pictures { get; set; }

        /// <summary>The other files in that folder, such as Word's filelist.xml, which are kept as they are.</summary>
        public IReadOnlyList<string>? OtherFiles { get; set; }

        /// <summary>Pictures that the HTML refers to and the folder lacks.</summary>
        public IReadOnlyList<string>? MissingPictures { get; set; }

        /// <summary>The pictures in the RTF.</summary>
        public IReadOnlyList<SignatureRtfPictureView>? RtfPictures { get; set; }

        /// <summary>For a roaming signature, the account it belongs to.</summary>
        public string? Account { get; set; }

        /// <summary>True for Outlook's copy of a signature in a mailbox, which OutlookAI does not change.</summary>
        public bool? ManagedInMailbox { get; set; }

        /// <summary>Where it is a default.</summary>
        public IReadOnlyList<SignatureDefaultUseView>? DefaultFor { get; set; }

        /// <summary>
        /// The formats that were cut because they are too long. Those are changed with <c>replace</c> and not sent back
        /// whole.
        /// </summary>
        public IReadOnlyList<string>? Truncated { get; set; }
    }

    /// <summary>What list_signatures answers.</summary>
    public sealed class SignaturesOutcome
    {
        /// <summary>The signatures by name.</summary>
        public IReadOnlyList<SignatureView> Signatures { get; set; } = Array.Empty<SignatureView>();

        /// <summary>Every Outlook profile with its accounts and their defaults.</summary>
        public IReadOnlyList<SignatureProfileView> Profiles { get; set; } = Array.Empty<SignatureProfileView>();

        /// <summary>The profile Outlook starts with, when one is set.</summary>
        public string? DefaultProfile { get; set; }

        /// <summary>The profile that Outlook has open, when it runs and answered.</summary>
        public string? RunningProfile { get; set; }

        /// <summary>Why <see cref="RunningProfile"/> is missing.</summary>
        public string? RunningProfileNote { get; set; }

        public SignatureFolderView Folder { get; set; } = new SignatureFolderView();

        /// <summary>What the administrator set; null when nothing is.</summary>
        public SignaturePolicyView? Policy { get; set; }

        public SignatureRoamingView Roaming { get; set; } = new SignatureRoamingView();

        /// <summary>The signature that was asked for by name, in full.</summary>
        public SignatureDetailView? Signature { get; set; }

        public string? Note { get; set; }

        /// <summary>Parts of the settings that could not be read.</summary>
        public IReadOnlyList<string>? Problems { get; set; }
    }

    /// <summary>How often one <c>replace</c> of manage_signature was done, in each format.</summary>
    public sealed class SignatureReplacementView
    {
        public string Find { get; set; } = string.Empty;

        /// <summary>In the .htm file; null when there is none.</summary>
        public int? Html { get; set; }

        /// <summary>In the .rtf file; null when there is none.</summary>
        public int? Rtf { get; set; }

        /// <summary>In the .txt file; null when there is none.</summary>
        public int? Text { get; set; }
    }

    /// <summary>What manage_signature answers.</summary>
    public sealed class ManageSignatureOutcome
    {
        /// <summary>What was done: create, update, delete, set_default or clear_default.</summary>
        public string Action { get; set; } = string.Empty;

        public string Name { get; set; } = string.Empty;

        public string? Folder { get; set; }

        /// <summary>The full paths of the files that were written: formats, pictures, Word's filelist.xml.</summary>
        public IReadOnlyList<string>? FilesWritten { get; set; }

        /// <summary>The formats that were written (html, rtf, text); for an update those that changed.</summary>
        public IReadOnlyList<string>? FormatsWritten { get; set; }

        /// <summary>For create, the formats that were made from the others.</summary>
        public IReadOnlyList<string>? FormatsDerived { get; set; }

        public IReadOnlyList<string>? PicturesAdded { get; set; }

        public IReadOnlyList<string>? PicturesReplaced { get; set; }

        public IReadOnlyList<string>? PicturesRemoved { get; set; }

        /// <summary>Each <c>replace</c> and how often it was done.</summary>
        public IReadOnlyList<SignatureReplacementView>? Replacements { get; set; }

        /// <summary>The full paths of what delete removed, files and folders.</summary>
        public IReadOnlyList<string>? FilesDeleted { get; set; }

        /// <summary>
        /// The folder with the files as they were before. Always there for update and delete; for create only when a
        /// folder of pictures was left from before.
        /// </summary>
        public string? BackupPath { get; set; }

        /// <summary>The profile whose default was set or cleared.</summary>
        public string? Profile { get; set; }

        /// <summary>The account whose default was set.</summary>
        public string? DefaultSetForAccount { get; set; }

        /// <summary>For what it was set: new, reply or both.</summary>
        public string? DefaultSetScope { get; set; }

        /// <summary>Every default that was set or cleared, with what it was before.</summary>
        public IReadOnlyList<SignatureDefaultChange>? DefaultsChanged { get; set; }

        /// <summary>The defaults, in any profile, that named a deleted signature and were cleared.</summary>
        public IReadOnlyList<SignatureDefaultChange>? DefaultsCleared { get; set; }

        /// <summary>Such as that Outlook has to start again before it uses a new default.</summary>
        public string? Advice { get; set; }
    }

    /// <summary>One folder of list_folders.</summary>
    public sealed class FolderView
    {
        /// <summary>The ID of the folder, which every folder_id and parent_id argument takes.</summary>
        public string? FolderId { get; set; }

        /// <summary>Its path in the mailbox, with '/' between the names, for reading.</summary>
        public string Path { get; set; } = string.Empty;

        public long? Items { get; set; }

        public long? Unread { get; set; }
    }

    /// <summary>The folders of one mailbox in list_folders.</summary>
    public sealed class StoreFoldersView
    {
        public string? StoreId { get; set; }

        /// <summary>The ID of the top of its folders, as parent_id to make a folder there.</summary>
        public string? RootFolderId { get; set; }

        public string Store { get; set; } = string.Empty;

        /// <summary>
        /// True when <see cref="Store"/> is a label (<c>Com.StoreNaming</c>), because Outlook did not give the name.
        /// Null otherwise.
        /// </summary>
        public bool? NameUnreadable { get; set; }

        /// <summary>Its folders on this page.</summary>
        public IReadOnlyList<FolderView> Folders { get; set; } = Array.Empty<FolderView>();
    }

    /// <summary>What list_folders answers: all folders, page by page, always in the same order.</summary>
    public sealed class FoldersOutcome
    {
        /// <summary>The folders on this page, by mailbox.</summary>
        public IReadOnlyList<StoreFoldersView> Stores { get; set; } = Array.Empty<StoreFoldersView>();

        /// <summary>
        /// How many folders there are on all pages. There are more when <see cref="WalkCapReached"/> or
        /// <see cref="FoldersNotRead"/> is set.
        /// </summary>
        public int FolderTotal { get; set; }

        /// <summary>Where this page begins; null for the first one.</summary>
        public int? Offset { get; set; }

        /// <summary>
        /// True when folders are missing here: more pages come (<see cref="NextOffset"/>), the walk stopped early
        /// (<see cref="WalkCapReached"/>), or a folder did not open (<see cref="FoldersNotRead"/>). Only for the first
        /// does a next page help.
        /// </summary>
        public bool Truncated { get; set; }

        /// <summary>Where the next page begins; null when there is none.</summary>
        public int? NextOffset { get; set; }

        /// <summary>
        /// True when the walk stopped at <see cref="MailService.FolderWalkAbsoluteCap"/> folders, so that folders or
        /// whole mailboxes are missing. Null otherwise. Another page does not help: the next call stops at the same
        /// place. Listing one mailbox does.
        /// </summary>
        public bool? WalkCapReached { get; set; }

        /// <summary>
        /// The folders that Outlook did not open, or did not list the folders of, so that something is missing. Null
        /// when there are none.
        /// </summary>
        public IReadOnlyList<NotReadView>? FoldersNotRead { get; set; }

        /// <summary>
        /// How many mailboxes are listed under a label, because Outlook did not give their name. Null when none is.
        /// </summary>
        public int? StoresUnnamed { get; set; }

        /// <summary>
        /// The mailboxes whose folders are missing because they did not open, each with what Outlook said. Null when
        /// there are none.
        /// </summary>
        public IReadOnlyList<string>? StoresUnopened { get; set; }

        /// <summary>What to know about folders that are missing here. Null when nothing is.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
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

    /// <summary>What goto_folder answers.</summary>
    public sealed class GotoFolderOutcome
    {
        public string Store { get; set; } = string.Empty;

        public string? StoreId { get; set; }

        /// <summary>The folder that is shown now, as its names joined by '/', for reading.</summary>
        public string? Folder { get; set; }

        /// <summary>The ID of that folder.</summary>
        public string? FolderId { get; set; }

        /// <summary>Outlook's own path of the folder it shows (\\Store\Folder\...).</summary>
        public string? ExplorerFolderPath { get; set; }

        /// <summary>The title of Outlook's window.</summary>
        public string? ExplorerCaption { get; set; }

        /// <summary>Always true: a failure is an error.</summary>
        public bool Displayed { get; set; }
    }

    /// <summary>
    /// What every draft tool says of the draft: <see cref="DraftOutcome"/> for the ones that make one,
    /// <see cref="UpdateDraftOutcome"/> for update_draft. The order of the fields in the JSON differs between the two,
    /// because the fields of the signature stand in another place. So no order is set here: <c>DraftResultKeyOrder</c>
    /// gives each its own, and T1 DraftOutcomeOrderTests holds both.
    /// </summary>
    public abstract class DraftOutcomeBase
    {
        /// <summary>
        /// The id of the hit, when one was asked for: of the mail that is answered or forwarded, or of the draft that
        /// is changed.
        /// </summary>
        public string? Id { get; set; }

        /// <summary>The EntryID of the saved draft.</summary>
        public string EntryId { get; set; } = string.Empty;

        public string? Store { get; set; }

        /// <summary>The name of the Drafts folder, in the language of the mailbox.</summary>
        public string? Folder { get; set; }

        /// <summary>The address the draft is sent from.</summary>
        public string? Account { get; set; }

        /// <summary>The subject as it was saved, with RE: or FW: for a reply or forward.</summary>
        public string? Subject { get; set; }

        /// <summary>True when the draft was opened in a window of Outlook.</summary>
        public bool Displayed { get; set; }

        /// <summary>
        /// The conversation. A reply or forward is in that of its mail, and on Exchange it stays there with another
        /// subject. In another kind of mailbox Outlook then gives it an id of its own.
        /// </summary>
        public string? ConversationId { get; set; }

        /// <summary>The recipients of the draft, at most <see cref="MailService.RecipientsCap"/>.</summary>
        public IReadOnlyList<RecipientView>? Recipients { get; set; }

        /// <summary>
        /// True when <see cref="Recipients"/> is not complete: there were more than the cap, or Outlook did not give
        /// all. Null otherwise.
        /// </summary>
        public bool? RecipientsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? RecipientsTotal { get; set; }

        /// <summary>
        /// The addresses that Outlook could not find; null for none. They stay on the draft, where the user can correct
        /// them. At most <see cref="MailService.UnresolvedRecipientsCap"/>.
        /// </summary>
        public IReadOnlyList<string>? UnresolvedRecipients { get; set; }

        /// <summary>True when <see cref="UnresolvedRecipients"/> was cut; null when it is complete.</summary>
        public bool? UnresolvedRecipientsTruncated { get; set; }

        /// <summary>How many there are, when the list was cut; null otherwise.</summary>
        public int? UnresolvedRecipientsTotal { get; set; }

        /// <summary>
        /// What to do when the list was cut (<see cref="MailService.DescribeUnresolvedRecipientCap"/>).
        /// </summary>
        public string? UnresolvedRecipientsAdvice { get; set; }

        /// <summary>
        /// Whether the topic of the conversation stayed, so that the draft is still grouped with it. Null when the
        /// subject was not changed.
        /// </summary>
        public bool? ConversationTopicPreserved { get; set; }

        /// <summary>"low" or "high"; null for normal.</summary>
        public string? Importance { get; set; }

        /// <summary>True when a read receipt is asked for; null otherwise.</summary>
        public bool? ReadReceiptRequested { get; set; }

        /// <summary>
        /// The signature that went in, null for none (<see cref="DraftOutcome.SignatureSource"/> says why). For
        /// update_draft the one that was asked for, "none" when it was taken out.
        /// </summary>
        public string? Signature { get; set; }

        /// <summary>
        /// Whether that signature went in; null when none was asked for. False means that the draft has no signature:
        /// the default does not take its place. update_draft with the same signature tries again.
        /// </summary>
        public bool? SignatureApplied { get; set; }

        /// <summary>
        /// Why this signature, or why none. For update_draft only when a signature was put in or taken out.
        /// </summary>
        public string? SignatureReason { get; set; }

        /// <summary>The default signature of the account, when the draft has another. update_draft takes it.</summary>
        public string? SignatureSuggestion { get; set; }

        /// <summary>"text" (from body) or "html" (from body_html); for an update, null without a body.</summary>
        public string? BodyFormat { get; set; }

        /// <summary>
        /// "wordEditor" when the text went in through Outlook's editor, as in its own window, or "html" when it was set
        /// as a whole. Then it can look less good: read with include_html shows it. For an update, null without a body.
        /// </summary>
        public string? BodyPlacement { get; set; }

        /// <summary>
        /// What was changed in body_html: taken out, unwrapped, escaped or repaired. Null when nothing was.
        /// </summary>
        public IReadOnlyList<string>? HtmlAdjustments { get; set; }

        /// <summary>
        /// The files on the saved draft, as Outlook gives them and not as they were asked for. Null for none.
        /// </summary>
        public IReadOnlyList<AttachmentView>? Attachments { get; set; }

        /// <summary>Total size of the attachment set in bytes; null for none.</summary>
        public long? AttachmentsTotalBytes { get; set; }
    }

    /// <summary>What the tools that make a draft answer. The draft is saved and not sent.</summary>
    public sealed class DraftOutcome : DraftOutcomeBase
    {
        /// <summary>"new", "reply", "replyall" or "forward".</summary>
        public string Kind { get; set; } = "new";

        /// <summary>The EntryID of the mail that is answered or forwarded.</summary>
        public string? SourceEntryId { get; set; }

        /// <summary>True when the account it is sent from was set.</summary>
        public bool AccountResolved { get; set; }

        /// <summary>
        /// True when a default signature went in, by OutlookAI or by Outlook itself. False for one that was asked for
        /// (<see cref="DraftOutcomeBase.Signature"/>).
        /// </summary>
        public bool SignatureInjected { get; set; }

        /// <summary>requested, accountDefault or none.</summary>
        public string? SignatureSource { get; set; }

        /// <summary>The Outlook profile whose defaults were used.</summary>
        public string? SignatureProfile { get; set; }

        /// <summary>Why <see cref="SignatureSuggestion"/>.</summary>
        public string? SignatureSuggestionReason { get; set; }

        /// <summary>
        /// Why the signature did not go in, without anything of a mail. The draft is there, without one.
        /// </summary>
        public string? SignatureError { get; set; }

        /// <summary>
        /// True when Outlook showed no window and gave its editor only after a window was opened for a moment. Null
        /// otherwise. The draft is as good either way.
        /// </summary>
        public bool? ComposeSurfacePromoted { get; set; }

        /// <summary>
        /// Why Outlook's editor was not used; null when it was. It is told whatever was asked, because such a draft has
        /// less than it should.
        /// </summary>
        public string? ComposeSurfaceError { get; set; }

        /// <summary>What to do then.</summary>
        public string? ComposeSurfaceAdvice { get; set; }

        /// <summary>How many files were asked for, to compare with the list of attachments; null for none.</summary>
        public int? AttachmentsRequested { get; set; }
    }

    /// <summary>
    /// What update_draft answers, from the draft as it was saved. <see cref="Changed"/> names the parts that were
    /// changed.
    /// </summary>
    public sealed class UpdateDraftOutcome : DraftOutcomeBase
    {
        /// <summary>Always "updated"; a refusal is an error.</summary>
        public string Status { get; set; } = "updated";

        /// <summary>
        /// True when this call finished an earlier one of which nobody knew how it ended; null otherwise.
        /// </summary>
        public bool? Resumed { get; set; }

        /// <summary>What that means for the other fields.</summary>
        public string? ResumedAdvice { get; set; }

        /// <summary>The parts that were changed (body, subject, to, cc, bcc, ...).</summary>
        public IReadOnlyList<string>? Changed { get; set; }

        /// <summary>For signature="none": true when the signature was taken out, false when there was none.</summary>
        public bool? SignatureRemoved { get; set; }

        /// <summary>
        /// The pictures, tables, charts and Office objects that the draft had before and still has, each by its marker
        /// (<c>[[picture:1]]</c>, a table's with its text), numbered as they are now. What came with the new body is
        /// not among them.
        /// </summary>
        public IReadOnlyList<string>? ObjectsKept { get; set; }

        /// <summary>Those that were taken out, numbered as they were before.</summary>
        public IReadOnlyList<string>? ObjectsRemoved { get; set; }

        /// <summary>What to do about <see cref="ObjectsKept"/>, and what the body's own markers did not do.</summary>
        public string? ObjectsAdvice { get; set; }

        public IReadOnlyList<string>? AttachmentsAdded { get; set; }

        public IReadOnlyList<string>? AttachmentsRemoved { get; set; }

        /// <summary>Files to take out that the draft does not have, such as a name with a typing mistake.</summary>
        public IReadOnlyList<string>? AttachmentsNotFound { get; set; }

        /// <summary>Files that Outlook refused to attach. The rest of the change was done.</summary>
        public IReadOnlyList<string>? AttachmentsFailed { get; set; }

        /// <summary>Files that were not taken out because Outlook refused the new one of that name.</summary>
        public IReadOnlyList<string>? AttachmentsKept { get; set; }

        /// <summary>
        /// How many pictures in the text were lost; null for none. Word cannot keep a picture that is only a link to a
        /// file (<c>file:///</c>). <see cref="InlineImagesAdvice"/> says what helps.
        /// </summary>
        public int? InlineImagesDropped { get; set; }

        public string? InlineImagesAdvice { get; set; }
    }

    /// <summary>
    /// What discard_draft answers. The draft is in Deleted Items, and with <see cref="NewEntryId"/> and
    /// <see cref="FromFolderId"/> it can be moved back.
    /// </summary>
    public sealed class DiscardDraftOutcome
    {
        /// <summary>Always "discarded".</summary>
        public string Status { get; set; } = "discarded";

        /// <summary>Always true.</summary>
        public bool Discarded { get; set; }

        /// <summary>The id of the hit, when one was asked for.</summary>
        public string? Id { get; set; }

        /// <summary>The EntryID it had, which opens nothing now.</summary>
        public string EntryId { get; set; } = string.Empty;

        /// <summary>The EntryID it has in Deleted Items, when it was found there.</summary>
        public string? NewEntryId { get; set; }

        public string? Store { get; set; }

        /// <summary>The folder it was in, for reading.</summary>
        public string? FromFolder { get; set; }

        /// <summary>The ID of the folder it was in. move_mail puts it back with this as folder_id.</summary>
        public string? FromFolderId { get; set; }

        /// <summary>The name of Deleted Items, in the language of the mailbox.</summary>
        public string? ToFolder { get; set; }

        public string? Subject { get; set; }

        /// <summary>How to undo it.</summary>
        public string? Advice { get; set; }
    }

    /// <summary>
    /// What send answers. "confirmation_required": nothing was sent, and this shows what would go out, with the code
    /// that sends it. "sent": the mail went out from the account named here. "already_sent": an earlier call sent it,
    /// and this one sent nothing.
    /// </summary>
    public sealed class SendOutcome
    {
        public string Status { get; set; } = "confirmation_required";

        /// <summary>True when the mail went out, by this call or an earlier one.</summary>
        public bool Sent { get; set; }

        /// <summary>What to do with this answer.</summary>
        public string? Warning { get; set; }

        /// <summary>The code that sends the draft as it is now (preview only).</summary>
        public string? ConfirmToken { get; set; }

        /// <summary>The id of the hit, when one was asked for.</summary>
        public string? Id { get; set; }

        /// <summary>The EntryID of the draft. On Exchange it opens nothing once the mail is sent.</summary>
        public string EntryId { get; set; } = string.Empty;

        public string? Store { get; set; }

        /// <summary>The folder of the draft (preview only).</summary>
        public string? Folder { get; set; }

        /// <summary>The address it is sent from, which is the account of the mailbox that holds the draft.</summary>
        public string? Account { get; set; }

        /// <summary>True when the account read back right before <c>Send()</c> was that one (status "sent").</summary>
        public bool? AccountVerified { get; set; }

        /// <summary>Who the mail was sent on behalf of, when that was asked for.</summary>
        public string? SentOnBehalfOf { get; set; }

        public string? Subject { get; set; }

        /// <summary>The recipients, at most <see cref="MailService.RecipientsCap"/>.</summary>
        public IReadOnlyList<RecipientView>? Recipients { get; set; }

        /// <summary>
        /// True when <see cref="Recipients"/> is not complete; null otherwise. The mail goes to all of them.
        /// </summary>
        public bool? RecipientsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? RecipientsTotal { get; set; }

        /// <summary>
        /// The text as it would go out, with the signature and the quoted mail (preview only), from its beginning.
        /// </summary>
        public string? Body { get; set; }

        /// <summary>The length of the whole text (preview only).</summary>
        public int? BodyTotalChars { get; set; }

        /// <summary>True when <see cref="Body"/> was cut; null otherwise. read gives the rest.</summary>
        public bool? BodyTruncated { get; set; }

        /// <summary>The files that would go with it (preview only); null for none.</summary>
        public IReadOnlyList<AttachmentView>? Attachments { get; set; }

        /// <summary>
        /// True when <see cref="Attachments"/> was cut; null otherwise. Every file goes with the mail.
        /// </summary>
        public bool? AttachmentsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? AttachmentsTotal { get; set; }

        /// <summary>The user's words this mail was sent on, as the audit log has them.</summary>
        public string? UserDirection { get; set; }

        /// <summary>
        /// Why a confirm_token beside the user's words did not count, "draft_changed" or "wrong_confirm_token", when
        /// the words sent the mail.
        /// </summary>
        public string? ConfirmTokenIgnored { get; set; }

        /// <summary>When an earlier call sent it, where the audit log has that (status "already_sent").</summary>
        public DateTime? SentAtUtc { get; set; }
    }

    /// <summary>Outlook in outlook_health.</summary>
    public sealed class OutlookHealthView
    {
        public bool Running { get; set; }

        /// <summary>
        /// True when Outlook runs without a window, as when OutlookAI started it; starting Outlook as usual opens one.
        /// Null when Outlook does not run.
        /// </summary>
        public bool? Headless { get; set; }

        /// <summary>The version of the OUTLOOK.EXE that is installed; null when it was not found.</summary>
        public string? Version { get; set; }

        /// <summary>True while the setup of OutlookAI runs, which keeps Outlook closed.</summary>
        public bool InstallerMutexHeld { get; set; }

        /// <summary>
        /// True when this server is connected and Outlook answered just now. Null when it was not asked, because it
        /// still works on an earlier call (<see cref="Busy"/>).
        /// </summary>
        public bool? ComConnected { get; set; }

        /// <summary>
        /// That Outlook is at work for an earlier call of this server, which one, and that its mailboxes were not read
        /// for that reason; null otherwise. It is no problem, so the status stays "ok".
        /// </summary>
        public string? Busy { get; set; }

        /// <summary>
        /// Whether Outlook handles its messages, as Windows says. False means that a call to it would not come back.
        /// Outlook itself is not asked, so this is right also when it hangs. Null when it does not run.
        /// </summary>
        public bool? Responding { get; set; }

        /// <summary>"not running", "starting", "responsive" or "not responding".</summary>
        public string? State { get; set; }

        /// <summary>How many mailboxes Outlook has open; null when it does not run or did not answer.</summary>
        public int? StoresReachable { get; set; }

        /// <summary>Their names.</summary>
        public IReadOnlyList<string>? Stores { get; set; }

        /// <summary>
        /// The mailboxes that did not open although Outlook answered, with what it said and, where it can be told,
        /// whose each is. They are not in <see cref="StoresReachable"/>. Null when there are none.
        /// </summary>
        public IReadOnlyList<StoreNotOpenedView>? StoresNotOpened { get; set; }

        /// <summary>
        /// The helper process that talks to Outlook: its state, its process and how often it was started again. A
        /// number that grows means that Outlook hangs again and again.
        /// </summary>
        public ComHostDiagnostics? ComHost { get; set; }

        /// <summary>
        /// The start of the Outlook that runs, and what OutlookAI had to do with it. Outlook itself is not asked, so it
        /// is there also when Outlook hangs or is starting.
        /// </summary>
        public OutlookStartHealthView? Start { get; set; }

        /// <summary>
        /// The servers of OutlookAI that use this Outlook, the hidden window that keeps it open, and whether OutlookAI
        /// had Word loaded in it. It comes from the registry. Null when Outlook does not run.
        /// </summary>
        public OutlookSessionsHealthView? Sessions { get; set; }
    }

    /// <summary>
    /// The start of Outlook in outlook_health. All of it comes from Windows, the registry and OutlookAI's own notes,
    /// and nothing from Outlook.
    /// </summary>
    public sealed class OutlookStartHealthView
    {
        /// <summary>
        /// "not-running", "settling" (it just started, and nothing is opened in it yet), "ready", or "not-responding"
        /// (it hangs, or has been starting for too long).
        /// </summary>
        public string State { get; set; } = string.Empty;

        public string? Detail { get; set; }

        /// <summary>The process, to end in Task Manager when it has to be ended.</summary>
        public int? ProcessId { get; set; }

        public DateTime? StartedUtc { get; set; }

        /// <summary>
        /// "outlookai" when OutlookAI started it; "unknown" when OutlookAI's notes do not say so, as when the user or
        /// another program did.
        /// </summary>
        public string? StartedBy { get; set; }

        /// <summary>The server of OutlookAI that started it.</summary>
        public int? StartedByServerProcessId { get; set; }

        /// <summary>Whether a window of it is on the screen now.</summary>
        public bool? HasWindow { get; set; }

        /// <summary>Whether a window of it was ever seen by OutlookAI.</summary>
        public bool? EverShowedWindow { get; set; }

        /// <summary>Since when it does not respond, as OutlookAI first saw it; null while it does.</summary>
        public DateTime? NotRespondingSinceUtc { get; set; }

        /// <summary>
        /// How far the last connection of OutlookAI to this Outlook came: "connected", "failed", or the step it is in
        /// or died in.
        /// </summary>
        public string? StartStep { get; set; }

        /// <summary>Since when it is in that step.</summary>
        public DateTime? StartStepSinceUtc { get; set; }

        /// <summary>The server that this connection is for.</summary>
        public int? StartStepServerProcessId { get; set; }

        /// <summary>Whether the add-in of OutlookAI in it is ready; null when none is set to load.</summary>
        public bool? AddInStarted { get; set; }

        /// <summary>The log of the starts, which holds nothing of any mail.</summary>
        public string LogPath { get; set; } = string.Empty;
    }

    /// <summary>
    /// Who uses this Outlook, what keeps it open and what will end it, in outlook_health. Process ids and times only.
    /// </summary>
    public sealed class OutlookSessionsHealthView
    {
        /// <summary>The servers of OutlookAI that use it, the oldest first.</summary>
        public IReadOnlyList<OutlookSessionHealthRow> Attached { get; set; } = Array.Empty<OutlookSessionHealthRow>();

        /// <summary>
        /// True when OutlookAI's notes say that OutlookAI started this Outlook; null when they do not. It is from the
        /// same note as <c>startedBy</c>.
        /// </summary>
        public bool? StartedByOutlookAI { get; set; }

        /// <summary>The hidden window that keeps Outlook open, as its handle in hex; null when there is none.</summary>
        public string? PinWindow { get; set; }

        /// <summary>The process that made this window.</summary>
        public int? PinMadeByPid { get; set; }

        /// <summary>
        /// Whether that process still uses Outlook. False means that another one took the window over, or none is left.
        /// </summary>
        public bool? PinMakerAttached { get; set; }

        public DateTime? PinSinceUtc { get; set; }

        /// <summary>
        /// When OutlookAI had Word loaded in this Outlook, for drafts that are made while it shows no window; null when
        /// it has not.
        /// </summary>
        public DateTime? PromotedUtc { get; set; }

        /// <summary>
        /// True when Outlook refused its editor for a draft, so that the next one has Word loaded again.
        /// </summary>
        public bool? NextDraftPromotes { get; set; }

        /// <summary>What keeps Outlook open and what will end it, as a sentence.</summary>
        public string WhatEndsOutlook { get; set; } = string.Empty;
    }

    /// <summary>One server of OutlookAI that uses Outlook.</summary>
    public sealed class OutlookSessionHealthRow
    {
        /// <summary>Its helper process.</summary>
        public int Pid { get; set; }

        public DateTime SinceUtc { get; set; }

        /// <summary>True when it started Outlook.</summary>
        public bool StartedOutlook { get; set; }

        /// <summary>True when it is this server.</summary>
        public bool ThisServer { get; set; }
    }

    /// <summary>The index in outlook_health.</summary>
    public sealed class IndexHealthView
    {
        /// <summary>
        /// How the index is asked ("OleDb" or "AdodbCom"), or "unavailable: ..." when it does not answer.
        /// </summary>
        public string Provider { get; set; } = string.Empty;

        public DateTime? NewestIndexedUtc { get; set; }

        /// <summary>How old that is, in minutes.</summary>
        public double? AgeMinutes { get; set; }

        /// <summary>A row for each mailbox; null when the index does not answer.</summary>
        public IReadOnlyList<StoreStaleness>? PerStore { get; set; }

        /// <summary>
        /// Places in the index, as <c>name($hash)</c>, that belong to no mailbox of this profile: those of other
        /// Outlook profiles of the user, because all share one index, and of mailboxes that were moved or removed. No
        /// search gives anything of them. Null when there was no map, as when Outlook does not run.
        /// </summary>
        public IReadOnlyList<string>? StoresNotInProfile { get; set; }

        /// <summary>How the service of Windows Search starts: automatic, manual, disabled or unknown.</summary>
        public string WSearchStartMode { get; set; } = "unknown";

        /// <summary>Whether the indexer of Windows Search runs; null when that is not known.</summary>
        public bool? IndexerProcessRunning { get; set; }
    }

    /// <summary>The audit log in outlook_health.</summary>
    public sealed class AuditHealthView
    {
        public string Path { get; set; } = string.Empty;

        /// <summary>Whether it can be written. Without it the tools that change something refuse.</summary>
        public bool Writable { get; set; }

        public string? Error { get; set; }

        /// <summary>
        /// How often this server waited for the lock of the log until the time was up, and wrote without it. Such a
        /// line is whole and says so itself (lock="timeout"); only its order is not certain. More than 0 means that
        /// another writer held the lock for seconds.
        /// </summary>
        public long LockTimeouts { get; set; }

        /// <summary>How often this server could not open the lock at all; null for never.</summary>
        public long? LockUnavailable { get; set; }

        /// <summary>How often this server got the lock from a writer that died with it; null for never.</summary>
        public long? LockAbandoned { get; set; }
    }

    /// <summary>
    /// The Search tuning and the other tuning groups in outlook_health, from the registry values that the add-in keeps
    /// (HKCU\Software\OutlookAI\Tuning).
    /// </summary>
    public sealed class TuningHealthView
    {
        /// <summary>True when the add-in has kept them, so it is installed and has run.</summary>
        public bool Managed { get; set; }

        /// <summary>Whether tuning is on at all.</summary>
        public bool? Enabled { get; set; }

        /// <summary>Whether the group for searching is on.</summary>
        public bool? SearchEnabled { get; set; }

        /// <summary>Whether the group for keeping all mail on this PC is on.</summary>
        public bool? CachingEnabled { get; set; }

        /// <summary>Whether the group for the size of the data files is on.</summary>
        public bool? OstEnabled { get; set; }

        /// <summary>True when Outlook has to start again before a change counts.</summary>
        public bool? RestartNeeded { get; set; }

        /// <summary>
        /// The values that the add-in left alone because a policy sets them, as ids with ';' between them; null for
        /// none.
        /// </summary>
        public string? PolicyConflicts { get; set; }

        /// <summary>
        /// The values that Windows did not let the add-in write, as ids with ';' between them; null for none. The
        /// add-in writes only settings of the user, so normally there are none.
        /// </summary>
        public string? NeedsAdministrator { get; set; }

        /// <summary>When the add-in last set them.</summary>
        public string? LastReconcileUtc { get; set; }

        /// <summary>
        /// Where Outlook's own search box searches now, from the registry: "local" in the same index as the search tool
        /// (DisableServerAssistedSearch is set), or "server-assisted" on the mail server, which cuts the list short and
        /// orders it in its own way. A value set by policy goes before that of the user.
        /// </summary>
        public string? UiSearchBackend { get; set; }
    }

    /// <summary>How OutlookAI is registered in the AI apps, in outlook_health.</summary>
    public sealed class McpRegistrationHealthView
    {
        /// <summary>The program this server runs from.</summary>
        public string? RunningFrom { get; set; }

        /// <summary>
        /// What RegisterAI says that each app has, the apps that were switched off, and the last check of each. The
        /// reading is at most ten minutes old; outlook_health never runs RegisterAI.
        /// </summary>
        public RegisterAiHealthView? RegisterAi { get; set; }
    }

    /// <summary>What RegisterAI says that each app has, and how the last check in each went.</summary>
    public sealed class RegisterAiHealthView
    {
        /// <summary>
        /// The RegisterAI that is asked, <c>{install folder}\RegisterAI\RegisterAI.exe</c>; null when no install folder
        /// was found.
        /// </summary>
        public string? Path { get; set; }

        /// <summary>The install folder, by which an entry counts as OutlookAI's (<c>--owned-root</c>).</summary>
        public string? InstallDir { get; set; }

        /// <summary>When it was read; null when it never was.</summary>
        public string? ReadUtc { get; set; }

        /// <summary>True while it is read again in the background; the next call shows that.</summary>
        public bool? Refreshing { get; set; }

        /// <summary>
        /// Whether RegisterAI answered. False means that nothing is known of any app, which is not "nothing
        /// registered"; <see cref="Problem"/> says why.
        /// </summary>
        public bool Answered { get; set; }

        /// <summary>Why it was not asked or did not answer.</summary>
        public string? Problem { get; set; }

        /// <summary>A row for each app that RegisterAI knows, in its order; null when it did not answer.</summary>
        public IReadOnlyList<RegisterAiClientHealthView>? Clients { get; set; }

        /// <summary>
        /// The apps that were switched off in OutlookAI Settings, by RegisterAI's ids; null for none. OutlookAI
        /// registers itself in all others.
        /// </summary>
        public IReadOnlyList<string>? SwitchedOff { get; set; }

        /// <summary>
        /// Whether the apps may run OutlookAI's tools without asking, which is one switch for all: <c>approve</c> when
        /// a person turned it on, <c>unset</c> when a person turned it off, and <c>default</c> when nobody touched it.
        /// That is on: RegisterAI then approves where an app says nothing of it, and leaves what somebody wrote there.
        /// </summary>
        public string? ToolApproval { get; set; }

        /// <summary>
        /// The last check in each app, by setup, the add-in or OutlookAI Settings; null when there was none.
        /// </summary>
        public IReadOnlyList<RegisterAiPassHealthView>? LastPasses { get; set; }

        /// <summary>What kept the last check from being done at all; null when nothing did.</summary>
        public RegisterAiPassHealthView? LastProblem { get; set; }
    }

    /// <summary>The entry of OutlookAI in one app, as RegisterAI reads it.</summary>
    public sealed class RegisterAiClientHealthView
    {
        public string Client { get; set; } = "";

        public string Name { get; set; } = "";

        /// <summary>
        /// RegisterAI's word: <c>ours</c> (the entry of this install), <c>ours-stale</c> (an entry of OutlookAI that
        /// names a file that is gone, or another one), <c>foreign</c> (an entry somebody else wrote), <c>absent</c>,
        /// <c>unreadable</c>, <c>unknown</c> (the app was not found), or a word that a later RegisterAI adds.
        /// </summary>
        public string State { get; set; } = "unknown";

        /// <summary>The command in the entry, as it is written.</summary>
        public string? Command { get; set; }

        /// <summary>The file that the app finds by that command.</summary>
        public string? ResolvesTo { get; set; }

        /// <summary>The program of the app; null when it is not on this PC.</summary>
        public string? ClientPath { get; set; }

        /// <summary>
        /// Whether the app runs the tools without asking, in RegisterAI's word: <c>approve</c> when it does,
        /// <c>none</c> where the entry says nothing, or the app's own word; null where RegisterAI does not say.
        /// </summary>
        public string? ToolApproval { get; set; }

        /// <summary>What went wrong, in RegisterAI's words.</summary>
        public string? Error { get; set; }

        /// <summary>What a person has to do or know, in RegisterAI's words.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>
    /// One check of the registration, in one app or as a whole (HKCU\Software\OutlookAI\Mcp\Clients).
    /// </summary>
    public sealed class RegisterAiPassHealthView
    {
        /// <summary>RegisterAI's id of the app; null for the check as a whole.</summary>
        public string? Client { get; set; }

        /// <summary>The name of the app; null for the check as a whole.</summary>
        public string? Name { get; set; }

        /// <summary><c>install</c>, <c>update</c>, <c>launch</c>, <c>settings</c> or <c>uninstall</c>.</summary>
        public string Pass { get; set; } = "";

        /// <summary>A word of McpClientPassReport, listed in McpServer/README.md.</summary>
        public string Outcome { get; set; } = "";

        /// <summary>RegisterAI's word for what it did; null when it did not run or did not answer.</summary>
        public string? Action { get; set; }

        /// <summary>What a person reads of it, with the error and the advice of RegisterAI.</summary>
        public string Detail { get; set; } = "";

        /// <summary>The command in the entry after it; null when there is none.</summary>
        public string? Command { get; set; }

        public string? Utc { get; set; }
    }

    /// <summary>What outlook_health answers: all that this server needs, and how far the index is.</summary>
    public sealed class HealthOutcome
    {
        /// <summary>"ok" when nothing is wrong, else "degraded".</summary>
        public string Status { get; set; } = "ok";

        /// <summary>What is wrong, a line for each; null when nothing is.</summary>
        public IReadOnlyList<string>? Problems { get; set; }

        public OutlookHealthView Outlook { get; set; } = new OutlookHealthView();

        public IndexHealthView Index { get; set; } = new IndexHealthView();

        /// <summary>
        /// Whether a search can find every mail, for each mailbox. <see cref="Status"/> does not follow it, and a
        /// search makes a check of its own. Null when Outlook does not run or does not answer.
        /// </summary>
        public OutlookAI.Core.SearchCheck.SearchCheckView? SearchCheck { get; set; }

        public AuditHealthView Audit { get; set; } = new AuditHealthView();

        public TuningHealthView Tuning { get; set; } = new TuningHealthView();

        public McpRegistrationHealthView Registration { get; set; } = new McpRegistrationHealthView();

        /// <summary>What to know besides, which is no problem.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>One line of the audit log, in audit_log.</summary>
    public sealed class AuditLogEntryView
    {
        /// <summary>When it was written.</summary>
        public DateTime Utc { get; set; }

        /// <summary>What was done, such as new_draft, send_refused or move_mail.</summary>
        public string Operation { get; set; } = string.Empty;

        /// <summary>
        /// The server that wrote it. Each app session has its own, so lines with one pid are of one session. Null for a
        /// line that does not say.
        /// </summary>
        public int? Pid { get; set; }

        /// <summary>
        /// The fields of the line, by the names they are written with. The log never holds a subject or a text.
        /// </summary>
        public IReadOnlyDictionary<string, string> Fields { get; set; } = new Dictionary<string, string>();
    }

    /// <summary>What audit_log answers.</summary>
    public sealed class AuditLogOutcome
    {
        /// <summary>The log that was read, never a copy beside it.</summary>
        public string Path { get; set; } = string.Empty;

        /// <summary>The newest lines that fit the filters, the newest first.</summary>
        public IReadOnlyList<AuditLogEntryView> Entries { get; set; } = Array.Empty<AuditLogEntryView>();

        public int Returned { get; set; }

        /// <summary>How many lines fit in all.</summary>
        public int Matched { get; set; }

        /// <summary>True when older ones are left after this page (<see cref="NextToken"/>).</summary>
        public bool Truncated { get; set; }

        /// <summary>How many older ones are left; null for none.</summary>
        public long? OlderMatches { get; set; }

        /// <summary>
        /// For the next page: the resume_token, with the same filters. Null on the last page. It names a place in the
        /// log, so it is good also after this server has ended.
        /// </summary>
        public string? NextToken { get; set; }

        /// <summary>How many lines were read, also those that could not be used.</summary>
        public long LinesScanned { get; set; }

        /// <summary>Lines that are not written as this server writes them, and were left out; null for none.</summary>
        public long? MalformedLines { get; set; }

        /// <summary>Those of them whose checksum is wrong, so they are damaged; null for none.</summary>
        public long? DamagedLines { get; set; }

        /// <summary>Lines that are missing by the numbers the writers give them; null for none.</summary>
        public long? MissingLines { get; set; }

        /// <summary>Which numbers are missing, and of which writer; null for none.</summary>
        public IReadOnlyList<string>? SequenceGaps { get; set; }

        /// <summary>Lines without a checksum, which are given unchecked; null for none.</summary>
        public long? UnverifiedLines { get; set; }

        /// <summary>
        /// Lines that were written without the lock. They are whole, but their order is not certain; null for none.
        /// </summary>
        public long? LinesWithoutWriterLock { get; set; }

        /// <summary>True when the last line was still being written and was left out; null otherwise.</summary>
        public bool? IncompleteLastLine { get; set; }

        /// <summary>True when there is no log yet; null otherwise.</summary>
        public bool? LogMissing { get; set; }

        /// <summary>What to know besides; null for nothing.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>What show_search_results answers.</summary>
    public sealed class ShowSearchResultsOutcome
    {
        /// <summary>What stands in Outlook's search box now.</summary>
        public string Query { get; set; } = string.Empty;

        /// <summary>Where it searches ("current_folder", "subfolders", "all_folders" or "all_outlook").</summary>
        public string Scope { get; set; } = string.Empty;

        /// <summary>
        /// Outlook's own path of the folder it shows, right after the search began. It can change to a view of results
        /// later.
        /// </summary>
        public string? ExplorerFolderPath { get; set; }

        /// <summary>The title of Outlook's window.</summary>
        public string? ExplorerCaption { get; set; }

        /// <summary>Always true: a failure is an error.</summary>
        public bool Displayed { get; set; }

        /// <summary>
        /// What to know when the list on the screen can differ from what the search tool finds, because the mail server
        /// does the search.
        /// </summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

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
        /// <c>applied</c> (it moved, and something after that failed, so the fields of the move are missing) or
        /// <c>unknown</c> (find the mail before doing anything else). Null when <see cref="Ok"/> is true.
        /// </summary>
        public string? Outcome { get; set; }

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

        /// <summary>How many did not go well; each says why.</summary>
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

        /// <summary>How many did not go well; each says why.</summary>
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
