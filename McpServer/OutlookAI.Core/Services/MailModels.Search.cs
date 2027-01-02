// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// What search is asked and what it answers, and the answer of show_search_results.

using System;
using System.Collections.Generic;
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

        /// <summary>True when another folder of a mailbox of the user's own has the same path. The search sets it.</summary>
        internal bool ScopeFolderPathShared { get; set; }

        /// <summary>
        /// Whether what is below <see cref="FolderId"/> is searched too, in the index and in Outlook. Without a folder
        /// it says nothing: a mailbox is always searched whole.
        /// <para>
        /// The index files all folders of a delegate mailbox side by side, so there each is asked for by its name. When
        /// they are too many for one query, the whole mailbox is asked, and what stands elsewhere is no hit.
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
        /// Whether an attachment that was found is a hit of its own, of every kind: documents, pictures, mails,
        /// invitations, media. Without it the mail is still found by the text of what is attached to it.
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
        /// The id for read, save_attachment and thread: an h, six digits of this server and a number. It is known as long as
        /// this server runs.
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
        /// True when the index files another folder of the mailbox as one with a folder that is searched, else null: one
        /// of the same path, or in a shared mailbox one of the same name. Of a shared mailbox the hits can then be of
        /// either, which the advice says with its name.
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
}
