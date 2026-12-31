// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Everything the service layer needs from a live Outlook session.
    /// <para>
    /// This interface is simultaneously two things, and it is worth knowing both. It is
    /// the TEST SEAM - <see cref="OutlookAI.Core.Services.MailService"/> depends on this
    /// rather than on a sealed COM class, so its logic is exercisable without a real
    /// Outlook. And it is the IPC CONTRACT - each method is one call across the pipe to
    /// the killable COM host (see McpServer/Docs/com-host.md). Those turned out to be the
    /// same artifact, which is why they are one interface rather than two.
    /// </para>
    /// <para>
    /// Deliberately free of any JSON attribute or serializer dependency: Core also
    /// targets net48, where System.Text.Json is not available. The wire encoding lives
    /// entirely in the OutlookAI.ComHost assembly.
    /// </para>
    /// <para>
    /// No member of this contract exposes a live COM object. Every implementation
    /// returns plain data snapshots, which is what makes the process split possible at
    /// all - an RCW cannot cross a process boundary, and cannot even be released from
    /// the wrong side of one.
    /// </para>
    /// </summary>
    public interface IOutlookSession
    {
        /// <summary>Current MAPI profile name. The cheap liveness ping - if this answers, the session is alive.</summary>
        string GetProfileName();

        /// <summary>Accounts configured in the profile.</summary>
        IReadOnlyList<ComAccountInfo> GetAccounts();

        /// <summary>Every store in the profile, with item counts where available.</summary>
        IReadOnlyList<ComStoreDetail> GetStoreDetails();

        /// <summary>
        /// Folder tree for one store - named by its own entry id, <c>Store.StoreID</c> - or all
        /// stores when null, bounded by <paramref name="absoluteWalkCap"/> - which the result REPORTS
        /// rather than merely obeying, because a list alone cannot say whether the tree or the cap
        /// ended it. Every folder carries its entry id, every store its root folder's (Q131, Q133).
        /// </summary>
        ComFolderTree ListFolders(string? storeEntryId, int absoluteWalkCap);

        /// <summary>
        /// Opens one folder by its entry id and describes it: its name, its names up to the store's
        /// root, its store, and whether mail may be moved into it (Q131-Q136). Read-only - it opens
        /// the folder with <c>GetFolderFromID</c>, which creates nothing. Null with
        /// <paramref name="error"/> <c>FolderNotFound</c> when no store of the profile has it.
        /// </summary>
        ComFolderDetail? TryDescribeFolder(string folderEntryId, out string? error);

        /// <summary>
        /// Creates one mail folder named <paramref name="name"/> - verbatim, a <c>/</c> included - directly
        /// under the folder <paramref name="parentFolderEntryId"/> (create_folder, Q134 (i)). Refused,
        /// with nothing created, when the parent cannot be opened, is not a mail folder, is Deleted
        /// Items or under it, or is the Outbox, when the parent already has a folder of that name
        /// (<c>FolderExists</c>, the existing folder's entry id after the colon), and when the parent's
        /// folders could not all be read (<c>SiblingsUnreadable</c>, what would not after the colon).
        /// </summary>
        ComFolderDetail? TryCreateFolder(string parentFolderEntryId, string name, out string? error);

        /// <summary>
        /// Store-relative folder paths for one store, bounded by
        /// <paramref name="absoluteWalkCap"/>, and whether that is all of them.
        /// </summary>
        /// <param name="storeEntryId">The store's own id; null where only its name is known, which finds nothing when two stores have it.</param>
        ComFolderPathList ListFolderPaths(string storeDisplayName, string? storeEntryId, int absoluteWalkCap);

        /// <summary>
        /// The freshness sweep: mail newer than <paramref name="sinceUtc"/> that the index
        /// has not caught up with. <paramref name="perStoreSinceUtc"/> overrides that start
        /// per store, by its entry id (each store's own index frontier); <paramref name="sinceUtc"/>
        /// is what a store not named in it gets.
        /// </summary>
        /// <param name="onlyStore">The one store to sweep, or null for all.</param>
        /// <param name="leaveOut">The stores of a sweep of all that are not to be opened, by entry id; null for none.</param>
        /// <param name="timeBudgetMs">
        /// Wall clock the walk may spend before it stops at the next store or folder
        /// boundary and returns what it covered: a folder it did not reach is in none of its lists.
        /// Zero or less means unbounded, which is what an in-process caller with its own bound asks for.
        /// <para>
        /// This is the SWEEP's own soft budget, not the gateway deadline above it. Without
        /// it, a sweep that ran long produced a timeout, the supervisor concluded the host
        /// was wedged, the child was killed, and every folder already swept was discarded -
        /// so a large mailbox lost its freshness tier entirely instead of getting a partial
        /// one.
        /// </para>
        /// </param>
        ComSweepResult SweepFoldersNewerThan(
            DateTime sinceUtc,
            int perFolderCap,
            bool includeBodies,
            SweptStore? onlyStore,
            bool includeSubfolders = true,
            IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc = null,
            int timeBudgetMs = 0,
            string? folderEntryId = null,
            IReadOnlyCollection<string>? leaveOut = null);

        /// <summary>Opens one item and snapshots it. Null with <paramref name="error"/> set when it cannot be opened.</summary>
        ComItemDetail? TryReadItem(
            string entryIdHex,
            string? storeId,
            bool includeHeaders,
            bool includeBody,
            out string? error,
            bool includeHtml = false);

        /// <summary>
        /// The conversation of one item as Outlook gives it: its newest <paramref name="maxItems"/> members, and what of it
        /// Outlook did not give. Null with <paramref name="error"/> set when it could not be read.
        /// </summary>
        ComConversation? TryGetConversationItems(string entryIdHex, string? storeId, int maxItems, out string? error);

        /// <summary>Attachment metadata for one item.</summary>
        IReadOnlyList<ComAttachmentInfo> SnapshotAttachmentsById(string entryId, string? storeId);

        /// <summary>Saves one attachment to disk; reports the written path and its size.</summary>
        /// <param name="targetDirectory">The folder as the caller asked for it, null for the download folder itself.</param>
        /// <param name="leftPath">
        /// The file that a save that failed left behind, at a name the caller cannot predict; null when it left none.
        /// </param>
        string? TrySaveAttachment(
            string entryIdHex,
            string? storeId,
            int attachmentIndex,
            string? targetDirectory,
            out long sizeBytes,
            out string? leftPath,
            out string? error);

        /// <summary>Opens an item by its entry id and reads what it is, without showing it; null with the reason when it does not open.</summary>
        ComOpenResult? TryOpenItem(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// The mails of one folder that can be the one asked for: those with its subject and its time (<see cref="SameMail.CanBe"/>). None gives the
        /// reason in <paramref name="error"/>. <paramref name="storeEntryId"/> goes before the store's name, which two stores can have.
        /// </summary>
        IReadOnlyList<ComMailCandidate> FindMails(
            string storeDisplayName, string? storeEntryId, IReadOnlyList<string> folderPath, ComMailMarks asked, out string? error);

        /// <summary>Opens an item in Outlook's own UI.</summary>
        ComOpenResult? TryDisplayItem(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// Navigates the active Explorer to the folder <paramref name="folderEntryId"/>, or - when that is
        /// null - to the Inbox of the store <paramref name="storeEntryId"/>.
        /// </summary>
        ComExplorerState? TryGotoFolder(string? folderEntryId, string? storeEntryId, out string? error);

        /// <summary>
        /// Drives Outlook's own search UI, after navigating to the folder <paramref name="folderEntryId"/>
        /// or the Inbox of the store <paramref name="storeEntryId"/> when either is given.
        /// </summary>
        ComExplorerState? TryShowSearchResults(
            string query,
            int olSearchScope,
            string? folderEntryId,
            string? storeEntryId,
            out string? error);

        /// <summary>Basic mail properties, used to resolve a hit before acting on it.</summary>
        ComDraftInfo? TryGetMailInfo(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// Resolves a store's designated Archive folder READ-ONLY: never creates anything. A
        /// store without one answers <c>NoDesignatedArchiveFolder</c>; a non-Exchange store
        /// whose designation could not be read answers <c>ArchiveDesignationUnreadable</c>.
        /// </summary>
        ComArchiveFolderInfo? TryResolveArchiveFolder(string storeDisplayName, out string? error);

        /// <summary>
        /// Resolves a store's designated Archive folder for archive_mail - the ONE lookup that
        /// may CREATE it (on a store that has none, Outlook makes it), because the caller asked
        /// for mail to be moved into it.
        /// </summary>
        /// <param name="storeEntryId">The store's own id; null where only its name is known, which is refused when two stores have it.</param>
        /// <param name="createdFolderPath">
        /// Store-relative path of the Archive folder this call CREATED, reported whether the
        /// resolution then succeeded or was refused by verification; null when it created
        /// nothing. This server cannot delete folders, so the caller has to be told.
        /// </param>
        ComArchiveFolderInfo? TryResolveOrCreateArchiveFolder(
            string storeDisplayName,
            string? storeEntryId,
            out string? createdFolderPath,
            out string? error);

        /// <summary>
        /// move_mail's move: one item into the folder <paramref name="targetFolderEntryId"/>, which must be
        /// in the item's own store (<c>CrossStoreTarget:</c> otherwise) and pass the move guard - a mail
        /// folder, not Deleted Items or anything under it, not the Outbox. Creates nothing: since Q134 (i)
        /// a folder is made only by <see cref="TryCreateFolder"/>.
        /// </summary>
        /// <param name="anyClass">
        /// Whether an item that is no mail is moved too, such as a bounce, a receipt or a meeting request: for the repair that
        /// moves what Windows Search cannot read. move_mail moves mail only.
        /// </param>
        ComMoveItemResult? TryMoveItemToFolder(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            out string? error,
            bool anyClass = false);

        /// <summary>Moves an item to a folder identified by EntryID.</summary>
        ComMoveItemResult? TryMoveItemToFolderId(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            string targetStoreId,
            out string? error);

        /// <summary>Creates a new draft.</summary>
        /// <param name="savedDraftEntryId">
        /// The EntryID of the draft as soon as <c>Save()</c> committed it, reported EVEN WHEN
        /// the call then fails. Four things happen after that save inside the same try - the
        /// hidden inspector close, the relocate to Drafts, the optional Display and the
        /// snapshot reads - and a COM failure in any of them used to lose the id, leaving a
        /// real draft in the mailbox that <c>discard_draft</c> was structurally unable to
        /// reach, because its registry gate only knows ids the caller was told. It is
        /// re-read after the relocate, since a move mints a new one.
        /// </param>
        ComDraftCreateResult? TryCreateNewDraft(
            string accountSmtpAddress,
            IReadOnlyList<string> toRecipients,
            string subject,
            ComDraftBody body,
            bool display,
            ComSignatureOverride? signatureOverride,
            ComDraftOptions? options,
            out string? savedDraftEntryId,
            out string? error);

        /// <summary>Creates a reply, reply-all or forward draft via Outlook's own derivation.</summary>
        /// <param name="savedDraftEntryId">
        /// Same contract as <see cref="TryCreateNewDraft"/>'s: the id of the saved draft,
        /// reported even when a later step fails, so a failed derivation cannot leave an
        /// orphan out of the cleanup tool's reach.
        /// </param>
        ComDraftCreateResult? TryCreateDerivedDraft(
            string sourceEntryIdHex,
            string? sourceStoreId,
            ComDerivedDraftKind kind,
            IReadOnlyList<string> toRecipients,
            ComDraftBody body,
            bool display,
            ComSignatureOverride? signatureOverride,
            ComDraftOptions? options,
            out string? savedDraftEntryId,
            out string? error);

        /// <summary>
        /// Edits an existing draft in place. <paramref name="resume"/> is null for an
        /// ordinary call and carries the pre-image recorded before an earlier attempt when
        /// this call is a REPEAT of one the COM host was killed part-way through.
        /// </summary>
        /// <param name="error">
        /// Null on success. <see cref="ComErrorTokens.RevisionNotSaved"/> when the edit ended before anything was saved -
        /// this call changed nothing - and the bare COM description from the save on, when that is unknown.
        /// </param>
        ComDraftUpdateResult? TryUpdateDraft(
            string entryIdHex,
            string? storeId,
            ComDraftBody? body,
            string? subject,
            IReadOnlyList<string>? toRecipients,
            IReadOnlyList<string>? ccRecipients,
            IReadOnlyList<string>? bccRecipients,
            int? importance,
            bool? requestReadReceipt,
            ComSignatureOverride? signatureOverride,
            IReadOnlyList<string> attachmentsToAdd,
            IReadOnlyList<string> attachmentsToRemove,
            ComDraftUpdateResume? resume,
            bool display,
            out string? error);

        /// <summary>Deletes a draft this server created.</summary>
        /// <param name="error">
        /// Null on success. A failure before the delete was issued is
        /// <see cref="ComErrorTokens.NotStarted"/> - the draft was NOT deleted (Q96 question
        /// 4 (b)); a failure from the delete on is the bare COM description, and then whether the
        /// draft was deleted is unknown.
        /// </param>
        ComDraftDiscardResult? TryDiscardDraft(
            string entryIdHex,
            string? storeId,
            out string? error);

        /// <summary>
        /// Saves the mail in the window the person has a draft open in, when that window holds something that is not saved, so
        /// that what is read of the draft next is what stands there. True when that was needed and done.
        /// </summary>
        /// <param name="error">
        /// Null when nothing is left unsaved, also when no window shows the draft; else why Outlook would not save it.
        /// </param>
        bool TrySaveOpenDraft(string entryIdHex, string? storeId, out string? error);

        /// <summary>Reads the state a draft must be in before it may be sent, including its content hash.</summary>
        ComSendableDraftState? TryGetSendableDraftState(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// Sends a draft, but only when its content still hashes to
        /// <paramref name="expectedContentHash"/>.
        /// </summary>
        ComSendResult? TrySendDraft(
            string entryIdHex,
            string? storeId,
            string expectedContentHash,
            string? sentOnBehalfOfName,
            out string? error);

        /// <summary>
        /// How Outlook is connected to Exchange - the profile's primary account and every account - for the search
        /// check (question 260), and what kind of account each is. Reads four properties per account; opens no store's folders.
        /// </summary>
        ComConnectionModes ReadConnectionModes();

        /// <summary>
        /// How many stores the profile has now, those that do not open included: what tells the search check that its list of
        /// them is no longer the profile's.
        /// </summary>
        int CountStores();

        /// <summary>
        /// Counts the items of the folders a search covers (question 260): one folder, with or without the folders below
        /// it, or a whole store when <paramref name="folderEntryId"/> is null. It opens no item, and it asks for each
        /// folder's name, count and id in one call where the folder list (<see cref="ListFolders"/>) takes ten. With
        /// <paramref name="untilMail"/> it stops at the first mail (<see cref="ComFolderCounts.MailFound"/>): for a mailbox
        /// the index does not hold, of which only that is asked. Of a whole store it says which folders are "Sync Issues" and the
        /// ones below it (<see cref="ComFolderCount.IsSyncIssues"/>), and what stands there is no such first mail. Throws when the
        /// store or the folder does not open.
        /// <para>
        /// <paramref name="storePosition"/> is the store's place in the profile's list (<see cref="ComStoreDetail.ProfilePosition"/>).
        /// It decides between two entries with one ID, a mailbox and its second view (<see cref="StoreTwins"/>), when a whole
        /// store is counted. After <paramref name="timeBudgetMs"/> the count ends between two folders and says so
        /// (<see cref="ComFolderCounts.TimeUsedUp"/>), as the sweep does; 0 is no limit. It has to be below the limit of the
        /// call itself: past that one the Outlook helper is ended.
        /// </para>
        /// </summary>
        ComFolderCounts CountFolders(
            string storeEntryId, int? storePosition, string? folderEntryId, bool includeSubfolders, int maxFolders, bool untilMail, int timeBudgetMs);

        /// <summary>
        /// What <see cref="CountFolders"/> says of a whole mailbox, for these mailboxes together and from one table each: Outlook is not
        /// asked folder by folder, which takes many times as long. It opens a mailbox by its id alone, so of one that the profile lists
        /// twice only the copy on this PC can be asked for (<see cref="ComMailboxToCount.OnlyTheCopyHere"/>). The answers stand in the order of the mailboxes, and one is null where no table came within
        /// <paramref name="timeLimitMs"/>, or one that has more than <paramref name="maxFolders"/> folders: <see cref="CountFolders"/>
        /// says of it what there is to say.
        /// </summary>
        IReadOnlyList<ComFolderCounts?> CountMailboxes(IReadOnlyList<ComMailboxToCount> mailboxes, int maxFolders, int timeLimitMs);

        /// <summary>
        /// How many items the server holds in each folder of these mailboxes, which Outlook keeps a copy of on this PC: what the copy
        /// lacks is on the server alone. Outlook itself has no word for that, so this is a session with the server of its own on the
        /// profile that runs, for which Outlook is not used and no window is shown. The answers stand in the order of the mailboxes, and one that
        /// was not read says why (<see cref="ComServerFolders.NotReadBecause"/>). After <paramref name="timeLimitMs"/> the question is
        /// given up, with the answers there are.
        /// </summary>
        IReadOnlyList<ComServerFolders> CountFoldersOnServer(IReadOnlyList<ComMailboxToCount> mailboxes, int timeLimitMs);

        /// <summary>
        /// One page of a folder's own table, for the lookup that names a folder's missing mails (question 260):
        /// <paramref name="skipRows"/> rows are passed over, and the page ends with the folder, after about a second
        /// (<see cref="FolderReading.StepMilliseconds"/>), or where the answer would come near the largest one the Outlook helper
        /// may send. A page can hold no row and say that there are more: its second went to the rows it passed over. No item is
        /// opened. The next call goes on in the same table when it asks for what comes after, or for the last row once more;
        /// where another folder was read in between, the table is read anew, and a mail that came in or went shifts the rows.
        /// It never starts Outlook (<see cref="ComSessionOperations.NeverStartsOutlook"/>). Throws when no folder has the id.
        /// </summary>
        ComFolderRows ReadFolderRows(string folderEntryId, string? storeEntryId, int skipRows);

        /// <summary>
        /// Opens these drafts and reads each whole, for a search that could not tell from the beginning of a text whether it is
        /// after the draft (question 260). Only those that stand in this Drafts folder at that moment are opened, so that a
        /// draft sent meanwhile is left alone in the Outbox; one that is not there or does not open is not in the answer.
        /// <paramref name="storeName"/> and <paramref name="folderPath"/> are given back with each. Throws when the folder
        /// does not open.
        /// </summary>
        IReadOnlyList<ComMailBrief> ReadDrafts(
            string folderEntryId, string storeEntryId, string storeName, string? folderPath, IReadOnlyList<string> entryIds);

        /// <summary>
        /// The contacts folders of one mailbox - named by <c>Store.StoreID</c> - or of every mailbox when null: the folders whose
        /// container class is <c>IPF.Contact</c>, without those Outlook hides for itself, without search folders and without
        /// what lies under Deleted Items. Public folders are named in <see cref="ComContactFolders.NotRead"/> and not walked.
        /// Read-only.
        /// </summary>
        ComContactFolders ListContactFolders(string? storeEntryId);

        /// <summary>
        /// Opens one contacts folder by its entry id. Read-only. Null with <paramref name="error"/> <c>FolderNotFound</c>, or
        /// <c>NotAContactsFolder</c> for a folder of another kind.
        /// </summary>
        ComContactFolder? TryDescribeContactFolder(string folderEntryId, out string? error);

        /// <summary>
        /// One page of a contacts folder's own table, from row <paramref name="skipRows"/> on: the fields a list shows, and no
        /// contact is opened. The page ends with the folder, or where the answer would come near the largest one the Outlook
        /// helper may send. Throws when no folder has the id.
        /// </summary>
        ComContactRows ReadContactRows(string folderEntryId, string? storeEntryId, int skipRows);

        /// <summary>
        /// Opens one contact or contact group and reads every filled field. Read-only. Null with <paramref name="error"/>
        /// <c>ItemNotFound</c> or <c>NotAContact</c>.
        /// </summary>
        ComContact? TryReadContact(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// Copies one contact whole to files in <paramref name="directory"/>, OutlookAI's own folder of a run of changes, under
        /// <paramref name="name"/>: Outlook's own file of it, its notes with their formatting, and its picture. The contact is
        /// not changed.
        /// </summary>
        ComContactCopy? TryCopyContact(string entryIdHex, string? storeId, string directory, string name, out string? error);

        /// <summary>
        /// Creates one contact - or a contact group, when <paramref name="values"/> has <c>DLName</c> - in the folder
        /// <paramref name="folderEntryId"/>, and reads it back. <paramref name="values"/> are by the names and in the text
        /// form of <c>ContactFields</c>.
        /// </summary>
        /// <param name="savedEntryId">The new contact's entry id as soon as it was saved, reported also when a later step fails.</param>
        ComContact? TryCreateContact(string folderEntryId, IReadOnlyDictionary<string, string> values, out string? savedEntryId, out string? error);

        /// <summary>
        /// Sets these fields of one contact, saves it and reads it back; an empty value empties the field and the others stay as
        /// they are. Refused with nothing written when it changed since <paramref name="expectedModifiedUtc"/>
        /// (<c>ChangedSince</c>), and when a window has it open with edits that are not saved (<c>OpenWithUnsavedEdits</c>).
        /// </summary>
        ComContact? TryChangeContact(
            string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, IReadOnlyDictionary<string, string> values, out string? error);

        /// <summary>
        /// Moves one contact to the contacts folder <paramref name="targetFolderEntryId"/>, in its own mailbox or another, or to
        /// the Deleted Items of its own mailbox when that is null, and reads it back there under its new entry id. Refused as
        /// <see cref="TryChangeContact"/> is. Nothing is ever deleted for good. To another mailbox its birthday and its anniversary
        /// go along, from the one calendar to the other.
        /// </summary>
        /// <param name="savedEntryId">The entry id it has since, as soon as that is known: also when it then does not read back.</param>
        /// <param name="withDays">Whether a delete also deletes its birthday and its anniversary from the calendar, where Outlook leaves them.</param>
        ComContact? TryMoveContact(
            string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, string? targetFolderEntryId, out string? savedEntryId, out string? error,
            bool withDays = false);

        /// <summary>
        /// Makes a contact again in the folder <paramref name="folderEntryId"/> from <see cref="ComContactCopy.MessageFile"/>, for
        /// the undo of a delete whose contact is no longer there.
        /// </summary>
        /// <param name="savedEntryId">The new contact's entry id as soon as it was saved, reported also when a later step fails.</param>
        ComContact? TryRestoreContact(string messageFile, string folderEntryId, out string? savedEntryId, out string? error);
    }
}
