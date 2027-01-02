// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Everything the service layer needs from a live Outlook session. Each method is one call across the pipe to the COM
    /// host (McpServer/Docs/com-host.md), and <see cref="OutlookAI.Core.Services.MailService"/> can be tested without an
    /// Outlook through it.
    /// <para>
    /// No method gives out a COM object, because one cannot cross to another process: every answer is plain data. There is
    /// no JSON attribute here, because Core is also built for net48; the encoding is in OutlookAI.ComHost.
    /// </para>
    /// </summary>
    public interface IOutlookSession
    {
        /// <summary>
        /// The name of the MAPI profile. The cheapest question, so it also tells whether Outlook answers.
        /// </summary>
        string GetProfileName();

        /// <summary>The accounts of the profile.</summary>
        IReadOnlyList<ComAccountInfo> GetAccounts();

        /// <summary>Every store of the profile, with item counts where there are any.</summary>
        IReadOnlyList<ComStoreDetail> GetStoreDetails();

        /// <summary>
        /// The folder tree of one store, named by its <c>Store.StoreID</c>, or of all when null. The walk ends at
        /// <paramref name="absoluteWalkCap"/> folders, and the result says when it did. Every folder carries its entry id,
        /// every store its root folder's.
        /// </summary>
        ComFolderTree ListFolders(string? storeEntryId, int absoluteWalkCap);

        /// <summary>
        /// Opens one folder by its entry id and describes it: its name, its names up to the store's root, its store, and
        /// whether mail may be moved into it. Changes nothing. Null with <paramref name="error"/> <c>FolderNotFound</c>
        /// when no store of the profile has it.
        /// </summary>
        ComFolderDetail? TryDescribeFolder(string folderEntryId, out string? error);

        /// <summary>
        /// Creates one mail folder with exactly this name, a <c>/</c> included, under the folder
        /// <paramref name="parentFolderEntryId"/>. Refused, with nothing created, when the parent cannot be opened, is no
        /// mail folder, is Deleted Items or under it, or is the Outbox; when it already has a folder of that name
        /// (<c>FolderExists</c>, with that folder's entry id after the colon); and when its folders could not all be read
        /// (<c>SiblingsUnreadable</c>, with what would not after the colon).
        /// </summary>
        ComFolderDetail? TryCreateFolder(string parentFolderEntryId, string name, out string? error);

        /// <summary>
        /// The folder paths of one store, at most <paramref name="absoluteWalkCap"/>, and whether that is all of them.
        /// </summary>
        /// <param name="storeEntryId">
        /// The store's own id; null where only its name is known, which finds nothing when two stores have it.
        /// </param>
        ComFolderPathList ListFolderPaths(string storeDisplayName, string? storeEntryId, int absoluteWalkCap);

        /// <summary>
        /// The check of recent mail: mail newer than <paramref name="sinceUtc"/> that the index may not have yet.
        /// <paramref name="perStoreSinceUtc"/> gives a store its own start, by its entry id.
        /// </summary>
        /// <param name="onlyStore">The one store to read, or null for all.</param>
        /// <param name="leaveOut">Of all stores, those not to open, by entry id; null for none.</param>
        /// <param name="timeBudgetMs">
        /// How long the walk may take before it stops at the next store or folder and returns what it covered; a folder it
        /// did not reach is in none of its lists. Zero or less is no limit. It has to be shorter than the deadline of the
        /// call: past that the COM host is ended and everything read is lost.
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

        /// <summary>Opens one item and reads it. Null with <paramref name="error"/> set when it cannot be opened.</summary>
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

        /// <summary>What one item's attachments are.</summary>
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

        /// <summary>
        /// Opens an item by its entry id and reads what it is, without showing it. Null with the reason when it does not
        /// open.
        /// </summary>
        ComOpenResult? TryOpenItem(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// The mails of one folder that can be the one asked for: those with its subject and its time
        /// (<see cref="SameMail.CanBe"/>). None gives the reason in <paramref name="error"/>.
        /// <paramref name="storeEntryId"/> goes before the store's name, which two stores can have.
        /// </summary>
        IReadOnlyList<ComMailCandidate> FindMails(
            string storeDisplayName, string? storeEntryId, IReadOnlyList<string> folderPath, ComMailMarks asked, out string? error);

        /// <summary>Shows an item in Outlook.</summary>
        ComOpenResult? TryDisplayItem(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// Takes Outlook's window to the folder <paramref name="folderEntryId"/>, or, when that is null, to the Inbox of
        /// the store <paramref name="storeEntryId"/>.
        /// </summary>
        ComExplorerState? TryGotoFolder(string? folderEntryId, string? storeEntryId, out string? error);

        /// <summary>
        /// Has Outlook search in its own window, in the folder <paramref name="folderEntryId"/> or the Inbox of the store
        /// <paramref name="storeEntryId"/> when either is given.
        /// </summary>
        ComExplorerState? TryShowSearchResults(
            string query,
            int olSearchScope,
            string? folderEntryId,
            string? storeEntryId,
            out string? error);

        /// <summary>The basic properties of a mail, to check it before something is done with it.</summary>
        ComDraftInfo? TryGetMailInfo(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// The Archive folder of a store. Never creates one. A store without one answers <c>NoDesignatedArchiveFolder</c>;
        /// a store outside Exchange whose setting could not be read answers <c>ArchiveDesignationUnreadable</c>.
        /// </summary>
        ComArchiveFolderInfo? TryResolveArchiveFolder(string storeDisplayName, out string? error);

        /// <summary>
        /// The Archive folder of a store, for archive_mail. Outlook creates it on a store that has none: the only lookup
        /// that may create something, because the caller asked for mail to be moved into it.
        /// </summary>
        /// <param name="storeEntryId">
        /// The store's own id; null where only its name is known, which is refused when two stores have it.
        /// </param>
        /// <param name="createdFolderPath">
        /// The path of the folder that this call created, also when the lookup then fails; null when it created none. The
        /// caller has to be told, because no tool deletes folders.
        /// </param>
        ComArchiveFolderInfo? TryResolveOrCreateArchiveFolder(
            string storeDisplayName,
            string? storeEntryId,
            out string? createdFolderPath,
            out string? error);

        /// <summary>
        /// Moves one item to the folder <paramref name="targetFolderEntryId"/>, which has to be in the item's own store
        /// (<c>CrossStoreTarget:</c> otherwise), a mail folder, and neither the Outbox nor Deleted Items or anything under
        /// it. Creates nothing.
        /// </summary>
        /// <param name="anyClass">
        /// Whether an item that is no mail is moved too, such as a bounce, a receipt or a meeting request: for the repair
        /// that moves what Windows Search cannot read. move_mail moves mail only.
        /// </param>
        ComMoveItemResult? TryMoveItemToFolder(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            out string? error,
            bool anyClass = false);

        /// <summary>Moves an item to the folder with this entry id.</summary>
        ComMoveItemResult? TryMoveItemToFolderId(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            string targetStoreId,
            out string? error);

        /// <summary>Creates a new draft.</summary>
        /// <param name="savedDraftEntryId">
        /// The draft's entry id as soon as it was saved, also when the call then fails: its window still has to be closed,
        /// the draft may have to move to Drafts, and it is read back. Without the id a draft would stay that
        /// <c>discard_draft</c> refuses. It is read again after the move, which gives a new one.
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

        /// <summary>Creates a reply, a reply to all or a forward, made by Outlook itself.</summary>
        /// <param name="savedDraftEntryId">
        /// As <see cref="TryCreateNewDraft"/>'s: the saved draft's id, also when a later step fails.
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
        /// Changes an existing draft. <paramref name="resume"/> is null for an ordinary call. When this call repeats one
        /// during which the COM host was ended, it holds what the draft was before that one.
        /// </summary>
        /// <param name="error">
        /// Null on success. <see cref="ComErrorTokens.RevisionNotSaved"/> when the change ended before anything was saved,
        /// so that nothing was changed; the bare COM description from the save on, when that is unknown.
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

        /// <summary>Deletes a draft that this server created.</summary>
        /// <param name="error">
        /// Null on success. <see cref="ComErrorTokens.NotStarted"/> for a failure before the delete: the draft is still
        /// there. The bare COM description from the delete on, when that is unknown.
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

        /// <summary>What has to be known of a draft before it may be sent, with the hash of its content.</summary>
        ComSendableDraftState? TryGetSendableDraftState(string entryIdHex, string? storeId, out string? error);

        /// <summary>
        /// Sends a draft, but only when the hash of its content is still <paramref name="expectedContentHash"/>.
        /// </summary>
        ComSendResult? TrySendDraft(
            string entryIdHex,
            string? storeId,
            string expectedContentHash,
            string? sentOnBehalfOfName,
            out string? error);

        /// <summary>
        /// How Outlook is connected to Exchange, for the profile's primary account and for every account, and what kind of
        /// account each is. For the search check. Opens no folder.
        /// </summary>
        ComConnectionModes ReadConnectionModes();

        /// <summary>
        /// How many stores the profile has now, those that do not open included. The search check sees by it that its list
        /// of them is old.
        /// </summary>
        int CountStores();

        /// <summary>
        /// Counts the items of the folders a search covers: one folder, with or without the folders below it, or a whole
        /// store when <paramref name="folderEntryId"/> is null. It opens no item, and it is quicker than
        /// <see cref="ListFolders"/> because it asks for each folder's name, count and id in one call. With
        /// <paramref name="untilMail"/> it stops at the first mail (<see cref="ComFolderCounts.MailFound"/>), for a mailbox
        /// the index does not hold. Of a whole store it says which folders are "Sync Issues" and the ones below it
        /// (<see cref="ComFolderCount.IsSyncIssues"/>), and what stands there is no such first mail. Throws when the store
        /// or the folder does not open.
        /// <para>
        /// <paramref name="storePosition"/> is the store's place in the profile's list
        /// (<see cref="ComStoreDetail.ProfilePosition"/>). It decides between two entries with one ID, a mailbox and its
        /// second view (<see cref="StoreTwins"/>), when a whole store is counted. After <paramref name="timeBudgetMs"/> the
        /// count ends between two folders and says so (<see cref="ComFolderCounts.TimeUsedUp"/>); 0 is no limit. It has to
        /// be shorter than the deadline of the call: past that the COM host is ended.
        /// </para>
        /// </summary>
        ComFolderCounts CountFolders(
            string storeEntryId, int? storePosition, string? folderEntryId, bool includeSubfolders, int maxFolders, bool untilMail, int timeBudgetMs);

        /// <summary>
        /// What <see cref="CountFolders"/> says of a whole mailbox, for these mailboxes together and from one table each.
        /// Outlook is not asked folder by folder, which takes many times as long. It opens a mailbox by its id alone, so of
        /// one that the profile lists twice only the copy on this PC can be asked for
        /// (<see cref="ComMailboxToCount.OnlyTheCopyHere"/>). The answers stand in the order of the mailboxes. One is null
        /// where no table came within <paramref name="timeLimitMs"/> or it has more than <paramref name="maxFolders"/>
        /// folders; <see cref="CountFolders"/> says what there is to say of it.
        /// </summary>
        IReadOnlyList<ComFolderCounts?> CountMailboxes(IReadOnlyList<ComMailboxToCount> mailboxes, int maxFolders, int timeLimitMs);

        /// <summary>
        /// How many items the server holds in each folder of these mailboxes, of which Outlook keeps a copy on this PC:
        /// what the copy lacks is on the server alone. Outlook itself cannot say that, so this is a session of its own with
        /// the server, on the profile that runs; it shows no window. The answers stand in the order of the mailboxes, and
        /// one that was not read says why (<see cref="ComServerFolders.NotReadBecause"/>). After
        /// <paramref name="timeLimitMs"/> it is given up, with the answers there are.
        /// </summary>
        IReadOnlyList<ComServerFolders> CountFoldersOnServer(IReadOnlyList<ComMailboxToCount> mailboxes, int timeLimitMs);

        /// <summary>
        /// One page of a folder's own table, for the lookup that names a folder's missing mails.
        /// <paramref name="skipRows"/> rows are passed over. The page ends with the folder, after about a second
        /// (<see cref="FolderReading.StepMilliseconds"/>), or where the answer would come near the largest one the COM host
        /// may send. It can hold no row and say that there are more: its second went to the rows it passed over. No item is
        /// opened. The next call goes on in the same table when it asks for what comes after, or for the last row once
        /// more. When another folder was read in between, the table is read anew, and a mail that came or went shifts the
        /// rows. Never starts Outlook (<see cref="ComSessionOperations.NeverStartsOutlook"/>). Throws when no folder has
        /// the id.
        /// </summary>
        ComFolderRows ReadFolderRows(string folderEntryId, string? storeEntryId, int skipRows);

        /// <summary>
        /// Opens these drafts and reads each whole, for a search that could not tell from the beginning of a text whether
        /// it is after the draft. Only those that stand in this Drafts folder at that moment are opened, so that a draft
        /// sent meanwhile is left alone in the Outbox; one that is not there or does not open is not in the answer.
        /// <paramref name="storeName"/> and <paramref name="folderPath"/> are given back with each. Throws when the folder
        /// does not open.
        /// </summary>
        IReadOnlyList<ComMailBrief> ReadDrafts(
            string folderEntryId, string storeEntryId, string storeName, string? folderPath, IReadOnlyList<string> entryIds);

        /// <summary>
        /// The contacts folders of one mailbox, named by <c>Store.StoreID</c>, or of every mailbox when null: the folders
        /// whose container class is <c>IPF.Contact</c>, without those Outlook hides for itself, without search folders and
        /// without what lies under Deleted Items. Public folders are named in <see cref="ComContactFolders.NotRead"/> and
        /// not walked.
        /// </summary>
        ComContactFolders ListContactFolders(string? storeEntryId);

        /// <summary>
        /// Opens one contacts folder by its entry id. Null with <paramref name="error"/> <c>FolderNotFound</c>, or
        /// <c>NotAContactsFolder</c> for a folder of another kind.
        /// </summary>
        ComContactFolder? TryDescribeContactFolder(string folderEntryId, out string? error);

        /// <summary>
        /// One page of a contacts folder's own table, from row <paramref name="skipRows"/> on, with the fields a list
        /// shows. No contact is opened. The page ends with the folder, or where the answer would come near the largest one
        /// the COM host may send. Throws when no folder has the id.
        /// </summary>
        ComContactRows ReadContactRows(string folderEntryId, string? storeEntryId, int skipRows);

        /// <summary>
        /// Opens one contact or contact group and reads every filled field. Null with <paramref name="error"/>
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
        /// Creates one contact in the folder <paramref name="folderEntryId"/>, or a contact group when
        /// <paramref name="values"/> has <c>DLName</c>, and reads it back. <paramref name="values"/> are by the names and
        /// in the text form of <c>ContactFields</c>.
        /// </summary>
        /// <param name="savedEntryId">
        /// The new contact's entry id as soon as it was saved, also when a later step fails.
        /// </param>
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
        /// Makes a contact again in the folder <paramref name="folderEntryId"/> from
        /// <see cref="ComContactCopy.MessageFile"/>, for the undo of a delete whose contact is gone.
        /// </summary>
        /// <param name="savedEntryId">
        /// The new contact's entry id as soon as it was saved, also when a later step fails.
        /// </param>
        ComContact? TryRestoreContact(string messageFile, string folderEntryId, out string? savedEntryId, out string? error);
    }
}
