// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// What the process that holds Outlook hands to the server and gets from it. It crosses between the two as JSON, so everything
// here is plain data, and no COM object can be in it.

using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>What is known of an opened item. Holds no COM object.</summary>
    public sealed class ComOpenResult
    {
        public ComOpenResult(string entryId, string? subject, DateTime? receivedTime, int? itemClass)
        {
            EntryId = entryId;
            Subject = subject;
            ReceivedTime = receivedTime;
            ItemClass = itemClass;
        }

        /// <summary>The EntryID as Outlook gives it.</summary>
        public string EntryId { get; }

        /// <summary>The subject; null when the item has none.</summary>
        public string? Subject { get; }

        /// <summary>When it came in, in UTC.</summary>
        public DateTime? ReceivedTime { get; }

        /// <summary>The OlObjectClass value (43 = olMail); null when it would not read.</summary>
        public int? ItemClass { get; }
    }

    /// <summary>One attachment of a mail.</summary>
    public sealed class ComAttachmentInfo
    {
        public ComAttachmentInfo(int index, string? fileName, long? sizeBytes, string? displayName = null, string? contentDigest = null)
        {
            ContentDigest = contentDigest;
            DisplayName = displayName;
            Index = index;
            FileName = fileName;
            SizeBytes = sizeBytes;
        }

        /// <summary>Its place in the mail's Attachments, counted from 1: what <c>save_attachment</c> is given.</summary>
        public int Index { get; }

        /// <summary>Null for a kind of attachment that has none, as an attached mail.</summary>
        public string? FileName { get; }

        public long? SizeBytes { get; }

        /// <summary>
        /// The name it is shown by, asked for only where it has no file name, as an attached mail has none: empty when it
        /// has no such name either, null when it was not asked for or did not read.
        /// </summary>
        public string? DisplayName { get; }

        /// <summary>
        /// SHA-256 of the file in it, read only for <c>send</c>. Null too when it has none, as an attached mail, or Outlook did not
        /// give it.
        /// </summary>
        public string? ContentDigest { get; }
    }

    /// <summary>
    /// An opened item, for the <c>read</c> tool, with its whole text.
    /// </summary>
    public sealed class ComItemDetail
    {
        public ComItemDetail(
            string entryId,
            string? storeDisplayName,
            string? folderPath,
            int? itemClass,
            string? subject,
            string? senderName,
            string? senderAddress,
            DateTime? receivedTime,
            DateTime? sentTime,
            IReadOnlyList<ComRecipientInfo> recipients,
            string body,
            string bodyOrigin,
            IReadOnlyList<ComAttachmentInfo> attachments,
            long? sizeBytes,
            bool? isRead,
            string? conversationId,
            string? internetMessageId,
            string? headers,
            string? htmlBody = null,
            string? folderEntryId = null,
            bool recipientsComplete = true,
            bool attachmentsComplete = true,
            int? recipientsTotal = null,
            int? attachmentsTotal = null,
            string? sentBy = null)
        {
            SentBy = sentBy;
            HtmlBody = htmlBody;
            FolderEntryId = folderEntryId;
            RecipientsComplete = recipientsComplete;
            AttachmentsComplete = attachmentsComplete;
            RecipientsTotal = recipientsTotal;
            AttachmentsTotal = attachmentsTotal;
            EntryId = entryId;
            StoreDisplayName = storeDisplayName;
            FolderPath = folderPath;
            ItemClass = itemClass;
            Subject = subject;
            SenderName = senderName;
            SenderAddress = senderAddress;
            ReceivedTime = receivedTime;
            SentTime = sentTime;
            Recipients = recipients;
            Body = body;
            BodyOrigin = bodyOrigin;
            Attachments = attachments;
            SizeBytes = sizeBytes;
            IsRead = isRead;
            ConversationId = conversationId;
            InternetMessageId = internetMessageId;
            Headers = headers;
        }

        /// <summary>
        /// Outlook's stored HTMLBody, only when it was asked for (<c>include_html</c>): it is several times as long as the text.
        /// Null too when Outlook did not give it, or the item is of a kind without HTML.
        /// </summary>
        public string? HtmlBody { get; }

        public string EntryId { get; }

        public string? StoreDisplayName { get; }

        /// <summary>As Outlook writes it: \\Store\Folder\...</summary>
        public string? FolderPath { get; }

        /// <summary>OlObjectClass: 43 is a mail.</summary>
        public int? ItemClass { get; }

        public string? Subject { get; }

        /// <summary>Who it is from: its From, and not its Sender where that is somebody else.</summary>
        public string? SenderName { get; }

        /// <summary>The SMTP address, where Outlook can give it.</summary>
        public string? SenderAddress { get; }

        /// <summary>Its Sender, as a name and an address, when that is somebody else; else null.</summary>
        public string? SentBy { get; }

        /// <summary>When it came in, in UTC.</summary>
        public DateTime? ReceivedTime { get; }

        /// <summary>When it was sent, in UTC.</summary>
        public DateTime? SentTime { get; }

        /// <summary>To/Cc/Bcc recipients, at most <see cref="Services.MailService.RecipientsCap"/>.</summary>
        public IReadOnlyList<ComRecipientInfo> Recipients { get; }

        public string Body { get; }

        /// <summary>"text" (native plain text), "html-converted", "none" for a mail without text, or <see cref="BodyUnreadable"/>.</summary>
        public string BodyOrigin { get; }

        /// <summary>The <see cref="BodyOrigin"/> of an empty body that Outlook did not give, where the mail may well have one.</summary>
        public const string BodyUnreadable = "unreadable";

        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        public long? SizeBytes { get; }

        public bool? IsRead { get; }

        public string? ConversationId { get; }

        /// <summary>The Message-ID header, which stays the same when the mail is moved.</summary>
        public string? InternetMessageId { get; }

        /// <summary>The transport headers, when they were asked for.</summary>
        public string? Headers { get; }

        /// <summary>
        /// <c>Folder.EntryID</c> of the folder the item is in, from which the folder's ID is made
        /// (<see cref="OutlookAI.Core.Mapi.OutlookIds"/>). Null when it did not read.
        /// </summary>
        public string? FolderEntryId { get; }

        /// <summary>Whether <see cref="Recipients"/> is every recipient Outlook counted (<see cref="MailRecipients.Read(object, out bool)"/>).</summary>
        public bool RecipientsComplete { get; }

        /// <summary>The same for <see cref="Attachments"/>.</summary>
        public bool AttachmentsComplete { get; }

        /// <summary>How many recipients Outlook counted, when those are more than were read; else null.</summary>
        public int? RecipientsTotal { get; }

        /// <summary>The same for <see cref="Attachments"/>.</summary>
        public int? AttachmentsTotal { get; }
    }

    /// <summary>One account of the profile.</summary>
    public sealed class ComAccountInfo
    {
        public ComAccountInfo(
            string? smtpAddress,
            string? displayName,
            string? deliveryStoreDisplayName,
            string? deliveryStoreEntryId = null,
            string? deliveryStoreOpenFailure = null)
        {
            DeliveryStoreOpenFailure = deliveryStoreOpenFailure;
            DeliveryStoreEntryId = deliveryStoreEntryId;
            SmtpAddress = smtpAddress;
            DisplayName = displayName;
            DeliveryStoreDisplayName = deliveryStoreDisplayName;
        }

        public string? SmtpAddress { get; }

        public string? DisplayName { get; }

        /// <summary>The name of the store that this account's new mail comes into.</summary>
        public string? DeliveryStoreDisplayName { get; }

        /// <summary><c>Store.StoreID</c> of that store, which ties the account to it; null when it did not read.</summary>
        public string? DeliveryStoreEntryId { get; }

        /// <summary>
        /// Why <c>Account.DeliveryStore</c> did not open, in the words of
        /// <see cref="OutlookAI.Core.AddIn.ComObjects.DescribeFailure"/>; null when it opened or the account has none. It can
        /// tell whose mailbox a store is that does not open (<see cref="StoreOpenFailures"/>). Without an address and a name, it is
        /// why the account itself did not open.
        /// </summary>
        public string? DeliveryStoreOpenFailure { get; }
    }

    /// <summary>One store of the profile, with what tells it from the others and what the index can know it by.</summary>
    public sealed class ComStoreDetail
    {
        public ComStoreDetail(
            string displayName,
            string storeId,
            int? exchangeStoreType,
            bool? isCachedExchange,
            bool nameUnreadable = false,
            string? filePath = null,
            string? mappingSignatureHex = null,
            string? exchangeProfileSectionHex = null,
            string? ownName = null,
            string? rootFolderEntryId = null,
            string? openFailure = null,
            int? profilePosition = null)
        {
            OpenFailure = openFailure;
            ProfilePosition = profilePosition;
            DisplayName = displayName;
            StoreId = storeId;
            RootFolderEntryId = rootFolderEntryId;
            ExchangeStoreType = exchangeStoreType;
            IsCachedExchange = isCachedExchange;
            NameUnreadable = nameUnreadable;
            FilePath = filePath;
            MappingSignatureHex = mappingSignatureHex;
            ExchangeProfileSectionHex = exchangeProfileSectionHex;
            OwnName = ownName;
        }

        /// <summary>
        /// <c>Store.DisplayName</c>, the name the profile gives the store. The index has an Exchange mailbox under it. A data
        /// file it has under <see cref="OwnName"/>, and the two can differ: a store can have its name in the profile alone, and
        /// of an ANSI .pst Outlook gives this name one character short
        /// (<see cref="OutlookAI.Core.IndexSearch.StoreIndexIdentity.NamesInIndex"/>).
        /// </summary>
        public string DisplayName { get; }

        /// <summary><c>Store.StoreID</c>, which GetItemFromID takes; empty for a store that did not open.</summary>
        public string StoreId { get; }

        /// <summary>What kind of store it is, one of <see cref="StoreTypes"/>.</summary>
        public int? ExchangeStoreType { get; }

        /// <summary>
        /// <c>Store.IsCachedExchange</c>. False of an Exchange mailbox says that it stays on the server; of a shared one it can
        /// say so while it is here as well (<see cref="IsOnThisPc"/>).
        /// </summary>
        public bool? IsCachedExchange { get; }

        /// <summary>
        /// True when Outlook did not give the store's name and <see cref="DisplayName"/> is a <see cref="StoreNaming"/> label,
        /// which cannot be passed back to choose the store.
        /// </summary>
        public bool NameUnreadable { get; }

        /// <summary>
        /// <c>Store.FilePath</c>: the .pst, or the .ost of a cached Exchange, IMAP or Outlook.com store; null when the store has
        /// no file or the path did not read. The hash the index has for a cached Exchange store can be made with its .ost path.
        /// </summary>
        public string? FilePath { get; }

        /// <summary>
        /// The Exchange store's own <c>PR_MAPPING_SIGNATURE</c> in hex, from which the hash the index has for a cached Exchange
        /// store can be made. Null for any other store, whose hash is made from <see cref="StoreId"/>, and when it did not read.
        /// </summary>
        public string? MappingSignatureHex { get; }

        /// <summary>
        /// The Exchange store's <c>PR_EMSMDB_SECTION_UID</c> in hex: the profile section with the account's settings, among them
        /// the <c>PR_MAPPING_SIGNATURE</c> that Microsoft's own store-hash code reads. Null for any other store and when it did
        /// not read.
        /// </summary>
        public string? ExchangeProfileSectionHex { get; }

        /// <summary>
        /// The store's own name, which is its root folder's (<c>Store.GetRootFolder().Name</c>). The index has a data file under
        /// it, and it need not be <see cref="DisplayName"/>. Null when it did not read.
        /// </summary>
        public string? OwnName { get; }

        /// <summary>
        /// <c>Store.GetRootFolder().EntryID</c>. Its bytes 4 to 19 are the provider UID that every entry id in the store carries,
        /// and from it the store's ID is made (<see cref="OutlookAI.Core.Mapi.OutlookIds.StoreIdOf"/>). Null when it did not
        /// read; the store then goes by its own entry id.
        /// </summary>
        public string? RootFolderEntryId { get; }

        /// <summary>
        /// Why the store did not open (<c>Stores.Item(i)</c> failed), in the words of
        /// <see cref="OutlookAI.Core.AddIn.ComObjects.DescribeFailure"/>, or null when it did. Such a store is listed so that it
        /// can be told of, and is never used: its <see cref="DisplayName"/> is a label and its <see cref="StoreId"/> is empty.
        /// <see cref="StoreOpenFailures"/> says what the failure means.
        /// </summary>
        public string? OpenFailure { get; }

        /// <summary>
        /// Its place in <c>Namespace.Stores</c>, the profile's order, counted from 1, when it was written down.
        /// </summary>
        public int? ProfilePosition { get; }

        /// <summary>
        /// Whether what Outlook has of it is on this PC, so that no server is asked for it. Outlook can say "not cached" of a
        /// shared mailbox that it keeps here as well, and then what the index holds of it tells.
        /// </summary>
        internal bool IsOnThisPc(bool inTheIndex)
        {
            return ExchangeStoreType == StoreTypes.NotExchange || IsCachedExchange == true || (ExchangeStoreType == StoreTypes.DelegateMailbox && inTheIndex);
        }
    }

    /// <summary>
    /// The folders a walk found, and what it left out: a list that was cut short and did not say so would pass for the whole
    /// tree.
    /// </summary>
    public sealed class ComFolderTree
    {
        public ComFolderTree(
            IReadOnlyList<ComFolderInfo> folders,
            bool walkCapReached = false,
            int storesUnnamed = 0,
            IReadOnlyList<ComStoreRoot>? stores = null,
            IReadOnlyList<ComStoreRoot>? storesUnopened = null,
            IReadOnlyList<ComNotRead>? notRead = null)
        {
            NotRead = notRead ?? Array.Empty<ComNotRead>();
            Stores = stores ?? Array.Empty<ComStoreRoot>();
            StoresUnopened = storesUnopened ?? Array.Empty<ComStoreRoot>();
            Folders = folders;
            WalkCapReached = walkCapReached;
            StoresUnnamed = storesUnnamed;
        }

        /// <summary>In the order of the walk, which is the same each time, because pages are cut from it.</summary>
        public IReadOnlyList<ComFolderInfo> Folders { get; }

        /// <summary>Every store the walk went into, in its order, also one that has no folder to show.</summary>
        public IReadOnlyList<ComStoreRoot> Stores { get; }

        /// <summary>True when the walk stopped at its highest number of folders.</summary>
        public bool WalkCapReached { get; }

        /// <summary>The folders that would not open: they, or what is in them, are not in <see cref="Folders"/>.</summary>
        public IReadOnlyList<ComNotRead> NotRead { get; }

        /// <summary>
        /// How many stores in this walk go by a <see cref="StoreNaming"/> label, because Outlook did not give their name.
        /// </summary>
        public int StoresUnnamed { get; }

        /// <summary>
        /// The stores that did not open, each under its <see cref="StoreNaming"/> label and with
        /// <see cref="ComStoreRoot.OpenFailure"/> set. Their folders are not in <see cref="Folders"/>, and an answer has to say
        /// so.
        /// </summary>
        public IReadOnlyList<ComStoreRoot> StoresUnopened { get; }
    }

    /// <summary>The folders of one store by their names, and whether that is all of them.</summary>
    public sealed class ComFolderPathList
    {
        public ComFolderPathList(IReadOnlyList<IReadOnlyList<string>> segments, bool incomplete = false)
        {
            Segments = segments;
            Incomplete = incomplete;
        }

        /// <summary>
        /// Each folder as its names from the store's top down, and before those in it. They are not joined into a path: a name can
        /// hold <c>/</c> itself, so a path cannot always be split into its folders again.
        /// </summary>
        public IReadOnlyList<IReadOnlyList<string>> Segments { get; }

        /// <summary>
        /// True when the store can have folders that are not here: one did not open, or there are more or deeper ones than are
        /// read. The index has a shared mailbox's folders without those above them, so a mail found there is looked for by the
        /// names in this list, and one that stands in a folder that is missing here is not found.
        /// </summary>
        public bool Incomplete { get; }
    }

    /// <summary>One folder, for a list of folders.</summary>
    public sealed class ComFolderInfo
    {
        public ComFolderInfo(
            string storeDisplayName, string path, string name, long? itemCount, long? unreadCount, string? entryId = null)
        {
            EntryId = entryId;
            StoreDisplayName = storeDisplayName;
            Path = path;
            Name = name;
            ItemCount = itemCount;
            UnreadCount = unreadCount;
        }

        public string StoreDisplayName { get; }

        /// <summary>From the store's top down, joined with '/'.</summary>
        public string Path { get; }

        public string Name { get; }

        /// <summary><c>PR_CONTENT_COUNT</c>; null when it did not read.</summary>
        public long? ItemCount { get; }

        /// <summary><c>PR_CONTENT_UNREAD</c>; null when it did not read.</summary>
        public long? UnreadCount { get; }

        /// <summary><c>Folder.EntryID</c>, from which the folder's ID is made; null when it did not read.</summary>
        public string? EntryId { get; }
    }

    /// <summary>One store of a walk over folders.</summary>
    public sealed class ComStoreRoot
    {
        public ComStoreRoot(
            string displayName, string? storeEntryId, string? rootFolderEntryId, bool nameUnreadable = false, string? openFailure = null)
        {
            OpenFailure = openFailure;
            DisplayName = displayName;
            StoreEntryId = storeEntryId;
            RootFolderEntryId = rootFolderEntryId;
            NameUnreadable = nameUnreadable;
        }

        /// <summary>Its name, or its <see cref="StoreNaming"/> label when <see cref="NameUnreadable"/>.</summary>
        public string DisplayName { get; }

        /// <summary><c>Store.StoreID</c>; null when it did not read.</summary>
        public string? StoreEntryId { get; }

        /// <summary><c>Store.GetRootFolder().EntryID</c>; null when it did not read.</summary>
        public string? RootFolderEntryId { get; }

        /// <summary>True when Outlook did not give the store's name.</summary>
        public bool NameUnreadable { get; }

        /// <summary>
        /// Why the store did not open, as in <see cref="ComStoreDetail.OpenFailure"/>; null for one the walk went into.
        /// </summary>
        public string? OpenFailure { get; }
    }

    /// <summary>
    /// One folder opened by its entry id: what it is, where it is and what it may be used for. What
    /// <see cref="IOutlookSession.TryDescribeFolder"/> and <see cref="IOutlookSession.TryCreateFolder"/> answer.
    /// </summary>
    public sealed class ComFolderDetail
    {
        public ComFolderDetail(
            string entryId,
            string name,
            IReadOnlyList<string> pathSegments,
            string storeDisplayName,
            string? storeEntryId,
            string? rootFolderEntryId,
            int? defaultItemType,
            long? itemCount,
            long? unreadCount,
            bool isStoreRoot,
            string? refusedAsTarget,
            bool pathComplete = true,
            bool pathShared = false,
            bool? holdsMailToSend = false)
        {
            HoldsMailToSend = holdsMailToSend;
            PathShared = pathShared;
            EntryId = entryId;
            Name = name;
            PathSegments = pathSegments;
            StoreDisplayName = storeDisplayName;
            StoreEntryId = storeEntryId;
            RootFolderEntryId = rootFolderEntryId;
            DefaultItemType = defaultItemType;
            ItemCount = itemCount;
            UnreadCount = unreadCount;
            IsStoreRoot = isStoreRoot;
            RefusedAsTarget = refusedAsTarget;
            PathComplete = pathComplete;
        }

        public string EntryId { get; }

        /// <summary>It can hold <c>/</c>: Outlook allows that.</summary>
        public string Name { get; }

        /// <summary>
        /// The folder's names from the top of its store down, its own last; empty for the top itself. Not a joined path, because
        /// a name can hold <c>/</c>.
        /// </summary>
        public IReadOnlyList<string> PathSegments { get; }

        public string StoreDisplayName { get; }

        /// <summary><c>Store.StoreID</c>; null when it did not read.</summary>
        public string? StoreEntryId { get; }

        /// <summary>Entry id of the store's top folder, from which the store's ID is made; null when it did not read.</summary>
        public string? RootFolderEntryId { get; }

        /// <summary><c>Folder.DefaultItemType</c>: 0 for a mail folder; null when it did not read.</summary>
        public int? DefaultItemType { get; }

        /// <summary><c>PR_CONTENT_COUNT</c>; null when it did not read.</summary>
        public long? ItemCount { get; }

        /// <summary><c>PR_CONTENT_UNREAD</c>; null when it did not read.</summary>
        public long? UnreadCount { get; }

        public bool IsStoreRoot { get; }

        /// <summary>
        /// Why no mail may be moved into this folder and no folder made under it: the word of <see cref="SpecialFolderGuards"/>
        /// for Deleted Items, a folder under it or the Outbox, or <c>TargetNotAMailFolder</c>. Null when nothing stands against
        /// it.
        /// </summary>
        public string? RefusedAsTarget { get; }

        /// <summary>
        /// False when the way up to the store's top stopped short, at a folder that did not answer or at the greatest depth:
        /// <see cref="PathSegments"/> then holds only the part below that.
        /// </summary>
        public bool PathComplete { get; }

        /// <summary>
        /// Whether it is known where in its store the folder stands. Where it is not, <see cref="PathSegments"/> can be empty for a
        /// folder that is not the top, or lack the names above it.
        /// </summary>
        public bool PlaceKnown => PathComplete && RootFolderEntryId != null && IsStoreRoot == (PathSegments.Count == 0);

        /// <summary>
        /// True when another folder of the store has the same path: there is one of the same name beside it, or beside a folder
        /// above it. An Exchange mailbox can have two folders "Conversation Action Settings" at its top. The index has both under
        /// one path, so a search in this folder finds the other's mail too.
        /// </summary>
        public bool PathShared { get; }

        /// <summary>
        /// True for the Outbox and for Drafts and what lies under it: a mail that a repair moved out of the Outbox would never
        /// be sent. Null when Outlook would not say which folders those are, or did not give every folder above this one.
        /// </summary>
        public bool? HoldsMailToSend { get; }
    }

    /// <summary>
    /// One mail, as the check of new mail and the reading of a conversation take it from Outlook. Its entry id is Outlook's own,
    /// so to read the mail it does not have to be found first.
    /// </summary>
    public sealed class ComMailBrief
    {
        public ComMailBrief(
            string entryId,
            string storeDisplayName,
            string? storeId,
            string? folderName,
            string? folderKind,
            string? subject,
            string? senderName,
            string? senderAddress,
            DateTime? receivedTime,
            bool? isRead,
            bool? hasAttachments,
            long? sizeBytes,
            string? body,
            string? messageClass = null,
            bool? bodyTruncated = null,
            string? folderEntryId = null,
            string? folderPath = null,
            ComSearchFields? searchFields = null,
            string? conversationId = null,
            DateTime? createdTime = null,
            DateTime? changedTime = null,
            bool? headerOnly = null)
        {
            CreatedTime = createdTime;
            ChangedTime = changedTime;
            HeaderOnly = headerOnly;
            ConversationId = conversationId;
            SearchFields = searchFields;
            BodyTruncated = bodyTruncated;
            FolderEntryId = folderEntryId;
            FolderPath = folderPath;
            EntryId = entryId;
            StoreDisplayName = storeDisplayName;
            StoreId = storeId;
            FolderName = folderName;
            FolderKind = folderKind;
            Subject = subject;
            SenderName = senderName;
            SenderAddress = senderAddress;
            ReceivedTime = receivedTime;
            IsRead = isRead;
            HasAttachments = hasAttachments;
            SizeBytes = sizeBytes;
            Body = body;
            MessageClass = messageClass;
        }

        public string EntryId { get; }

        public string StoreDisplayName { get; }

        /// <summary>What GetItemFromID takes beside the entry id; null when it is not known.</summary>
        public string? StoreId { get; }

        /// <summary>The folder's own name, in the mailbox's language, as it stands in an index address.</summary>
        public string? FolderName { get; }

        /// <summary>
        /// <c>Folder.EntryID</c> of the folder, from which a hit's folderId is made; null when it was not read.
        /// </summary>
        public string? FolderEntryId { get; }

        /// <summary>
        /// The folder as every tool shows one: its names from the store's top down, joined with <c>/</c>. Null when it is not
        /// known and for a mail in the store's top folder; the hit then shows <see cref="FolderName"/>. That one is needed beside
        /// it, because a mail is compared with the index's hits by its folder's own name
        /// (<see cref="OutlookAI.Core.Services.FreshMerge.IsDuplicate"/>).
        /// </summary>
        public string? FolderPath { get; }

        /// <summary>
        /// One of <see cref="OutlookComSession.DefaultSweepFolderKinds"/> when the check of new mail found it there; null
        /// elsewhere.
        /// </summary>
        public string? FolderKind { get; }

        public string? Subject { get; }

        /// <summary>Who it is from: its From, and not its Sender where that is somebody else. <see cref="SearchFields"/> has both.</summary>
        public string? SenderName { get; }

        /// <summary>The SMTP address, where Outlook can give it.</summary>
        public string? SenderAddress { get; }

        /// <summary>
        /// When it came in, in UTC. A draft never did and has the time it was made, as in the index; a mail in the Outbox has that of
        /// its last change.
        /// </summary>
        public DateTime? ReceivedTime { get; }

        public bool? IsRead { get; }

        public bool? HasAttachments { get; }

        public long? SizeBytes { get; }

        /// <summary>The plain text, read only when words have to be looked for in it.</summary>
        public string? Body { get; }

        /// <summary>
        /// <c>ConversationID</c>, which tells whether a new mail belongs to a conversation. Of a mail in the Outbox or in Drafts it
        /// comes from the folder's list. Null where Outlook gives none.
        /// </summary>
        public string? ConversationId { get; }

        /// <summary>When it was made, in UTC, for a mail read from the list of the Outbox or of Drafts; null for any other.</summary>
        public DateTime? CreatedTime { get; }

        /// <summary>When it last changed, in UTC, for the same mail; null for any other.</summary>
        public DateTime? ChangedTime { get; }

        /// <summary>What a search looks in besides the subject, the body and the sender shown; read with the body, null without it.</summary>
        public ComSearchFields? SearchFields { get; }

        /// <summary>
        /// True when <see cref="Body"/> is only the beginning of the mail's text, because a limit cut it
        /// (<see cref="OutlookComSession.SweepBodyCharsCap"/> or <see cref="OutlookComSession.SweepBodyBytesBudget"/>); null when
        /// it is whole or was not asked for.
        /// <para>
        /// It stands with the mail and not once for the whole check, because whether the cut matters shows per mail, when the
        /// words are looked for (<see cref="OutlookAI.Core.Services.FreshMerge.MatchesWords"/>). And it is null and not false,
        /// because a null is left out of what goes between the processes, which can hold hundreds of mails.
        /// </para>
        /// </summary>
        public bool? BodyTruncated { get; }

        /// <summary>
        /// True when only the header of the mail is on this PC and its text on the mail server; <see cref="BodyTruncated"/> is true then too.
        /// Null otherwise, and when the text was not asked for.
        /// </summary>
        public bool? HeaderOnly { get; }

        /// <summary>
        /// <c>PR_MESSAGE_CLASS</c>: <c>IPM.Note</c>, <c>REPORT.IPM.Note.NDR</c>, <c>IPM.Schedule.Meeting.Request</c> and so on;
        /// null when it did not read. Bounces, receipts, meeting requests and posts are found along with mail, and this tells
        /// them apart: a hit that is no ordinary mail shows it as <c>itemClass</c>
        /// (<see cref="OutlookAI.Core.Mapi.MailItemAdmission.DescribeComItemClass"/>).
        /// </summary>
        public string? MessageClass { get; }
    }

    /// <summary>
    /// The texts of a mail that a search looks in besides its subject and body, one string per value, as far as Outlook gives
    /// them: the properties of <see cref="OutlookAI.Core.IndexSearch.WsSqlBuilder.SearchedColumns"/> without the text inside
    /// attachments, which only the index has. What Outlook did not give is said beside them, for a word that may stand there is
    /// not a word that is missing.
    /// </summary>
    public sealed class ComSearchFields
    {
        /// <summary>The five that say whether it is whole have no default, so that every caller says it.</summary>
        public ComSearchFields(
            IReadOnlyList<string>? senderNames,
            IReadOnlyList<string>? senderAddresses,
            IReadOnlyList<string>? recipientNames,
            IReadOnlyList<string>? recipientAddresses,
            IReadOnlyList<string>? others,
            bool senderAddressesKnown,
            bool recipientsComplete,
            bool recipientAddressesKnown,
            bool attachmentsComplete,
            bool othersComplete)
        {
            SenderAddressesKnown = senderAddressesKnown;
            RecipientsComplete = recipientsComplete;
            RecipientAddressesKnown = recipientAddressesKnown;
            AttachmentsComplete = attachmentsComplete;
            OthersComplete = othersComplete;
            SenderNames = senderNames ?? Array.Empty<string>();
            SenderAddresses = senderAddresses ?? Array.Empty<string>();
            RecipientNames = recipientNames ?? Array.Empty<string>();
            RecipientAddresses = recipientAddresses ?? Array.Empty<string>();
            Others = others ?? Array.Empty<string>();
        }

        /// <summary>The name of From and, where somebody sent on another's behalf, of Sender.</summary>
        public IReadOnlyList<string> SenderNames { get; }

        /// <summary>The addresses of the same.</summary>
        public IReadOnlyList<string> SenderAddresses { get; }

        /// <summary>The names in To, Cc and Bcc.</summary>
        public IReadOnlyList<string> RecipientNames { get; }

        /// <summary>The addresses in To, Cc and Bcc.</summary>
        public IReadOnlyList<string> RecipientAddresses { get; }

        /// <summary>Attachment names, categories, a meeting's place and a flagged mail's to-do title.</summary>
        public IReadOnlyList<string> Others { get; }

        /// <summary>
        /// Whether everybody in <see cref="SenderNames"/> has an address in <see cref="SenderAddresses"/>: of somebody in Exchange
        /// Outlook can give the name alone.
        /// </summary>
        public bool SenderAddressesKnown { get; }

        /// <summary>Whether these are all the names in To, Cc and Bcc.</summary>
        public bool RecipientsComplete { get; }

        /// <summary>
        /// Whether everybody among them who has an address is in <see cref="RecipientAddresses"/>. A bounce and the table of the
        /// Outbox and Drafts show names alone, and for an Exchange recipient Outlook can lack the address a person knows. A name
        /// in a draft that was not resolved yet has no address, which is known.
        /// </summary>
        public bool RecipientAddressesKnown { get; }

        /// <summary>Whether <see cref="Others"/> has the name of every attachment.</summary>
        public bool AttachmentsComplete { get; }

        /// <summary>Whether everything else was read: the subject, the text, the sender, the categories, the place and the to-do title.</summary>
        public bool OthersComplete { get; }
    }

    /// <summary>What the main window of Outlook shows.</summary>
    public sealed class ComExplorerState
    {
        public ComExplorerState(
            string? caption, string? currentFolderPath, string? currentFolderName, int? windowState,
            string? currentFolderEntryId = null)
        {
            CurrentFolderEntryId = currentFolderEntryId;
            Caption = caption;
            CurrentFolderPath = currentFolderPath;
            CurrentFolderName = currentFolderName;
            WindowState = windowState;
        }

        /// <summary>Also the title Windows knows the window by.</summary>
        public string? Caption { get; }

        /// <summary>As Outlook writes it: \\Store\Folder\...</summary>
        public string? CurrentFolderPath { get; }

        public string? CurrentFolderName { get; }

        /// <summary>OlWindowState: 0 maximized, 1 minimized, 2 normal; null when it did not read.</summary>
        public int? WindowState { get; }

        /// <summary><c>Folder.EntryID</c> of that folder; null when it did not read.</summary>
        public string? CurrentFolderEntryId { get; }
    }

    /// <summary>One open mail window.</summary>
    public sealed class ComInspectorInfo
    {
        public ComInspectorInfo(string? entryId, string? subject, int? itemClass)
        {
            EntryId = entryId;
            Subject = subject;
            ItemClass = itemClass;
        }

        /// <summary>Null for an item that was never saved.</summary>
        public string? EntryId { get; }

        public string? Subject { get; }

        /// <summary>OlObjectClass: 43 is a mail.</summary>
        public int? ItemClass { get; }
    }

    /// <summary>
    /// Which of Outlook's own methods makes a draft from a mail. Only they keep the draft in the mail's conversation.
    /// </summary>
    public enum ComDerivedDraftKind
    {
        Reply = 0,

        ReplyAll = 1,

        Forward = 2,
    }

    /// <summary>
    /// What a saved draft is: where it lies, the account it would go out from, who it is for and its conversation.
    /// </summary>
    public sealed class ComDraftInfo
    {
        public ComDraftInfo(
            string entryId,
            string? storeDisplayName,
            string? storeId,
            string? parentFolderName,
            string? parentFolderEntryId,
            string? subject,
            string? sendUsingAccountSmtp,
            string? conversationIndex,
            string? conversationId,
            IReadOnlyList<ComRecipientInfo> recipients,
            string? conversationTopic = null,
            int? importance = null,
            bool readReceiptRequested = false,
            bool recipientsComplete = true)
        {
            RecipientsComplete = recipientsComplete;
            EntryId = entryId;
            StoreDisplayName = storeDisplayName;
            StoreId = storeId;
            ParentFolderName = parentFolderName;
            ParentFolderEntryId = parentFolderEntryId;
            Subject = subject;
            SendUsingAccountSmtp = sendUsingAccountSmtp;
            ConversationIndex = conversationIndex;
            ConversationId = conversationId;
            Recipients = recipients;
            ConversationTopic = conversationTopic;
            Importance = importance;
            ReadReceiptRequested = readReceiptRequested;
        }

        /// <summary>It changes when the draft is moved.</summary>
        public string EntryId { get; }

        public string? StoreDisplayName { get; }

        public string? StoreId { get; }

        /// <summary>In the mailbox's language: Drafts, Concepten.</summary>
        public string? ParentFolderName { get; }

        public string? ParentFolderEntryId { get; }

        /// <summary>With the RE: or FW: that Outlook put in front of it.</summary>
        public string? Subject { get; }

        /// <summary>The address of <c>MailItem.SendUsingAccount</c>; null when Outlook names none.</summary>
        public string? SendUsingAccountSmtp { get; }

        /// <summary><c>PR_CONVERSATION_INDEX</c> in hex. A reply's begins with that of the mail it answers.</summary>
        public string? ConversationIndex { get; }

        public string? ConversationId { get; }

        public IReadOnlyList<ComRecipientInfo> Recipients { get; }

        /// <summary>
        /// <c>PR_CONVERSATION_TOPIC</c>, by which Outlook groups a mail whose PR_CONVERSATION_INDEX does not tell its
        /// conversation.
        /// </summary>
        public string? ConversationTopic { get; }

        /// <summary>OlImportance: 0 low, 1 normal, 2 high; null when it did not read.</summary>
        public int? Importance { get; }

        public bool ReadReceiptRequested { get; }

        /// <summary>Whether <see cref="Recipients"/> is every recipient Outlook counted (<see cref="MailRecipients.Read(object, out bool)"/>).</summary>
        public bool RecipientsComplete { get; }
    }

    /// <summary>
    /// The text a draft is to get, in one of the two forms the tools take. The form is said, so that nobody has to guess whether
    /// a text is prose or markup.
    /// </summary>
    public sealed class ComDraftBody
    {
        private ComDraftBody(bool isHtml, string text, string html, bool leavesText, AddIn.DraftWriteOptions options)
        {
            IsHtml = isHtml;
            Text = text;
            Html = html;
            LeavesText = leavesText;
            Options = options;
        }

        /// <summary>What the COM host's pipe builds it with again, from what it wrote of it. No <paramref name="remove"/> means that everything stays.</summary>
        [JsonConstructor]
        private ComDraftBody(bool isHtml, string text, string html, bool leavesText, IReadOnlyList<string>? remove, IReadOnlyList<string>? ownTables)
            : this(isHtml, text, html, leavesText, remove == null ? AddIn.DraftWriteOptions.KeepEverything : new AddIn.DraftWriteOptions(remove, ownTables!))
        {
        }

        /// <summary>Plain text: its line breaks stay, and every character is put in as it stands.</summary>
        public static ComDraftBody FromText(string text)
        {
            return new ComDraftBody(false, text ?? string.Empty, string.Empty, false, AddIn.DraftWriteOptions.KeepEverything);
        }

        /// <summary>HTML, which has to have been through <see cref="OutlookAI.Core.Text.HtmlFragmentNormalizer"/>.</summary>
        public static ComDraftBody FromHtml(string normalizedHtml)
        {
            return new ComDraftBody(true, string.Empty, normalizedHtml ?? string.Empty, false, AddIn.DraftWriteOptions.KeepEverything);
        }

        /// <summary>No new text: a revision that only takes out of the draft what <paramref name="options"/> names.</summary>
        public static ComDraftBody NoText(AddIn.DraftWriteOptions options)
        {
            return new ComDraftBody(false, string.Empty, string.Empty, true, options);
        }

        /// <summary>This body, taking out of the draft what <paramref name="options"/> names.</summary>
        public ComDraftBody With(AddIn.DraftWriteOptions options)
        {
            return new ComDraftBody(IsHtml, Text, Html, LeavesText, options);
        }

        /// <summary>True when the draft's text stays as it is (<see cref="NoText"/>).</summary>
        public bool LeavesText { get; }

        /// <summary>What a revision may take out of the draft beside its text. A new draft holds nothing it could name.</summary>
        [JsonIgnore]
        public AddIn.DraftWriteOptions Options { get; }

        /// <summary>The names in <see cref="Options"/> as they cross the pipe. Null, and so left out, when everything stays.</summary>
        [JsonInclude]
        private IReadOnlyList<string>? Remove => ReferenceEquals(Options, AddIn.DraftWriteOptions.KeepEverything) ? null : Options.Remove;

        /// <summary>As <see cref="Remove"/>, for the tables OutlookAI put in the draft itself.</summary>
        [JsonInclude]
        private IReadOnlyList<string>? OwnTables => ReferenceEquals(Options, AddIn.DraftWriteOptions.KeepEverything) ? null : Options.OwnTables;

        public bool IsHtml { get; }

        /// <summary>Empty for an HTML body.</summary>
        public string Text { get; }

        /// <summary>Empty for a plain-text body.</summary>
        public string Html { get; }

        /// <summary>"text" or "html", for the answer and the audit log.</summary>
        [JsonIgnore]
        public string FormatName => IsHtml ? "html" : "text";
    }

    /// <summary>
    /// What the tools that make a draft can set beside its text. Cc and Bcc are added to those Outlook put on the draft itself,
    /// which all stay. Another subject takes the place of Outlook's RE: or FW: one, and the draft stays in its conversation.
    /// </summary>
    public sealed class ComDraftOptions
    {
        public ComDraftOptions(
            IReadOnlyList<string>? ccRecipients = null,
            IReadOnlyList<string>? bccRecipients = null,
            string? subjectOverride = null,
            int? importance = null,
            bool? requestReadReceipt = null,
            IReadOnlyList<string>? attachmentPaths = null)
        {
            CcRecipients = ccRecipients ?? Array.Empty<string>();
            BccRecipients = bccRecipients ?? Array.Empty<string>();
            SubjectOverride = subjectOverride;
            Importance = importance;
            RequestReadReceipt = requestReadReceipt;
            AttachmentPaths = attachmentPaths ?? Array.Empty<string>();
        }

        /// <summary>
        /// Whole paths, which <see cref="OutlookAI.Core.Services.DraftAttachments.Validate"/> checked before Outlook is asked
        /// anything.
        /// </summary>
        public IReadOnlyList<string> AttachmentPaths { get; }

        public IReadOnlyList<string> CcRecipients { get; }

        public IReadOnlyList<string> BccRecipients { get; }

        /// <summary>Null keeps Outlook's own.</summary>
        public string? SubjectOverride { get; }

        /// <summary>OlImportance: 0 low, 1 normal, 2 high; null leaves Outlook's default.</summary>
        public int? Importance { get; }

        /// <summary>Null leaves the account's default.</summary>
        public bool? RequestReadReceipt { get; }
    }

    /// <summary>
    /// The signature a draft tool was asked for: one by its name, or with <see cref="None"/> no signature, and then
    /// <c>update_draft</c> takes out the one there is. No object at all means the account's default, which is chosen where the
    /// account and the running profile are known.
    /// </summary>
    public sealed class ComSignatureOverride
    {
        public ComSignatureOverride(string name, string filePath, bool none = false)
        {
            Name = name;
            FilePath = filePath;
            None = none;
        }

        public static ComSignatureOverride NoSignature()
        {
            return new ComSignatureOverride(AddIn.SignatureRequest.NoSignatureKeyword, string.Empty, none: true);
        }

        /// <summary>For the answer and the audit log; "none" for <see cref="None"/>.</summary>
        public string Name { get; }

        /// <summary>
        /// The file to put in, the .htm by preference, because Word then takes its pictures into the draft; empty for
        /// <see cref="None"/>.
        /// </summary>
        public string FilePath { get; }

        public bool None { get; }
    }

    /// <summary>Which signature a draft got, and why. Chosen where Outlook is held, and given back for the answer.</summary>
    public sealed class ComSignatureOutcome
    {
        public ComSignatureOutcome(
            string? name,
            string source,
            string reason,
            string? profile,
            string? suggestion = null,
            string? suggestionReason = null,
            bool? removed = null)
        {
            Name = name;
            Source = source;
            Reason = reason;
            Profile = profile;
            Suggestion = suggestion;
            SuggestionReason = suggestionReason;
            Removed = removed;
        }

        /// <summary>Null when none went in.</summary>
        public string? Name { get; }

        /// <summary>requested, accountDefault or none.</summary>
        public string Source { get; }

        /// <summary>In one sentence.</summary>
        public string Reason { get; }

        /// <summary>The profile whose defaults decided it.</summary>
        public string? Profile { get; }

        /// <summary>The sending account's own default, when the draft got something else.</summary>
        public string? Suggestion { get; }

        /// <summary>Why that one is suggested.</summary>
        public string? SuggestionReason { get; }

        /// <summary>
        /// Whether there was a signature to take out, when <c>update_draft</c> was asked for "none"; null otherwise.
        /// </summary>
        public bool? Removed { get; }

        public static ComSignatureOutcome From(AddIn.SignatureDecision decision, string? insertedName, bool? removed = null)
        {
            if (decision == null)
            {
                throw new ArgumentNullException(nameof(decision));
            }

            return new ComSignatureOutcome(
                insertedName, decision.Source, decision.Reason, decision.Profile, decision.Suggestion, decision.SuggestionReason, removed);
        }
    }

    /// <summary>
    /// What a repeat of an interrupted <c>update_draft</c> needs to finish what the first attempt began.
    /// <para>
    /// One such call is some twenty calls to Outlook, and the Outlook helper can be ended between two of them. It reports nothing
    /// then, so a repeat has only the draft as it is now and what the server wrote down before the first attempt.
    /// </para>
    /// <para>
    /// So this is how the draft was before, and not how far the attempt came. It also keeps what an interrupted attempt destroys:
    /// Outlook makes a new PR_CONVERSATION_INDEX when <c>Subject</c> is set, and a repeat that read it from the draft would put
    /// back the new one.
    /// </para>
    /// <para>Null (no object) is a first attempt.</para>
    /// </summary>
    public sealed class ComDraftUpdateResume
    {
        public ComDraftUpdateResume(
            IReadOnlyList<string>? attachmentNamesBefore = null,
            string? conversationIndex = null,
            string? conversationTopic = null)
        {
            AttachmentNamesBefore = attachmentNamesBefore ?? Array.Empty<string>();
            ConversationIndex = conversationIndex;
            ConversationTopic = conversationTopic;
        }

        /// <summary>
        /// The attachments' file names, in index order. They tell a file that the first attempt attached from one of the same
        /// name that was there before.
        /// </summary>
        public IReadOnlyList<string> AttachmentNamesBefore { get; }

        public string? ConversationIndex { get; }

        public string? ConversationTopic { get; }

        /// <summary>
        /// The conversation index to put back after a change of the subject: the one written down when this is a repeat, else the
        /// draft's own. The other way round a repeat would put back the new index, report that the conversation was kept, and
        /// leave the draft outside it.
        /// </summary>
        public static string? ThreadIndexFor(ComDraftUpdateResume? resume, string? live)
        {
            return resume?.ConversationIndex ?? live;
        }

        /// <summary>The conversation topic to put back, chosen in the same way.</summary>
        public static string? ThreadTopicFor(ComDraftUpdateResume? resume, string? live)
        {
            return resume?.ConversationTopic ?? live;
        }
    }

    /// <summary>A draft that was made, and how that went.</summary>
    public sealed class ComDraftCreateResult
    {
        public ComDraftCreateResult(
            ComDraftInfo draft,
            bool accountResolved,
            bool signatureInjected,
            bool movedToDrafts,
            string? initialSaveFolderName,
            bool displayed,
            string? signatureOverrideName = null,
            bool signatureOverrideApplied = false,
            string? signatureOverrideError = null,
            bool bodyPlacedViaWordEditor = false,
            IReadOnlyList<string>? unresolvedRecipients = null,
            bool? conversationTopicPreserved = null,
            IReadOnlyList<ComAttachmentInfo>? attachments = null,
            bool composeSurfacePromoted = false,
            string? composeSurfaceError = null,
            ComSignatureOutcome? signatureOutcome = null,
            int linkedPictures = 0,
            bool attachmentsComplete = true)
        {
            AttachmentsComplete = attachmentsComplete;
            LinkedPictures = linkedPictures;
            SignatureOutcome = signatureOutcome;
            ComposeSurfacePromoted = composeSurfacePromoted;
            ComposeSurfaceError = composeSurfaceError;
            Attachments = attachments ?? Array.Empty<ComAttachmentInfo>();
            Draft = draft;
            AccountResolved = accountResolved;
            SignatureInjected = signatureInjected;
            MovedToDrafts = movedToDrafts;
            InitialSaveFolderName = initialSaveFolderName;
            Displayed = displayed;
            SignatureOverrideName = signatureOverrideName;
            SignatureOverrideApplied = signatureOverrideApplied;
            SignatureOverrideError = signatureOverrideError;
            BodyPlacedViaWordEditor = bodyPlacedViaWordEditor;
            UnresolvedRecipients = unresolvedRecipients ?? Array.Empty<string>();
            ConversationTopicPreserved = conversationTopicPreserved;
        }

        /// <summary>Read back from the saved draft, so they are what Outlook holds and not what was asked for.</summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>Whether <see cref="Attachments"/> is every attachment of the draft, each with a name or a size.</summary>
        public bool AttachmentsComplete { get; }

        /// <summary>How many pictures above the quoted mail Outlook did not store: they are links to a file.</summary>
        public int LinkedPictures { get; }

        /// <summary>Its entry id is the last one, from after the move when there was one.</summary>
        public ComDraftInfo Draft { get; }

        /// <summary>Whether the account of the mailbox was found, and set as the draft's <c>SendUsingAccount</c>.</summary>
        public bool AccountResolved { get; }

        /// <summary>
        /// True when a default signature went in: OutlookAI put it in, or Outlook did, which shows when opening the draft's
        /// editor made its text longer. Text is counted and not markup, because Outlook's template adds markup without a
        /// signature too.
        /// </summary>
        public bool SignatureInjected { get; }

        /// <summary>Which signature went in, and why.</summary>
        public ComSignatureOutcome? SignatureOutcome { get; }

        /// <summary>True when <c>Save()</c> put the draft in another folder and it was moved to the mailbox's Drafts.</summary>
        public bool MovedToDrafts { get; }

        /// <summary>The folder <c>Save()</c> put the draft in.</summary>
        public string? InitialSaveFolderName { get; }

        /// <summary>True when the draft was opened in a window for the person.</summary>
        public bool Displayed { get; }

        /// <summary>The signature chosen, asked for or the account's default; null for none.</summary>
        public string? SignatureOverrideName { get; }

        /// <summary>Whether that signature went in. When it did not, the draft has none: nothing else puts one in.</summary>
        public bool SignatureOverrideApplied { get; }

        /// <summary>Why it did not, without anything of the mail's text.</summary>
        public string? SignatureOverrideError { get; }

        /// <summary>
        /// True when the text went in through Word's editor, false when it was written into HTMLBody because the editor was not
        /// to be had.
        /// </summary>
        public bool BodyPlacedViaWordEditor { get; }

        /// <summary>
        /// True when Outlook had no window on screen, and Word's editor came only after one was activated unseen.
        /// </summary>
        public bool ComposeSurfacePromoted { get; }

        /// <summary>
        /// Why Word's editor was not to be had, without anything of the mail's text. Set whenever the text went into HTMLBody,
        /// also when no signature was asked for: such a draft has no signature, and the answer has to say so.
        /// </summary>
        public string? ComposeSurfaceError { get; }

        /// <summary>Addresses Outlook did not find in the address book.</summary>
        public IReadOnlyList<string> UnresolvedRecipients { get; }

        /// <summary>What to say of a reply that does not go to the sender of its mail (<see cref="AnswersElsewhere"/>); null otherwise.</summary>
        public string? ReplyToAdvice { get; set; }

        /// <summary>
        /// Whether the draft stayed in its conversation although it got another subject; null when it got none.
        /// </summary>
        public bool? ConversationTopicPreserved { get; }
    }

    /// <summary>
    /// What the <c>send</c> tool has to know of a draft: whether it can go out, what is shown of it and goes into its
    /// confirmation code, and the account that delivers into its store, which it would go out from. That account is null when no
    /// account of the profile does, as for a shared mailbox.
    /// </summary>
    public sealed class ComSendableDraftState
    {
        public ComSendableDraftState(
            string entryId,
            string? storeId,
            string? storeDisplayName,
            string? parentFolderName,
            string? subject,
            bool isSent,
            string? bodyText,
            string? resolvedAccountSmtp,
            IReadOnlyList<ComRecipientInfo> recipients,
            IReadOnlyList<ComAttachmentInfo>? attachments = null,
            string? bodyHtmlDigest = null,
            bool recipientsComplete = true,
            bool attachmentsComplete = true,
            bool subjectRead = true,
            bool textRead = true,
            bool inDeletedItems = false,
            ComDraftDelivery? delivery = null,
            IReadOnlyList<string>? otherAccounts = null,
            string? accountInFrom = null,
            int linkedPictures = 0,
            string? accountNotOpened = null,
            bool sentRead = true)
        {
            SentRead = sentRead;
            LinkedPictures = linkedPictures;
            AccountNotOpened = accountNotOpened;
            InDeletedItems = inDeletedItems;
            Delivery = delivery ?? ComDraftDelivery.Plain;
            OtherAccounts = otherAccounts ?? Array.Empty<string>();
            AccountInFrom = accountInFrom;
            RecipientsComplete = recipientsComplete;
            AttachmentsComplete = attachmentsComplete;
            SubjectRead = subjectRead;
            TextRead = textRead;
            EntryId = entryId;
            StoreId = storeId;
            StoreDisplayName = storeDisplayName;
            ParentFolderName = parentFolderName;
            Subject = subject;
            IsSent = isSent;
            BodyText = bodyText;
            ResolvedAccountSmtp = resolvedAccountSmtp;
            Recipients = recipients;
            Attachments = attachments ?? Array.Empty<ComAttachmentInfo>();
            BodyHtmlDigest = bodyHtmlDigest;
        }

        /// <summary>
        /// They go into the confirmation code, so one that is added or taken away after the code was given makes it invalid.
        /// </summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>
        /// SHA-256 of the stored HTML, which goes into the confirmation code too: a change of the markup alone leaves the plain
        /// text the same. Null when the draft has no HTML that reads.
        /// </summary>
        public string? BodyHtmlDigest { get; }

        /// <summary>How many pictures above the quoted mail are only a link to a file, so that nobody else sees them.</summary>
        public int LinkedPictures { get; }

        public string EntryId { get; }

        public string? StoreId { get; }

        public string? StoreDisplayName { get; }

        public string? ParentFolderName { get; }

        public string? Subject { get; }

        /// <summary>
        /// Whether it was sent, or waits in the Outbox to be sent. Of one that waits nothing else is here, because nothing else of
        /// it was read.
        /// </summary>
        public bool IsSent { get; }

        /// <summary>Whether Outlook said that it was sent or that it was not. When it said neither, nothing else was read.</summary>
        public bool SentRead { get; }

        /// <summary>What <see cref="UnreadPart"/> calls that.</summary>
        internal const string WhetherItWasSent = "the state, sent or unsent,";

        /// <summary>The plain text. It goes into the confirmation code and is shown for the yes; no log gets it.</summary>
        public string? BodyText { get; }

        public string? ResolvedAccountSmtp { get; }

        /// <summary>
        /// What Outlook answered for an account it did not open, when there is no <see cref="ResolvedAccountSmtp"/>: that
        /// account can be the one. Null otherwise.
        /// </summary>
        public string? AccountNotOpened { get; }

        /// <summary>
        /// The other accounts that deliver into the same mailbox, when the draft does not say from which of them it goes: then
        /// <see cref="ResolvedAccountSmtp"/> is only Outlook's first. Empty when it is certain.
        /// </summary>
        public IReadOnlyList<string> OtherAccounts { get; }

        /// <summary>
        /// The account the draft's own From names, when that is another one than <see cref="ResolvedAccountSmtp"/>, which it is
        /// sent from all the same; null otherwise.
        /// </summary>
        public string? AccountInFrom { get; }

        /// <summary>In whose name it goes, where the answers go, when, and what it asks of who gets it.</summary>
        public ComDraftDelivery Delivery { get; }

        public IReadOnlyList<ComRecipientInfo> Recipients { get; }

        /// <summary>Whether <see cref="Recipients"/> is every recipient Outlook counted (<see cref="MailRecipients.Read(object, out bool)"/>).</summary>
        public bool RecipientsComplete { get; }

        /// <summary>The same for <see cref="Attachments"/>.</summary>
        public bool AttachmentsComplete { get; }

        /// <summary>Whether Outlook gave the subject; false is a refusal, not a mail without one.</summary>
        public bool SubjectRead { get; }

        /// <summary>The same for the text, as plain text and as HTML.</summary>
        public bool TextRead { get; }

        /// <summary>Whether the draft lies in Deleted Items or in a folder under it; false too when that could not be read.</summary>
        public bool InDeletedItems { get; }

        /// <summary>
        /// What Outlook did not give of the draft, in words, or null when it gave it all. A draft with such a part
        /// is neither shown for a yes nor sent: the mail would say something, carry a file or go to somebody that
        /// nobody was shown.
        /// </summary>
        public string? UnreadPart()
        {
            if (!SentRead)
            {
                return WhetherItWasSent;
            }

            List<string> parts = new List<string>();
            if (!SubjectRead)
            {
                parts.Add("the subject");
            }

            if (!TextRead)
            {
                parts.Add("the text");
            }

            if (!RecipientsComplete)
            {
                parts.Add("all the recipients");
            }

            if (!AttachmentsComplete)
            {
                parts.Add("all the attachments");
            }

            return parts.Count == 0 ? null : string.Join(" and ", parts);
        }
    }

    /// <summary>
    /// One mail that was sent. All of it was read before <c>Send()</c>: in Sent Items the mail gets another entry id.
    /// </summary>
    public sealed class ComSendResult
    {
        public ComSendResult(
            string entryIdAtSend,
            string? storeDisplayName,
            string accountSmtp,
            string? sentOnBehalfOfName,
            string? subject,
            IReadOnlyList<ComRecipientInfo> recipients)
        {
            EntryIdAtSend = entryIdAtSend;
            StoreDisplayName = storeDisplayName;
            AccountSmtp = accountSmtp;
            SentOnBehalfOfName = sentOnBehalfOfName;
            Subject = subject;
            Recipients = recipients;
        }

        /// <summary>The draft's entry id when <c>Send()</c> was called; it opens nothing after that.</summary>
        public string EntryIdAtSend { get; }

        public string? StoreDisplayName { get; }

        /// <summary>
        /// The account the mail went out from, read back from the mail right before <c>Send()</c>. It has to be set through the
        /// property's own set-by-reference call: a plain late-bound assignment does nothing and says nothing, and the default
        /// account would send.
        /// </summary>
        public string AccountSmtp { get; }

        /// <summary>The other name it went out under: the one that was asked for, or else the draft's own.</summary>
        public string? SentOnBehalfOfName { get; }

        public string? Subject { get; }

        public IReadOnlyList<ComRecipientInfo> Recipients { get; }
    }

    /// <summary>One of a store's default folders.</summary>
    public sealed class ComDefaultFolderInfo
    {
        public ComDefaultFolderInfo(string entryId, string name)
        {
            EntryId = entryId;
            Name = name;
        }

        public string EntryId { get; }

        /// <summary>In the mailbox's language.</summary>
        public string Name { get; }
    }

    /// <summary>
    /// A store's Archive folder: the one that Outlook's own Archive (Backspace), a swipe on a phone and Outlook on the web use.
    /// </summary>
    public sealed class ComArchiveFolderInfo
    {
        public ComArchiveFolderInfo(string storeDisplayName, string storeId, string entryId, string name, string storeRelativePath, string via)
        {
            StoreDisplayName = storeDisplayName;
            StoreId = storeId;
            EntryId = entryId;
            Name = name;
            StoreRelativePath = storeRelativePath;
            Via = via;
        }

        public string StoreDisplayName { get; }

        public string StoreId { get; }

        public string EntryId { get; }

        /// <summary>In the mailbox's language (Archive, Archiveren): read from Outlook, never guessed.</summary>
        public string Name { get; }

        /// <summary>From the store's top down, joined with '/'.</summary>
        public string StoreRelativePath { get; }

        /// <summary>
        /// How it was found: "outlookDefaultFolder" (<c>GetDefaultFolder(39)</c>); "storeArchiveProperty", "inboxArchiveProperty"
        /// or "rootArchiveProperty" (<c>PR_IPM_ARCHIVE_ENTRYID</c> of the store, of its Inbox or of its top folder); or
        /// "inboxAdditionalRenEntryIdsEx" (block 0x800F of the Inbox's <c>PR_ADDITIONAL_REN_ENTRYIDS_EX</c>, where Outlook notes
        /// the Archive folder of a data file). All but the first find it without the call that can make one.
        /// </summary>
        public string Via { get; }
    }

    /// <summary>
    /// One mail that was moved. Every move gives it another entry id; to move <see cref="NewEntryId"/> to
    /// <see cref="FromFolderPath"/> undoes this one, but where that is Deleted Items.
    /// </summary>
    public sealed class ComMoveItemResult
    {
        public ComMoveItemResult(
            string oldEntryId,
            string? newEntryId,
            string storeDisplayName,
            string fromFolderPath,
            string toFolderPath,
            IReadOnlyList<string> createdFolderPaths,
            string? fromFolderEntryId = null,
            string? toFolderEntryId = null)
        {
            FromFolderEntryId = fromFolderEntryId;
            ToFolderEntryId = toFolderEntryId;
            OldEntryId = oldEntryId;
            NewEntryId = newEntryId;
            StoreDisplayName = storeDisplayName;
            FromFolderPath = fromFolderPath;
            ToFolderPath = toFolderPath;
            CreatedFolderPaths = createdFolderPaths;
        }

        /// <summary>It opens nothing any more, but that Exchange in cached mode can go on for a moment.</summary>
        public string OldEntryId { get; }

        /// <summary>Null when the mail was moved and did not give it.</summary>
        public string? NewEntryId { get; }

        public string StoreDisplayName { get; }

        /// <summary>From the store's top down, joined with '/'.</summary>
        public string FromFolderPath { get; }

        /// <summary>From the store's top down, joined with '/'.</summary>
        public string ToFolderPath { get; }

        /// <summary>Folders made for this move, the outermost first.</summary>
        public IReadOnlyList<string> CreatedFolderPaths { get; }

        /// <summary><c>Folder.EntryID</c>; null when it did not read.</summary>
        public string? FromFolderEntryId { get; }

        /// <summary><c>Folder.EntryID</c>; null when it did not read.</summary>
        public string? ToFolderEntryId { get; }
    }

    /// <summary>What one check of new mail read, and what it could not.</summary>
    public sealed class ComSweepResult
    {
        public ComSweepResult(
            IReadOnlyList<ComMailBrief> items,
            int foldersSwept,
            int foldersSkipped,
            IReadOnlyList<string>? sweptFolders = null,
            int foldersFailed = 0,
            IReadOnlyList<string>? itemCappedFolders = null,
            int foldersAbsent = 0,
            IReadOnlyList<string>? storesRead = null,
            int rowsUnreadable = 0,
            int sortRefusedFolders = 0,
            IReadOnlyList<string>? foldersStoppedEarly = null,
            IReadOnlyList<string>? foldersReadWhole = null,
            IReadOnlyList<string>? draftsNotRead = null)
        {
            DraftsNotRead = draftsNotRead ?? Array.Empty<string>();
            FoldersReadWhole = foldersReadWhole ?? Array.Empty<string>();
            FoldersStoppedEarly = foldersStoppedEarly ?? Array.Empty<string>();
            SortRefusedFolders = sortRefusedFolders;
            Items = items;
            FoldersSwept = foldersSwept;
            FoldersSkipped = foldersSkipped;
            SweptFolders = sweptFolders ?? Array.Empty<string>();
            FoldersFailed = foldersFailed;
            ItemCappedFolders = itemCappedFolders ?? Array.Empty<string>();
            FoldersAbsent = foldersAbsent;
            StoresRead = storesRead ?? Array.Empty<string>();
            RowsUnreadable = rowsUnreadable;
        }

        /// <summary>
        /// Folders whose table took the received date as a column and then refused to sort by it. It only informs: mail that is
        /// missing for it is told by <see cref="FoldersFailed"/>.
        /// </summary>
        public int SortRefusedFolders { get; }

        /// <summary>
        /// The entry ids of the folders that were read from their first item to their last, whenever each was written: the Outbox
        /// and Drafts (<see cref="OutlookComSession.IsReadWhole"/>). An empty one is here too: that it holds nothing is then
        /// Outlook's own word.
        /// </summary>
        public IReadOnlyList<string> FoldersReadWhole { get; }

        /// <summary>
        /// The mailboxes of which nothing was read of Drafts, by entry id: Outlook did not open it or give its list, or the time was up
        /// before. Not one that has no Drafts, nor a shared one that does not let the user in there: nobody sees those drafts, nor
        /// counts them.
        /// </summary>
        public IReadOnlyList<string> DraftsNotRead { get; }

        /// <summary>
        /// The folders whose reading stopped before their last mail, at the limit or because the time was up, by entry id: read
        /// newest first, so whole from the oldest of their <see cref="Items"/> on and not before it. One that Outlook would not sort is
        /// among <see cref="FoldersFailed"/> then, and gave no items.
        /// </summary>
        public IReadOnlyList<string> FoldersStoppedEarly { get; }

        /// <summary>The mails received or sent since the check's start, and all of a folder that is read whole.</summary>
        public IReadOnlyList<ComMailBrief> Items { get; }

        public int FoldersSwept { get; }

        /// <summary>
        /// Folders that did not open or did not give their list, so that mail can be missing. A default folder the store does not
        /// have is not one of them (<see cref="FoldersAbsent"/>).
        /// </summary>
        public int FoldersSkipped { get; }

        /// <summary>
        /// Default folders that the stores do not have, as a data file without Junk Email: no mail is missing for them. With
        /// <see cref="FoldersSwept"/> and <see cref="FoldersSkipped"/> they make up all the folders the check came to. Always 0
        /// when one folder was asked for: one that is not there counts as skipped.
        /// </summary>
        public int FoldersAbsent { get; }

        /// <summary>The folders read, each as <c>store/path</c>.</summary>
        public IReadOnlyList<string> SweptFolders { get; }

        /// <summary>
        /// The mailboxes of which a folder was read, by entry id: one the check did not come to, or that opened none of its
        /// folders, is not here. One whose id does not read stands here as an empty text.
        /// </summary>
        public IReadOnlyList<string> StoresRead { get; }

        /// <summary>
        /// Folders whose list failed, or stopped before its end without being in order, so that nobody can say which mails are
        /// missing.
        /// </summary>
        public int FoldersFailed { get; }

        /// <summary>
        /// Rows that gave no mail: they had no entry id, or their item did not open. Only this tells of a folder where every row
        /// failed, because that folder is in <see cref="FoldersSwept"/> all the same.
        /// </summary>
        public int RowsUnreadable { get; }

        /// <summary>
        /// The folders, by name, that had more mails than are read of one. They are read newest first, so the oldest since the
        /// check's start are missing.
        /// </summary>
        public IReadOnlyList<string> ItemCappedFolders { get; }
    }

    /// <summary>A draft that <c>update_draft</c> changed, and what it changed, read back from the saved draft.</summary>
    public sealed class ComDraftUpdateResult
    {
        public ComDraftUpdateResult(
            ComDraftInfo draft,
            IReadOnlyList<string> changedFields,
            IReadOnlyList<string> unresolvedRecipients,
            IReadOnlyList<ComAttachmentInfo> attachments,
            IReadOnlyList<string> attachmentsAdded,
            IReadOnlyList<string> attachmentsRemoved,
            IReadOnlyList<string> attachmentsFailed,
            bool bodyReplaced,
            bool bodyPlacedViaWordEditor,
            bool displayed,
            string? signatureOverrideName,
            bool signatureOverrideApplied,
            string? signatureOverrideError,
            bool? conversationTopicPreserved,
            int inlineImagesDropped = 0,
            ComSignatureOutcome? signatureOutcome = null,
            AddIn.DraftWriteReport? objects = null,
            bool windowsNotRead = false,
            int linkedPictures = 0,
            bool attachmentsComplete = true)
        {
            AttachmentsComplete = attachmentsComplete;
            LinkedPictures = linkedPictures;
            SignatureOutcome = signatureOutcome;
            Objects = objects;
            WindowsNotRead = windowsNotRead;
            InlineImagesDropped = inlineImagesDropped;
            Draft = draft;
            ChangedFields = changedFields;
            UnresolvedRecipients = unresolvedRecipients;
            Attachments = attachments;
            AttachmentsAdded = attachmentsAdded;
            AttachmentsRemoved = attachmentsRemoved;
            AttachmentsFailed = attachmentsFailed;
            BodyReplaced = bodyReplaced;
            BodyPlacedViaWordEditor = bodyPlacedViaWordEditor;
            Displayed = displayed;
            SignatureOverrideName = signatureOverrideName;
            SignatureOverrideApplied = signatureOverrideApplied;
            SignatureOverrideError = signatureOverrideError;
            ConversationTopicPreserved = conversationTopicPreserved;
        }

        /// <summary>
        /// How many <c>&lt;img&gt;</c> elements the stored text lost, without those that were to go. The usual cause is a picture
        /// that was a <c>file:///</c> link and not part of the draft (<c>cid:</c>): Word cannot write such a link, and puts an
        /// empty shape in its place.
        /// </summary>
        public int InlineImagesDropped { get; }

        /// <summary>How many pictures above the quoted mail the draft still has as a link to a file.</summary>
        public int LinkedPictures { get; }

        /// <summary>
        /// True when a window of Outlook did not say which mail it holds: the person can have the draft open there, with the old
        /// text.
        /// </summary>
        public bool WindowsNotRead { get; }

        public ComDraftInfo Draft { get; }

        public IReadOnlyList<string> ChangedFields { get; }

        /// <summary>Addresses Outlook did not find in the address book; they stay on the draft.</summary>
        public IReadOnlyList<string> UnresolvedRecipients { get; }

        /// <summary>Those the draft has after the update.</summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>Whether that is every attachment of the draft, each with a name or a size.</summary>
        public bool AttachmentsComplete { get; }

        /// <summary>File names, with those that an earlier attempt attached.</summary>
        public IReadOnlyList<string> AttachmentsAdded { get; }

        /// <summary>File names, with those that an earlier attempt took off.</summary>
        public IReadOnlyList<string> AttachmentsRemoved { get; }

        /// <summary>
        /// File names that Outlook did not attach although they passed the check before. They are reported and not thrown: the
        /// draft is changed by then, and an error would say that nothing happened.
        /// </summary>
        public IReadOnlyList<string> AttachmentsFailed { get; }

        /// <summary>Whether the draft got a new text.</summary>
        public bool BodyReplaced { get; }

        /// <summary>Whether that text went in through Word's editor.</summary>
        public bool BodyPlacedViaWordEditor { get; }

        public bool Displayed { get; }

        /// <summary>The signature asked for, or null.</summary>
        public string? SignatureOverrideName { get; }

        /// <summary>Whether it went in.</summary>
        public bool SignatureOverrideApplied { get; }

        /// <summary>Why it did not, without anything of the mail's text.</summary>
        public string? SignatureOverrideError { get; }

        /// <summary>Which signature the revision put in or took out, and why (null when the signature was left alone).</summary>
        public ComSignatureOutcome? SignatureOutcome { get; }

        /// <summary>What became of the draft's pictures, tables and other objects; null when neither text nor objects were asked for.</summary>
        public AddIn.DraftWriteReport? Objects { get; }

        /// <summary>Whether the draft stayed in its conversation; null when the subject was not changed.</summary>
        public bool? ConversationTopicPreserved { get; }
    }

    /// <summary>
    /// A draft that <c>discard_draft</c> moved to Deleted Items: where it came from and where it is now, so that it can be put
    /// back.
    /// </summary>
    public sealed class ComDraftDiscardResult
    {
        public ComDraftDiscardResult(
            string oldEntryId,
            string? newEntryId,
            string? storeDisplayName,
            string? fromFolder,
            string? toFolder,
            string? subject,
            string? fromFolderEntryId = null)
        {
            FromFolderEntryId = fromFolderEntryId;
            OldEntryId = oldEntryId;
            NewEntryId = newEntryId;
            StoreDisplayName = storeDisplayName;
            FromFolder = fromFolder;
            ToFolder = toFolder;
            Subject = subject;
        }

        /// <summary>It opens nothing any more.</summary>
        public string OldEntryId { get; }

        /// <summary>Null when the draft was not found again in Deleted Items.</summary>
        public string? NewEntryId { get; }

        public string? StoreDisplayName { get; }

        public string? FromFolder { get; }

        /// <summary>In the mailbox's language.</summary>
        public string? ToFolder { get; }

        /// <summary>
        /// <c>Folder.EntryID</c> of the folder it was in, where <c>move_mail</c> puts it back; null when it did not read.
        /// </summary>
        public string? FromFolderEntryId { get; }

        public string? Subject { get; }
    }
}
