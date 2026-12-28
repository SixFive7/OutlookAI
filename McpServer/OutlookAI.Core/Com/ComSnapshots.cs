using System;
using System.Collections.Generic;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>One attachment of a mail item (COM-free data).</summary>
    public sealed class ComAttachmentInfo
    {
        /// <summary>Creates an attachment snapshot.</summary>
        public ComAttachmentInfo(int index, string? fileName, long? sizeBytes)
        {
            Index = index;
            FileName = fileName;
            SizeBytes = sizeBytes;
        }

        /// <summary>1-based index into the item's Attachments collection.</summary>
        public int Index { get; }

        /// <summary>Attachment file name (null for attachment types without one).</summary>
        public string? FileName { get; }

        /// <summary>Size in bytes as reported by Outlook.</summary>
        public long? SizeBytes { get; }
    }

    /// <summary>
    /// Full detail snapshot of an opened item for the MCP <c>read</c> tool (v3.MD
    /// section 8 L2). All strings are plain data; the body arrives already capped at the
    /// requested maximum with the real total length reported separately.
    /// </summary>
    public sealed class ComItemDetail
    {
        /// <summary>Creates a detail snapshot (data only).</summary>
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
            long bodyTotalChars,
            string bodyOrigin,
            IReadOnlyList<ComAttachmentInfo> attachments,
            long? sizeBytes,
            bool? isRead,
            string? conversationId,
            string? internetMessageId,
            string? headers,
            string? htmlBody = null,
            string? folderEntryId = null)
        {
            HtmlBody = htmlBody;
            FolderEntryId = folderEntryId;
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
            BodyTotalChars = bodyTotalChars;
            BodyOrigin = bodyOrigin;
            Attachments = attachments;
            SizeBytes = sizeBytes;
            IsRead = isRead;
            ConversationId = conversationId;
            InternetMessageId = internetMessageId;
            Headers = headers;
        }

        /// <summary>
        /// Outlook's stored HTMLBody, transferred only when the caller asked for it
        /// (read include_html - batch B, B2). Null otherwise: it is several times the size
        /// of the text rendering and no other consumer needs it.
        /// </summary>
        public string? HtmlBody { get; }

        /// <summary>Real (object-model) EntryID hex string.</summary>
        public string EntryId { get; }

        /// <summary>Containing store display name.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>Folder path as reported by Outlook (\\Store\Folder\...).</summary>
        public string? FolderPath { get; }

        /// <summary>OlObjectClass (43 = olMail).</summary>
        public int? ItemClass { get; }

        /// <summary>Subject.</summary>
        public string? Subject { get; }

        /// <summary>Sender display name.</summary>
        public string? SenderName { get; }

        /// <summary>Sender SMTP address when resolvable.</summary>
        public string? SenderAddress { get; }

        /// <summary>ReceivedTime (local wall time as COM reports it).</summary>
        public DateTime? ReceivedTime { get; }

        /// <summary>SentOn (local wall time as COM reports it).</summary>
        public DateTime? SentTime { get; }

        /// <summary>To/Cc/Bcc recipients.</summary>
        public IReadOnlyList<ComRecipientInfo> Recipients { get; }

        /// <summary>Plain-text body, capped at the requested maximum length.</summary>
        public string Body { get; }

        /// <summary>Real total body length in characters before capping.</summary>
        public long BodyTotalChars { get; }

        /// <summary>"text" (native plain text), "html-converted", or "none".</summary>
        public string BodyOrigin { get; }

        /// <summary>Attachment list (indexes are stable for save_attachment).</summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>Total item size in bytes.</summary>
        public long? SizeBytes { get; }

        /// <summary>Read state (true = read).</summary>
        public bool? IsRead { get; }

        /// <summary>Outlook ConversationID.</summary>
        public string? ConversationId { get; }

        /// <summary>Internet Message-ID header value (durable across moves).</summary>
        public string? InternetMessageId { get; }

        /// <summary>Raw transport headers when requested (may be capped by the caller).</summary>
        public string? Headers { get; }

        /// <summary>
        /// <c>Folder.EntryID</c> of the folder the item is in - what the tools hand back as the
        /// folder's ID (<see cref="OutlookAI.Core.Mapi.OutlookIds"/>). Null when it would not read.
        /// </summary>
        public string? FolderEntryId { get; }
    }

    /// <summary>One profile account (COM-free data).</summary>
    public sealed class ComAccountInfo
    {
        /// <summary>Creates an account snapshot.</summary>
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

        /// <summary>Account SMTP address.</summary>
        public string? SmtpAddress { get; }

        /// <summary>Account display name.</summary>
        public string? DisplayName { get; }

        /// <summary>Display name of the store new mail for this account lands in.</summary>
        public string? DeliveryStoreDisplayName { get; }

        /// <summary><c>Store.StoreID</c> of that store - what ties the account to its store's ID (Q133); null when it would not read.</summary>
        public string? DeliveryStoreEntryId { get; }

        /// <summary>
        /// Why <c>Account.DeliveryStore</c> would not open, in the few words of
        /// <see cref="OutlookAI.Core.AddIn.ComObjects.DescribeFailure"/>; null when it opened or the account has none. What
        /// can name the account whose mailbox a store that will not open is (<see cref="StoreOpenFailures"/>, question 243 (d)).
        /// </summary>
        public string? DeliveryStoreOpenFailure { get; }
    }

    /// <summary>Detailed store description for list_accounts (COM-free data).</summary>
    public sealed class ComStoreDetail
    {
        /// <summary>Creates a store snapshot.</summary>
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
        /// Store display name - <c>Store.DisplayName</c>, the name the PROFILE gives the store. NOT
        /// necessarily the name in the store's index URL: that one is the store's own
        /// <c>PR_DISPLAY_NAME</c> (its root folder's name), and the two differ for a store named in
        /// the profile only, and for an ANSI PST, whose <c>Store.DisplayName</c> Outlook reports one
        /// character short (both measured, Q92/Q99). The index is matched by hash
        /// (<see cref="OutlookAI.Core.IndexSearch.StoreIndexMatcher"/>); this name is used only
        /// where the hash does not decide, by the name rule that preceded it.
        /// </summary>
        public string DisplayName { get; }

        /// <summary>StoreID for GetItemFromID.</summary>
        public string StoreId { get; }

        /// <summary>Raw OlExchangeStoreType value (0 primary, 1 additional/delegate, 2 public folders, 3 not Exchange).</summary>
        public int? ExchangeStoreType { get; }

        /// <summary>Store.IsCachedExchange - false means server-only (not locally indexed, D22/D25).</summary>
        public bool? IsCachedExchange { get; }

        /// <summary>
        /// True when <see cref="DisplayName"/> is a <see cref="StoreNaming"/> LABEL because
        /// Outlook would not report the store's real name (gap G2). Such a store used to be
        /// dropped from every list this snapshot feeds; it is listed now, and this flag is
        /// what stops the label being read as a name that can be passed back as a scope.
        /// </summary>
        public bool NameUnreadable { get; }

        /// <summary>
        /// <c>Store.FilePath</c> - the .pst, or the .ost of a cached Exchange, IMAP or Outlook.com
        /// store; null when the store has no file or the path would not read. A <c>.pst</c> is what
        /// makes a store's index hash authoritative (the measured case), and a cached Exchange
        /// store's entry-ID hash variant hashes its .ost path in.
        /// </summary>
        public string? FilePath { get; }

        /// <summary>
        /// The Exchange store's own <c>PR_MAPPING_SIGNATURE</c> as hex - one route to the input
        /// Microsoft documents for a cached Exchange store's index hash. Null for every
        /// non-Exchange store (whose hash input is <see cref="StoreId"/>) and when it would not read.
        /// </summary>
        public string? MappingSignatureHex { get; }

        /// <summary>
        /// The Exchange store's <c>PR_EMSMDB_SECTION_UID</c> as hex: the profile section that holds
        /// the account's settings, including the <c>PR_MAPPING_SIGNATURE</c> Microsoft's
        /// store-hash code reads. Null for every non-Exchange store and when it would not read.
        /// </summary>
        public string? ExchangeProfileSectionHex { get; }

        /// <summary>
        /// The store's OWN name - its root folder's (<c>Store.GetRootFolder().Name</c>), which is the
        /// name the search index files the store under and which need not be <see cref="DisplayName"/>
        /// (measured, Q92/Q99). Read for every store Outlook reports as not Exchange, the stores the
        /// index is matched by name AND hash for (Q113 (a)); null for an Exchange store, which keeps
        /// its pre-Q113 match until Q113 (b) is measured, and when it would not read.
        /// </summary>
        public string? OwnName { get; }

        /// <summary>
        /// <c>Store.GetRootFolder().EntryID</c>: its bytes 4..19 are the provider UID every entry id
        /// in the store carries, which is what the store's ID is built from
        /// (<see cref="OutlookAI.Core.Mapi.OutlookIds.StoreIdOf"/>, Q133). Read for every store since
        /// 2026-11-18, an Exchange store Outlook does not cache included (its root is a server round
        /// trip, measured at 2-3 ms on the Exchange guest); null when it would not read, and the store is
        /// then addressed by its own entry id instead.
        /// </summary>
        public string? RootFolderEntryId { get; }

        /// <summary>
        /// Why the store would not open - <c>Stores.Item(i)</c> failed, in the few words of
        /// <see cref="OutlookAI.Core.AddIn.ComObjects.DescribeFailure"/> - or null for a store that opened (question 243,
        /// <see cref="StoreWalker"/>). Such a store is listed so it can be told about, never used: its
        /// <see cref="DisplayName"/> is a <see cref="StoreNaming"/> label, <see cref="NameUnreadable"/> is true, and it
        /// has no <see cref="StoreId"/>. <see cref="StoreOpenFailures"/> says what the failure means.
        /// </summary>
        public string? OpenFailure { get; }

        /// <summary>The store's 1-based position in <c>Namespace.Stores</c> - the profile's order - when it was recorded.</summary>
        public int? ProfilePosition { get; }
    }

    /// <summary>
    /// A whole-tree folder walk plus what BOUNDED it (gap G3). The list alone could not say
    /// whether it was the tree or the cap that ended, so a truncated walk paged out as a
    /// complete answer with <c>truncated: false</c> on it.
    /// </summary>
    public sealed class ComFolderTree
    {
        /// <summary>Creates a folder-walk snapshot.</summary>
        public ComFolderTree(
            IReadOnlyList<ComFolderInfo> folders,
            bool walkCapReached = false,
            bool depthLimitReached = false,
            int storesUnnamed = 0,
            IReadOnlyList<ComStoreRoot>? stores = null,
            IReadOnlyList<ComStoreRoot>? storesUnopened = null)
        {
            Stores = stores ?? Array.Empty<ComStoreRoot>();
            StoresUnopened = storesUnopened ?? Array.Empty<ComStoreRoot>();
            Folders = folders;
            WalkCapReached = walkCapReached;
            DepthLimitReached = depthLimitReached;
            StoresUnnamed = storesUnnamed;
        }

        /// <summary>The folders the walk collected, in the stable traversal order.</summary>
        public IReadOnlyList<ComFolderInfo> Folders { get; }

        /// <summary>
        /// Every store the walk entered, in walk order, with its own entry id and its root folder's -
        /// what a store's ID is built from (Q133), listed even when the store has no folder to show.
        /// </summary>
        public IReadOnlyList<ComStoreRoot> Stores { get; }

        /// <summary>True when the absolute walk cap stopped the traversal short of the tree.</summary>
        public bool WalkCapReached { get; }

        /// <summary>True when the walk refused folders deeper than the depth guard.</summary>
        public bool DepthLimitReached { get; }

        /// <summary>
        /// Stores in this walk carrying a <see cref="StoreNaming"/> label rather than a real
        /// display name (gap G2).
        /// </summary>
        public int StoresUnnamed { get; }

        /// <summary>
        /// The stores the walk could not enter because they would not open (question 243), each under its
        /// <see cref="StoreNaming"/> label with <see cref="ComStoreRoot.OpenFailure"/> set: their folders are not in
        /// <see cref="Folders"/>, and a listing that leaves them out has to say so.
        /// </summary>
        public IReadOnlyList<ComStoreRoot> StoresUnopened { get; }
    }

    /// <summary>
    /// A names-only folder walk of one store plus what bounded it - the
    /// <see cref="ComFolderTree"/> of the delegate scope path (gap G4).
    /// </summary>
    public sealed class ComFolderPathList
    {
        /// <summary>Creates a folder-path walk snapshot.</summary>
        public ComFolderPathList(
            IReadOnlyList<string> paths,
            bool walkCapReached = false,
            bool depthLimitReached = false,
            IReadOnlyList<IReadOnlyList<string>>? segments = null)
        {
            Paths = paths;
            WalkCapReached = walkCapReached;
            DepthLimitReached = depthLimitReached;
            Segments = segments;
        }

        /// <summary>Store-relative folder paths, '/'-joined, depth-first.</summary>
        public IReadOnlyList<string> Paths { get; }

        /// <summary>
        /// The same folders, in the same order, as their NAMES from the store's top down - or null from
        /// a producer that only had the joined paths. A folder's name may itself hold <c>/</c>, so a
        /// joined path cannot always be split back into its folders, and this can: the delegate folder
        /// scope reads its subtree and leaf names from here when it is present
        /// (<see cref="OutlookAI.Core.Services.FolderScopeResolver.ForDelegateStoreSegments"/>).
        /// </summary>
        public IReadOnlyList<IReadOnlyList<string>>? Segments { get; }

        /// <summary>True when the absolute walk cap stopped the traversal short of the tree.</summary>
        public bool WalkCapReached { get; }

        /// <summary>True when the walk refused folders deeper than the depth guard.</summary>
        public bool DepthLimitReached { get; }

        /// <summary>
        /// True when this list is SHORT of the store's real folder set for any reason. The
        /// delegate index namespace is flat, so a folder scope there is matched by NAME
        /// against this list - a short list therefore under-returns mail, and the caller has
        /// to be able to say so without knowing which bound did it.
        /// </summary>
        public bool Incomplete => WalkCapReached || DepthLimitReached;
    }

    /// <summary>One folder in a store tree (COM-free data).</summary>
    public sealed class ComFolderInfo
    {
        /// <summary>Creates a folder snapshot.</summary>
        public ComFolderInfo(
            string storeDisplayName, string path, string name, long? itemCount, long? unreadCount, int childFolderCount,
            string? entryId = null)
        {
            EntryId = entryId;
            StoreDisplayName = storeDisplayName;
            Path = path;
            Name = name;
            ItemCount = itemCount;
            UnreadCount = unreadCount;
            ChildFolderCount = childFolderCount;
        }

        /// <summary>Containing store display name.</summary>
        public string StoreDisplayName { get; }

        /// <summary>Store-relative path, segments joined with '/'.</summary>
        public string Path { get; }

        /// <summary>Folder display name.</summary>
        public string Name { get; }

        /// <summary>Total items (PR_CONTENT_COUNT) when available.</summary>
        public long? ItemCount { get; }

        /// <summary>Unread items (PR_CONTENT_UNREAD) when available.</summary>
        public long? UnreadCount { get; }

        /// <summary>Number of direct child folders.</summary>
        public int ChildFolderCount { get; }

        /// <summary><c>Folder.EntryID</c> - what the folder's ID is built from (Q131); null when it would not read.</summary>
        public string? EntryId { get; }
    }

    /// <summary>One store a folder walk entered (COM-free data).</summary>
    public sealed class ComStoreRoot
    {
        /// <summary>Creates a store-root snapshot.</summary>
        public ComStoreRoot(
            string displayName, string? storeEntryId, string? rootFolderEntryId, bool nameUnreadable = false, string? openFailure = null)
        {
            OpenFailure = openFailure;
            DisplayName = displayName;
            StoreEntryId = storeEntryId;
            RootFolderEntryId = rootFolderEntryId;
            NameUnreadable = nameUnreadable;
        }

        /// <summary>The store's display name, or its <see cref="StoreNaming"/> label when <see cref="NameUnreadable"/>.</summary>
        public string DisplayName { get; }

        /// <summary><c>Store.StoreID</c>; null when it would not read.</summary>
        public string? StoreEntryId { get; }

        /// <summary><c>Store.GetRootFolder().EntryID</c>; null when it would not read.</summary>
        public string? RootFolderEntryId { get; }

        /// <summary>True when Outlook would not report the store's name (gap G2).</summary>
        public bool NameUnreadable { get; }

        /// <summary>
        /// Why the store would not open, as <see cref="ComStoreDetail.OpenFailure"/> records it; null for a store the
        /// walk entered.
        /// </summary>
        public string? OpenFailure { get; }
    }

    /// <summary>
    /// One folder opened by its entry id (Q131-Q136): who it is, where it is, and what it may be used
    /// for - the answer of <see cref="IOutlookSession.TryDescribeFolder"/> and
    /// <see cref="IOutlookSession.TryCreateFolder"/>. COM-free data.
    /// </summary>
    public sealed class ComFolderDetail
    {
        /// <summary>Creates a folder snapshot.</summary>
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
            bool pathShared = false)
        {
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

        /// <summary><c>Folder.EntryID</c> as Outlook reports it.</summary>
        public string EntryId { get; }

        /// <summary>The folder's own name. May hold <c>/</c>: Outlook allows it.</summary>
        public string Name { get; }

        /// <summary>
        /// The folder's names from the top of its store down, the folder itself last - empty for the
        /// store's root. Names, never a joined path, because a name may hold <c>/</c>.
        /// </summary>
        public IReadOnlyList<string> PathSegments { get; }

        /// <summary>Display name of the folder's store.</summary>
        public string StoreDisplayName { get; }

        /// <summary><c>Store.StoreID</c> of the folder's store; null when it would not read.</summary>
        public string? StoreEntryId { get; }

        /// <summary>Entry id of the store's root folder - what the store's ID is built from; null when it would not read.</summary>
        public string? RootFolderEntryId { get; }

        /// <summary><c>Folder.DefaultItemType</c>: 0 for a mail folder; null when it would not read.</summary>
        public int? DefaultItemType { get; }

        /// <summary>Total items (PR_CONTENT_COUNT) when available.</summary>
        public long? ItemCount { get; }

        /// <summary>Unread items (PR_CONTENT_UNREAD) when available.</summary>
        public long? UnreadCount { get; }

        /// <summary>True when the folder is its store's root folder (the top of the folder tree).</summary>
        public bool IsStoreRoot { get; }

        /// <summary>
        /// Why mail may not be moved INTO this folder, nor a folder made under it: the move guard's own
        /// refusal token (Deleted Items or anything under it, the Outbox) or <c>TargetNotAMailFolder</c>
        /// - or null when nothing refuses it.
        /// </summary>
        public string? RefusedAsTarget { get; }

        /// <summary>
        /// False when the walk up to the store's root stopped short (a parent would not answer, or the
        /// depth guard): <see cref="PathSegments"/> then holds only the part below the stop.
        /// </summary>
        public bool PathComplete { get; }

        /// <summary>
        /// True when another folder of the store has the same names path - a folder of the same name beside
        /// this one or beside any folder above it (measured on the Exchange guest: two top-level
        /// "Conversation Action Settings" folders, one index row for the path). The search index files both
        /// under one path, so an index scope of this folder covers the other's mail too.
        /// </summary>
        public bool PathShared { get; }
    }

    /// <summary>
    /// Compact mail snapshot used by the fresh-mode gap sweep and the COM conversation
    /// walk (v3.MD D19). Carries the REAL EntryID, so reads on these hits skip the
    /// locate step entirely. Public constructor: the merge logic is unit-tested with
    /// fabricated instances.
    /// </summary>
    public sealed class ComMailBrief
    {
        /// <summary>Creates a brief snapshot (data only).</summary>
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
            string? folderPath = null)
        {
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

        /// <summary>Real (object-model) EntryID hex string.</summary>
        public string EntryId { get; }

        /// <summary>Store display name.</summary>
        public string StoreDisplayName { get; }

        /// <summary>StoreID for direct GetItemFromID opens (null when unknown).</summary>
        public string? StoreId { get; }

        /// <summary>Containing folder display name (localized, matches index URL segments).</summary>
        public string? FolderName { get; }

        /// <summary><c>Folder.EntryID</c> of the containing folder - what a hit's folderId is built from; null where the producer did not read it.</summary>
        public string? FolderEntryId { get; }

        /// <summary>
        /// The containing folder as every tool prints a folder: store-relative, its names from the
        /// store's top down joined by <c>/</c> - the path an index hit, <c>list_folders</c> and
        /// <c>read</c> show for it. Null from a producer that did not know it, and for a mail item in
        /// the store's own top folder; a hit then shows <see cref="FolderName"/>, the folder's own name.
        /// Kept beside <see cref="FolderName"/>, never instead of it: the sweep's merge with the index
        /// tier compares folders by their own names (<c>FreshMerge.IsDuplicate</c>).
        /// </summary>
        public string? FolderPath { get; }

        /// <summary>"inbox" or "sent" for sweep results; null elsewhere.</summary>
        public string? FolderKind { get; }

        /// <summary>Subject.</summary>
        public string? Subject { get; }

        /// <summary>Sender display name.</summary>
        public string? SenderName { get; }

        /// <summary>Sender SMTP address when resolvable.</summary>
        public string? SenderAddress { get; }

        /// <summary>ReceivedTime (local wall time as COM reports it).</summary>
        public DateTime? ReceivedTime { get; }

        /// <summary>Read state.</summary>
        public bool? IsRead { get; }

        /// <summary>Whether the item has attachments.</summary>
        public bool? HasAttachments { get; }

        /// <summary>Item size in bytes.</summary>
        public long? SizeBytes { get; }

        /// <summary>Plain-text body - populated only when the sweep needs term matching.</summary>
        public string? Body { get; }

        /// <summary>
        /// True when <see cref="Body"/> is a PREFIX of the item's real body because the
        /// sweep's body bounds cut it (<see cref="OutlookComSession.SweepBodyCharsCap"/> or
        /// <see cref="OutlookComSession.SweepBodyBytesBudget"/>); null when the body arrived
        /// whole, or when no body was asked for.
        /// <para>
        /// It rides on the ITEM rather than only on the sweep because the loss it describes
        /// is per item and the thing that decides whether the loss cost anything - did this
        /// item match the query terms - is decided per item too, one layer up
        /// (<see cref="OutlookAI.Core.Services.FreshMerge.MatchesTerms"/>). A whole-sweep
        /// counter could say "some body was cut" and could never say "and THAT is why you got
        /// fewer hits".
        /// </para>
        /// <para>
        /// Nullable rather than a plain bool for frame size, which is the very thing the cap
        /// exists to bound: the serializer omits nulls, so an untruncated sweep of 800 items
        /// carries this field zero times instead of 800 times.
        /// </para>
        /// </summary>
        public bool? BodyTruncated { get; }

        /// <summary>
        /// PR_MESSAGE_CLASS as Outlook reports it (<c>IPM.Note</c>,
        /// <c>REPORT.IPM.Note.NDR</c>, <c>IPM.Schedule.Meeting.Request</c>, ...); null when
        /// the read failed.
        /// <para>
        /// Read since the tiers stopped filtering by class (gap B3): the COM tiers now
        /// return bounce reports, receipts, meeting requests and posts alongside mail, and a
        /// result set a caller cannot tell apart is the tidiness half of the price this
        /// decision accepted. It is paid HERE - by saying what each hit is - rather than by
        /// narrowing the answer back down. Surfaces as <c>itemClass</c> on hits that are not
        /// ordinary mail (<see cref="OutlookAI.Core.Mapi.MailItemAdmission.DescribeComItemClass"/>).
        /// </para>
        /// </summary>
        public string? MessageClass { get; }
    }

    /// <summary>State snapshot of the active Outlook Explorer window (COM-free data).</summary>
    public sealed class ComExplorerState
    {
        /// <summary>Creates an explorer state snapshot.</summary>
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

        /// <summary>Explorer window caption (also the Win32 window title).</summary>
        public string? Caption { get; }

        /// <summary>Absolute FolderPath of the current folder (\\Store\Folder\...).</summary>
        public string? CurrentFolderPath { get; }

        /// <summary>Display name of the current folder.</summary>
        public string? CurrentFolderName { get; }

        /// <summary>OlWindowState (0 maximized, 1 minimized, 2 normal) when readable.</summary>
        public int? WindowState { get; }

        /// <summary><c>Folder.EntryID</c> of the folder now on screen; null when it would not read.</summary>
        public string? CurrentFolderEntryId { get; }
    }

    /// <summary>One open Inspector window (COM-free data).</summary>
    public sealed class ComInspectorInfo
    {
        /// <summary>Creates an inspector snapshot.</summary>
        public ComInspectorInfo(string? entryId, string? subject, int? itemClass)
        {
            EntryId = entryId;
            Subject = subject;
            ItemClass = itemClass;
        }

        /// <summary>EntryID of the item shown in the Inspector (null for unsaved items).</summary>
        public string? EntryId { get; }

        /// <summary>Subject of the shown item.</summary>
        public string? Subject { get; }

        /// <summary>OlObjectClass of the shown item (43 = olMail).</summary>
        public int? ItemClass { get; }
    }

    /// <summary>
    /// Where a resumable exhaustive scan left off, handed back to the child unchanged on the
    /// next page. OPAQUE TO THE PARENT: the MCP server stores it beside its continuation
    /// token and never reads a field of it, so the walk's own rules can change without the
    /// parent learning a second copy of them.
    /// <para>
    /// A plain DTO with one public constructor whose parameter names match its properties,
    /// because <c>RemoteSessionProxy</c> serializes contract arguments with
    /// System.Text.Json (<c>JsonSerializerDefaults.Web</c>) - anything it cannot round-trip
    /// would cross the process boundary as nulls and resume in the wrong place.
    /// </para>
    /// </summary>
    public sealed class ComScanCursor
    {
        /// <summary>Creates a cursor.</summary>
        public ComScanCursor(
            IReadOnlyList<string>? completedFolderEntryIds = null,
            string? folderEntryId = null,
            string? tier = null,
            DateTime? dateCursorUtc = null,
            IReadOnlyList<string>? tieEntryIds = null,
            int rowOrdinal = 0,
            string? watermarkEntryId = null,
            IReadOnlyList<string>? emittedEntryIds = null,
            bool dedupCapacityReached = false)
        {
            CompletedFolderEntryIds = completedFolderEntryIds;
            FolderEntryId = folderEntryId;
            Tier = tier;
            DateCursorUtc = dateCursorUtc;
            TieEntryIds = tieEntryIds;
            RowOrdinal = rowOrdinal;
            WatermarkEntryId = watermarkEntryId;
            EmittedEntryIds = emittedEntryIds;
            DedupCapacityReached = dedupCapacityReached;
        }

        /// <summary>
        /// Every mail folder the chain has already finished, by EntryID. It is the ONE thing
        /// that can prove no folder was skipped, and it is why the walk state lives in the
        /// server parent rather than in a self-describing token: it is far too big for the
        /// wire an agent reads.
        /// <para>
        /// <c>PidTagEntryId</c> is a LONG-TERM id, so a rename or a move within the store
        /// preserves it and the set survives both. A cross-store move changes it and reads
        /// here exactly like a deletion, which is handled the same way.
        /// </para>
        /// </summary>
        public IReadOnlyList<string>? CompletedFolderEntryIds { get; }

        /// <summary>The folder to resume INSIDE, or null to start at the first unfinished folder.</summary>
        public string? FolderEntryId { get; }

        /// <summary>Which rung of the resumption ladder produced this cursor: date, ordinal or restart.</summary>
        public string? Tier { get; }

        /// <summary>
        /// The whole second of the last item admitted from the cursor folder (tier <c>date</c> only). Whole seconds since
        /// Q229 (a), 2026-11-30: the resume bound admits this entire second (<see cref="ScanDateCursor"/>).
        /// </summary>
        public DateTime? DateCursorUtc { get; }

        /// <summary>
        /// Every item already returned within the second <see cref="DateCursorUtc"/> names (tier <c>date</c>), by this
        /// page and by every earlier page whose cursor stood in the same second. The resume restriction admits that whole
        /// second, so without this set each of them would come back a second time (Q229 (a)).
        /// </summary>
        public IReadOnlyList<string>? TieEntryIds { get; }

        /// <summary>Rows consumed from the cursor folder's table (tier <c>ordinal</c>).</summary>
        public int RowOrdinal { get; }

        /// <summary>
        /// EntryID of the row at <see cref="RowOrdinal"/> - 1 (tier <c>ordinal</c>). MAPI
        /// documents no row order for an unsorted table, so the skip is a GUESS; comparing
        /// this id after the skip is what turns it into a verified precondition, and a
        /// mismatch falls to the restart rung instead of resuming somewhere wrong.
        /// </summary>
        public string? WatermarkEntryId { get; }

        /// <summary>
        /// Items already returned FROM THE CURSOR FOLDER, for the restart rung's duplicate
        /// suppression. Scoped to one folder rather than to the session: once a folder is
        /// finished nothing can re-read it, so carrying its ids further would only cost wire.
        /// </summary>
        public IReadOnlyList<string>? EmittedEntryIds { get; }

        /// <summary>
        /// True once <see cref="EmittedEntryIds"/> hit its cap, so duplicate suppression has
        /// stopped. Latched rather than recomputed: the page that overflowed is the page that
        /// has to say so, and every later page of the same chain inherits the doubt.
        /// </summary>
        public bool DedupCapacityReached { get; }
    }

    /// <summary>
    /// How far a resumable exhaustive scan got, in terms a caller can act on WITHOUT the
    /// token. That is deliberate: the token lives in one server process, so an MCP-server
    /// restart loses it - and a caller holding this block can continue by hand with the
    /// <c>folder</c> and <c>before</c> parameters that already exist.
    /// </summary>
    public sealed class ComScanPosition
    {
        /// <summary>Creates a position.</summary>
        public ComScanPosition(
            ComScanCursor cursor,
            int foldersDone,
            int foldersTotal,
            string? resumeFolderPath = null,
            bool resumeWithinFolder = false,
            DateTime? resumeCursorUtc = null,
            string? resumeTier = null,
            string? resumeFolderEntryId = null)
        {
            ResumeFolderEntryId = resumeFolderEntryId;
            Cursor = cursor;
            FoldersDone = foldersDone;
            FoldersTotal = foldersTotal;
            ResumeFolderPath = resumeFolderPath;
            ResumeWithinFolder = resumeWithinFolder;
            ResumeCursorUtc = resumeCursorUtc;
            ResumeTier = resumeTier;
        }

        /// <summary>The opaque cursor to hand back on the next page.</summary>
        public ComScanCursor Cursor { get; }

        /// <summary>Mail folders finished across the whole chain.</summary>
        public int FoldersDone { get; }

        /// <summary>Mail folders in scope, counted by the ordered enumeration this page ran.</summary>
        public int FoldersTotal { get; }

        /// <summary>Store-relative path of the folder the next page starts in.</summary>
        public string? ResumeFolderPath { get; }

        /// <summary>Entry id of that folder - what its folder ID is built from, so a hand resume names it by ID.</summary>
        public string? ResumeFolderEntryId { get; }

        /// <summary>True when the next page resumes PART WAY THROUGH that folder.</summary>
        public bool ResumeWithinFolder { get; }

        /// <summary>The date cursor the next page restricts on, when the folder sorted.</summary>
        public DateTime? ResumeCursorUtc { get; }

        /// <summary>Which rung the next page will use: date, ordinal or restart.</summary>
        public string? ResumeTier { get; }
    }

    /// <summary>One <c>Table.Sort</c> attempt in the read-only sort probe.</summary>
    public sealed class ComTableSortAttempt
    {
        /// <summary>Creates an attempt record.</summary>
        public ComTableSortAttempt(
            string? property,
            bool columnAdded,
            string? columnError,
            bool sortApplied,
            string? sortError,
            string? firstRowEntryId,
            DateTime? firstRowReceivedUtc)
        {
            Property = property;
            ColumnAdded = columnAdded;
            ColumnError = columnError;
            SortApplied = sortApplied;
            SortError = sortError;
            FirstRowEntryId = firstRowEntryId;
            FirstRowReceivedUtc = firstRowReceivedUtc;
        }

        /// <summary>The property spelling asked for, or null for the untouched baseline table.</summary>
        public string? Property { get; }

        /// <summary>Whether <c>Columns.Add</c> accepted that spelling.</summary>
        public bool ColumnAdded { get; }

        /// <summary>Why <c>Columns.Add</c> refused it, or null.</summary>
        public string? ColumnError { get; }

        /// <summary>Whether <c>Table.Sort</c> returned without throwing.</summary>
        public bool SortApplied { get; }

        /// <summary>Why <c>Table.Sort</c> refused it, or null.</summary>
        public string? SortError { get; }

        /// <summary>EntryID of the first row after the attempt - the evidence the order changed.</summary>
        public string? FirstRowEntryId { get; }

        /// <summary>Received date of the first row, when the column could be read.</summary>
        public DateTime? FirstRowReceivedUtc { get; }
    }

    /// <summary>
    /// What one folder's table did when asked to sort newest-first under each spelling of
    /// the received-date property. Read-only diagnostic; nothing here reaches the MCP tools.
    /// </summary>
    public sealed class ComTableSortProbe
    {
        /// <summary>Creates a probe result.</summary>
        public ComTableSortProbe(
            string storeDisplayName,
            string folderName,
            int rowCount,
            ComTableSortAttempt baseline,
            IReadOnlyList<ComTableSortAttempt> attempts)
        {
            StoreDisplayName = storeDisplayName;
            FolderName = folderName;
            RowCount = rowCount;
            Baseline = baseline;
            Attempts = attempts;
        }

        /// <summary>Store the folder lives in.</summary>
        public string StoreDisplayName { get; }

        /// <summary>Leaf name of the probed folder.</summary>
        public string FolderName { get; }

        /// <summary>Rows the unfiltered table reports, or -1 when <c>GetRowCount</c> refused.</summary>
        public int RowCount { get; }

        /// <summary>
        /// The same table with NO sort asked for. Without it, "the first row is the newest"
        /// after a successful sort proves nothing - the provider might have returned that
        /// order anyway.
        /// </summary>
        public ComTableSortAttempt Baseline { get; }

        /// <summary>One record per property spelling tried, in the order they were tried.</summary>
        public IReadOnlyList<ComTableSortAttempt> Attempts { get; }
    }

    /// <summary>
    /// One item's received date read three ways, which is what settles whether an Outlook
    /// <c>Table</c> reports date-time values in UTC or in local time.
    /// <para>
    /// All three readings are of ONE item, found by the row's own EntryID, so a difference
    /// between them is a difference in INTERPRETATION and not two different items. Read-only
    /// diagnostic; nothing here reaches the MCP tools, and nothing here carries a subject, a
    /// sender or a body.
    /// </para>
    /// </summary>
    public sealed class ComTableDateKindProbe
    {
        /// <summary>Creates a reading.</summary>
        public ComTableDateKindProbe(
            string storeDisplayName,
            string folderName,
            int rowsExamined,
            string? entryId,
            DateTime? tableRawValue,
            string tableRawKind,
            DateTime? tableThroughSharedHelper,
            DateTime? itemRawValue,
            string itemRawKind,
            DateTime? itemThroughSharedHelper,
            int localOffsetMinutes,
            string? error)
        {
            StoreDisplayName = storeDisplayName;
            FolderName = folderName;
            RowsExamined = rowsExamined;
            EntryId = entryId;
            TableRawValue = tableRawValue;
            TableRawKind = tableRawKind;
            TableThroughSharedHelper = tableThroughSharedHelper;
            ItemRawValue = itemRawValue;
            ItemRawKind = itemRawKind;
            ItemThroughSharedHelper = itemThroughSharedHelper;
            LocalOffsetMinutes = localOffsetMinutes;
            Error = error;
        }

        /// <summary>A reading that could not be taken, carrying the reason instead.</summary>
        public static ComTableDateKindProbe Failed(
            string storeDisplayName, string folderName, int rowsExamined, string error)
        {
            return new ComTableDateKindProbe(
                storeDisplayName, folderName, rowsExamined, null, null, "none", null, null, "none", null, 0, error);
        }

        /// <summary>Store the probed folder lives in.</summary>
        public string StoreDisplayName { get; }

        /// <summary>Leaf name of the probed folder.</summary>
        public string FolderName { get; }

        /// <summary>Rows read before one carried both an EntryID and a date.</summary>
        public int RowsExamined { get; }

        /// <summary>EntryID of the item all three readings describe, or null when none was read.</summary>
        public string? EntryId { get; }

        /// <summary>
        /// The date column's value exactly as COM handed it over, with no conversion at all.
        /// This is the number the whole question is about.
        /// </summary>
        public DateTime? TableRawValue { get; }

        /// <summary>
        /// The <see cref="DateTimeKind"/> COM gave that value. Expected to be
        /// <c>Unspecified</c>; anything else would mean the marshaller is saying more than
        /// this repository has assumed it says, which would itself settle the question.
        /// </summary>
        public string TableRawKind { get; }

        /// <summary>The same value through <c>ComDateValue.FromTableValue</c>, which is what ships.</summary>
        public DateTime? TableThroughSharedHelper { get; }

        /// <summary>
        /// <c>MailItem.ReceivedTime</c> off the OPENED item, unconverted. The object model is
        /// documented to return local wall time, so this is the reference the table value is
        /// judged against.
        /// </summary>
        public DateTime? ItemRawValue { get; }

        /// <summary>The <see cref="DateTimeKind"/> COM gave the item's value.</summary>
        public string ItemRawKind { get; }

        /// <summary>The item's value through <c>ComDateValue.FromItemValue</c>.</summary>
        public DateTime? ItemThroughSharedHelper { get; }

        /// <summary>
        /// This machine's UTC offset in minutes AT the probed instant, so the comparison
        /// accounts for daylight saving rather than for today's offset. Zero makes the run
        /// inconclusive: on a UTC machine both readings agree and neither is tested.
        /// </summary>
        public int LocalOffsetMinutes { get; }

        /// <summary>Why no reading could be taken, or null when one was.</summary>
        public string? Error { get; }
    }

    /// <summary>Result of one exhaustive folder/date-bounded COM scan (COM-free data).</summary>
    public sealed class ComExhaustiveResult
    {
        /// <summary>Creates an exhaustive scan result.</summary>
        public ComExhaustiveResult(
            IReadOnlyList<ComMailBrief> items,
            int foldersScanned,
            int foldersSkipped,
            string engine,
            bool instantSearchEnabled,
            bool truncated,
            bool timedOut,
            int rowsDropped = 0,
            int rowsUnreadable = 0,
            bool depthLimitReached = false,
            string stopReason = ComScanStopReasons.Complete,
            ComScanPosition? position = null,
            int treeChangedFoldersAdded = 0,
            int treeChangedFoldersMissing = 0,
            bool cursorFolderMissing = false,
            bool resumedUnsorted = false,
            bool resumePositionLost = false,
            bool dedupCapacityReached = false)
        {
            Items = items;
            FoldersScanned = foldersScanned;
            FoldersSkipped = foldersSkipped;
            Engine = engine;
            InstantSearchEnabled = instantSearchEnabled;
            Truncated = truncated;
            TimedOut = timedOut;
            RowsDropped = rowsDropped;
            RowsUnreadable = rowsUnreadable;
            DepthLimitReached = depthLimitReached;
            StopReason = stopReason;
            Position = position;
            TreeChangedFoldersAdded = treeChangedFoldersAdded;
            TreeChangedFoldersMissing = treeChangedFoldersMissing;
            CursorFolderMissing = cursorFolderMissing;
            ResumedUnsorted = resumedUnsorted;
            ResumePositionLost = resumePositionLost;
            DedupCapacityReached = dedupCapacityReached;
        }

        /// <summary>Matched mail items with their REAL EntryIDs.</summary>
        public IReadOnlyList<ComMailBrief> Items { get; }

        /// <summary>Folders the scan filtered (mail folders in scope).</summary>
        public int FoldersScanned { get; }

        /// <summary>Folders where both filter engines failed.</summary>
        public int FoldersSkipped { get; }

        /// <summary>
        /// "ci_phrasematch", "like", or "ci_phrasematch+like" (per-folder downgrades). "ci_phrasematch" only when a
        /// ci_phrasematch clause ran - a whole-word term on a store with Instant Search - so prefix terms alone, or no
        /// terms, read "like" (2026-12-15, Docs/completeness-gaps.md F6).
        /// </summary>
        public string Engine { get; }

        /// <summary>Store.IsInstantSearchEnabled as reported by Outlook.</summary>
        public bool InstantSearchEnabled { get; }

        /// <summary>True when the result cap cut the scan short.</summary>
        public bool Truncated { get; }

        /// <summary>True when the time budget cut the scan short.</summary>
        public bool TimedOut { get; }

        /// <summary>
        /// Rows the scan examined and did not admit, for any reason: no usable EntryID
        /// column, the item would not open, its <c>Class</c> would not read, or its class
        /// was not mail. Never counted before (gap F5), so a scan that lost rows was
        /// indistinguishable from one that found nothing.
        /// </summary>
        public int RowsDropped { get; }

        /// <summary>
        /// The FAILURE subset of <see cref="RowsDropped"/> - everything except the
        /// deliberate item-class filter. This is the number that makes a scan partial; the
        /// class filter is the mode working as designed.
        /// </summary>
        public int RowsUnreadable { get; }

        /// <summary>
        /// True when the walk refused at least one subtree for being deeper than
        /// <c>OutlookComSession.FolderWalkDepthGuard</c>, so those folders were never
        /// filtered (gap F4). The guard exists because an unbounded recursion over a cyclic
        /// folder graph is a <c>StackOverflowException</c> that no <c>catch</c> can reach and
        /// that ends the COM host process; the FLAG exists because a bound this mode hits
        /// silently would be the completeness defect the mode is chosen to avoid.
        /// </summary>
        public bool DepthLimitReached { get; }

        /// <summary>
        /// Which bound ENDED the walk: one of <see cref="ComScanStopReasons"/>. RECORDED at
        /// the moment the walk stops, never derived afterwards from
        /// <see cref="Truncated"/> / <see cref="TimedOut"/>.
        /// <para>
        /// Both of those can be true at once and their remedies point in different
        /// directions - a budget stop means "keep resuming, there is no cheaper route", a cap
        /// stop means "keep resuming, or narrow, and narrowing is cheaper" - so deriving the
        /// reason would guess wrong roughly half the time it matters. And
        /// <see cref="DepthLimitReached"/> never stops the walk at all, so it can never be a
        /// stop reason however true it is.
        /// </para>
        /// </summary>
        public string StopReason { get; }

        /// <summary>Where to carry on, or null when the walk covered its whole scope.</summary>
        public ComScanPosition? Position { get; }

        /// <summary>
        /// Folders found in scope on this page that the chain had not finished and had not
        /// seen: added, moved, or renamed into an earlier position. They are SCANNED, never
        /// skipped - the count exists so the caller learns the tree moved under the answer.
        /// </summary>
        public int TreeChangedFoldersAdded { get; }

        /// <summary>
        /// Folders the chain had already finished that are no longer in scope: deleted, or
        /// moved out. Nothing is lost - they were covered - but the tree moved.
        /// </summary>
        public int TreeChangedFoldersMissing { get; }

        /// <summary>
        /// True when the folder the previous page stopped inside was gone. The walk resumes
        /// at the next folder in the stable order rather than throwing, and the folder's
        /// unread remainder is a genuine hole.
        /// </summary>
        public bool CursorFolderMissing { get; }

        /// <summary>True when a folder had to be re-read from the beginning because its table would not sort.</summary>
        public bool ResumedUnsorted { get; }

        /// <summary>True when the ordinal rung's watermark did not match, so the row order had not held.</summary>
        public bool ResumePositionLost { get; }

        /// <summary>True when the per-folder duplicate-suppression set filled, so duplicates may now appear.</summary>
        public bool DedupCapacityReached { get; }
    }

    /// <summary>
    /// The three ways an exhaustive walk can end. One vocabulary, spelled once, because the
    /// value crosses a process boundary as a string and is compared on both sides.
    /// </summary>
    public static class ComScanStopReasons
    {
        /// <summary>The walk covered its whole scope; there is nothing left to resume.</summary>
        public const string Complete = "complete";

        /// <summary>The wall-clock budget stopped it. Resuming is the only route to the rest.</summary>
        public const string TimeBudget = "time_budget";

        /// <summary>The result cap stopped it. Resuming works, and narrowing is cheaper.</summary>
        public const string ResultCap = "result_cap";
    }

    /// <summary>How a derived draft is created from its source mail (v3.MD section 3: threading ONLY via these).</summary>
    public enum ComDerivedDraftKind
    {
        /// <summary>MailItem.Reply() - answer the sender.</summary>
        Reply = 0,

        /// <summary>MailItem.ReplyAll() - answer sender + all recipients.</summary>
        ReplyAll = 1,

        /// <summary>MailItem.Forward() - forward to new recipients.</summary>
        Forward = 2,
    }

    /// <summary>
    /// Identity/threading snapshot of a mail item (COM-free data): where it lives, the
    /// account it would send as, and its conversation linkage. Used for draft results
    /// and for re-open verification of drafts.
    /// </summary>
    public sealed class ComDraftInfo
    {
        /// <summary>Creates a draft-info snapshot (data only).</summary>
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
            bool readReceiptRequested = false)
        {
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

        /// <summary>Real (object-model) EntryID hex string (changes when the item is moved).</summary>
        public string EntryId { get; }

        /// <summary>Containing store display name.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>Containing store's StoreID.</summary>
        public string? StoreId { get; }

        /// <summary>Containing folder display name (localized, e.g. Drafts/Concepten).</summary>
        public string? ParentFolderName { get; }

        /// <summary>Containing folder EntryID (compare against a store's default Drafts folder).</summary>
        public string? ParentFolderEntryId { get; }

        /// <summary>Subject (RE:/FW: prefixes included for derived drafts).</summary>
        public string? Subject { get; }

        /// <summary>SmtpAddress of MailItem.SendUsingAccount (null when Outlook reports none).</summary>
        public string? SendUsingAccountSmtp { get; }

        /// <summary>PR_CONVERSATION_INDEX as the hex string the object model reports; a reply's index EXTENDS its parent's.</summary>
        public string? ConversationIndex { get; }

        /// <summary>Outlook ConversationID.</summary>
        public string? ConversationId { get; }

        /// <summary>To/Cc/Bcc recipients currently on the item.</summary>
        public IReadOnlyList<ComRecipientInfo> Recipients { get; }

        /// <summary>
        /// PR_CONVERSATION_TOPIC (0x0070001F) - the grouping key Outlook falls back to
        /// when a conversation cannot be resolved from the ConversationIndex GUID. Read
        /// through the PropertyAccessor because the object model exposes it read-only.
        /// </summary>
        public string? ConversationTopic { get; }

        /// <summary>OlImportance as reported by the item: 0 low, 1 normal, 2 high (null when unreadable).</summary>
        public int? Importance { get; }

        /// <summary>MailItem.ReadReceiptRequested.</summary>
        public bool ReadReceiptRequested { get; }
    }

    /// <summary>
    /// The agent-authored body of a draft, in exactly one of the two forms the tools
    /// accept (soak fix batch B - B1, v3.MD D45). Plain text is the default and unchanged
    /// path; HTML carries an ALREADY-NORMALIZED fragment (see
    /// <c>HtmlFragmentNormalizer</c>) that is inserted as real markup into the draft
    /// region only. Keeping the two apart in one object means the COM layer never has to
    /// guess whether a string is prose or markup.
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

        /// <summary>Plain-text body (line breaks preserved, everything escaped on the way in).</summary>
        public static ComDraftBody FromText(string text)
        {
            return new ComDraftBody(false, text ?? string.Empty, string.Empty, false, AddIn.DraftWriteOptions.KeepEverything);
        }

        /// <summary>HTML body - the fragment MUST already have passed <c>HtmlFragmentNormalizer</c>.</summary>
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
        public AddIn.DraftWriteOptions Options { get; }

        /// <summary>True when the body is HTML and must be inserted as markup, not as characters.</summary>
        public bool IsHtml { get; }

        /// <summary>The plain text (empty for an HTML body).</summary>
        public string Text { get; }

        /// <summary>The normalized HTML fragment (empty for a plain-text body).</summary>
        public string Html { get; }

        /// <summary>"text" or "html" - reported on the outcome and in the audit line.</summary>
        public string FormatName => IsHtml ? "html" : "text";
    }

    /// <summary>
    /// Optional cross-tool draft settings shared by all four draft creators (soak fix
    /// batch A - A2/A3/A4). Everything here is additive: Cc/Bcc are APPENDED to whatever
    /// Outlook already put on the item (a reply-all's recipient list is never replaced),
    /// the subject override replaces the derived RE:/FW: subject while the original
    /// conversation topic is carried over, and importance / read-receipt are plain item
    /// properties.
    /// </summary>
    public sealed class ComDraftOptions
    {
        /// <summary>Creates a draft-options bundle (all parts optional).</summary>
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
        /// Absolute paths to attach, already existence/readability-validated PRE-COM by
        /// <c>DraftAttachments.Validate</c> (D46/C3) - the STA side only adds them.
        /// </summary>
        public IReadOnlyList<string> AttachmentPaths { get; }

        /// <summary>Addresses APPENDED as Cc.</summary>
        public IReadOnlyList<string> CcRecipients { get; }

        /// <summary>Addresses APPENDED as Bcc.</summary>
        public IReadOnlyList<string> BccRecipients { get; }

        /// <summary>Replacement subject (derived drafts; null keeps Outlook's RE:/FW: subject).</summary>
        public string? SubjectOverride { get; }

        /// <summary>OlImportance: 0 low, 1 normal, 2 high (null leaves Outlook's default).</summary>
        public int? Importance { get; }

        /// <summary>Whether to request a read receipt (null leaves the account default).</summary>
        public bool? RequestReadReceipt { get; }
    }

    /// <summary>
    /// The draft tools' signature request, across the process boundary (soak fix D37, Q157 (a)):
    /// a named signature to put in the _MailAutoSig region by the WordEditor bookmark dance (the
    /// add-in's proven pattern), or - with <see cref="None"/> - no signature at all, which on
    /// update_draft removes the region. Null (no object) is the sending account's effective default,
    /// decided in the COM host where the account and the running profile are known.
    /// </summary>
    public sealed class ComSignatureOverride
    {
        /// <summary>Creates a request.</summary>
        public ComSignatureOverride(string name, string filePath, bool none = false)
        {
            Name = name;
            FilePath = filePath;
            None = none;
        }

        /// <summary>signature="none": no signature, and on update_draft the draft's own removed.</summary>
        public static ComSignatureOverride NoSignature()
        {
            return new ComSignatureOverride(AddIn.SignatureRequest.NoSignatureKeyword, string.Empty, none: true);
        }

        /// <summary>Signature name (for reporting/audit); "none" for <see cref="None"/>.</summary>
        public string Name { get; }

        /// <summary>Signature file to insert (.htm preferred - Word converts and embeds its images natively); empty for <see cref="None"/>.</summary>
        public string FilePath { get; }

        /// <summary>True for signature="none".</summary>
        public bool None { get; }
    }

    /// <summary>
    /// Which signature a draft got and why (Q155 (c), Q157 (a)) - the COM host's decision, carried
    /// back for the draft result. Content-free apart from signature, profile and account names.
    /// </summary>
    public sealed class ComSignatureOutcome
    {
        /// <summary>Creates the outcome.</summary>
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

        /// <summary>The signature that went in, or null.</summary>
        public string? Name { get; }

        /// <summary>requested | accountDefault | none (policyDefault is gone since 2026-11-18: Outlook was measured not to use one).</summary>
        public string Source { get; }

        /// <summary>Why, in one sentence.</summary>
        public string Reason { get; }

        /// <summary>The profile whose defaults decided it.</summary>
        public string? Profile { get; }

        /// <summary>The sending account's own default, when the draft got something else.</summary>
        public string? Suggestion { get; }

        /// <summary>Why the suggestion.</summary>
        public string? SuggestionReason { get; }

        /// <summary>update_draft with "none": whether a signature region was there to remove.</summary>
        public bool? Removed { get; }

        /// <summary>The outcome of a decision.</summary>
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
    /// What a REPEAT of an interrupted <c>update_draft</c> needs in order to finish the
    /// first attempt rather than perform it a second time.
    /// <para>
    /// <b>Why this has to cross the process boundary at all.</b> One contract method is
    /// not one COM call: <c>TryUpdateDraft</c> is roughly twenty sequential cross-process
    /// calls with no transaction around them, and the deadline kill terminates the COM
    /// host between two of them far more often than inside one. The child that died
    /// reported nothing, so the only thing a second attempt can rely on is what was
    /// written down BEFORE the first attempt started - in the parent, which survives the
    /// kill - plus what it can see on the draft now.
    /// </para>
    /// <para>
    /// <b>Both fields are a PRE-IMAGE, not a progress log.</b> Progress cannot be
    /// recorded: only the dying process knew it. What is recorded instead is the state the
    /// draft was in before anything was applied, which is enough to compute the remaining
    /// work from the draft's current state - and enough to repair the one field a partial
    /// attempt DESTROYS. Assigning <c>Subject</c> makes Outlook regenerate
    /// PR_CONVERSATION_INDEX, so a second attempt that captured the index live would
    /// capture the regenerated one and "restore" it over itself; the original is only
    /// still knowable because it was written down first.
    /// </para>
    /// <para>
    /// Absent (null) means an ordinary first attempt, and every step then behaves exactly
    /// as it always has.
    /// </para>
    /// </summary>
    public sealed class ComDraftUpdateResume
    {
        /// <summary>Creates a resume record.</summary>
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
        /// Attachment file names the draft carried before the first attempt, in index
        /// order. It is what lets a repeat tell "this file is already on because attempt
        /// one put it there" from "the draft always had one by that name", which by name
        /// alone is indistinguishable.
        /// </summary>
        public IReadOnlyList<string> AttachmentNamesBefore { get; }

        /// <summary>PR_CONVERSATION_INDEX as it was BEFORE the first attempt, so a repeat restores the thread rather than the regenerated value.</summary>
        public string? ConversationIndex { get; }

        /// <summary>PR_CONVERSATION_TOPIC as it was BEFORE the first attempt, for the same reason.</summary>
        public string? ConversationTopic { get; }

        /// <summary>
        /// The conversation index to restore after a subject change: the RECORDED one when
        /// this call is a repeat, the live one otherwise.
        /// <para>
        /// A named method rather than a <c>??</c> inside the COM sequence, because the wrong
        /// order here is invisible. Assigning Subject regenerates the index, so a repeat that
        /// preferred the live value would faithfully restore the value the interrupted
        /// attempt had already destroyed, report <c>conversationTopicPreserved: true</c>, and
        /// leave the draft out of its thread.
        /// </para>
        /// </summary>
        public static string? ThreadIndexFor(ComDraftUpdateResume? resume, string? live)
        {
            return resume?.ConversationIndex ?? live;
        }

        /// <summary>The conversation topic to restore, chosen on the same rule and for the same reason.</summary>
        public static string? ThreadTopicFor(ComDraftUpdateResume? resume, string? live)
        {
            return resume?.ConversationTopic ?? live;
        }
    }

    /// <summary>Result of one draft-creation operation (COM-free data).</summary>
    public sealed class ComDraftCreateResult
    {
        /// <summary>Creates a draft-creation result.</summary>
        public ComDraftCreateResult(
            ComDraftInfo draft,
            bool accountResolved,
            bool signatureInjected,
            long bodyTextCharsBeforeSignature,
            long bodyTextCharsAfterSignature,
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
            ComSignatureOutcome? signatureOutcome = null)
        {
            SignatureOutcome = signatureOutcome;
            ComposeSurfacePromoted = composeSurfacePromoted;
            ComposeSurfaceError = composeSurfaceError;
            Attachments = attachments ?? Array.Empty<ComAttachmentInfo>();
            Draft = draft;
            AccountResolved = accountResolved;
            SignatureInjected = signatureInjected;
            BodyTextCharsBeforeSignature = bodyTextCharsBeforeSignature;
            BodyTextCharsAfterSignature = bodyTextCharsAfterSignature;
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

        /// <summary>
        /// Attachments read back from the SAVED item (D46/C3) - a real round trip, not an
        /// echo of the requested paths, so what the agent is told is what Outlook holds.
        /// </summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>The created draft (EntryID is final - post-move when a move happened).</summary>
        public ComDraftInfo Draft { get; }

        /// <summary>True when SendUsingAccount was pinned from a matched Account OBJECT (v3.MD section 3).</summary>
        public bool AccountResolved { get; }

        /// <summary>
        /// True when a DEFAULT signature went in: the body's TEXT grew across the re-opened item's
        /// GetInspector touch (Outlook injected one itself - text-based: template HTML expansion
        /// without a signature adds markup but no text), or OutlookAI inserted the effective default
        /// because Outlook did not (since the 2026-10-04 crash fix, the usual case).
        /// </summary>
        public bool SignatureInjected { get; }

        /// <summary>Which signature went in and why (null from a COM host older than Q157).</summary>
        public ComSignatureOutcome? SignatureOutcome { get; }

        /// <summary>Non-whitespace body text chars before the GetInspector touch.</summary>
        public long BodyTextCharsBeforeSignature { get; }

        /// <summary>Non-whitespace body text chars after the GetInspector touch.</summary>
        public long BodyTextCharsAfterSignature { get; }

        /// <summary>True when Save() landed the draft elsewhere and it was moved to the target Drafts folder.</summary>
        public bool MovedToDrafts { get; }

        /// <summary>Folder name Save() initially landed in (fact-finding; equals the final folder when no move happened).</summary>
        public string? InitialSaveFolderName { get; }

        /// <summary>True when the draft was opened in an Inspector window (D4 default).</summary>
        public bool Displayed { get; }

        /// <summary>The signature chosen for the draft - the caller's or the effective default (null = none).</summary>
        public string? SignatureOverrideName { get; }

        /// <summary>
        /// True when the chosen signature was inserted (Word bookmark dance completed). On false the draft
        /// carries NO signature: since the 2026-10-04 crash fix nothing else puts one in.
        /// </summary>
        public bool SignatureOverrideApplied { get; }

        /// <summary>Content-free failure reason when the chosen signature could not be applied.</summary>
        public string? SignatureOverrideError { get; }

        /// <summary>
        /// True when the agent body was placed through the held Inspector's WordEditor
        /// (the _MailAutoSig anchoring the add-in has proven), false when the composition
        /// fell back to the single wholesale HTMLBody assignment.
        /// </summary>
        public bool BodyPlacedViaWordEditor { get; }

        /// <summary>
        /// D49: true when the Word editor only became available because the compose surface
        /// was promoted invisibly (Outlook was window-less). Reported so headless
        /// composition is observable rather than merely assumed to work.
        /// </summary>
        public bool ComposeSurfacePromoted { get; }

        /// <summary>
        /// D49: content-free reason the Word compose surface could not be obtained, set
        /// WHENEVER the composition fell back to the HTMLBody splice - never gated on a
        /// signature override having been requested, because the fallback degrades the
        /// draft either way and a degradation the caller cannot see is the D48 defect.
        /// </summary>
        public string? ComposeSurfaceError { get; }

        /// <summary>Addresses Outlook could not resolve against the address book (never silently dropped).</summary>
        public IReadOnlyList<string> UnresolvedRecipients { get; }

        /// <summary>
        /// Only set when the caller overrode a derived draft's subject: whether the
        /// original conversation topic could be carried over to the draft.
        /// </summary>
        public bool? ConversationTopicPreserved { get; }
    }

    /// <summary>
    /// Sendable-state snapshot of a mail item for the send tool (Phase 5, v3.MD D4;
    /// Q257): where the item lives, whether it is still unsent, its recipients and
    /// plain-text body (hash input - never logged), and the account whose delivery
    /// store contains it (= the identity a send would use; null when no profile account
    /// delivers into that store, e.g. delegate caches).
    /// </summary>
    public sealed class ComSendableDraftState
    {
        /// <summary>Creates the snapshot (data only).</summary>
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
            string? bodyHtmlDigest = null)
        {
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
        /// Attachments currently on the draft - a content-hash input since D46, so a file
        /// added or removed after a confirm code was given makes that code no longer fit.
        /// </summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>
        /// SHA-256 of the stored HTML body (content-hash input since D46: a markup-only
        /// edit leaves the plain text identical, so the text alone cannot see it). Null
        /// when the item has no readable HTML body.
        /// </summary>
        public string? BodyHtmlDigest { get; }

        /// <summary>Real EntryID as the object model reports it.</summary>
        public string EntryId { get; }

        /// <summary>Containing store's StoreID.</summary>
        public string? StoreId { get; }

        /// <summary>Containing store display name.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>Containing folder display name (localized).</summary>
        public string? ParentFolderName { get; }

        /// <summary>Subject.</summary>
        public string? Subject { get; }

        /// <summary>MailItem.Sent - true means this is NOT a sendable draft.</summary>
        public bool IsSent { get; }

        /// <summary>Plain-text body (content-hash input; kept out of every log/output).</summary>
        public string? BodyText { get; }

        /// <summary>SmtpAddress of the account delivering into this store (the send identity), or null.</summary>
        public string? ResolvedAccountSmtp { get; }

        /// <summary>To/Cc/Bcc recipients currently on the item.</summary>
        public IReadOnlyList<ComRecipientInfo> Recipients { get; }
    }

    /// <summary>
    /// Result of one EXECUTED send (Phase 5). All fields are captured BEFORE
    /// <c>Send()</c> - a sent item gets a new EntryID in Sent Items, so
    /// <see cref="EntryIdAtSend"/> stops resolving after the transport accepts it.
    /// </summary>
    public sealed class ComSendResult
    {
        /// <summary>Creates the result (data only).</summary>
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

        /// <summary>Draft EntryID at the moment Send() was invoked (invalid afterwards).</summary>
        public string EntryIdAtSend { get; }

        /// <summary>Store the draft lived in.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>
        /// SmtpAddress the mail went out as - pinned via the PROPERTYPUTREF accessor and
        /// getter-verified IN-SESSION immediately before Send() (Phase-4 footgun: a
        /// dynamic assignment silently no-ops and the DEFAULT account would send).
        /// </summary>
        public string AccountSmtp { get; }

        /// <summary>SentOnBehalfOfName applied to the outgoing mail (send-as), when requested.</summary>
        public string? SentOnBehalfOfName { get; }

        /// <summary>Subject of the sent mail.</summary>
        public string? Subject { get; }

        /// <summary>Recipients the mail went to.</summary>
        public IReadOnlyList<ComRecipientInfo> Recipients { get; }
    }

    /// <summary>Identity of a store's default folder (COM-free data).</summary>
    public sealed class ComDefaultFolderInfo
    {
        /// <summary>Creates a default-folder snapshot.</summary>
        public ComDefaultFolderInfo(string entryId, string name)
        {
            EntryId = entryId;
            Name = name;
        }

        /// <summary>Folder EntryID.</summary>
        public string EntryId { get; }

        /// <summary>Folder display name (localized).</summary>
        public string Name { get; }
    }

    /// <summary>
    /// A store's designated Archive folder (D39) - the folder Outlook's own Archive
    /// action (Backspace), mobile swipe-archive and OWA use. COM-free data.
    /// </summary>
    public sealed class ComArchiveFolderInfo
    {
        /// <summary>Creates an archive-folder snapshot.</summary>
        public ComArchiveFolderInfo(string storeDisplayName, string storeId, string entryId, string name, string storeRelativePath, string via)
        {
            StoreDisplayName = storeDisplayName;
            StoreId = storeId;
            EntryId = entryId;
            Name = name;
            StoreRelativePath = storeRelativePath;
            Via = via;
        }

        /// <summary>Store the archive folder belongs to.</summary>
        public string StoreDisplayName { get; }

        /// <summary>StoreID for direct folder/item opens.</summary>
        public string StoreId { get; }

        /// <summary>Archive folder EntryID.</summary>
        public string EntryId { get; }

        /// <summary>Folder display name (localized - e.g. "Archive" or "Archiveren"; resolved, never guessed).</summary>
        public string Name { get; }

        /// <summary>Store-relative folder path (list_folders convention).</summary>
        public string StoreRelativePath { get; }

        /// <summary>
        /// Resolution mechanism: "outlookDefaultFolder" (GetDefaultFolder 39),
        /// "storeArchiveProperty" (PR_IPM_ARCHIVE_ENTRYID on the store object),
        /// "inboxArchiveProperty" (PR_IPM_ARCHIVE_ENTRYID on the Inbox),
        /// "inboxAdditionalRenEntryIdsEx" (block 0x800F of the Inbox's PR_ADDITIONAL_REN_ENTRYIDS_EX,
        /// where Outlook records the Archive folder it made on a PST - measured 2026-10-03) or
        /// "rootArchiveProperty" (PR_IPM_ARCHIVE_ENTRYID on the store's true root folder). The last
        /// four are how a read-only lookup finds a non-Exchange store's Archive folder without asking
        /// Outlook for it.
        /// </summary>
        public string Via { get; }
    }

    /// <summary>
    /// Result of one item move (D39). EntryIDs CHANGE on any move: <see cref="OldEntryId"/>
    /// stops resolving, <see cref="NewEntryId"/> is the item's new identity, and
    /// <see cref="FromFolderPath"/> is the undo address (move back = move
    /// NewEntryId to FromFolderPath). COM-free data.
    /// </summary>
    public sealed class ComMoveItemResult
    {
        /// <summary>Creates a move result.</summary>
        public ComMoveItemResult(
            string oldEntryId,
            string newEntryId,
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

        /// <summary>EntryID before the move (stale from now on).</summary>
        public string OldEntryId { get; }

        /// <summary>EntryID after the move (the item's current identity).</summary>
        public string NewEntryId { get; }

        /// <summary>Store the item lives in (moves are same-store in v1).</summary>
        public string StoreDisplayName { get; }

        /// <summary>Store-relative path of the folder the item came FROM (undo address).</summary>
        public string FromFolderPath { get; }

        /// <summary>Store-relative path of the folder the item is in now.</summary>
        public string ToFolderPath { get; }

        /// <summary>Store-relative paths of folders created for this move (create_folder=true), outermost first.</summary>
        public IReadOnlyList<string> CreatedFolderPaths { get; }

        /// <summary><c>Folder.EntryID</c> of the folder the item came FROM - the undo address; null when it would not read.</summary>
        public string? FromFolderEntryId { get; }

        /// <summary><c>Folder.EntryID</c> of the folder the item is in now; null when it would not read.</summary>
        public string? ToFolderEntryId { get; }
    }

    /// <summary>
    /// One store's share of a sweep's folder counters.
    /// <para>
    /// The swept-folder LIST has always been attributable (its entries are
    /// <c>store/path</c>), the counters were not - and a cached all-stores sweep may serve
    /// a store-scoped search (SweepCache), which then reported another store's unreadable
    /// folder as this search's coverage gap. Since those counters drive the coverage codes
    /// they also drive <c>degraded</c>, the one field the search tool tells an agent to
    /// relay, so the mis-attribution was visible to the user.
    /// </para>
    /// </summary>
    public sealed class ComStoreSweepCounters
    {
        /// <summary>Creates one store's counters.</summary>
        public ComStoreSweepCounters(
            string storeDisplayName,
            int foldersSwept,
            int foldersSkipped,
            int foldersFailed,
            int foldersAbsent,
            int rowsUnreadable = 0)
        {
            StoreDisplayName = storeDisplayName;
            FoldersSwept = foldersSwept;
            FoldersSkipped = foldersSkipped;
            FoldersFailed = foldersFailed;
            FoldersAbsent = foldersAbsent;
            RowsUnreadable = rowsUnreadable;
        }

        /// <summary>The store these counters belong to.</summary>
        public string StoreDisplayName { get; }

        /// <summary>Folders of this store that were swept.</summary>
        public int FoldersSwept { get; }

        /// <summary>Folders of this store that could not be resolved or enumerated.</summary>
        public int FoldersSkipped { get; }

        /// <summary>Folders of this store whose item enumeration failed.</summary>
        public int FoldersFailed { get; }

        /// <summary>Default folders this store does not have at all.</summary>
        public int FoldersAbsent { get; }

        /// <summary>
        /// Rows in this store's swept folders that could not be turned into items. A hole
        /// INSIDE a folder that was successfully enumerated, so no folder counter here can
        /// express it (gap H1).
        /// </summary>
        public int RowsUnreadable { get; }
    }

    /// <summary>Result of one gap sweep (COM-free data).</summary>
    public sealed class ComSweepResult
    {
        /// <summary>Creates a sweep result.</summary>
        public ComSweepResult(
            IReadOnlyList<ComMailBrief> items,
            int foldersSwept,
            int foldersSkipped,
            IReadOnlyList<string>? sweptFolders = null,
            int foldersFailed = 0,
            IReadOnlyList<string>? itemCappedFolders = null,
            bool folderCapReached = false,
            bool depthLimitReached = false,
            bool timeBudgetExceeded = false,
            int foldersAbsent = 0,
            IReadOnlyList<ComStoreSweepCounters>? perStore = null,
            int rowsUnreadable = 0,
            int storesUnnamed = 0,
            IReadOnlyList<string>? itemCappedFoldersUnsorted = null,
            int bodiesTruncated = 0,
            bool bodyBudgetExhausted = false,
            bool sweepBudgetExpired = false,
            int sortRefusedFolders = 0,
            IReadOnlyList<string>? storesUnopened = null)
        {
            StoresUnopened = storesUnopened ?? Array.Empty<string>();
            SortRefusedFolders = sortRefusedFolders;
            SweepBudgetExpired = sweepBudgetExpired;
            BodiesTruncated = bodiesTruncated;
            BodyBudgetExhausted = bodyBudgetExhausted;
            Items = items;
            FoldersSwept = foldersSwept;
            FoldersSkipped = foldersSkipped;
            SweptFolders = sweptFolders ?? Array.Empty<string>();
            FoldersFailed = foldersFailed;
            ItemCappedFolders = itemCappedFolders ?? Array.Empty<string>();
            FolderCapReached = folderCapReached;
            DepthLimitReached = depthLimitReached;
            TimeBudgetExceeded = timeBudgetExceeded;
            FoldersAbsent = foldersAbsent;
            PerStore = perStore ?? Array.Empty<ComStoreSweepCounters>();
            RowsUnreadable = rowsUnreadable;
            StoresUnnamed = storesUnnamed;
            ItemCappedFoldersUnsorted = itemCappedFoldersUnsorted ?? Array.Empty<string>();
        }

        /// <summary>
        /// Folders where the sweep added the received-date COLUMN successfully and
        /// <c>Table.Sort</c> then threw anyway. A pure diagnostic: it raises no coverage
        /// code, changes no advice and never degrades an answer.
        /// <para>
        /// It is here to settle, from a real sweep rather than from a probe, why the sweep's
        /// sort has been observed not to apply. Microsoft documents that a sort property may
        /// be referenced "by their explicit string names only; cannot reference properties by
        /// their namespaces", and the shipped call passes a namespace. If that is the cause,
        /// this number equals the number of folders swept on EVERY store and every profile;
        /// if the provider is at fault it varies by store. Until 2026-08-19 one <c>catch</c>
        /// wrapped the column add and the sort together, so the two failures were
        /// indistinguishable and no telemetry could tell them apart.
        /// </para>
        /// </summary>
        public int SortRefusedFolders { get; }

        /// <summary>
        /// Stores this sweep reached whose display name Outlook would not report, so they
        /// were swept under a <see cref="StoreNaming"/> label (gap G2).
        /// <para>
        /// Before the label existed, such a store was abandoned at the name read: its four
        /// default folders were added to <see cref="FoldersSkipped"/> and to no per-store
        /// bucket, so an unscoped search lost that store's fresh mail entirely and the only
        /// trace was four skips nobody could attribute. It is swept now, which is the
        /// coverage half; this counter is the reporting half, because a store the caller
        /// cannot NAME is one it cannot scope a follow-up search to.
        /// </para>
        /// </summary>
        public int StoresUnnamed { get; }

        /// <summary>
        /// The stores an all-stores sweep could not sweep because they would not open (question 243), each as its
        /// <see cref="StoreNaming"/> label, a colon and what it answered in words. Their default folders are in
        /// <see cref="FoldersSkipped"/> and in a <see cref="PerStore"/> entry under the label, so the coverage
        /// arithmetic still adds up; this list is what lets the answer say which store and why. A scoped sweep
        /// leaves such a store alone, as it leaves an unnamed one, and lists none.
        /// </summary>
        public IReadOnlyList<string> StoresUnopened { get; }

        /// <summary>
        /// Items whose <see cref="ComMailBrief.Body"/> was cut to keep this answer inside the
        /// frame the COM host can send. The whole-sweep total; the per-item flag is
        /// <see cref="ComMailBrief.BodyTruncated"/> and it is the one that can be attributed.
        /// <para>
        /// Deliberately NOT attributed per store, unlike every counter beside it. The budget
        /// is spent against ONE frame carrying every store the sweep visited, so an item cut
        /// in store B was cut because store A's mail was already in the frame - the loss has
        /// no single owner. What IS attributable is the per-item flag, and the payload's
        /// store-scoped counters are built from that instead
        /// (<c>MailService.RunGapSweep</c>).
        /// </para>
        /// </summary>
        public int BodiesTruncated { get; }

        /// <summary>
        /// True when the whole-sweep body budget ran out, so items swept AFTER that point
        /// carry little or none of their body. Distinct from the per-item ceiling, which cuts
        /// one enormous mail and leaves every other item whole.
        /// <para>
        /// It is a separate fact because the remedies differ: a per-item cut means one mail is
        /// bigger than the sweep will move and the remedy is to read that mail, while an
        /// exhausted budget means the sweep as a whole carried more text than a frame holds
        /// and the remedy is a narrower window, store or folder.
        /// </para>
        /// </summary>
        public bool BodyBudgetExhausted { get; }

        /// <summary>Items received/sent at or after the sweep start.</summary>
        public IReadOnlyList<ComMailBrief> Items { get; }

        /// <summary>Folders that were swept.</summary>
        public int FoldersSwept { get; }

        /// <summary>
        /// Folders that could not be resolved or enumerated (or fell past the folder cap) -
        /// every one of them a coverage hole. A default folder the store simply does not
        /// HAVE is not one of these; it is counted in <see cref="FoldersAbsent"/>.
        /// </summary>
        public int FoldersSkipped { get; }

        /// <summary>
        /// Default folders the stores in scope do not have at all (a data file with no Junk
        /// Email, say). Reported so the arithmetic stays checkable -
        /// <c>FoldersSwept + FoldersSkipped + FoldersAbsent</c> covers the whole folder set
        /// the sweep set out to walk - and NOT as a coverage hole: nothing can arrive in a
        /// folder that does not exist, so absence hides no mail. Always 0 for a
        /// folder-scoped sweep, which is asked for a NAMED folder and reports one that does
        /// not resolve as skipped.
        /// </summary>
        public int FoldersAbsent { get; }

        /// <summary>
        /// The swept folders as <c>store/store-relative path</c>, so a caller can report
        /// exactly what the freshness sweep covered (soak fix 13).
        /// </summary>
        public IReadOnlyList<string> SweptFolders { get; }

        /// <summary>
        /// The same counters attributed per store, so a search scoped to one store can
        /// report ITS coverage instead of the whole sweep's.
        /// <para>
        /// One entry per store the sweep actually visited; empty only when it visited none.
        /// The scalar counters above stay whole-sweep totals - they are what an unscoped
        /// search reports - and the two agree by construction except for a store whose very
        /// DisplayName could not be read: those skips belong to no nameable store, so they
        /// count in the total and in no entry here.
        /// </para>
        /// </summary>
        public IReadOnlyList<ComStoreSweepCounters> PerStore { get; }

        /// <summary>
        /// Folders whose item enumeration FAILED through COM. Before soak fix 15 such a
        /// folder was counted as successfully swept with zero rows, which reported a hole
        /// in freshness coverage as full coverage.
        /// </summary>
        public int FoldersFailed { get; }

        /// <summary>
        /// Table rows the sweep could not turn into items, over the whole sweep: the row
        /// carried no usable EntryID column, or <c>GetItemFromID</c> refused to open it.
        /// The per-store split is on <see cref="PerStore"/>.
        /// <para>
        /// A row-level counter is the only thing that can report this. Such a row was
        /// skipped AND did not count toward the per-folder cap, so a folder where every row
        /// failed came back as a COMPLETE sweep with zero items and was counted in
        /// <see cref="FoldersSwept"/> - full coverage, having produced nothing (gap H1).
        /// </para>
        /// </summary>
        public int RowsUnreadable { get; }

        /// <summary>
        /// Folders where the per-folder item cap cut the sweep short - the cap is applied
        /// newest-first, so the OLDEST items in the freshness window are the ones that
        /// vanish. Named so the caller can say which coverage is partial (section-12
        /// no-silent-caps discipline).
        /// <para>
        /// "Newest-first" holds only for the folders NOT in
        /// <see cref="ItemCappedFoldersUnsorted"/>; this list stays the complete set of
        /// capped folders, and the subset is what splits the claim from the exception.
        /// </para>
        /// </summary>
        public IReadOnlyList<string> ItemCappedFolders { get; }

        /// <summary>
        /// The subset of <see cref="ItemCappedFolders"/> whose table Outlook refused to sort
        /// by received time, so the cap kept an ARBITRARY slice of the window instead of its
        /// newest end (gap H2).
        /// <para>
        /// The sort failure alone was already survivable and was treated as such - an
        /// unsorted sweep still reads the whole window, and only the cap can turn the order
        /// into a loss. What did not survive it was the SENTENCE the cap emits, which tells
        /// the caller the oldest mail in the window is the part that is missing. Over an
        /// unsorted folder that is not merely imprecise, it points at the wrong mail: the
        /// hole is arbitrary, so narrowing with 'after' recovers no particular item and the
        /// caller cannot reason about what it did not get.
        /// </para>
        /// <para>
        /// Empty on every healthy sweep, which is why it is a SUBSET rather than a flag on
        /// the sweep: one folder in a store may refuse the sort while its siblings sort
        /// fine, and a whole-sweep boolean would then either overstate the damage or hide it.
        /// </para>
        /// </summary>
        public IReadOnlyList<string> ItemCappedFoldersUnsorted { get; }

        /// <summary>
        /// True when the scoped sweep's FOLDER cap stopped the subtree walk, so folders
        /// below the cut-off were never visited (and are therefore not even counted in
        /// <see cref="FoldersSkipped"/> beyond the first refusal).
        /// </summary>
        public bool FolderCapReached { get; }

        /// <summary>
        /// True when the scoped sweep's subtree walk refused a folder deeper than
        /// <c>OutlookComSession.FolderWalkDepthGuard</c>. A real tree is a handful of
        /// levels deep, so this means the tree is pathological (or cyclic) - and the
        /// guard is what keeps a recursive walk from taking the process down with an
        /// uncatchable StackOverflowException.
        /// </summary>
        public bool DepthLimitReached { get; }

        /// <summary>
        /// True when the scoped sweep's subtree walk ran out of
        /// <c>OutlookComSession.ScopedSweepTimeBudgetMs</c>, so the folders it had not
        /// reached yet were never swept. Reported for the same reason as
        /// <see cref="FolderCapReached"/>: a bound that stops the walk must never be
        /// invisible (section-12 no-silent-caps discipline).
        /// </summary>
        public bool TimeBudgetExceeded { get; }

        /// <summary>
        /// True when the WHOLE sweep's own soft budget ran out, so it stopped at a store or
        /// folder boundary and the folders it had not reached were never swept.
        /// <para>
        /// A separate fact from <see cref="TimeBudgetExceeded"/>, which belongs to the
        /// folder-scoped subtree walk, for the reason the payload's vocabulary always
        /// splits on: the remedies differ. That one means the SUBTREE is wide - scope
        /// narrower, or pass <c>include_subfolders: false</c>. This one means the PROFILE is
        /// big - name a store, or a folder, so the sweep has less ground to cover.
        /// </para>
        /// <para>
        /// The alternative to reporting it is what used to happen: the sweep had no budget
        /// of its own, the gateway deadline expired instead, the supervisor read that as an
        /// unresponsive host, killed the child - and every folder already swept was thrown
        /// away, so a big mailbox lost its whole freshness tier rather than getting a
        /// partial one.
        /// </para>
        /// </summary>
        public bool SweepBudgetExpired { get; }
    }

    /// <summary>
    /// Outcome of <c>update_draft</c> (v3.MD D46/C1): the re-snapshotted draft plus what
    /// the revision actually changed, all read back from the SAVED item rather than
    /// echoed from the request.
    /// </summary>
    public sealed class ComDraftUpdateResult
    {
        /// <summary>Creates the update outcome.</summary>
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
            AddIn.DraftWriteReport? objects = null)
        {
            SignatureOutcome = signatureOutcome;
            Objects = objects;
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
        /// How many <c>&lt;img&gt;</c> elements the stored body LOST across this revision
        /// (D47), as a net count over the whole body. The usual cause is an inline image
        /// that was still a <c>file:///</c> LINK rather than an embedded <c>cid:</c>
        /// resource - Word cannot re-serialize such a link and replaces it with a
        /// placeholder shape. Never silent: the outcome reports it and says what helps.
        /// </summary>
        public int InlineImagesDropped { get; }

        /// <summary>The draft as it stands AFTER the update.</summary>
        public ComDraftInfo Draft { get; }

        /// <summary>Names of the fields this call actually changed.</summary>
        public IReadOnlyList<string> ChangedFields { get; }

        /// <summary>Addresses Outlook could not resolve (they stay on the draft).</summary>
        public IReadOnlyList<string> UnresolvedRecipients { get; }

        /// <summary>Attachments on the SAVED draft after the update.</summary>
        public IReadOnlyList<ComAttachmentInfo> Attachments { get; }

        /// <summary>File names added by this call.</summary>
        public IReadOnlyList<string> AttachmentsAdded { get; }

        /// <summary>File names removed by this call.</summary>
        public IReadOnlyList<string> AttachmentsRemoved { get; }

        /// <summary>
        /// File names Outlook refused at <c>Attachments.Add</c> despite passing the
        /// pre-COM checks. Reported rather than thrown: the draft already exists, so a
        /// blanket failure would tell the caller nothing happened when something did.
        /// </summary>
        public IReadOnlyList<string> AttachmentsFailed { get; }

        /// <summary>True when the draft region was rewritten (a body was supplied).</summary>
        public bool BodyReplaced { get; }

        /// <summary>True when the body went in through the held-Inspector WordEditor.</summary>
        public bool BodyPlacedViaWordEditor { get; }

        /// <summary>True when the updated draft was (re)opened for the user.</summary>
        public bool Displayed { get; }

        /// <summary>Requested signature-override name, when one was requested.</summary>
        public string? SignatureOverrideName { get; }

        /// <summary>Whether the requested signature override was applied.</summary>
        public bool SignatureOverrideApplied { get; }

        /// <summary>Content-free reason a requested override failed.</summary>
        public string? SignatureOverrideError { get; }

        /// <summary>Which signature the revision put in or took out, and why (null when the signature was left alone).</summary>
        public ComSignatureOutcome? SignatureOutcome { get; }

        /// <summary>What became of the draft's pictures, tables and other objects; null when neither text nor objects were asked for.</summary>
        public AddIn.DraftWriteReport? Objects { get; }

        /// <summary>Only set when the subject was replaced: whether threading survived it (A3).</summary>
        public bool? ConversationTopicPreserved { get; }
    }

    /// <summary>
    /// Outcome of <c>discard_draft</c> (v3.MD D46/C2, S1 v3): the identity of the draft
    /// that was SOFT-deleted, its source folder, and - best effort - where it landed, so
    /// the operation stays reversible in the same way a move is.
    /// </summary>
    public sealed class ComDraftDiscardResult
    {
        /// <summary>Creates the discard outcome.</summary>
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

        /// <summary>EntryID the draft had before the soft delete.</summary>
        public string OldEntryId { get; }

        /// <summary>EntryID in Deleted Items when it could be re-located (EntryIDs change on any move).</summary>
        public string? NewEntryId { get; }

        /// <summary>Store the draft lived in.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>Folder the draft was discarded FROM (the undo address).</summary>
        public string? FromFolder { get; }

        /// <summary>Deleted Items folder name (localized) it was moved to.</summary>
        public string? ToFolder { get; }

        /// <summary><c>Folder.EntryID</c> of the Drafts folder the draft was discarded FROM - where move_mail puts it back; null when it would not read.</summary>
        public string? FromFolderEntryId { get; }

        /// <summary>The discarded draft's subject (echoed so the agent can confirm what went).</summary>
        public string? Subject { get; }
    }
}
