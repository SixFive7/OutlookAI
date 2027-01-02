// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Folders and stores addressed by ID: every tool that takes a folder takes its folder ID, every tool that takes a
    /// store its store ID, and names are only shown (<see cref="OutlookIds"/>). This half of the service resolves those
    /// IDs, against Outlook or against the search index, and holds the tools that work by them: find_folder,
    /// create_folder, move_mail, goto_folder, show_search_results and list_folders.
    /// <para>
    /// Where the folder of an ID was is never remembered: it is looked up each time, so one that was moved or renamed
    /// is still found. The only list kept is Outlook's list of its stores, for <see cref="StoreDetailsCacheTtl"/>.
    /// </para>
    /// </summary>
    public sealed partial class MailService
    {
        /// <summary>Most candidates one find_folder call returns; the total says how many matched.</summary>
        public const int FindFolderCandidatesCap = 50;

        /// <summary>The longest folder name create_folder takes, near Outlook's own limit.</summary>
        public const int FolderNameCharsCap = 255;

        /// <summary>
        /// The folder was found by its own row in the index (<see cref="SearchScopeInfo.FolderFoundVia"/>).
        /// </summary>
        internal const string FolderFoundViaIndex = "index";

        /// <summary>The folder was opened in Outlook (<see cref="SearchScopeInfo.FolderFoundVia"/>).</summary>
        internal const string FolderFoundViaOutlook = "outlook";

        // ------------------------------------------------------------------ store IDs

        /// <summary>
        /// A store's ID as every tool shows it: <c>S</c> and the provider UID that its root folder's id carries, or
        /// <c>T</c> and the store's own entry id when its root folder does not read
        /// (<see cref="OutlookIds.StoreIdOf"/>). What stands for a mailbox that does not open has its own
        /// (<see cref="UnopenedMailbox"/>). Null when nothing reads. Two entries of one mailbox share an ID
        /// (<see cref="StoreTwins"/>), and it names the kept one (<see cref="PickStore"/>).
        /// </summary>
        public static string? StoreIdOf(ComStoreDetail detail)
        {
            if (detail == null)
            {
                throw new ArgumentNullException(nameof(detail));
            }

            return UnopenedMailbox.PlaceOf(detail.StoreId) != null ? detail.StoreId : OutlookIds.StoreIdOf(detail.RootFolderEntryId, detail.StoreId);
        }

        /// <summary>
        /// Whether a store answers to this store ID: an <c>S</c> ID by the provider UID of the store's root folder, a
        /// <c>T</c> ID by the store's own entry id.
        /// </summary>
        public static bool StoreMatchesId(ComStoreDetail detail, StoreIdParts parts)
        {
            if (detail == null)
            {
                throw new ArgumentNullException(nameof(detail));
            }

            if (parts == null)
            {
                throw new ArgumentNullException(nameof(parts));
            }

            if (parts.ProviderUidHex != null)
            {
                return string.Equals(
                    OutlookIds.ProviderUidHexOf(detail.RootFolderEntryId), parts.ProviderUidHex, StringComparison.OrdinalIgnoreCase);
            }

            return Hex.TryDecode(detail.StoreId, out byte[] own)
                && Hex.TryDecode(parts.StoreEntryIdHex, out byte[] asked)
                && own.Length == asked.Length
                && own.SequenceEqual(asked);
        }

        /// <summary>
        /// The store that a store ID names among <paramref name="stores"/>: the kept entry when those that answer to it
        /// are entries of one mailbox (<see cref="StoreTwins"/>). Throws, with the reason in words, when no store
        /// answers to it or stores of different mailboxes do.
        /// </summary>
        public static ComStoreDetail PickStore(IReadOnlyList<ComStoreDetail> stores, StoreIdParts parts, string parameterName)
        {
            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            List<ComStoreDetail> matches = stores.Where(d => StoreMatchesId(d, parts)).ToList();
            if (matches.Count == 1)
            {
                return matches[0];
            }

            // A mailbox can stand in the profile twice: its own cached store, and the online entry Exchange adds beside
            // it.
            ComStoreDetail? kept = KeptEntryAmong(stores, matches);
            if (kept != null)
            {
                return kept;
            }

            if (matches.Count == 0)
            {
                throw new ArgumentException(
                    "No store in this Outlook profile has the ID '" + parts.Id + "' (" + parameterName + "). It may come "
                    + "from another profile or from a store removed since. " + DescribeStoreList(stores)
                    + DescribeUnopenedForId(stores)
                    + " list_accounts lists every store with its storeId.",
                    parameterName);
            }

            throw new ArgumentException(
                matches.Count.ToString(CultureInfo.InvariantCulture) + " stores of this Outlook profile answer to the ID '"
                + parts.Id + "': " + string.Join(", ", matches.Select(m => "'" + m.DisplayName + "'"))
                + " - stores that are not one mailbox in two entries, so the ID cannot say which is meant and nothing is "
                + "picked at random. Address a folder of one by its folderId instead (find_folder, list_folders).",
                parameterName);
        }

        /// <summary>
        /// The kept entry of the one mailbox that <paramref name="matches"/> are entries of (<see cref="StoreTwins"/>);
        /// null when they are not all of one mailbox.
        /// </summary>
        internal static ComStoreDetail? KeptEntryAmong(IReadOnlyList<ComStoreDetail> stores, IReadOnlyList<ComStoreDetail> matches)
        {
            if (matches.Count < 2)
            {
                return null;
            }

            int[] keptEntryOf = StoreTwins.KeptEntryOf(stores);
            List<ComStoreDetail> keptOnes = matches
                .Where(m => KeptEntryOf(stores, keptEntryOf, m) < 0)
                .ToList();
            if (keptOnes.Count != 1)
            {
                return null;
            }

            ComStoreDetail kept = keptOnes[0];
            int keptIndex = IndexOf(stores, kept);
            return matches.All(m => ReferenceEquals(m, kept) || KeptEntryOf(stores, keptEntryOf, m) == keptIndex) ? kept : null;
        }

        /// <summary>
        /// The store of the profile with this own entry id (<c>Store.StoreID</c>), or null. Two entries of one mailbox
        /// can share it: then the kept one (<see cref="StoreTwins"/>), as a store ID resolves.
        /// </summary>
        internal static ComStoreDetail? StoreWithEntryId(IReadOnlyList<ComStoreDetail>? stores, string? storeEntryId)
        {
            if (stores == null || string.IsNullOrEmpty(storeEntryId))
            {
                return null;
            }

            List<ComStoreDetail> withId = stores
                .Where(d => string.Equals(d.StoreId, storeEntryId, StringComparison.OrdinalIgnoreCase))
                .ToList();
            return withId.Count <= 1 ? withId.FirstOrDefault() : KeptEntryAmong(stores, withId) ?? withId[0];
        }

        private static int KeptEntryOf(IReadOnlyList<ComStoreDetail> stores, int[] keptEntryOf, ComStoreDetail store)
        {
            int index = IndexOf(stores, store);
            return index < 0 ? -1 : keptEntryOf[index];
        }

        private static int IndexOf(IReadOnlyList<ComStoreDetail> stores, ComStoreDetail store)
        {
            for (int i = 0; i < stores.Count; i++)
            {
                if (ReferenceEquals(stores[i], store))
                {
                    return i;
                }
            }

            return -1;
        }

        /// <summary>
        /// For a refusal of an ID that no store has: the stores that would not open, whose ID cannot be read, so the ID
        /// may be one of theirs. Empty when every store opened.
        /// </summary>
        internal static string DescribeUnopenedForId(IReadOnlyList<ComStoreDetail> stores)
        {
            IReadOnlyList<ComStoreDetail> unopened = StoreOpenFailures.Unopened(stores);
            if (unopened.Count == 0)
            {
                return string.Empty;
            }

            return " " + UnopenedStoresSentence(stores)
                + " A store that will not open shows no ID, so the ID may be " + (unopened.Count == 1 ? "that store's" : "one of theirs") + ".";
        }

        /// <summary>
        /// For a "not found" while a store of the profile would not open at the last listing: the
        /// <paramref name="what"/> may be in that store. Empty when every store opened.
        /// </summary>
        internal static string DescribeUnopenedForNotFound(IReadOnlyList<ComStoreDetail>? listing, string what)
        {
            IReadOnlyList<ComStoreDetail> unopened = StoreOpenFailures.Unopened(listing);
            if (unopened.Count == 0)
            {
                return string.Empty;
            }

            return " " + UnopenedStoresSentence(listing)
                + " The " + what + " may be in " + (unopened.Count == 1 ? "it" : "one of them") + ", which nothing can look into until it opens.";
        }

        /// <summary>
        /// The sentence of outlook_health for each store of <paramref name="listing"/> that would not open ("Store 3
        /// (of 5) of the profile would not open: ..."), without the accounts, which a refusal does not stop to ask for.
        /// </summary>
        private static string UnopenedStoresSentence(IReadOnlyList<ComStoreDetail>? listing)
        {
            return string.Join(" ", StoreOpenFailures.DescribeUnopened(listing, accounts: null));
        }

        /// <summary>"The stores here are: 'A' (S...), 'B' (S...)." - capped, for a refusal.</summary>
        private static string DescribeStoreList(IReadOnlyList<ComStoreDetail> stores)
        {
            const int shown = 10;
            if (stores.Count == 0)
            {
                return "Outlook lists no store at all.";
            }

            string list = string.Join(
                ", ", stores.Take(shown).Select(d => "'" + d.DisplayName + "' (" + (StoreIdOf(d) ?? "no ID") + ")"));
            return "The stores here are: " + list
                + (stores.Count > shown ? " and " + (stores.Count - shown).ToString(CultureInfo.InvariantCulture) + " more." : ".");
        }

        /// <summary>
        /// The profile's stores as Outlook gives them (kept for <see cref="StoreDetailsCacheTtl"/>), else as it gave
        /// them last; null when it has given none since this server started. A store keeps its ID for as long as it is
        /// in the profile, so the last list still says which store an ID names. A store that would not open is in it
        /// under its label: it matches no ID, and a refusal can say that it may be the store an ID names.
        /// </summary>
        private IReadOnlyList<ComStoreDetail>? TryGetStoreDetailsForIds() => TryGetStoreDetailsForIds(out _);

        /// <summary><see cref="TryGetStoreDetailsForIds()"/>, with the reason in words when there is no list.</summary>
        private IReadOnlyList<ComStoreDetail>? TryGetStoreDetailsForIds(out string? whyNone)
        {
            whyNone = null;
            try
            {
                return _gateway.Run(s => GetStoreListing(s));
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                IReadOnlyList<ComStoreDetail>? last = LastKnownStoreListing();
                if (last == null)
                {
                    whyNone = DescribeStoreListUnavailable(ex);
                }

                return last;
            }
        }

        /// <summary>What stopped a read of Outlook's store list: health and a store_id refusal both sort it this one way.</summary>
        internal enum StoreListFailure
        {
            /// <summary>The wait for Outlook's answer ran out (<see cref="TimeoutException"/>).</summary>
            NoAnswer,

            /// <summary>OutlookAI could not attach to Outlook (<see cref="OutlookUnavailableException"/>).</summary>
            NotAttached,

            /// <summary>Outlook answered, with an error.</summary>
            Failed,
        }

        /// <summary>
        /// Sorts <paramref name="ex"/>, from a read of Outlook's store list, and gives its <paramref name="cause"/> in
        /// words: for <see cref="StoreListFailure.NoAnswer"/> that Outlook is busy or which wait ran out, for
        /// <see cref="StoreListFailure.NotAttached"/> the reason the attach gave, and for
        /// <see cref="StoreListFailure.Failed"/> a COM failure decoded, or the type and message of anything else.
        /// </summary>
        internal static StoreListFailure SortStoreListFailure(Exception ex, out string cause)
        {
            if (ex == null)
            {
                throw new ArgumentNullException(nameof(ex));
            }

            if (ex is TimeoutException)
            {
                cause = Com.OutlookBusyException.ShortReason(ex);
                return StoreListFailure.NoAnswer;
            }

            string message = (ex.Message ?? string.Empty).TrimEnd('.');
            if (ex is OutlookUnavailableException)
            {
                cause = message.Length == 0 ? ex.GetType().Name : message;
                return StoreListFailure.NotAttached;
            }

            cause = ex is System.Runtime.InteropServices.COMException
                ? StoreOpenFailures.Describe(ComObjects.DescribeFailure(ex))
                : ex.GetType().Name + (message.Length == 0 ? string.Empty : ": " + message);
            return StoreListFailure.Failed;
        }

        /// <summary>
        /// Why Outlook's store list could not be read, in words for a store_id refusal
        /// (<see cref="SortStoreListFailure"/>).
        /// </summary>
        public static string DescribeStoreListUnavailable(Exception ex)
        {
            switch (SortStoreListFailure(ex, out string cause))
            {
                case StoreListFailure.NoAnswer:
                    return "Outlook did not answer when asked for its stores (" + cause + ")";
                case StoreListFailure.NotAttached:
                    return "Outlook is not answering - it is not running or could not be reached (" + cause + ")";
                default:
                    return "Outlook's store list could not be read (" + cause + ")";
            }
        }

        /// <summary>
        /// What has to change before an ID can be looked up that only Outlook knows. The call has started Outlook or
        /// waited for it before it says this, so to try again at once is no help.
        /// </summary>
        private const string OutlookHasToAnswer = "Outlook has to answer first; outlook_health says what keeps it from that.";

        /// <summary>
        /// The store a <c>store_id</c> argument names. Refused, with what to do, when the value is no store ID, when it
        /// names no store of the profile or several, and when Outlook has never given its list of stores.
        /// </summary>
        internal ComStoreDetail ResolveStoreId(string storeId, string parameterName)
        {
            if (!OutlookIds.TryDecodeStoreId(storeId, parameterName, out StoreIdParts? parts, out string? problem) || parts == null)
            {
                throw new ArgumentException(problem, parameterName);
            }

            IReadOnlyList<ComStoreDetail>? stores = TryGetStoreDetailsForIds(out string? whyNone);
            if (stores == null)
            {
                throw new ArgumentException(
                    "store_id '" + parts.Id + "' cannot be looked up right now: " + whyNone + ", and no list of its stores "
                    + "was read since this server started. " + OutlookHasToAnswer,
                    parameterName);
            }

            return PickStore(stores, parts, parameterName);
        }

        /// <summary>
        /// The ID to show for a store known by its own entry id or by any entry id in it: from the profile's list when
        /// that has the store, so that every tool shows one store in one way, else the provider UID that the entry id
        /// carries.
        /// </summary>
        private string? StoreIdForEntries(string? storeEntryId, string? anyEntryIdInStore)
        {
            if (UnopenedMailbox.PlaceOf(storeEntryId) != null)
            {
                return storeEntryId;
            }

            if (!string.IsNullOrEmpty(storeEntryId))
            {
                ComStoreDetail? detail = StoreWithEntryId(LastKnownStoreDetails(), storeEntryId);
                if (detail != null)
                {
                    return StoreIdOf(detail);
                }
            }

            return OutlookIds.StoreIdOfEntryId(anyEntryIdInStore);
        }

        /// <summary>
        /// The ID of an account's delivery store: the store whose own entry id the account reports, else the only store
        /// of that display name. Null when there is no such store, or more than one.
        /// </summary>
        internal static string? DeliveryStoreIdOf(ComAccountInfo account, IReadOnlyList<ComStoreDetail> stores)
        {
            if (account == null || stores == null)
            {
                return null;
            }

            ComStoreDetail? byId = StoreWithEntryId(stores, account.DeliveryStoreEntryId);
            if (byId != null)
            {
                return StoreIdOf(byId);
            }

            int byName = StoreTwins.OnlyOneNamed(stores, account.DeliveryStoreDisplayName, out _);
            return byName < 0 ? null : StoreIdOf(stores[byName]);
        }

        // ------------------------------------------------------------------ folder IDs

        /// <summary>
        /// A folder ID argument as the folder's entry id (hex), or the refusal that points to find_folder.
        /// </summary>
        internal static string DecodeFolderIdOrThrow(string? folderId, string parameterName)
        {
            if (!OutlookIds.TryDecodeFolderId(folderId, parameterName, out string entryIdHex, out string? problem))
            {
                throw new ArgumentException(problem, parameterName);
            }

            return entryIdHex;
        }

        /// <summary>
        /// The folder a folder ID names, opened in Outlook to read; refused when no store of the profile has it any
        /// more.
        /// </summary>
        private ComFolderDetail DescribeFolderOrThrow(string folderId, string entryIdHex, string parameterName, int? budgetMs = null)
        {
            Func<IOutlookSession, (ComFolderDetail? Detail, string? Error)> describe = s =>
            {
                ComFolderDetail? d = s.TryDescribeFolder(entryIdHex, out string? e);
                return (d, e);
            };
            (ComFolderDetail? detail, string? error) = budgetMs.HasValue
                ? _gateway.Run(describe, budgetMs.Value)
                : _gateway.Run(describe);
            if (detail != null)
            {
                return detail;
            }

            throw new ArgumentException(DescribeFolderNotOpened(parameterName, folderId, error, LastKnownStoreListing()), parameterName);
        }

        /// <summary>
        /// Why a folder ID did not open, as a refusal. When a store of <paramref name="listing"/> would not open, it
        /// says that the folder may be in that one.
        /// </summary>
        public static string DescribeFolderNotOpened(
            string parameterName, string folderId, string? comError, IReadOnlyList<ComStoreDetail>? listing = null)
        {
            if (comError == null || comError == "FolderNotFound")
            {
                return "No folder in this Outlook profile has the ID '" + folderId + "' (" + parameterName + "): the folder "
                    + "was deleted for good (a folder in Deleted Items still keeps its ID), or the ID comes from another "
                    + "profile or from a data file no longer attached. Get a current folderId from find_folder or "
                    + "list_folders." + DescribeUnopenedForNotFound(listing, "folder");
            }

            return "The folder with ID '" + folderId + "' (" + parameterName + ") could not be read in Outlook ("
                + comError + "). Nothing was changed. Retry when Outlook is responsive (see outlook_health).";
        }

        // ------------------------------------------------------------------ search: the scope from IDs

        /// <summary>
        /// Turns a search's <see cref="SearchRequest.StoreId"/> and <see cref="SearchRequest.FolderId"/> into the scope
        /// it looks in, and sets what the rest of the search reads (<see cref="SearchRequest.ScopeStoreName"/>,
        /// <see cref="SearchRequest.ScopeFolderPath"/>, <see cref="SearchRequest.ScopeFolderEntryId"/>). Null when the
        /// search names neither. <paramref name="stores"/> is the profile's list as Outlook gave it for this search,
        /// and <paramref name="folderFoundVia"/> says how a folder was found.
        /// </summary>
        private FolderScopeResolution? ResolveSearchScope(SearchRequest request, IReadOnlyList<ComStoreDetail> stores, out string? folderFoundVia)
        {
            folderFoundVia = null;
            if (request.FolderId != null)
            {
                return ResolveSearchFolder(request, stores, out folderFoundVia);
            }

            if (request.StoreId == null)
            {
                return null;
            }

            if (!OutlookIds.TryDecodeStoreId(request.StoreId, "store_id", out StoreIdParts? parts, out string? problem) || parts == null)
            {
                throw new ArgumentException(problem, "store_id");
            }

            ComStoreDetail detail = PickStore(stores, parts, "store_id");
            request.ScopeStoreName = detail.DisplayName;
            request.ScopeStoreEntryId = detail.StoreId;
            return ResolveFolderScope(detail, null, request.IncludeSubfolders, stores);
        }

        /// <summary>
        /// A search's folder by its ID. A folder of a local data file (a PST-format ID) is first looked up by its own
        /// row in the index, so it is searched where the index files its mail now, also when a rename or move has not
        /// reached the index yet. Any other folder, and a local one without a row, is opened in Outlook, and its names
        /// make the scope.
        /// <para>
        /// Only Outlook can say where an Exchange folder is: the <c>System.ProviderItemID</c> of its row in the index
        /// is the .ost file's own node id, which the folder's 46-byte id does not carry and which changes when the .ost
        /// is built again.
        /// </para>
        /// </summary>
        private FolderScopeResolution ResolveSearchFolder(SearchRequest request, IReadOnlyList<ComStoreDetail> stores, out string? folderFoundVia)
        {
            folderFoundVia = null;
            string folderId = request.FolderId!;
            string entryIdHex = DecodeFolderIdOrThrow(folderId, "folder_id");
            Hex.TryDecode(entryIdHex, out byte[] bytes);
            string? folderUid = OutlookIds.ProviderUidHexOf(entryIdHex);
            CheckFolderInRequestedStore(request.StoreId, folderUid, folderId);

            request.ScopeFolderEntryId = entryIdHex;
            if (OutlookIds.Classify(bytes) == FolderIdLayout.Pst && folderUid != null)
            {
                FolderScopeResolution? byRow = TryResolveFolderByIndexRow(request, stores, bytes, folderUid);
                if (byRow != null)
                {
                    folderFoundVia = FolderFoundViaIndex;
                    return byRow;
                }
            }

            ComFolderDetail detail = OrRefuse("Outlook's word on the folder", () => DescribeFolderOrThrow(folderId, entryIdHex, "folder_id"));
            request.ScopeFolderEntryId = detail.EntryId;
            request.ScopeStoreName = detail.StoreDisplayName;
            request.ScopeStoreEntryId = detail.StoreEntryId;
            request.ScopeFolderPath = FolderScopeResolver.JoinNames(detail.PathSegments);
            request.ScopeFolderPathShared = detail.PathShared;
            folderFoundVia = FolderFoundViaOutlook;
            return ResolveFolderScope(
                StoreWithEntryId(stores, detail.StoreEntryId), detail.IsStoreRoot ? null : detail.PathSegments,
                request.IncludeSubfolders, stores);
        }

        /// <summary>
        /// Refuses a <c>store_id</c> that names another store than the <c>folder_id</c> beside it, which names its own.
        /// A store ID that carries no provider UID is looked up in the profile's list.
        /// </summary>
        private void CheckFolderInRequestedStore(string? storeId, string? folderUid, string folderId)
        {
            if (storeId == null)
            {
                return;
            }

            if (!OutlookIds.TryDecodeStoreId(storeId, "store_id", out StoreIdParts? parts, out string? problem) || parts == null)
            {
                throw new ArgumentException(problem, "store_id");
            }

            string? storeUid = parts.ProviderUidHex;
            if (storeUid == null)
            {
                IReadOnlyList<ComStoreDetail>? stores = TryGetStoreDetailsForIds();
                storeUid = stores == null ? null : OutlookIds.ProviderUidHexOf(PickStore(stores, parts, "store_id").RootFolderEntryId);
            }

            if (storeUid != null && folderUid != null && !string.Equals(storeUid, folderUid, StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException(
                    "folder_id '" + folderId + "' is a folder of another store than store_id '" + parts.Id + "'. A folder ID "
                    + "names its own store, so store_id is not needed beside it - pass folder_id alone, or the storeId "
                    + "find_folder shows beside the folder.",
                    "store_id");
            }
        }

        /// <summary>
        /// The scope of a PST-format folder ID from the index alone. Null when the index does not answer, and when it
        /// has not exactly one store with the ID's store UID and one row in it with its node id, as for a folder that
        /// never held indexed mail. Outlook is asked then.
        /// </summary>
        private FolderScopeResolution? TryResolveFolderByIndexRow(
            SearchRequest request, IReadOnlyList<ComStoreDetail> stores, byte[] entryId, string folderUid)
        {
            string? providerItemId = OutlookIds.PstProviderItemId(entryId);
            if (providerItemId == null)
            {
                return null;
            }

            try
            {
                IReadOnlyList<StoreScopeInfo> roots = _index.FindStoreRootsByProviderUid(folderUid, SearchIndexTimeoutSeconds);
                if (roots.Count != 1)
                {
                    return null;
                }

                IReadOnlyList<string> rows = _index.FindRowUrlsByProviderItemId(roots[0].StorePrefix, providerItemId, SearchIndexTimeoutSeconds);
                if (rows.Count != 1)
                {
                    return null;
                }

                FolderScopeResolution scope = FolderScopeResolver.ForIndexedFolder(roots[0].StorePrefix, rows[0], request.IncludeSubfolders);
                ComStoreDetail? store = StoreForUid(stores, folderUid);
                request.ScopeStoreName = store?.DisplayName ?? roots[0].StoreDisplayName;
                request.ScopeStoreEntryId = store?.StoreId;
                request.ScopeFolderPath = scope.RequestedFolder;
                request.ScopeFolderPathShared = PathSharedIfOutlookIsAt(request.ScopeFolderEntryId!);
                return scope;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>
        /// Whether another folder has this folder's path, which the index cannot tell because it keeps one row for
        /// both. Outlook is asked only when this server is connected to it: a search by the index must not start it.
        /// False when it is not at hand or does not answer.
        /// </summary>
        private bool PathSharedIfOutlookIsAt(string folderEntryId)
        {
            if (!_gateway.IsConnected)
            {
                return false;
            }

            try
            {
                return _gateway.Run(s => s.TryDescribeFolder(folderEntryId, out _))?.PathShared == true;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return false;
            }
        }

        /// <summary>The store whose items carry <paramref name="providerUidHex"/>, when Outlook's list has exactly one.</summary>
        private static ComStoreDetail? StoreForUid(IReadOnlyList<ComStoreDetail> stores, string providerUidHex)
        {
            List<ComStoreDetail> named = stores
                .Where(d => string.Equals(OutlookIds.ProviderUidHexOf(d.RootFolderEntryId), providerUidHex, StringComparison.OrdinalIgnoreCase))
                .ToList();
            return named.Count == 1 ? named[0] : null;
        }

        /// <summary>
        /// Where in the index a search of one mailbox, or of a folder given by its names, looks: at the place the
        /// mailbox is tied to (<see cref="StoreIndexMatcher"/>), or for a shared mailbox below the one account of this
        /// profile that holds it. In any other case there is nothing to query
        /// (<see cref="FolderScopeResolver.ForUnindexedStore"/>): the index has no place for it, or does not say which
        /// of several is its own. That is never widened to the other mailboxes or to another store of its name; the
        /// comparison with Outlook then says what is wrong with the mailbox.
        /// </summary>
        private FolderScopeResolution ResolveFolderScope(
            ComStoreDetail? store, IReadOnlyList<string>? folderSegments, bool includeSubfolders, IReadOnlyList<ComStoreDetail> open)
        {
            string? folder = folderSegments == null || folderSegments.Count == 0 ? null : FolderScopeResolver.JoinNames(folderSegments);
            StoreIndexMap? map = store == null ? null : ReadStoreIndexMap(SearchIndexTimeoutSeconds, null);
            StoreIndexMatch? match = store == null ? null : MatchOf(store, map);
            if (match?.Root != null)
            {
                return FolderScopeResolver.ForPrimaryStoreSegments(match.Root.StorePrefix, folderSegments, includeSubfolders);
            }

            if (match == null || map!.CannotTell(match))
            {
                return FolderScopeResolver.ForUnindexedStore(folder);
            }

            foreach (string sharedName in match.Store.SharedNames)
            {
                // The place of one account, never the first of several.
                IReadOnlyList<string>? places = SharedPlacesOf(match, sharedName, map, open, SearchIndexTimeoutSeconds);
                if (places?.Count != 1)
                {
                    continue;
                }

                // The index files the folders of a shared mailbox flat, each under its own name. Outlook's tree says
                // which names stand below the folder asked for and which are there twice. It is taken as names, because
                // a folder's own name can hold a "/" or begin or end with a space, which a joined path split again does
                // not give back.
                ComFolderPathList? tree = folder == null ? null : TryGetFolderPaths(sharedName, match.Store.StoreEntryId);
                IReadOnlyList<IReadOnlyList<string>>? treeNames = tree == null
                    ? null
                    : tree.Segments ?? tree.Paths.Select(p => (IReadOnlyList<string>)(p ?? string.Empty).Split('/')).ToList();
                return FolderScopeResolver.ForDelegateStoreSegments(places[0], folderSegments, includeSubfolders, treeNames, tree?.Incomplete ?? false);
            }

            return FolderScopeResolver.ForUnindexedStore(folder);
        }

        // ------------------------------------------------------------------ find_folder

        /// <summary>
        /// find_folder: the folders whose name matches <paramref name="name"/>, in every store or in the one
        /// <paramref name="storeId"/> names, with their ID, store and path. Which one is meant is the caller's to say.
        /// Read-only; needs Outlook, and walks the folders as list_folders does.
        /// </summary>
        public FindFolderOutcome FindFolder(string? name, string? storeId = null)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException(
                    "name is required: the folder's name, or part of it (matched case-insensitively).", nameof(name));
            }

            ComStoreDetail? detail = storeId == null ? null : ResolveStoreId(storeId, "store_id");
            ComFolderTree tree = _gateway.Run(s => s.ListFolders(detail?.StoreId, FolderWalkAbsoluteCap));
            return MatchFolders(tree, name!, TryGetStoreDetailsForIds(), FindFolderCandidatesCap);
        }

        /// <summary>
        /// The find_folder answer for a walked tree. A folder matches by its own name, by the end of its path (so
        /// <c>Projects/2026</c> finds the folder 2026 in Projects as well as a folder of that name), or by a part of
        /// its name; in that order, then in the order of the walk, and without regard to case. At most
        /// <paramref name="cap"/> are given, with the number of all that match.
        /// <para>
        /// The name is matched with the spaces at its ends, because Outlook keeps those in a folder's name.
        /// </para>
        /// </summary>
        public static FindFolderOutcome MatchFolders(
            ComFolderTree tree, string name, IReadOnlyList<ComStoreDetail>? stores, int cap = FindFolderCandidatesCap)
        {
            if (tree == null)
            {
                throw new ArgumentNullException(nameof(tree));
            }

            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException("name is required.", nameof(name));
            }

            string wanted = name;

            List<(int Rank, int Order, ComFolderInfo Folder)> matched = new List<(int, int, ComFolderInfo)>();
            for (int i = 0; i < tree.Folders.Count; i++)
            {
                ComFolderInfo f = tree.Folders[i];
                int rank;
                if (string.Equals(f.Name, wanted, StringComparison.OrdinalIgnoreCase))
                {
                    rank = 0;
                }
                else if (string.Equals(f.Path, wanted, StringComparison.OrdinalIgnoreCase)
                    || f.Path.EndsWith("/" + wanted, StringComparison.OrdinalIgnoreCase))
                {
                    rank = 1;
                }
                else if (f.Name.IndexOf(wanted, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    rank = 2;
                }
                else
                {
                    continue;
                }

                matched.Add((rank, i, f));
            }

            List<FolderCandidateView> candidates = matched
                .OrderBy(m => m.Rank)
                .ThenBy(m => m.Order)
                .Take(Math.Max(1, cap))
                .Select(m => ToCandidate(m.Folder, m.Rank, tree, stores))
                .ToList();

            List<string> advice = new List<string>();
            if (matched.Count == 0)
            {
                // create_folder is named only when every folder was read: one that was not can be the folder asked for.
                // So can one of a shared mailbox that its server alone has.
                bool shared = tree.Stores.Any(root => StoreWithEntryId(stores, root.StoreEntryId)?.ExchangeStoreType == StoreTypes.DelegateMailbox);
                bool allRead = !shared && !tree.WalkCapReached && tree.NotRead.Count == 0 && tree.StoresUnopened.Count == 0;
                advice.Add("No folder's name matches '" + wanted + "'. Names are matched case-insensitively, as a whole name, "
                    + "as the end of a folder's path, or as part of a name. list_folders shows the tree with every folderId"
                    + (allRead ? "; create_folder makes a folder that is not there yet." : ".")
                    + (shared ? " " + OnlyOnItsServer : string.Empty));
            }
            else if (matched.Count > 1 && matched.Count(m => m.Rank == 0) != 1)
            {
                advice.Add("More than one folder matches: pick the right one by its store and path (ask the user if it "
                    + "is not clear) and pass its folderId. Never guess between folders that share a name.");
            }

            List<string> sharedPaths = matched
                .GroupBy(m => (Store: m.Folder.StoreDisplayName, Path: m.Folder.Path), new SharedPathComparer())
                .Where(g => g.Count() > 1)
                .Select(g => "'" + g.Key.Path + "' in '" + g.Key.Store + "'")
                .ToList();
            if (sharedPaths.Count > 0)
            {
                advice.Add("Folders of the same name sit side by side at " + string.Join(", ", sharedPaths) + ": they share one "
                    + "path but each has its own folderId - pass the one that is meant. The search index files them under "
                    + "that one path, so a search of either can include the other's mail (its scope block says so).");
            }

            if (tree.WalkCapReached)
            {
                advice.Add("There are more folders than find_folder looks through, so a matching one can be missing here: narrow it with store_id.");
            }

            if (tree.NotRead.Count > 0)
            {
                advice.Add("Outlook did not open every folder, so a matching folder can be missing here. foldersNotRead says where and why.");
            }

            // A store that would not open was not walked.
            IReadOnlyList<string>? unopened = UnopenedStoreLines(tree.StoresUnopened);
            if (unopened != null)
            {
                advice.Add(unopened.Count.ToString(CultureInfo.InvariantCulture) + " store(s) would not open, so a folder in "
                    + (unopened.Count == 1 ? "it" : "them") + " is not listed: " + string.Join("; ", unopened)
                    + ". outlook_health names them; ask again once Outlook can open them.");
            }

            return new FindFolderOutcome
            {
                Name = wanted,
                Candidates = candidates,
                Total = matched.Count,
                Truncated = matched.Count > candidates.Count,
                WalkCapReached = tree.WalkCapReached ? true : (bool?)null,
                FoldersNotRead = NotReadView.Of(tree.NotRead),
                StoresUnopened = unopened,
                Advice = advice.Count > 0 ? advice : null,
            };
        }

        /// <summary>Said where a folder of a shared mailbox can be missing from a list of Outlook's.</summary>
        public const string OnlyOnItsServer =
            "A shared mailbox can have a folder on its server that Outlook does not list: a search of that mailbox names it when it holds mail.";

        /// <summary>A store and a path compared the way Outlook compares names: case-insensitively.</summary>
        private sealed class SharedPathComparer : IEqualityComparer<(string Store, string Path)>
        {
            public bool Equals((string Store, string Path) x, (string Store, string Path) y)
            {
                return string.Equals(x.Store, y.Store, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(x.Path, y.Path, StringComparison.OrdinalIgnoreCase);
            }

            public int GetHashCode((string Store, string Path) value)
            {
                return StringComparer.OrdinalIgnoreCase.GetHashCode(value.Store ?? string.Empty)
                    ^ StringComparer.OrdinalIgnoreCase.GetHashCode(value.Path ?? string.Empty);
            }
        }

        private static FolderCandidateView ToCandidate(ComFolderInfo folder, int rank, ComFolderTree tree, IReadOnlyList<ComStoreDetail>? stores)
        {
            return new FolderCandidateView
            {
                FolderId = OutlookIds.FolderIdFromEntryId(folder.EntryId) ?? string.Empty,
                Name = folder.Name,
                Store = folder.StoreDisplayName,
                StoreId = StoreIdForWalkedFolder(folder, tree, stores),
                Folder = folder.Path,
                Match = rank == 0 ? "exact" : rank == 1 ? "path" : "partial",
                Items = folder.ItemCount,
                Unread = folder.UnreadCount,
            };
        }

        /// <summary>
        /// The store ID of a folder from a walk: from the profile's list when that has its store, so that list_folders,
        /// find_folder and list_accounts show one store in one way.
        /// </summary>
        internal static string? StoreIdForWalkedFolder(ComFolderInfo folder, ComFolderTree tree, IReadOnlyList<ComStoreDetail>? stores)
        {
            string? uid = OutlookIds.ProviderUidHexOf(folder.EntryId);
            ComStoreRoot? root = tree.Stores.FirstOrDefault(r =>
                    uid != null && string.Equals(OutlookIds.ProviderUidHexOf(r.RootFolderEntryId), uid, StringComparison.OrdinalIgnoreCase))
                ?? tree.Stores.FirstOrDefault(r => string.Equals(r.DisplayName, folder.StoreDisplayName, StringComparison.OrdinalIgnoreCase));
            return StoreIdForRoot(root, stores) ?? OutlookIds.StoreIdOfEntryId(folder.EntryId);
        }

        /// <summary>
        /// The ID of the root folder of the store a walked folder belongs to: the parent_id for a folder at the top of
        /// that store.
        /// </summary>
        internal static string? RootFolderIdForWalkedStore(ComFolderInfo folder, ComFolderTree tree)
        {
            string? uid = OutlookIds.ProviderUidHexOf(folder.EntryId);
            ComStoreRoot? root = tree.Stores.FirstOrDefault(r =>
                    uid != null && string.Equals(OutlookIds.ProviderUidHexOf(r.RootFolderEntryId), uid, StringComparison.OrdinalIgnoreCase))
                ?? tree.Stores.FirstOrDefault(r => string.Equals(r.DisplayName, folder.StoreDisplayName, StringComparison.OrdinalIgnoreCase));
            return OutlookIds.FolderIdFromEntryId(root?.RootFolderEntryId);
        }

        /// <summary>
        /// The ID of a walked store: from the profile's list when that has it, else from its own ids.
        /// </summary>
        internal static string? StoreIdForRoot(ComStoreRoot? root, IReadOnlyList<ComStoreDetail>? stores)
        {
            if (root == null)
            {
                return null;
            }

            ComStoreDetail? detail = StoreWithEntryId(stores, root.StoreEntryId);
            return detail != null ? StoreIdOf(detail) : OutlookIds.StoreIdOf(root.RootFolderEntryId, root.StoreEntryId);
        }

        // ------------------------------------------------------------------ create_folder

        /// <summary>
        /// create_folder: one folder named <paramref name="name"/>, in which a <c>/</c> is a part of the name, directly
        /// under the folder <paramref name="parentId"/>. Refused, with nothing made, under Deleted Items, the Outbox or
        /// a folder that is for neither mail nor contacts, and when the parent already has a folder of that name, whose
        /// folderId the refusal gives.
        /// </summary>
        public CreateFolderOutcome CreateFolder(string? parentId, string? name)
        {
            string parentEntryId = DecodeFolderIdOrThrow(parentId, "parent_id");
            ValidateFolderName(name);

            _folderPages.Forget();
            (ComFolderDetail? created, string? error) = _gateway.Run(s =>
            {
                ComFolderDetail? d = s.TryCreateFolder(parentEntryId, name!, out string? e);
                return (d, e);
            });

            if (created == null)
            {
                throw CreateFolderFailure(error, parentId!, name!);
            }

            return RecordCreatedFolder(created, parentId!);
        }

        /// <summary>
        /// The failure of a create_folder. A folder that was made but did not read back gets its audit line first, with
        /// its id and, in the place of its path, the name that was asked for.
        /// </summary>
        private OperationOutcomeException CreateFolderFailure(string? error, string parentId, string name)
        {
            OperationOutcomeException failure = DescribeCreateFolderFailure(error, parentId, name);
            string? madeEntryId = MadeButUnreadEntryIdOf(error);
            if (madeEntryId == null)
            {
                return failure;
            }

            try
            {
                AuditCreatedFolder(null, StoreIdForEntries(null, madeEntryId), null, parentId, name, madeEntryId);
                return failure;
            }
            catch (InvalidOperationException ex)
            {
                return new OperationOutcomeException(
                    failure.Outcome, failure.Message + " Its audit line could not be written either: " + ex.Message);
            }
        }

        /// <summary>The audit line of a folder that was made; what Outlook did not give stays out of it. Throws when it cannot be written.</summary>
        private static void AuditCreatedFolder(string? store, string? storeId, string? parentFolder, string? parentId, string? folder, string? folderEntryId)
        {
            Audit.AuditLog.Append(
                "create_folder",
                ("store", store),
                ("storeId", storeId),
                ("parentFolder", parentFolder),
                ("parentFolderId", OutlookIds.Canonical(parentId) ?? parentId),
                ("folder", folder),
                ("folderId", OutlookIds.FolderIdFromEntryId(folderEntryId)),
                ("folderEntryId", folderEntryId));
        }

        /// <summary>The audit line of a folder that was made, and what the caller is told of it.</summary>
        private CreateFolderOutcome RecordCreatedFolder(ComFolderDetail created, string parentId)
        {
            string folderId = OutlookIds.FolderIdFromEntryId(created.EntryId) ?? string.Empty;
            string path = FolderScopeResolver.JoinNames(created.PathSegments);
            string parentPath = created.PathSegments.Count > 1
                ? FolderScopeResolver.JoinNames(created.PathSegments.Take(created.PathSegments.Count - 1).ToList())
                : string.Empty;
            string? storeId = StoreIdForEntries(created.StoreEntryId, created.EntryId);
            try
            {
                AuditCreatedFolder(created.StoreDisplayName, storeId, parentPath, parentId, path, created.EntryId);
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The folder WAS created (folderId " + folderId + ", '" + path + "' in store '" + created.StoreDisplayName
                    + "') but the audit line could not be written: " + ex.Message + " Do not create it again.");
            }

            return new CreateFolderOutcome
            {
                Created = true,
                FolderId = folderId,
                Name = created.Name,
                Folder = path,
                Store = created.StoreDisplayName,
                StoreId = storeId,
                ParentId = OutlookIds.Canonical(parentId) ?? parentId,
                ParentFolder = parentPath,
            };
        }

        /// <summary>The rules for a folder's name, before anything is asked of Outlook.</summary>
        public static void ValidateFolderName(string? name)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException("name is required: the new folder's name, exactly as it should read.", nameof(name));
            }

            if (name!.Length > FolderNameCharsCap)
            {
                throw new ArgumentException(
                    "name is too long: at most " + FolderNameCharsCap.ToString(CultureInfo.InvariantCulture) + " characters.",
                    nameof(name));
            }

            foreach (char c in name)
            {
                if (char.IsControl(c))
                {
                    throw new ArgumentException("name must not contain control characters (tabs, line breaks).", nameof(name));
                }
            }
        }

        /// <summary>What Outlook's side answers when the parent has a folder of that name already, before that folder's entry id.</summary>
        private const string FolderExists = "FolderExists:";

        /// <summary>
        /// The ID of the folder that was there already, by that answer; null for any other answer, or an id that does
        /// not read.
        /// </summary>
        private static string? ExistingFolderIdOf(string? error)
        {
            return error != null && error.StartsWith(FolderExists, StringComparison.Ordinal)
                ? OutlookIds.FolderIdFromEntryId(error.Substring(FolderExists.Length))
                : null;
        }

        /// <summary>What Outlook's side answers when the folder was made and did not read back, before that folder's entry id.</summary>
        private const string CreatedUnreadable = "CreatedUnreadable:";

        /// <summary>
        /// The entry id of a folder that was made and did not read back, by that answer; null for any other answer.
        /// </summary>
        private static string? MadeButUnreadEntryIdOf(string? error)
        {
            return error != null && error.StartsWith(CreatedUnreadable, StringComparison.Ordinal) ? error.Substring(CreatedUnreadable.Length) : null;
        }

        /// <summary>
        /// What a refused or failed create_folder tells the caller; where it stopped decides the outcome.
        /// </summary>
        public static OperationOutcomeException DescribeCreateFolderFailure(string? error, string parentId, string name)
        {
            const string nothing = " Nothing was created.";
            if (error != null && error.StartsWith(FolderExists, StringComparison.Ordinal))
            {
                string? existing = ExistingFolderIdOf(error);
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The parent folder already has a folder named '" + name + "' (Outlook compares names case-insensitively): "
                    + (existing != null
                        ? "its folderId is " + existing + " - use that one."
                        : "its folderId would not read - find_folder shows it.")
                    + nothing);
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.NotStarted, out string earlyFailure))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Outlook failed before the folder was made (" + earlyFailure + ")." + nothing + " Retry when Outlook is "
                    + "responsive (see outlook_health).");
            }

            if (error != null && error.StartsWith("SiblingsUnreadable:", StringComparison.Ordinal))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Refused: the parent's folders could not all be read (" + error.Substring("SiblingsUnreadable:".Length)
                    + "), so whether it already has a folder named '" + name + "' is not known, and a folder made now could "
                    + "not be told from one that was there." + nothing + " Retry when Outlook is responsive (see "
                    + "outlook_health), or look with find_folder.");
            }

            if (error != null && error.StartsWith("CreateFailed:", StringComparison.Ordinal))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Outlook refused to create the folder (" + error.Substring("CreateFailed:".Length) + "), and the parent "
                    + "was checked afterwards: no folder of that name is there." + nothing);
            }

            if (error != null && error.StartsWith("CreateUnconfirmed:", StringComparison.Ordinal))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unknown,
                    "Outlook failed while creating the folder (" + error.Substring("CreateUnconfirmed:".Length) + "), and the "
                    + "parent's folders could not be read again afterwards, so WHETHER A FOLDER NAMED '" + name + "' WAS "
                    + "CREATED IS UNKNOWN - look with find_folder before trying again.");
            }

            string? madeEntryId = MadeButUnreadEntryIdOf(error);
            if (madeEntryId != null)
            {
                string made = OutlookIds.FolderIdFromEntryId(madeEntryId) ?? "unknown";
                return new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The folder WAS created (folderId " + made + ") but could not be read back. Do not create it again; "
                    + "find_folder shows it.");
            }

            switch (error)
            {
                case "ParentFolderNotFound":
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unchanged,
                        DescribeFolderNotOpened("parent_id", parentId, null) + nothing);
                case "TargetNotAMailFolder":
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unchanged,
                        "Refused: the parent holds neither mail nor contacts (it is a calendar or another folder), and this "
                        + "tool makes mail folders and contacts folders only." + nothing);
                case ContactErrorTokens.HiddenFolder:
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unchanged,
                        "Refused: the parent is a contacts folder Outlook keeps for itself." + nothing);
                case "TargetIsDeletedItems":
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unchanged,
                        "Refused: folders are not made in Deleted Items or under it - that is the bin." + nothing);
                case "TargetIsOutbox":
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unchanged,
                        "Refused: folders are not made in the Outbox." + nothing);
                case SpecialFolderGuards.TargetGuardUnreadable:
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unchanged,
                        "Refused: whether the parent is the store's Deleted Items (or under it) or its Outbox could not be "
                        + "checked - Outlook would not say which folders those are." + nothing
                        + " Retry when Outlook is responsive (see outlook_health).");
                case SpecialFolderGuards.TargetPathUnreadable:
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unchanged,
                        "Refused: whether the parent stands in Deleted Items could not be checked - Outlook did not give every "
                        + "folder above it - and folders are not made in the bin." + nothing
                        + " Retry when Outlook is responsive (see outlook_health).");
                default:
                    // Everything above is decided before Folders.Add runs or checked after it. This is any other
                    // failure, also of that call.
                    return new OperationOutcomeException(
                        Com.MutationOutcome.Unknown,
                        "Creating the folder failed (" + (error ?? "unknown") + "). WHETHER IT WAS CREATED IS UNKNOWN - look "
                        + "with find_folder before trying again.");
            }
        }

        // ------------------------------------------------------------------ move_mail

        /// <summary>
        /// Moves 1 to 50 items (hit ids or EntryIDs) into the folder <paramref name="folderId"/>, within one store: an
        /// item of another store than the folder's is refused by itself. The folder is checked once, before any item:
        /// one that does not open, the top of a store, Deleted Items or anything under it, the Outbox or a folder that
        /// is not for mail refuses the whole call with nothing moved. It makes no folder.
        /// </summary>
        public MoveMailOutcome MoveMail(IReadOnlyList<string>? ids, string? folderId)
        {
            return MoveItems(ids, folderId, anyClass: false);
        }

        /// <summary>
        /// <see cref="MoveMail"/>, and with <paramref name="anyClass"/> also for items that are no mail: the search
        /// check counts a bounce, a receipt or a meeting request like any mail, so the repair that moves what Windows
        /// Search cannot read has to move those too.
        /// </summary>
        internal MoveMailOutcome MoveItems(IReadOnlyList<string>? ids, string? folderId, bool anyClass)
        {
            IReadOnlyList<string> requestIds = ValidateMoveIds(ids);
            if (string.IsNullOrWhiteSpace(folderId))
            {
                throw new ArgumentException(
                    "folder_id is required: the ID of the folder to move the mail into - get it from find_folder or "
                    + "list_folders, and make a folder that is not there yet with create_folder first.",
                    "folder_id");
            }

            string targetEntryId = DecodeFolderIdOrThrow(folderId, "folder_id");
            ComFolderDetail target = DescribeFolderOrThrow(folderId!, targetEntryId, "folder_id");
            string targetEcho = target.PathSegments.Count > 0 ? FolderScopeResolver.JoinNames(target.PathSegments) : target.Name;
            string? refusal = target.IsStoreRoot ? "TargetIsStoreRoot" : target.RefusedAsTarget;
            if (refusal != null)
            {
                const string nothing = "Nothing was moved.";
                string said = DescribeMoveRefusal(refusal, targetEcho);
                throw new OperationOutcomeException(Com.MutationOutcome.Unchanged, said.Contains(nothing) ? said : said + " " + nothing);
            }

            List<MoveItemView> items = MoveBatch(
                requestIds,
                (string id, int itemBudgetMs, out bool auditFailed) => MoveOne(id, target.EntryId, targetEcho, anyClass, itemBudgetMs, out auditFailed));

            int movedCount = items.Count(i => i.Ok);
            return new MoveMailOutcome
            {
                Requested = requestIds.Count,
                Moved = movedCount,
                Failed = items.Count - movedCount,
                TargetFolder = targetEcho,
                TargetFolderId = OutlookIds.FolderIdFromEntryId(target.EntryId),
                TargetStore = target.StoreDisplayName,
                TargetStoreId = StoreIdForEntries(target.StoreEntryId, target.EntryId),
                Items = items,
                Advice = movedCount > 0 ? new[] { MoveEntryIdAdvice } : null,
            };
        }

        private MoveItemView MoveOne(string id, string targetEntryId, string targetEcho, bool anyClass, int itemBudgetMs, out bool auditFailed)
        {
            Stopwatch itemClock = Stopwatch.StartNew();
            auditFailed = false;
            MoveItemView? unresolved = ResolveMoveId(id, itemBudgetMs, out string entryId, out string? storeId, out string? hitId);
            if (unresolved != null)
            {
                return unresolved;
            }

            int timeLeft = (int)Math.Max(0, itemBudgetMs - itemClock.ElapsedMilliseconds);
            if (timeLeft < MinimumItemBudgetMs)
            {
                return FailedItem(id, BatchBudgetExhaustedMessage);
            }

            try
            {
                (ComMoveItemResult? moved, string? comError) = _gateway.Run(
                    s =>
                {
                    ComMoveItemResult? r = s.TryMoveItemToFolder(entryId, storeId, targetEntryId, out string? e, anyClass);
                    if (ShouldSearchOtherStores(storeId, r != null, e))
                    {
                        foreach (ComStoreDetail candidate in GetStoreDetails(s))
                        {
                            r = s.TryMoveItemToFolder(entryId, candidate.StoreId, targetEntryId, out e, anyClass);
                            if (!KeepSearchingStores(r != null, e))
                            {
                                break;
                            }
                        }
                    }

                    return (r, e);
                },
                    timeLeft,
                    allowConnectFloor: true);

                if (moved == null)
                {
                    return FailedItem(id, DescribeMoveFailure(comError, targetEcho), MoveFailureOutcome(comError));
                }

                return CompleteMove("move_mail", id, hitId, moved, out auditFailed);
            }
            catch (OutlookUnavailableException)
            {
                throw;
            }
            catch (OutlookNotReadyException ex)
            {
                // Raised before the move was sent.
                return FailedItem(id, ex.Message);
            }
            catch (TimeoutException ex)
            {
                return FailedItem(id, BatchItemTimedOutMessage(ex.Message), Com.MutationOutcome.Unknown);
            }
            catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException)
            {
                // One item that fails does not end the others.
                return FailedItem(id, ex.Message, OutcomeOf(ex));
            }
        }

        // ------------------------------------------------------------------ goto_folder / show_search_results

        /// <summary>
        /// Navigates the user's Outlook window to the folder <paramref name="folderId"/>, or - when that is
        /// null - to the Inbox of the store <paramref name="storeId"/>.
        /// </summary>
        public GotoFolderOutcome GotoFolder(string? folderId = null, string? storeId = null)
        {
            NavigationTarget target = ResolveNavigationTarget(folderId, storeId, required: true)!;
            ComExplorerState state = _gateway.Run(s =>
            {
                ComExplorerState? result = s.TryGotoFolder(target.FolderEntryId, target.StoreEntryId, out string? error);
                return result ?? throw BuildNavigationError(error);
            });

            return new GotoFolderOutcome
            {
                Store = target.StoreName,
                StoreId = target.StoreId,
                Folder = target.FolderPath ?? OutlookComSession.ToStoreRelativeFolderPath(state.CurrentFolderPath, target.StoreName),
                FolderId = OutlookIds.FolderIdFromEntryId(state.CurrentFolderEntryId) ?? target.FolderId,
                ExplorerFolderPath = state.CurrentFolderPath,
                ExplorerCaption = state.Caption,
                Displayed = true,
            };
        }

        /// <summary>
        /// Shows a result list in Outlook's own search UI, after navigating to the folder
        /// <paramref name="folderId"/> or the Inbox of the store <paramref name="storeId"/> when either is given.
        /// </summary>
        public ShowSearchResultsOutcome ShowSearchResults(
            string query, string scope = "current_folder", string? folderId = null, string? storeId = null)
        {
            if (string.IsNullOrWhiteSpace(query))
            {
                throw new ArgumentException("query is required.", nameof(query));
            }

            if (query.Length > ShowSearchQueryCharsCap)
            {
                throw new ArgumentException(
                    "query is too long for the Outlook search box (max "
                    + ShowSearchQueryCharsCap.ToString(CultureInfo.InvariantCulture) + " chars).",
                    nameof(query));
            }

            foreach (char c in query)
            {
                if (char.IsControl(c))
                {
                    throw new ArgumentException("query must not contain control characters.", nameof(query));
                }
            }

            int olScope = MapSearchScope(scope);
            NavigationTarget? target = ResolveNavigationTarget(folderId, storeId, required: false);
            ComExplorerState state = _gateway.Run(s =>
            {
                ComExplorerState? result = s.TryShowSearchResults(
                    query, olScope, target?.FolderEntryId, target?.StoreEntryId, out string? error);
                return result ?? throw BuildNavigationError(error);
            });

            List<string>? advice = null;
            if (HealthReporting.ReadUiSearchBackendFromRegistry() == HealthReporting.UiSearchBackendServerAssisted)
            {
                advice = new List<string> { ServerAssistedUiSearchAdvice };
            }

            return new ShowSearchResultsOutcome
            {
                Query = query,
                Scope = NormalizeScopeName(scope),
                ExplorerFolderPath = state.CurrentFolderPath,
                ExplorerCaption = state.Caption,
                Displayed = true,
                Advice = advice,
            };
        }

        /// <summary>Where a show-me tool navigates: a folder by its entry id, or a store's Inbox by the store's own entry id.</summary>
        private sealed class NavigationTarget
        {
            internal string? FolderEntryId { get; set; }

            internal string? FolderId { get; set; }

            internal string? FolderPath { get; set; }

            internal string? StoreEntryId { get; set; }

            internal string StoreName { get; set; } = string.Empty;

            internal string? StoreId { get; set; }
        }

        /// <summary>
        /// The folder or store a show-me tool was given. A folder is opened to read first, so that one that is gone is
        /// refused before the window moves. Null when neither is given and none is <paramref name="required"/>.
        /// </summary>
        private NavigationTarget? ResolveNavigationTarget(string? folderId, string? storeId, bool required)
        {
            if (folderId != null)
            {
                string entryId = DecodeFolderIdOrThrow(folderId, "folder_id");
                CheckFolderInRequestedStore(storeId, OutlookIds.ProviderUidHexOf(entryId), folderId);
                ComFolderDetail detail = DescribeFolderOrThrow(folderId, entryId, "folder_id");
                return new NavigationTarget
                {
                    FolderEntryId = detail.EntryId,
                    FolderId = OutlookIds.FolderIdFromEntryId(detail.EntryId),
                    FolderPath = FolderScopeResolver.JoinNames(detail.PathSegments),
                    StoreEntryId = detail.StoreEntryId,
                    StoreName = detail.StoreDisplayName,
                    StoreId = StoreIdForEntries(detail.StoreEntryId, detail.EntryId),
                };
            }

            if (storeId != null)
            {
                ComStoreDetail store = ResolveStoreId(storeId, "store_id");
                return new NavigationTarget
                {
                    StoreEntryId = store.StoreId,
                    StoreName = store.DisplayName,
                    StoreId = StoreIdOf(store),
                };
            }

            if (required)
            {
                throw new ArgumentException(
                    "Pass folder_id (the folder to show - from find_folder or list_folders) or store_id (to show that "
                    + "store's Inbox - from list_accounts).",
                    "folder_id");
            }

            return null;
        }

        private static Exception BuildNavigationError(string? error)
        {
            if (error == "StoreNotFound")
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The store could not be opened in Outlook, so nothing was opened or moved on screen. list_accounts "
                    + "lists the stores with their storeId.");
            }

            if (error == "FolderNotFound")
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The folder could not be opened in Outlook, so nothing was opened or moved on screen. Get a current "
                    + "folderId from find_folder or list_folders.");
            }

            return new OperationOutcomeException(
                Com.MutationOutcome.Unknown,
                "Outlook could not confirm the requested view (" + (error ?? "unknown") + "). THE WINDOW MAY HAVE MOVED "
                + "ANYWAY: an Explorer can have been created and shown, the current folder set, and a search started "
                + "before this failed. Ask the user what they can see before navigating again.");
        }

        // ------------------------------------------------------------------ list_folders

        /// <summary>The walked folders of a store, or of all of them under an empty text, for the pages of list_folders.</summary>
        private readonly KeptForPages<string, ComFolderTree> _folderPages = new KeptForPages<string, ComFolderTree>();

        /// <summary>
        /// list_folders: the folders of every store, or of the store <paramref name="storeId"/> names, in pages of a
        /// stable order. Each folder carries its folderId, and each store its storeId and the ID of its root folder,
        /// which is the parent_id for a folder at its top. The folders are walked once for all pages.
        /// </summary>
        public FoldersOutcome ListFolders(string? storeId = null, int offset = 0)
        {
            if (offset < 0)
            {
                offset = 0;
            }

            ComStoreDetail? detail = storeId == null ? null : ResolveStoreId(storeId, "store_id");
            ComFolderTree tree = _folderPages.For(
                detail?.StoreId ?? string.Empty, offset, () => _gateway.Run(s => s.ListFolders(detail?.StoreId, FolderWalkAbsoluteCap)));
            FoldersOutcome page = PageFolders(tree, offset, TryGetStoreDetailsForIds());
            if (page.NextOffset == null)
            {
                _folderPages.Forget();
            }

            return page;
        }
    }
}
