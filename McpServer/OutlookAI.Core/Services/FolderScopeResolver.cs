// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>How a mailbox, a folder and include_subfolders became conditions of an index query.</summary>
    public enum FolderScopeKind
    {
        /// <summary>No folder was given: the whole mailbox.</summary>
        WholeStore = 0,

        /// <summary>
        /// A folder of a primary store with its subfolders: the folder's URL as SCOPE, which takes in what is below it.
        /// </summary>
        PrimaryRecursive = 1,

        /// <summary>
        /// A folder of a primary store without its subfolders: its SCOPE and one equality on the folder path.
        /// </summary>
        PrimaryNonRecursive = 2,

        /// <summary>
        /// A folder of another person's mailbox: the SCOPE of that whole mailbox. The folders' own names come with the
        /// comparison, which finds them by their ids (<see cref="FolderScopeResolver.ForDelegateStore"/>).
        /// </summary>
        DelegateFolder = 3,

        /// <summary>
        /// The profile has the store and the index has no address for it
        /// (<see cref="FolderScopeResolver.ForUnindexedStore"/>). A search refuses then, unless the store holds no
        /// mail.
        /// </summary>
        StoreNotIndexed = 4,
    }

    /// <summary>The conditions of an index query for one mailbox or folder.</summary>
    public sealed class FolderScopeResolution
    {
        internal FolderScopeResolution(
            FolderScopeKind kind,
            string? scope,
            string? storeScope,
            IReadOnlyList<string>? folderPaths,
            bool isDelegateStore,
            string? requestedFolder)
        {
            Kind = kind;
            Scope = scope;
            StoreScope = storeScope;
            FolderPaths = folderPaths;
            IsDelegateStore = isDelegateStore;
            RequestedFolder = requestedFolder;
        }

        /// <summary>
        /// The SCOPE, or null when the index has no address for the store. A query without a SCOPE would search every
        /// mailbox of the profile, so look at <see cref="IndexAddressable"/> first and ask the index nothing when it is
        /// false.
        /// </summary>
        public string? Scope { get; }

        /// <summary>
        /// The SCOPE of the whole store the folder is in, for a question about the store; null like
        /// <see cref="Scope"/>.
        /// </summary>
        public string? StoreScope { get; }

        /// <summary>
        /// The folder paths that may match, besides the SCOPE; null when the SCOPE is the only condition.
        /// </summary>
        public IReadOnlyList<string>? FolderPaths { get; }

        public FolderScopeKind Kind { get; }

        /// <summary>True for another person's mailbox, which the index keeps under <c>/1/</c>.</summary>
        public bool IsDelegateStore { get; }

        /// <summary>
        /// The names of the folder that was asked for, joined by <c>/</c>, for reading; null for the whole store.
        /// </summary>
        public string? RequestedFolder { get; }

        /// <summary>Whether the index can be asked about this store.</summary>
        public bool IndexAddressable => Kind != FolderScopeKind.StoreNotIndexed;
    }

    /// <summary>
    /// Turns a mailbox, a folder and <c>include_subfolders</c> into the conditions of an index query. It asks neither
    /// Outlook nor the index.
    /// <para>
    /// <b>The index files another person's mailbox flat.</b> A folder there has the address
    /// <c>&lt;host&gt;/1/&lt;mailbox&gt;/&lt;name of the folder&gt;</c>, with every folder between left out, and its
    /// <c>System.ItemFolderPathDisplay</c> is as flat. An address with the folders between finds nothing, without an
    /// error. So the SCOPE is the whole mailbox and the folders are matched by their paths there.
    /// </para>
    /// <para>
    /// A primary store has the folders between in both, so there the folder's own address is the SCOPE.
    /// </para>
    /// </summary>
    public static class FolderScopeResolver
    {
        /// <summary>
        /// The most folder paths one query for another person's mailbox matches. With more it takes the whole mailbox, and
        /// what stands outside the folder is no hit (<see cref="SearchCheck.SearchedPlaces"/>).
        /// Measured against Windows Search: a query takes 43 ms without them, 71 ms with 40 and 101 ms with 80, and
        /// between 95 and 100 the provider fails with 0x8000FFFF.
        /// </summary>
        public const int DelegateFolderOrSetCap = 40;

        /// <summary>
        /// The scope of a primary store: the whole store without a folder, and otherwise the folder's own address.
        /// <para>
        /// The folder is given as its names from the store's top down, as Outlook has them. Each is written the way the
        /// index writes it (<see cref="MapiUrlSegment.Encode"/>), on its own: <c>50% off</c> becomes <c>.../0/50%25
        /// off</c>, and the folder <c>a/b</c> becomes <c>.../a%2Fb</c>, which is one folder and not two.
        /// </para>
        /// </summary>
        public static FolderScopeResolution ForPrimaryStoreSegments(
            string storePrefix, IReadOnlyList<string>? folderSegments, bool includeSubfolders)
        {
            if (string.IsNullOrWhiteSpace(storePrefix))
            {
                throw new ArgumentException("Store prefix is required.", nameof(storePrefix));
            }

            if (folderSegments == null || folderSegments.Count == 0)
            {
                return new FolderScopeResolution(
                    FolderScopeKind.WholeStore, storePrefix, storePrefix, null, false, null);
            }

            return BuildPrimary(storePrefix, folderSegments.Select(MapiUrlSegment.Encode).ToList(), folderSegments, includeSubfolders);
        }

        /// <summary>
        /// The scope of a folder by the address of its own row in the index, <paramref name="folderRowUrl"/>. That is
        /// where the index has the folder's mail now: when a folder is renamed or moved, its row and its mail go to the
        /// new address together, some time after Outlook. Throws when the address is not one of a folder of
        /// <paramref name="storePrefix"/>.
        /// </summary>
        public static FolderScopeResolution ForIndexedFolder(string storePrefix, string folderRowUrl, bool includeSubfolders)
        {
            if (string.IsNullOrWhiteSpace(storePrefix))
            {
                throw new ArgumentException("Store prefix is required.", nameof(storePrefix));
            }

            string prefix = storePrefix.TrimEnd('/') + "/0/";
            string url = (folderRowUrl ?? string.Empty).TrimEnd('/');
            if (!url.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) || url.Length == prefix.Length)
            {
                throw new ArgumentException("The folder row's URL is not a folder of the store: " + folderRowUrl, nameof(folderRowUrl));
            }

            List<string> encoded = url.Substring(prefix.Length).Split('/').ToList();
            List<string> names = encoded.Select(MapiUrlSegment.Decode).ToList();
            return BuildPrimary(storePrefix.TrimEnd('/'), encoded, names, includeSubfolders);
        }

        /// <summary>How a folder is shown. It is never read back, because a name can hold <c>/</c>.</summary>
        public static string JoinNames(IReadOnlyList<string>? names)
        {
            return names == null ? string.Empty : string.Join("/", names);
        }

        /// <summary>
        /// The scope of a folder of a primary store, from its names and from the same names as the index writes them.
        /// <para>
        /// The index does not match a SCOPE that ends in white space, and a folder's name can end in it. So with
        /// subfolders the address of such a folder gets its <c>/</c>, and without them the SCOPE is the folder above
        /// it, and the folder path, which holds the space, does the rest.
        /// </para>
        /// </summary>
        private static FolderScopeResolution BuildPrimary(
            string storePrefix, IReadOnlyList<string> encodedSegments, IReadOnlyList<string> names, bool includeSubfolders)
        {
            string requested = JoinNames(names);
            string scope = storePrefix + "/0/" + string.Join("/", encodedSegments);
            bool endsWithSpace = EndsWithWhitespace(names[names.Count - 1]);
            if (includeSubfolders)
            {
                return new FolderScopeResolution(
                    FolderScopeKind.PrimaryRecursive, endsWithSpace ? scope + "/" : scope, storePrefix, null, false, requested);
            }

            if (!MapiItemUrl.TryBuildFolderPathDisplay(scope, out string? displayPath) || displayPath == null)
            {
                // Without the equality the folder's subfolders are in the answer too; without the SCOPE the whole
                // mailbox would be.
                return new FolderScopeResolution(
                    FolderScopeKind.PrimaryRecursive, scope, storePrefix, null, false, requested);
            }

            string boundScope = scope;
            if (endsWithSpace)
            {
                boundScope = storePrefix;
                if (encodedSegments.Count > 1)
                {
                    boundScope = storePrefix + "/0/" + string.Join("/", encodedSegments.Take(encodedSegments.Count - 1));
                    if (EndsWithWhitespace(names[names.Count - 2]))
                    {
                        boundScope += "/";
                    }
                }
            }

            return new FolderScopeResolution(
                FolderScopeKind.PrimaryNonRecursive, boundScope, storePrefix, new[] { displayPath },
                false, requested);
        }

        /// <summary>Whether the index would not match a SCOPE that ends in this name.</summary>
        private static bool EndsWithWhitespace(string name)
        {
            return name.Length > 0 && char.IsWhiteSpace(name[name.Length - 1]);
        }

        /// <summary>
        /// A store the profile has and the index has no address for: a data file that is not indexed, or any store
        /// while Windows Search is off or still building. It is no error here, because the search check says what is
        /// wrong and what repairs it, and answers for a store without mail. A store the profile does not have is
        /// refused by the caller.
        /// </summary>
        /// <param name="folder">The folder that was asked for, which the answer names.</param>
        public static FolderScopeResolution ForUnindexedStore(string? folder)
        {
            return new FolderScopeResolution(
                FolderScopeKind.StoreNotIndexed,
                scope: null,
                storeScope: null,
                folderPaths: null,
                isDelegateStore: false,
                requestedFolder: folder);
        }

        /// <summary>
        /// The scope of another person's mailbox, or of a folder in it: always the whole mailbox
        /// (<see cref="FolderScopeResolver"/> says why). Which paths the folder and those below it have in the index is
        /// not said here: the comparison with Outlook reads every folder of the mailbox by its id, and the query takes
        /// the paths of those it found.
        /// </summary>
        /// <param name="delegateStoreScope">
        /// <c>mapi16://{SID}/&lt;host&gt;($hash)/1/&lt;delegate&gt;</c>.
        /// </param>
        /// <param name="folder">The names of the folder, joined, or null for the whole mailbox.</param>
        public static FolderScopeResolution ForDelegateStore(string delegateStoreScope, string? folder)
        {
            if (string.IsNullOrWhiteSpace(delegateStoreScope))
            {
                throw new ArgumentException("Delegate store scope is required.", nameof(delegateStoreScope));
            }

            string root = delegateStoreScope.TrimEnd('/');
            return new FolderScopeResolution(
                folder == null ? FolderScopeKind.WholeStore : FolderScopeKind.DelegateFolder, root, root, null, true, folder);
        }
    }
}
