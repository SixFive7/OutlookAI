// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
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
        /// Folders of another person's mailbox: the SCOPE of that whole mailbox and equalities on the folders' own
        /// names, the only shape that reaches a subfolder there.
        /// </summary>
        DelegateFlat = 3,

        /// <summary>
        /// A folder of another person's mailbox with its subfolders, whose names are not known or are more than
        /// <see cref="FolderScopeResolver.DelegateFolderOrSetCap"/>: the query takes the whole mailbox, and what stands
        /// outside the folder is no hit (<see cref="SearchCheck.SearchedPlaces"/>).
        /// </summary>
        DelegateWidened = 4,

        /// <summary>
        /// The profile has the store and the index has no address for it
        /// (<see cref="FolderScopeResolver.ForUnindexedStore"/>). A search refuses then, unless the store holds no
        /// mail.
        /// </summary>
        StoreNotIndexed = 5,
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
            string? requestedFolder,
            bool folderTreeTruncated = false)
        {
            Kind = kind;
            Scope = scope;
            StoreScope = storeScope;
            FolderPaths = folderPaths;
            IsDelegateStore = isDelegateStore;
            RequestedFolder = requestedFolder;
            FolderTreeTruncated = folderTreeTruncated;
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

        /// <summary>
        /// True when the folder walk of another person's mailbox stopped at its limit or its depth, so that names are
        /// missing in <see cref="FolderPaths"/>. The caller then leaves those out of the query, which would miss
        /// folders, and what stands elsewhere is no hit.
        /// </summary>
        public bool FolderTreeTruncated { get; }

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
    /// error. So the SCOPE is the whole mailbox and the folders are matched by name.
    /// </para>
    /// <para>
    /// A primary store has the folders between in both, so there the folder's own address is the SCOPE.
    /// </para>
    /// </summary>
    public static class FolderScopeResolver
    {
        /// <summary>
        /// The most folder paths one query for another person's mailbox matches; with more it takes the whole mailbox.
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
        /// The scope of another person's mailbox: always the whole mailbox, with the folders as paths to match
        /// (<see cref="FolderScopeResolver"/> says why).
        /// <para>
        /// Folders are given as their names from the mailbox's top down and compared name by name, because a name can
        /// hold <c>/</c> and can begin or end with a space. That the index keeps such names unchanged was measured in a
        /// primary store, not in another person's mailbox.
        /// </para>
        /// </summary>
        /// <param name="delegateStoreScope">
        /// <c>mapi16://{SID}/&lt;host&gt;($hash)/1/&lt;delegate&gt;</c>.
        /// </param>
        /// <param name="folderSegments">The folder, or null for the whole mailbox.</param>
        /// <param name="comFolderSegments">
        /// Every folder of the mailbox, as Outlook has them
        /// (<see cref="OutlookAI.Core.Com.ComFolderPathList.Segments"/>). Null when Outlook did not give them: a
        /// question with subfolders then takes the whole mailbox, because their names are not known.
        /// </param>
        /// <param name="comFolderPathsTruncated">
        /// True when the folder walk stopped before its end (<see cref="FolderScopeResolution.FolderTreeTruncated"/>).
        /// </param>
        public static FolderScopeResolution ForDelegateStoreSegments(
            string delegateStoreScope,
            IReadOnlyList<string>? folderSegments,
            bool includeSubfolders,
            IReadOnlyList<IReadOnlyList<string>>? comFolderSegments,
            bool comFolderPathsTruncated = false)
        {
            if (string.IsNullOrWhiteSpace(delegateStoreScope))
            {
                throw new ArgumentException("Delegate store scope is required.", nameof(delegateStoreScope));
            }

            string root = delegateStoreScope.TrimEnd('/');
            if (folderSegments == null || folderSegments.Count == 0)
            {
                return new FolderScopeResolution(
                    FolderScopeKind.WholeStore, root, root, null, true, null, comFolderPathsTruncated);
            }

            if (!MapiItemUrl.TryBuildFolderPathDisplay(root, out string? rootPath) || rootPath == null)
            {
                throw new ArgumentException(
                    "Delegate store scope is not a mapi URL: " + delegateStoreScope,
                    nameof(delegateStoreScope));
            }

            string normalized = JoinNames(folderSegments);
            string leaf = folderSegments[folderSegments.Count - 1];
            if (!includeSubfolders)
            {
                return new FolderScopeResolution(
                    FolderScopeKind.DelegateFlat,
                    root,
                    root,
                    new[] { rootPath + "/" + leaf },
                    true,
                    normalized,
                    comFolderPathsTruncated);
            }

            if (comFolderSegments == null)
            {
                // The names of the subfolders are not known. Too much is put right later; the one name alone would
                // leave out the subfolders that were asked for.
                return new FolderScopeResolution(
                    FolderScopeKind.DelegateWidened, root, root, null, true, normalized);
            }

            List<string> leaves = SubtreeLeafNames(comFolderSegments, folderSegments, leaf);
            if (leaves.Count > DelegateFolderOrSetCap)
            {
                return new FolderScopeResolution(
                    FolderScopeKind.DelegateWidened, root, root, null, true, normalized, comFolderPathsTruncated);
            }

            List<string> paths = new List<string>(leaves.Count);
            foreach (string name in leaves)
            {
                paths.Add(rootPath + "/" + name);
            }

            return new FolderScopeResolution(
                FolderScopeKind.DelegateFlat,
                root,
                root,
                paths,
                true,
                normalized,
                comFolderPathsTruncated);
        }

        /// <summary>
        /// The names of the folder and of everything below it, each once whatever its case: the index cannot tell two
        /// folders of one name apart here.
        /// </summary>
        private static List<string> SubtreeLeafNames(
            IReadOnlyList<IReadOnlyList<string>> comFolderSegments,
            IReadOnlyList<string> requestedFolder,
            string requestedLeaf)
        {
            List<string> ordered = new List<string> { requestedLeaf };
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { requestedLeaf };
            foreach (IReadOnlyList<string>? path in comFolderSegments)
            {
                if (path == null || !IsBelow(path, requestedFolder))
                {
                    continue;
                }

                string leaf = path[path.Count - 1];
                if (leaf.Length > 0 && seen.Add(leaf))
                {
                    ordered.Add(leaf);
                }
            }

            return ordered;
        }

        /// <summary>
        /// Whether <paramref name="path"/> lies below <paramref name="folder"/>, name by name: <c>a/b</c> as one
        /// folder's name is not below <c>a</c>.
        /// </summary>
        private static bool IsBelow(IReadOnlyList<string> path, IReadOnlyList<string> folder)
        {
            if (path.Count <= folder.Count)
            {
                return false;
            }

            for (int i = 0; i < folder.Count; i++)
            {
                if (!string.Equals(path[i], folder[i], StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }
            }

            return true;
        }
    }
}
