using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>How a store + folder + include_subfolders request was turned into index predicates.</summary>
    public enum FolderScopeKind
    {
        /// <summary>No folder given: the whole store subtree (a bare recursive SCOPE).</summary>
        WholeStore = 0,

        /// <summary>Primary store, subfolders included: today's recursive SCOPE on the folder URL.</summary>
        PrimaryRecursive = 1,

        /// <summary>Primary store, subfolders excluded: folder SCOPE + one folder-path equality.</summary>
        PrimaryNonRecursive = 2,

        /// <summary>
        /// Delegate store: the delegate STORE ROOT scope plus folder-path equalities on
        /// FLAT leaf names - the only shape that reaches a delegate subfolder at all.
        /// </summary>
        DelegateFlat = 3,

        /// <summary>
        /// Delegate store, subfolders requested but the leaf set could not be narrowed
        /// (no folder tree available, or the set exceeded
        /// <see cref="FolderScopeResolver.DelegateFolderOrSetCap"/>): the query widened to
        /// the whole delegate store - a SUPERSET of what was asked, never a subset, and
        /// always reported.
        /// </summary>
        DelegateWidened = 4,

        /// <summary>
        /// The store exists in the PROFILE but the local index has no scope that addresses
        /// it, so there is nothing to query the index tier with. The freshness sweep covers
        /// the store on its own and the answer says so; see
        /// <see cref="FolderScopeResolver.ForUnindexedStore"/> for why this is a resolution
        /// rather than an error.
        /// </summary>
        StoreNotIndexed = 5,
    }

    /// <summary>
    /// The index predicates one store+folder request resolves to, plus everything the
    /// caller must tell the agent about (widening, leaf collisions). Data only.
    /// </summary>
    public sealed class FolderScopeResolution
    {
        internal FolderScopeResolution(
            FolderScopeKind kind,
            string? scope,
            string? storeScope,
            IReadOnlyList<string>? folderPaths,
            bool isDelegateStore,
            string? requestedFolder,
            IReadOnlyList<string>? collidingLeafNames,
            bool folderTreeUnavailable,
            bool folderTreeTruncated = false)
        {
            Kind = kind;
            Scope = scope;
            StoreScope = storeScope;
            FolderPaths = folderPaths;
            IsDelegateStore = isDelegateStore;
            RequestedFolder = requestedFolder;
            CollidingLeafNames = collidingLeafNames;
            FolderTreeUnavailable = folderTreeUnavailable;
            FolderTreeTruncated = folderTreeTruncated;
        }

        /// <summary>
        /// The SCOPE predicate value, or null when the index cannot address this store at
        /// all (<see cref="FolderScopeKind.StoreNotIndexed"/>).
        /// <para>
        /// NULLABLE ON PURPOSE, and it is the whole point of that kind. Null here means
        /// "do not query the index tier"; it must never be read as "query it without a
        /// SCOPE", because an unscoped query answers a store-scoped request with the whole
        /// profile's mail. Callers branch on <see cref="IndexAddressable"/> rather than
        /// null-coalescing this to anything.
        /// </para>
        /// </summary>
        public string? Scope { get; }

        /// <summary>
        /// The whole-store SCOPE this folder lives under. The zero-row guard falls back to
        /// it: rows here but none under the folder bound means the FOLDER did not resolve,
        /// which is a different answer from "the folder holds no match". Null under
        /// <see cref="FolderScopeKind.StoreNotIndexed"/>, where there is no such scope and
        /// the guard does not run.
        /// </summary>
        public string? StoreScope { get; }

        /// <summary>Folder-path equalities ORed with the scope; null = recursive scope only.</summary>
        public IReadOnlyList<string>? FolderPaths { get; }

        /// <summary>Which shape was chosen.</summary>
        public FolderScopeKind Kind { get; }

        /// <summary>True when the scope addresses a delegate (<c>/1/</c>) store.</summary>
        public bool IsDelegateStore { get; }

        /// <summary>The store-relative folder path the caller asked for (null = whole store).</summary>
        public string? RequestedFolder { get; }

        /// <summary>
        /// Leaf names inside the requested delegate subtree that more than one COM folder
        /// shares. The flat delegate index namespace cannot separate them, so results may
        /// OVER-return - never silently (v3.MD constraint C3).
        /// </summary>
        public IReadOnlyList<string>? CollidingLeafNames { get; }

        /// <summary>True when the delegate folder tree could not be read (Outlook down).</summary>
        public bool FolderTreeUnavailable { get; }

        /// <summary>
        /// True when the delegate folder tree WAS read and is short of the mailbox's real
        /// folder set, because the COM walk hit its absolute cap or its depth guard (gap
        /// G4). The leaf names built from it are then incomplete, and the flat delegate
        /// namespace matches by name - so folders whose names are missing are searched by
        /// no tier at all.
        /// <para>
        /// Distinct from <see cref="FolderTreeUnavailable"/>, which means there was no tree
        /// to read: that widens the scope (over-return, the safe direction), while this one
        /// NARROWS it silently, which is the direction this whole contract exists to catch.
        /// </para>
        /// </summary>
        public bool FolderTreeTruncated { get; }

        /// <summary>True when the query covers more than was asked and the caller must say so.</summary>
        public bool Widened => Kind == FolderScopeKind.DelegateWidened;

        /// <summary>
        /// Whether the index tier can be asked about this scope at all. False only for
        /// <see cref="FolderScopeKind.StoreNotIndexed"/>, where the caller must SKIP the
        /// index query rather than run it unscoped, and report that it did.
        /// </summary>
        public bool IndexAddressable => Kind != FolderScopeKind.StoreNotIndexed;
    }

    /// <summary>
    /// Turns a store scope + store-relative folder path + <c>include_subfolders</c> into
    /// the index-tier predicates. Pure logic - no COM, no index, fully unit-testable; the
    /// caller supplies the delegate store's COM folder paths when it has them.
    /// <para>
    /// ⚠ THE DELEGATE (<c>/1/</c>) INDEX NAMESPACE IS FLAT (measured 2026-07-27). A
    /// delegate folder is indexed as <c>&lt;host&gt;/1/&lt;delegate&gt;/&lt;LEAF NAME&gt;</c>
    /// with every intermediate COM folder dropped, and its
    /// <c>System.ItemFolderPathDisplay</c> is flattened the same way. Building a NESTED
    /// delegate URL - what this code used to do - addresses a folder that does not exist,
    /// so it returned 0 rows, silently, for every delegate subfolder (~3,871 items across
    /// 15 subfolders on this profile). The fix: scope to the delegate STORE ROOT and match
    /// the flat leaf path (verified exact against COM: 594/594 and 142/142).
    /// </para>
    /// <para>
    /// Primary stores keep full nesting in both the URL and the display path, so they use
    /// the folder URL as the scope and narrow with one equality when subfolders are
    /// excluded.
    /// </para>
    /// </summary>
    public static class FolderScopeResolver
    {
        /// <summary>
        /// Most folder-path equalities the delegate recursive shape will OR together
        /// before it gives up and widens to the whole delegate store.
        /// <para>
        /// MEASURED (read-only ADODB battery, 2026-07-27, delegate store root, agent-sized
        /// TOP 26 + ORDER BY, warm best-of-3): bare SCOPE 43 ms; OR-set x10 53 ms; x20
        /// 59 ms; x40 71 ms; x80 101 ms - and the provider FAILS OUTRIGHT
        /// ("Catastrophic failure", 0x8000FFFF) between 95 and 100 literals. 40 keeps the
        /// worst case around +28 ms while leaving a 2.4x margin to the hard ceiling; the
        /// real delegate mailboxes here index 11 and 23 distinct folder paths in total, so
        /// the cap is never reached in practice.
        /// </para>
        /// </summary>
        public const int DelegateFolderOrSetCap = 40;

        /// <summary>
        /// Resolves a PRIMARY (store-type 0) store scope. <paramref name="folder"/> null
        /// = whole store; otherwise the folder URL is the scope and, when
        /// <paramref name="includeSubfolders"/> is false, one folder-path equality narrows
        /// it to that folder alone (its attachment rows included - they inherit the
        /// parent's folder display path).
        /// <para>
        /// ⚠ The folder URL spells each name the way the INDEX does
        /// (<see cref="MapiUrlSegment.EncodePath"/>): <c>% / \ * ?</c> percent-encoded, nothing
        /// else touched. It used to be the raw name, which addressed no folder at all for a
        /// name holding one of those characters - a folder called <c>50% off</c> is filed as
        /// <c>.../0/50%25 off</c> - so the search answered from the freshness sweep alone and
        /// the zero-row guard blamed the path. <see cref="FolderScopeResolution.RequestedFolder"/>
        /// keeps the raw name, which is what the sweep and the exhaustive scan look the folder
        /// up by in Outlook.
        /// </para>
        /// </summary>
        public static FolderScopeResolution ForPrimaryStore(string storePrefix, string? folder, bool includeSubfolders)
        {
            // The path as a plain '/'-split, empty parts kept where they are - byte for byte the
            // scope this method always built from a string.
            string? normalized = NormalizeFolder(folder);
            return ForPrimaryStoreSegments(storePrefix, normalized?.Split('/'), includeSubfolders);
        }

        /// <summary>
        /// As <see cref="ForPrimaryStore(string, string?, bool)"/>, for a folder given as its NAMES from
        /// the store's top down - what Outlook reports for a folder opened by its ID (Q131-Q136). A name
        /// may hold <c>/</c>: each name is encoded on its own (<see cref="MapiUrlSegment.Encode"/>), so the
        /// folder <c>a/b</c> is scoped as <c>.../a%2Fb</c>, the index's own spelling, and never as two
        /// folders (salvaged from the Q99 follow-up, branch <c>q99-name-encoding-followup</c>).
        /// <see cref="FolderScopeResolution.RequestedFolder"/> is the names joined by <c>/</c>, for
        /// reading only.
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
                    FolderScopeKind.WholeStore, storePrefix, storePrefix, null, false, null, null, false);
            }

            return BuildPrimary(storePrefix, folderSegments.Select(MapiUrlSegment.Encode).ToList(), folderSegments, includeSubfolders);
        }

        /// <summary>
        /// A folder found by its OWN index row (Q132 (i)): <paramref name="folderRowUrl"/> is the URL the
        /// index files the folder under, read off the row whose <c>System.ProviderItemID</c> is the node id
        /// its ID carries - so it is spelled the index's way already, and it is where the index has the
        /// folder's mail NOW, a rename or move the index has not re-filed yet included (measured: a row and
        /// its folder's items move together, never at both paths and never at neither). Its names, for the
        /// non-recursive bound and for reading, are the URL's segments decoded. Refused when the URL is not
        /// a folder of <paramref name="storePrefix"/>.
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

        /// <summary>The names of a folder joined by <c>/</c> - how a folder is shown, never read back.</summary>
        public static string JoinNames(IReadOnlyList<string>? names)
        {
            return names == null ? string.Empty : string.Join("/", names);
        }

        /// <summary>
        /// The one builder of a primary store's folder scope, from the folder's segments spelled the
        /// index's way and the same segments as names.
        /// <para>
        /// A folder whose name ENDS with whitespace (Outlook keeps such a name, and the index keeps the
        /// space in the URL and the display path - measured on guest one, runbook section 8 item 30 of the
        /// Q99 follow-up): its own URL as a SCOPE ends with that space, which the index does not match. So
        /// the recursive scope keeps its separator, and the non-recursive one is the parent's scope
        /// narrowed by the folder's display path, which holds the space exactly; a parent whose own name
        /// ends with whitespace is scoped with its separator too.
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
                    FolderScopeKind.PrimaryRecursive, endsWithSpace ? scope + "/" : scope, storePrefix, null, false, requested, null, false);
            }

            if (!MapiItemUrl.TryBuildFolderPathDisplay(scope, out string? displayPath) || displayPath == null)
            {
                // Unreachable for a well-formed store prefix; degrade to the recursive
                // scope rather than dropping the folder bound altogether.
                return new FolderScopeResolution(
                    FolderScopeKind.PrimaryRecursive, scope, storePrefix, null, false, requested, null, false);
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
                false, requested, null, false);
        }

        /// <summary>Whether a folder name ends with whitespace, which a SCOPE ending there does not match.</summary>
        private static bool EndsWithWhitespace(string name)
        {
            return name.Length > 0 && char.IsWhiteSpace(name[name.Length - 1]);
        }

        /// <summary>
        /// Resolves a store the PROFILE has and the local index cannot address: a PST, an
        /// archive-only data file, a fresh install, a machine where Windows Search is off,
        /// excluded or still building. There is no scope and no folder bound, because the
        /// index holds nothing to bound.
        /// <para>
        /// ⚠ THIS EXISTS BECAUSE STORE SCOPE WAS RESOLVED AGAINST THE INDEX RATHER THAN
        /// AGAINST OUTLOOK (measured 2026-08-18, clean machine, single PST profile not in
        /// the Windows Search index). The store answered <c>list_folders</c>, answered an
        /// exhaustive search and was swept by an UNSCOPED search - which degraded honestly
        /// and said so - yet every non-exhaustive search naming it failed outright with
        /// "Store 'X' was not found in the local index. Known stores: ", an empty
        /// enumeration whose remedy pointed at <c>list_accounts</c>, which returns the very
        /// name that just failed. A whole feature dead on an ordinary configuration.
        /// </para>
        /// <para>
        /// It resolves rather than throwing because the question "which mail is in this
        /// store" has a true answer that one tier can still produce. The index contributes
        /// nothing, the freshness sweep covers the store, and the payload reports the hole
        /// through machinery that already existed for exactly this state
        /// (<c>no_index_frontier</c>, <c>sweep.storesWithoutIndex</c>, <c>degraded</c>) -
        /// the same state an unscoped search on the same profile has always reported.
        /// </para>
        /// <para>
        /// A store that is in NEITHER the index nor the profile still throws, from the
        /// caller: that is the case this cannot be reached for, and telling the two apart
        /// is why the caller asks Outlook before it gets here.
        /// </para>
        /// </summary>
        /// <param name="folder">
        /// The store-relative folder the caller asked for, kept so the payload can report
        /// what was requested. It bounds the SWEEP, which the caller drives from the request
        /// directly; it cannot bound an index query that is not being made, which is why no
        /// <c>include_subfolders</c> is taken here.
        /// </param>
        public static FolderScopeResolution ForUnindexedStore(string? folder)
        {
            return new FolderScopeResolution(
                FolderScopeKind.StoreNotIndexed,
                scope: null,
                storeScope: null,
                folderPaths: null,
                isDelegateStore: false,
                requestedFolder: NormalizeFolder(folder),
                collidingLeafNames: null,
                folderTreeUnavailable: false);
        }

        /// <summary>
        /// Resolves a DELEGATE (store-type 1) store scope. The scope is ALWAYS the
        /// delegate store root - nested delegate URLs do not exist in the index - and the
        /// folder bound is expressed as flat leaf-path equalities.
        /// </summary>
        /// <param name="delegateStoreScope">
        /// <c>mapi16://{SID}/&lt;host&gt;($hash)/1/&lt;delegate&gt;</c>.
        /// </param>
        /// <param name="folder">Store-relative COM folder path, or null for the whole delegate store.</param>
        /// <param name="includeSubfolders">Whether the COM subtree below <paramref name="folder"/> is in scope.</param>
        /// <param name="comFolderPaths">
        /// Every store-relative folder path of the delegate store as COM sees it (nested,
        /// '/'-separated). Null when Outlook could not be reached - the recursive request
        /// then widens rather than silently narrowing.
        /// </param>
        /// <param name="comFolderPathsTruncated">
        /// True when that walk was cut short by its own cap or depth guard, so the paths are
        /// a PREFIX of the mailbox's folder set rather than all of it (gap G4). It changes no
        /// scope here - a short list is still the best bound available, and widening on it
        /// would answer with the whole delegate mailbox - but it rides out on the resolution
        /// so the search can say the folder scope was built from an incomplete tree.
        /// </param>
        public static FolderScopeResolution ForDelegateStore(
            string delegateStoreScope,
            string? folder,
            bool includeSubfolders,
            IReadOnlyList<string>? comFolderPaths,
            bool comFolderPathsTruncated = false)
        {
            // Plain '/'-splits on both sides, empty parts kept where they are - segment for segment
            // the string comparisons this method always made (a prefix of "folder/", a leaf after
            // the last '/').
            string? normalized = NormalizeFolder(folder);
            return ForDelegateStoreSegments(
                delegateStoreScope,
                normalized?.Split('/'),
                includeSubfolders,
                comFolderPaths?.Select(p => (IReadOnlyList<string>)(p ?? string.Empty).Split('/')).ToList(),
                comFolderPathsTruncated);
        }

        /// <summary>
        /// As <see cref="ForDelegateStore(string, string?, bool, IReadOnlyList{string}?, bool)"/>, for a
        /// folder and a COM folder tree given as NAMES from the store's top down - what Outlook reports
        /// for a folder opened by its ID (Q131-Q136) and what the folder walk reads
        /// (<see cref="OutlookAI.Core.Com.ComFolderPathList.Segments"/>). A name may hold <c>/</c> and may
        /// begin or end with a space, so the folder's leaf and its subtree are decided name by name,
        /// never by splitting or trimming a joined path: the leaf of <c>Parent</c> &gt; <c>a/b</c> is
        /// <c>a/b</c>, the name the flat delegate namespace files it under, where the joined path's
        /// last part is <c>b</c> - another folder's name, or none. Carried over from the Q99 follow-up
        /// (branch <c>q99-name-encoding-followup</c>); unmeasured on Exchange, where delegate mailboxes
        /// live: it applies to a delegate's folder what the primary-store measurement found, that the
        /// index's display path holds each name as it is (<c>Docs/live-tier-on-the-vm.md</c> section 8
        /// items 26 and 30).
        /// </summary>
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
                // The whole delegate store: the root scope already covers every flat
                // folder, so no filter is needed and the flag cannot change the answer.
                return new FolderScopeResolution(
                    FolderScopeKind.WholeStore, root, root, null, true, null, null, comFolderSegments == null,
                    comFolderPathsTruncated);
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
                    FindCollisions(comFolderSegments, new[] { leaf }),
                    comFolderSegments == null,
                    comFolderPathsTruncated);
            }

            if (comFolderSegments == null)
            {
                // No folder tree, so the subtree's leaf names are unknown. Widening to the
                // delegate store root over-returns; narrowing to the single leaf would
                // silently drop the subfolders that were explicitly asked for.
                return new FolderScopeResolution(
                    FolderScopeKind.DelegateWidened, root, root, null, true, normalized, null, true);
            }

            List<string> leaves = SubtreeLeafNames(comFolderSegments, folderSegments, leaf);
            if (leaves.Count > DelegateFolderOrSetCap)
            {
                return new FolderScopeResolution(
                    FolderScopeKind.DelegateWidened, root, root, null, true, normalized, null, false,
                    comFolderPathsTruncated);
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
                FindCollisions(comFolderSegments, leaves),
                false,
                comFolderPathsTruncated);
        }

        /// <summary>
        /// Human-readable reason for a widened delegate scope, for the advice line
        /// (v3.MD constraint C2: an unhonorable narrowing is reported, never silent).
        /// </summary>
        public static string DescribeWidening(FolderScopeResolution resolution)
        {
            if (resolution == null)
            {
                throw new ArgumentNullException(nameof(resolution));
            }

            string reason = resolution.FolderTreeUnavailable
                ? "Outlook could not be reached to read the mailbox's folder tree"
                : "the subtree has more than " + DelegateFolderOrSetCap.ToString(CultureInfo.InvariantCulture)
                    + " folders, more than one index query can match at once";

            // Only a DelegateWidened resolution reaches here, and that kind always carries
            // the delegate root as its scope - so the fallback is unreachable rather than a
            // guess about what an unindexed store would be called.
            return "Delegate mailboxes are indexed WITHOUT their folder nesting, so subfolders of '"
                + resolution.RequestedFolder + "' can only be covered by listing them individually - and "
                + reason + ". The search was WIDENED to the whole '" + LeafOf(resolution.Scope ?? string.Empty)
                + "' mailbox instead of narrowing it silently: results may include mail from outside that folder. "
                + "Narrow with include_subfolders:false (that folder only), or search the subfolder directly.";
        }

        /// <summary>Advice text for a detected leaf-name collision (v3.MD constraint C3).</summary>
        public static string DescribeCollision(FolderScopeResolution resolution)
        {
            if (resolution == null)
            {
                throw new ArgumentNullException(nameof(resolution));
            }

            IReadOnlyList<string> names = resolution.CollidingLeafNames ?? Array.Empty<string>();
            return "Delegate mailboxes are indexed by folder NAME only (nesting is dropped), and this mailbox has "
                + "more than one folder named " + string.Join(", ", Quote(names))
                + " - the index cannot tell them apart, so these results can OVER-RETURN: they may include mail "
                + "from the same-named folder elsewhere in the mailbox. Use exhaustive:true to scan the exact "
                + "folder through Outlook.";
        }

        /// <summary>
        /// Advice text for the non-silent zero-row guard (v3.MD constraint C7): the index has no row for the
        /// folder although it has rows elsewhere in the store. An empty folder and a folder the index does not
        /// cover yet both explain that, so the sentence names both and ranks neither (question 11 (b), decided
        /// 2026-12-16). It does not say the search found nothing: the guard is judged on the index tier's own
        /// rows, so the freshness sweep may have found mail in the folder (gap G5), which is why the first cause
        /// is "no mail other than what this answer lists". And the remedy drops the query terms: a scan with them
        /// that finds nothing says only that no mail matched, and on a store with Instant Search it matches them
        /// through this same index as well (Docs/completeness-gaps.md F6).
        /// </summary>
        public static string DescribeUnresolvedFolder(string? folder, string store)
        {
            return "The index has no rows for the folder '" + folder + "' in store '" + store
                + "', although it has rows elsewhere in that store. The folder may hold no mail other than what this "
                + "answer lists, or the index may not cover it yet: a folder created, renamed or moved a moment ago is "
                + "re-filed within seconds, and one that has never held indexed mail has no rows at all. To tell the two "
                + "apart, search with exhaustive:true and no query terms to scan the folder through Outlook directly, "
                + "or retry shortly.";
        }

        private static IEnumerable<string> Quote(IReadOnlyList<string> names)
        {
            foreach (string name in names)
            {
                yield return "'" + name + "'";
            }
        }

        /// <summary>
        /// Leaf names of the requested folder and every COM descendant, de-duplicated
        /// case-insensitively (two descendants sharing a name collapse to one equality -
        /// the index cannot separate them anyway).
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
        /// Whether <paramref name="path"/> lies strictly below <paramref name="folder"/>: longer, and equal
        /// to it name for name, case-insensitively - the string prefix <c>folder + "/"</c> this used to be,
        /// without a name holding <c>/</c> matching across a boundary it does not have (the folder
        /// <c>a/b</c> is not below the folder <c>a</c>).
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

        /// <summary>
        /// Leaf names in <paramref name="selectedLeaves"/> that more than one COM folder
        /// of the delegate store carries - the flat namespace merges them.
        /// </summary>
        private static IReadOnlyList<string>? FindCollisions(
            IReadOnlyList<IReadOnlyList<string>>? comFolderSegments, IReadOnlyList<string> selectedLeaves)
        {
            if (comFolderSegments == null || comFolderSegments.Count == 0)
            {
                return null;
            }

            Dictionary<string, int> counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (IReadOnlyList<string>? path in comFolderSegments)
            {
                if (path == null || path.Count == 0 || (path.Count == 1 && path[0].Length == 0))
                {
                    continue;
                }

                string leaf = path[path.Count - 1];
                counts[leaf] = counts.TryGetValue(leaf, out int n) ? n + 1 : 1;
            }

            List<string>? collisions = null;
            HashSet<string> reported = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string leaf in selectedLeaves)
            {
                if (counts.TryGetValue(leaf, out int n) && n > 1 && reported.Add(leaf))
                {
                    (collisions ??= new List<string>()).Add(leaf);
                }
            }

            return collisions;
        }

        private static string LeafOf(string path)
        {
            int slash = path.LastIndexOf('/');
            return slash < 0 ? path : path.Substring(slash + 1);
        }

        private static string? NormalizeFolder(string? folder)
        {
            if (folder == null)
            {
                return null;
            }

            string trimmed = folder.Trim().Trim('/');
            return trimmed.Length == 0 ? null : trimmed;
        }
    }
}
