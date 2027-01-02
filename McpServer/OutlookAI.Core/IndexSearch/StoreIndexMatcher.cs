// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>How an Outlook store was tied to its place in the Windows Search index: by its name and its hash together, or not at all.</summary>
    public enum StoreIndexMatchKind
    {
        /// <summary>
        /// The store is tied to no index store: none has its name together with its hash, or its id or its name would not read. An index
        /// store of the same name is not taken in its place: that is another store's, or what a data file that was made anew left behind.
        /// <see cref="StoreIndexMatch.Note"/> says what there is to say.
        /// </summary>
        None = 0,

        /// <summary>
        /// The index store's name is one the index files the store under (<see cref="StoreIndexIdentity.NamesInIndex"/>), its <c>($hash)</c>
        /// is one of the store's hashes, and no other Outlook store has both. What a rename left (the same hash under the old name) and
        /// another store of the same name (another hash) are passed over.
        /// </summary>
        NameAndHash = 1,

        /// <summary>
        /// Another Outlook store has the name and hash of this index store too, or more than one index store has them, so the index cannot
        /// tell this store's mail from another's. A search that covers the store refuses, and outlook_health says so.
        /// </summary>
        Ambiguous = 2,

        /// <summary>
        /// A shared mailbox: it is never a store of its own in the index. Its cached items stand under the store of the
        /// account that opened it, as <c>/1/&lt;name&gt;</c>, so the caller looks for it there.
        /// </summary>
        Delegate = 3,

        /// <summary>
        /// A second entry of a mailbox that the profile also holds as the entry that is indexed: the online entry Exchange adds
        /// by itself beside the mailbox's own cached store (<see cref="StoreIndexIdentity.SecondViewOf"/>,
        /// <c>OutlookAI.Core.Com.StoreTwins</c>). It claims nothing in the index: searches cover the mailbox once, through the other entry.
        /// </summary>
        SecondView = 4,
    }

    /// <summary>One Outlook store as the matcher sees it: a name to report, its own name, and the hashes it may carry.</summary>
    public sealed class StoreIndexIdentity
    {
        public StoreIndexIdentity(
            string displayName,
            int? exchangeStoreType,
            IReadOnlyList<StoreHashCandidate> candidates,
            bool nameUnreadable = false,
            string? filePath = null,
            string? ownName = null,
            string? storeEntryId = null,
            string? storeId = null,
            string? secondViewOf = null,
            IReadOnlyList<string>? sharedNames = null)
        {
            SharedNames = sharedNames ?? (exchangeStoreType == StoreTypes.DelegateMailbox ? new[] { displayName } : Array.Empty<string>());
            SecondViewOf = string.IsNullOrEmpty(secondViewOf) ? null : secondViewOf;
            StoreEntryId = storeEntryId;
            StoreId = storeId;
            DisplayName = displayName ?? throw new ArgumentNullException(nameof(displayName));
            ExchangeStoreType = exchangeStoreType;
            Candidates = candidates ?? throw new ArgumentNullException(nameof(candidates));
            NameUnreadable = nameUnreadable;
            FilePath = filePath;
            OwnName = string.IsNullOrEmpty(ownName) ? null : ownName;
        }

        /// <summary><c>Store.DisplayName</c>, the name every tool takes and gives.</summary>
        public string DisplayName { get; }

        /// <summary>What kind of store it is, one of <see cref="StoreTypes"/>.</summary>
        public int? ExchangeStoreType { get; }

        /// <summary>The hashes Microsoft's algorithm can give this store (<see cref="StoreHash.Candidates"/>).</summary>
        public IReadOnlyList<StoreHashCandidate> Candidates { get; }

        /// <summary>True when <see cref="DisplayName"/> is a label because Outlook would not report the name.</summary>
        public bool NameUnreadable { get; }

        /// <summary><c>Store.FilePath</c>: the store's .pst or .ost, or null when it has none or it would not read.</summary>
        public string? FilePath { get; }

        /// <summary>
        /// The store's own name, that of its root folder, under which the index files a data file. It need not be <see cref="DisplayName"/>:
        /// a store can be named in the profile only, and of an ANSI PST Outlook gives a <c>Store.DisplayName</c> that is one character short.
        /// Null when it would not read.
        /// </summary>
        public string? OwnName { get; }

        /// <summary>
        /// The names the index may file the store under. For a data file that is <see cref="OwnName"/> alone. An Exchange mailbox stood there
        /// under the name Outlook shows for it; whether its root folder always has that name too was not measured, so for such a store
        /// either name will do. That ties nothing that is another's: the hash has to fit as well.
        /// </summary>
        public IReadOnlyList<string> NamesInIndex
        {
            get
            {
                var names = new List<string>(2);
                if (OwnName != null)
                {
                    names.Add(OwnName);
                }

                if (ExchangeStoreType != StoreTypes.NotExchange && !NameUnreadable)
                {
                    names.Add(DisplayName);
                }

                return names;
            }
        }

        /// <summary>
        /// Where the index can file the store below <paramref name="userRoot"/>, by its names and hashes: what is asked about a store the
        /// index holds nothing of. With a hash that begins with a zero, both with and without that zero. Microsoft documents the digits
        /// without it, and Outlook 16 writes them so.
        /// </summary>
        internal IReadOnlyList<string> PlacesBelow(string userRoot)
        {
            return NamesInIndex
                .SelectMany(name => Candidates.SelectMany(c => new[] { "x8", "x" }.Select(
                    digits => userRoot + MapiUrlSegment.Encode(name) + "($" + c.Hash.ToString(digits, CultureInfo.InvariantCulture) + ")")))
                .Distinct(StringComparer.Ordinal)
                .ToList();
        }

        /// <summary><c>Store.StoreID</c>: which store of the profile this is, whatever its name.</summary>
        public string? StoreEntryId { get; }

        /// <summary>The store's ID as the tools show it (<see cref="OutlookAI.Core.Mapi.OutlookIds.StoreIdOf"/>); null when it has none.</summary>
        public string? StoreId { get; }

        /// <summary>
        /// The display name of the entry this store is a second entry beside (<see cref="StoreIndexMatchKind.SecondView"/>). Null for
        /// every store that is its mailbox's own entry.
        /// </summary>
        public string? SecondViewOf { get; }

        /// <summary>
        /// The names under which the index can hold the mailbox below an account that opened it: its own for a shared mailbox,
        /// and for an account the profile also lists as a shared mailbox the name it has there. Empty for any other store.
        /// </summary>
        public IReadOnlyList<string> SharedNames { get; }

        /// <summary>
        /// Whether what the index makes the store's hash of was read: a mapping signature for an Exchange mailbox, and its ID
        /// for any other store. Without it a store that is tied to nothing may still be in the index.
        /// </summary>
        internal bool HashIsKnown => ExchangeStoreType == StoreTypes.PublicFolders || ExchangeStoreType == StoreTypes.NotExchange
            ? Candidates.Count > 0
            : Candidates.Any(c => c.Input == StoreHashInput.ProfileMappingSignature || c.Input == StoreHashInput.MappingSignature);

        /// <summary>
        /// Whether this store is a PST file, of which it was measured what the index makes its hash of. For an IMAP or Outlook.com <c>.ost</c>
        /// that is only documented, and the note of a store that is tied to nothing says so.
        /// </summary>
        public bool IsPstFile =>
            ExchangeStoreType == StoreTypes.NotExchange
            && FilePath != null
            && FilePath.EndsWith(".pst", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The outcome for one store.</summary>
    public sealed class StoreIndexMatch
    {
        internal StoreIndexMatch(
            StoreIndexIdentity store,
            StoreScopeInfo? root,
            StoreIndexMatchKind kind,
            StoreHashInput? input,
            string? note,
            IReadOnlyList<StoreScopeInfo>? contested = null,
            IReadOnlyList<string>? sharedWith = null)
        {
            Store = store;
            Root = root;
            Kind = kind;
            Input = input;
            Note = note;
            Contested = contested ?? Array.Empty<StoreScopeInfo>();
            SharedWith = sharedWith ?? Array.Empty<string>();
        }

        public StoreIndexIdentity Store { get; }

        /// <summary>The index store it was tied to: set for <see cref="StoreIndexMatchKind.NameAndHash"/> only.</summary>
        public StoreScopeInfo? Root { get; }

        public StoreIndexMatchKind Kind { get; }

        /// <summary>For a tied store, what the hash in the index was made of.</summary>
        public StoreHashInput? Input { get; }

        /// <summary>
        /// Why the store was not tied, when there is something to say: who else claims its place, where its hash or its name alone was
        /// found, and what of it would not read or was not measured.
        /// </summary>
        public string? Note { get; }

        /// <summary>
        /// For <see cref="StoreIndexMatchKind.Ambiguous"/>: the index stores with this store's name and hash. Empty for every other kind.
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> Contested { get; }

        /// <summary>
        /// For <see cref="StoreIndexMatchKind.Ambiguous"/>: the display names of the other Outlook stores that claim the same index store.
        /// Empty for every other kind, and when two index stores have the name and hash.
        /// </summary>
        public IReadOnlyList<string> SharedWith { get; }
    }

    /// <summary>
    /// Index stores that have the name of one of the profile's stores while that store is tied to another one of the name: what Windows
    /// Search keeps of an Outlook data file that was rebuilt, or a store of another Outlook profile with the same name. No search
    /// reads one, because no mailbox is tied to it. They are named, because the name alone does not say which of the two was searched.
    /// </summary>
    public sealed class StoreIndexCopies
    {
        internal StoreIndexCopies(StoreIndexMatch store, StoreScopeInfo live, IReadOnlyList<StoreScopeInfo> copies)
        {
            Store = store;
            Live = live;
            Copies = copies;
        }

        /// <summary>The profile's store whose name the copies carry.</summary>
        public StoreIndexMatch Store { get; }

        /// <summary>The index store <see cref="Store"/> is tied to by its name and its hash.</summary>
        public StoreScopeInfo Live { get; }

        /// <summary>The other index stores of the name, which nothing in the profile is tied to, in index order.</summary>
        public IReadOnlyList<StoreScopeInfo> Copies { get; }
    }

    /// <summary>
    /// Every Outlook store with the index store that is its own, and the index stores that are nobody's (<see cref="StoreIndexMatcher.Match"/>).
    /// </summary>
    public sealed class StoreIndexMap
    {
        internal StoreIndexMap(
            IReadOnlyList<StoreIndexMatch> stores, IReadOnlyList<StoreScopeInfo> unclaimed, IReadOnlyList<StoreIndexCopies>? copies = null)
        {
            Stores = stores;
            Unclaimed = unclaimed;
            Copies = copies ?? Array.Empty<StoreIndexCopies>();
            Tied = stores.Where(m => m.Root != null).Select(m => m.Root!).ToList();
        }

        /// <summary>The other index stores of a tied store's name, one entry per store that has any, in store order.</summary>
        public IReadOnlyList<StoreIndexCopies> Copies { get; }

        /// <summary>One entry per store, in the order the stores were given.</summary>
        public IReadOnlyList<StoreIndexMatch> Stores { get; }

        /// <summary>
        /// The index stores one mailbox of this profile is tied to. These alone hold mail of this profile a search may give, a
        /// shared mailbox's included, which stands in the store of the account that opened it.
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> Tied { get; }

        /// <summary>
        /// Index stores that belong to no store of this profile: those of another Outlook profile (one Windows user has one index for all), of
        /// a store that was moved or removed, and what a rename left.
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> Unclaimed { get; }

        /// <summary>
        /// Whether the index may hold this store's mail where nothing says which mailbox's it is: another store claims the
        /// place too, or its hash or its name would not read and an index store that fits the other belongs to nobody.
        /// </summary>
        internal bool CannotTell(StoreIndexMatch match)
        {
            return match.Kind == StoreIndexMatchKind.Ambiguous
                || (match.Kind == StoreIndexMatchKind.None && Unclaimed.Any(root => match.Store.NamesInIndex.Count == 0
                    ? StoreIndexMatcher.HashHit(match.Store, root) != null
                    : !match.Store.HashIsKnown && StoreIndexMatcher.NamesAgree(match.Store, root)));
        }

        /// <summary>The Outlook store an index store belongs to, or null when none was tied to it: the mailbox of a hit, by its URL.</summary>
        public StoreIndexIdentity? StoreForPrefix(string? storePrefix)
        {
            return string.IsNullOrEmpty(storePrefix)
                ? null
                : Stores.FirstOrDefault(m => m.Root != null && string.Equals(m.Root.StorePrefix, storePrefix, StringComparison.OrdinalIgnoreCase))?.Store;
        }
    }

    /// <summary>
    /// Ties each Outlook store to the index store that is its own.
    /// <para>
    /// An index store, <c>mapi16://{SID}/&lt;name&gt;($hash)</c>, is a store's when its name is one the index files that store under
    /// (<see cref="StoreIndexIdentity.NamesInIndex"/>), its hash is one Microsoft's algorithm gives the store
    /// (<see cref="StoreHash.Candidates"/>), and no other Outlook store has both. Two that share both cannot be told apart by the index
    /// itself and are refused (<see cref="StoreIndexMatchKind.Ambiguous"/>). A store is never tied by its name alone.
    /// </para>
    /// <para>
    /// Names are compared decoded (<see cref="MapiUrlSegment"/>) and in any case, as Windows compares a scope, and without white space at
    /// either end, because the URL parser drops a space at the end.
    /// </para>
    /// </summary>
    public static class StoreIndexMatcher
    {
        /// <summary>Matches <paramref name="stores"/> against the index's <paramref name="roots"/>.</summary>
        public static StoreIndexMap Match(IReadOnlyList<StoreIndexIdentity> stores, IReadOnlyList<StoreScopeInfo> roots)
        {
            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            if (roots == null)
            {
                throw new ArgumentNullException(nameof(roots));
            }

            // Every (store, root, input) that fits. A shared mailbox has no store of its own in the index, and a second entry of a mailbox
            // has its mail under the other one: neither claims anything.
            var claims = new List<(int Store, int Root, StoreHashInput Input)>();
            for (int s = 0; s < stores.Count; s++)
            {
                if (stores[s].ExchangeStoreType == StoreTypes.DelegateMailbox || stores[s].SecondViewOf != null)
                {
                    continue;
                }

                for (int r = 0; r < roots.Count; r++)
                {
                    StoreHashCandidate? hit = HashHit(stores[s], roots[r]);
                    if (hit != null && NamesAgree(stores[s], roots[r]))
                    {
                        claims.Add((s, r, hit.Input));
                    }
                }
            }

            var results = new StoreIndexMatch?[stores.Count];
            var claimedRoots = new bool[roots.Count];
            foreach ((int _, int r, StoreHashInput _) in claims)
            {
                claimedRoots[r] = true;
            }

            foreach (IGrouping<int, (int Store, int Root, StoreHashInput Input)> byStore in claims.GroupBy(c => c.Store))
            {
                int s = byStore.Key;
                List<int> mine = byStore.Select(c => c.Root).Distinct().ToList();
                List<int> rivals = claims
                    .Where(c => c.Store != s && mine.Contains(c.Root))
                    .Select(c => c.Store)
                    .Distinct()
                    .ToList();

                if (mine.Count > 1 || rivals.Count > 0)
                {
                    List<string> sharedWith = rivals.Select(o => stores[o].DisplayName).ToList();
                    results[s] = new StoreIndexMatch(
                        stores[s],
                        null,
                        StoreIndexMatchKind.Ambiguous,
                        null,
                        DescribeAmbiguity(roots, mine, sharedWith),
                        mine.Select(r => roots[r]).ToList(),
                        sharedWith);
                    continue;
                }

                results[s] = new StoreIndexMatch(
                    stores[s], roots[mine[0]], StoreIndexMatchKind.NameAndHash, byStore.First().Input, null);
            }

            List<StoreIndexMatch> matches = stores.Select((store, s) => results[s] ?? Untied(store, roots)).ToList();
            List<StoreScopeInfo> unclaimed = roots.Where((_, r) => !claimedRoots[r]).ToList();
            return new StoreIndexMap(matches, unclaimed, FindCopies(matches, unclaimed));
        }

        private static StoreIndexMatch Untied(StoreIndexIdentity store, IReadOnlyList<StoreScopeInfo> roots)
        {
            if (store.SecondViewOf != null)
            {
                return new StoreIndexMatch(store, null, StoreIndexMatchKind.SecondView, null, null);
            }

            return store.ExchangeStoreType == StoreTypes.DelegateMailbox
                ? new StoreIndexMatch(store, null, StoreIndexMatchKind.Delegate, null, null)
                : new StoreIndexMatch(store, null, StoreIndexMatchKind.None, null, DescribeUntied(store, roots));
        }

        /// <summary>The other index stores of a tied store's name.</summary>
        private static IReadOnlyList<StoreIndexCopies> FindCopies(IReadOnlyList<StoreIndexMatch> matches, IReadOnlyList<StoreScopeInfo> unclaimed)
        {
            return matches
                .Where(m => m.Root != null)
                .Select(m => new StoreIndexCopies(m, m.Root!, unclaimed.Where(r => SameName(IndexName(r), IndexName(m.Root!))).ToList()))
                .Where(c => c.Copies.Count > 0)
                .ToList();
        }

        /// <summary>Whether two names are one to the index: in any case, and without white space at either end.</summary>
        private static bool SameName(string? a, string? b)
        {
            return a != null && b != null && string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// The name of <paramref name="root"/> as its URL has it, decoded; not trimmed, unlike <see cref="StoreScopeInfo.StoreDisplayName"/>.
        /// Null when it carries no <c>($hash)</c>.
        /// </summary>
        internal static string? IndexName(StoreScopeInfo root)
        {
            if (root == null)
            {
                throw new ArgumentNullException(nameof(root));
            }

            int open = root.StoreSegment.LastIndexOf("($", StringComparison.Ordinal);
            return open < 0 || root.StoreHash == null
                ? null
                : MapiUrlSegment.Decode(root.StoreSegment.Substring(0, open));
        }

        /// <summary>Whether <paramref name="root"/> has a name the index files <paramref name="store"/> under.</summary>
        internal static bool NamesAgree(StoreIndexIdentity store, StoreScopeInfo root)
        {
            return store.NamesInIndex.Any(name => SameName(name, IndexName(root)));
        }

        /// <summary>The hash of <paramref name="store"/> that <paramref name="root"/> carries, or null when it carries none.</summary>
        internal static StoreHashCandidate? HashHit(StoreIndexIdentity store, StoreScopeInfo root)
        {
            uint? rootHash = root.StoreHash;
            return rootHash == null ? null : store.Candidates.FirstOrDefault(c => c.Hash == rootHash.Value);
        }

        private static string Segments(IEnumerable<StoreScopeInfo> roots)
            => string.Join(", ", roots.Select(r => r.StoreSegment).Distinct(StringComparer.Ordinal));

        /// <summary>What a store that stands for two, or has two, means for a search, and what helps.</summary>
        private static string DescribeAmbiguity(IReadOnlyList<StoreScopeInfo> roots, IReadOnlyList<int> mine, IReadOnlyList<string> sharedWith)
        {
            string segments = Segments(mine.Select(r => roots[r]));
            if (sharedWith.Count > 0)
            {
                return "The index cannot tell this store apart from "
                    + string.Join(", ", sharedWith.Select(n => "'" + n + "'"))
                    + ": the index store " + segments
                    + " carries the name and hash of both. So a search that covers either is refused while it holds mail. "
                    + "Renaming one of them (its data file name in Outlook) files it apart.";
            }

            return "More than one index store carries this store's own name and hash (" + segments
                + "), and nothing says which holds its mail. So a search that covers it is refused while it holds mail.";
        }

        /// <summary>
        /// Why a store is tied to nothing and what that means for a search, when there is more to say than that it is not in the index. Null
        /// for a PST of which neither the name nor the hash is there.
        /// </summary>
        private static string? DescribeUntied(StoreIndexIdentity store, IReadOnlyList<StoreScopeInfo> roots)
        {
            if (store.ExchangeStoreType == StoreTypes.PublicFolders)
            {
                return "Outlook reads public folders from their server. The index does not have them, and no search covers them.";
            }

            var parts = new List<string>();
            if (store.Candidates.Count == 0)
            {
                parts.Add("Outlook did not give its store ID, by which its place is found.");
            }
            else if (store.NamesInIndex.Count == 0)
            {
                parts.Add("Outlook did not give its own name, that of its top folder, by which its place is found.");
            }
            else
            {
                string hashElsewhere = Segments(roots.Where(r => HashHit(store, r) != null));
                string nameElsewhere = Segments(roots.Where(r => HashHit(store, r) == null && NamesAgree(store, r)));
                if (hashElsewhere.Length > 0)
                {
                    parts.Add("The index has its hash only under another name (" + hashElsewhere
                        + "), as after a rename until Windows Search files the store again. That place is not used.");
                }

                if (nameElsewhere.Length > 0)
                {
                    parts.Add("The index store of its name (" + nameElsewhere + (store.HashIsKnown
                        ? ") carries another hash and is not used: it is another store's, perhaps of another Outlook profile, or this one's from before its "
                            + "file was moved or made anew."
                        : ") may be its own or another store's, and is not used."));
                }
            }

            if (store.ExchangeStoreType != StoreTypes.NotExchange)
            {
                if (!store.HashIsKnown)
                {
                    parts.Add("Outlook did not give what the index makes an Exchange mailbox's hash of.");
                }
            }
            else if (!store.IsPstFile)
            {
                parts.Add("Windows Search may have filed this kind of account at a place that OutlookAI does not know.");
            }

            return parts.Count == 0
                ? null
                : "No place in the index is known to be this store's, so a search that covers it is refused while it holds mail. " + string.Join(" ", parts);
        }
    }
}
