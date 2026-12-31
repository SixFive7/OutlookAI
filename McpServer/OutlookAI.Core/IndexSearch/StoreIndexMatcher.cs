// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>How an Outlook store was tied to its slice of the Windows Search index.</summary>
    /// <remarks>
    /// One rule for every store that is a store of its own there: by its name AND its hash, or not at all (Q113 (a),
    /// decided by the maintainer 2026-10-03: deterministic, never a guess). An Exchange mailbox was the one exception,
    /// by its hash alone or else by its name alone, until both were measured for it (Q113 (b), 2026-12-28).
    /// </remarks>
    public enum StoreIndexMatchKind
    {
        /// <summary>
        /// The store is tied to NO index store: none carries its name together with its hash - or its id or its name
        /// would not read, so it has no name and hash to match. Never widened to a same-named index store: that is
        /// another store's, or what a data file made anew left behind. <see cref="StoreIndexMatch.Note"/> says what
        /// there is to say.
        /// </summary>
        None = 0,

        /// <summary>
        /// The index store's name is one the index files the store under (<see cref="StoreIndexIdentity.NamesInIndex"/>),
        /// its <c>($hash)</c> is one of the store's documented hashes, and no other Outlook store makes the same claim.
        /// The index URL carries both, so where two stores differ in either, this tells them apart with certainty: a
        /// rename's leftover root (the same hash under the old name) and another store of the same name (another hash)
        /// are both passed over.
        /// </summary>
        NameAndHash = 1,

        /// <summary>
        /// REFUSED. The index store carrying this store's name and hash is claimed by another Outlook store too, or
        /// more than one index store carries them, so the index itself cannot tell this store's mail from another's.
        /// Nothing is picked: a search that covers the store refuses, and outlook_health says so for the store.
        /// </summary>
        Ambiguous = 2,

        /// <summary>
        /// A shared mailbox: it is never a store of its own in the index - its cached items sit under the store of the
        /// account that opened it, as <c>/1/&lt;name&gt;</c> - so the caller looks for it there.
        /// </summary>
        Delegate = 3,

        /// <summary>
        /// A SECOND VIEW of an indexed mailbox (decision 207 (b), 2026-11-18): another store entry of a
        /// mailbox the profile also holds as the entry that is kept and indexed - the online entry Exchange
        /// automaps beside the mailbox's own cached store (<see cref="StoreIndexIdentity.SecondViewOf"/>,
        /// <c>OutlookAI.Core.Com.StoreTwins</c>). It claims nothing in the index: its mail is the kept
        /// entry's, and searches cover it once, through that entry. Not a degradation.
        /// </summary>
        SecondView = 4,
    }

    /// <summary>One Outlook store as the matcher sees it: a name to report, its own name, and the hashes it may carry.</summary>
    public sealed class StoreIndexIdentity
    {
        /// <summary>Creates an identity.</summary>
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

        /// <summary><c>Store.DisplayName</c> - the name every tool takes and reports.</summary>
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
        /// The store's OWN name - its root folder's, which is the name the index files a data file under
        /// (measured, <c>Docs/live-tier-on-the-vm.md</c> section 8 item 24) and which need not be
        /// <see cref="DisplayName"/>: a store named in the profile only, and an ANSI PST, whose
        /// <c>Store.DisplayName</c> Outlook reports one character short. Null when it would not read.
        /// </summary>
        public string? OwnName { get; }

        /// <summary>
        /// The names the index may file the store under. For a data file that is <see cref="OwnName"/> and nothing else. An
        /// Exchange mailbox stood there under the name Outlook shows for it (measured on the Exchange VM, 2026-12-16 and
        /// 2026-12-28); whether its top folder always has that name too was not measured, so for such a store either name
        /// will do. That ties nothing that is another's: the hash has to fit as well.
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
        /// index holds nothing of. Both spellings, because Microsoft documents the digits without leading zeros and Outlook 16 was
        /// seen to write seven where the first is a zero.
        /// </summary>
        internal IReadOnlyList<string> PlacesBelow(string userRoot)
        {
            return NamesInIndex
                .SelectMany(name => Candidates.SelectMany(c => new[] { "x8", "x" }.Select(
                    digits => userRoot + MapiUrlSegment.Encode(name) + "($" + c.Hash.ToString(digits, CultureInfo.InvariantCulture) + ")")))
                .Distinct(StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>
        /// <c>Store.StoreID</c> - what ties this identity to the one store of the profile it came from,
        /// whatever its name (Q133: a store named by its ID is decided by identity, never by name).
        /// </summary>
        public string? StoreEntryId { get; }

        /// <summary>The store's ID as the tools show it (<see cref="OutlookAI.Core.Mapi.OutlookIds.StoreIdOf"/>); null when it has none.</summary>
        public string? StoreId { get; }

        /// <summary>
        /// The display name of the entry this store is a second view of (<see cref="StoreIndexMatchKind.SecondView"/>):
        /// the kept, indexed entry of the same mailbox. Null for every store that is its mailbox's own entry.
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
        /// Whether this store is a PST FILE - not Exchange and a <c>.pst</c> path - whose hash input is MEASURED (Q92/Q99:
        /// Unicode and ANSI, renamed, copied, re-keyed, in two profiles, after a catalog reset). It changes no decision.
        /// It changes what an unmatched store's note can claim - "not in the index" for a PST, "not tied, input
        /// unmeasured" for an IMAP or Outlook.com <c>.ost</c>.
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

        /// <summary>The store.</summary>
        public StoreIndexIdentity Store { get; }

        /// <summary>The index store it was tied to: set for <see cref="StoreIndexMatchKind.NameAndHash"/> only.</summary>
        public StoreScopeInfo? Root { get; }

        /// <summary>How it was tied.</summary>
        public StoreIndexMatchKind Kind { get; }

        /// <summary>For a tied store, the documented input whose hash the index carries.</summary>
        public StoreHashInput? Input { get; }

        /// <summary>
        /// Why the store was not tied, when there is something to say: a claim refused (two stores on
        /// one index store, one store on two), or the near misses of an untied store - its hash under
        /// another name (a rename's leftover), its name under another hash (another store's) - and
        /// what of it would not read or was never measured.
        /// </summary>
        public string? Note { get; }

        /// <summary>
        /// For <see cref="StoreIndexMatchKind.Ambiguous"/>: the index store(s) carrying this store's
        /// name and hash that the index cannot attribute to it alone. Empty for every other kind.
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> Contested { get; }

        /// <summary>
        /// For <see cref="StoreIndexMatchKind.Ambiguous"/>: the display names of the other Outlook
        /// stores that claim the same index store. Empty for every other kind, and when the store is
        /// ambiguous only because two index stores carry its name and hash.
        /// </summary>
        public IReadOnlyList<string> SharedWith { get; }
    }

    /// <summary>
    /// Index stores that carry the name of one of the profile's stores while that store is tied to another one of the
    /// name: what Windows Search keeps of an Outlook data file that was rebuilt (measured by stream A on the
    /// Exchange guest, 2026-11-17: <c>&lt;address&gt;($9b7b502)</c> beside the live
    /// <c>&lt;address&gt;($b37770e)</c>, the same folder paths under both), or a store of another Outlook
    /// profile with the same name. No search reads one: no mailbox is tied to it. They are named, because the name alone
    /// does not say which of the two was searched.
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
    /// Every Outlook store tied to the index store that is its own, and the index stores no
    /// Outlook store claimed. Built by <see cref="StoreIndexMatcher.Match"/>.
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

        /// <summary>
        /// The other index stores of a tied store's name, one entry per store that has any
        /// (<see cref="StoreIndexCopies"/>), in store order.
        /// </summary>
        public IReadOnlyList<StoreIndexCopies> Copies { get; }

        /// <summary>One entry per store, in the order the stores were given.</summary>
        public IReadOnlyList<StoreIndexMatch> Stores { get; }

        /// <summary>
        /// The index stores one mailbox of this profile is tied to. These alone hold mail of this profile a search may give, a
        /// shared mailbox's included, which stands in the store of the account that opened it.
        /// </summary>
        public IReadOnlyList<StoreScopeInfo> Tied { get; }

        /// <summary>
        /// Index stores no Outlook store claimed: another Outlook profile's stores (one Windows
        /// user has ONE index across all their profiles), a store moved or removed since its rows
        /// were pushed, a rename's leftover root.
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

        /// <summary>
        /// The Outlook store an index store prefix belongs to, or null when no store was tied to it.
        /// What turns an index hit's URL back into a mailbox of the profile.
        /// </summary>
        public StoreIndexIdentity? StoreForPrefix(string? storePrefix)
        {
            return string.IsNullOrEmpty(storePrefix)
                ? null
                : Stores.FirstOrDefault(m => m.Root != null && string.Equals(m.Root.StorePrefix, storePrefix, StringComparison.OrdinalIgnoreCase))?.Store;
        }
    }

    /// <summary>
    /// Ties each Outlook store to the index store that is its own (Q92/Q99, Q113). Pure.
    /// <para>
    /// THE RULE (Q113 (a), decided by the maintainer 2026-10-03: deterministic matching, never a
    /// guess). An index store - <c>mapi16://{SID}/&lt;name&gt;($hash)</c> - is a store's when its
    /// NAME is one the index files that store under (<see cref="StoreIndexIdentity.NamesInIndex"/>), its HASH is one
    /// Microsoft's algorithm gives the store (<see cref="StoreHash.Candidates"/>), and no other Outlook store makes the
    /// same claim. The URL carries both, so two stores that differ in either are told apart with certainty. Two that
    /// share both cannot be told apart by the index itself, and are refused
    /// (<see cref="StoreIndexMatchKind.Ambiguous"/>) rather than resolved by picking. No store ever falls back to its
    /// name alone: without a match it is tied to nothing (<see cref="StoreIndexMatchKind.None"/>).
    /// </para>
    /// <para>
    /// NAMES are compared the way the index stores them: the URL's name, percent-decoded
    /// (<see cref="MapiUrlSegment"/>), against the store's, ordinal and case-insensitive -
    /// the server treats an index store prefix as case-insensitive everywhere, and a SCOPE matches
    /// one so - with white space at either end not counted, because the URL parser trims a
    /// trailing space and nothing has measured how the index spells one. Two stores whose names
    /// differ only there would need the same 32-bit hash as well to be confused, and are then
    /// refused, never picked.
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

            // Every (store, root, input) that is a CLAIM. A shared mailbox has no store of its own in the index, and a second
            // view of an indexed mailbox has its mail in the kept entry's: neither claims anything.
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

        /// <summary>The other index stores of a tied store's name (<see cref="StoreIndexCopies"/>).</summary>
        private static IReadOnlyList<StoreIndexCopies> FindCopies(IReadOnlyList<StoreIndexMatch> matches, IReadOnlyList<StoreScopeInfo> unclaimed)
        {
            return matches
                .Where(m => m.Root != null)
                .Select(m => new StoreIndexCopies(m, m.Root!, unclaimed.Where(r => SameName(IndexName(r), IndexName(m.Root!))).ToList()))
                .Where(c => c.Copies.Count > 0)
                .ToList();
        }

        /// <summary>Two names the way the index is matched: ordinal, case-insensitive, white space at either end not counted.</summary>
        private static bool SameName(string? a, string? b)
        {
            return a != null && b != null && string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// The name the index files <paramref name="root"/> under, exactly as its URL spells it but
        /// percent-decoded - unlike <see cref="StoreScopeInfo.StoreDisplayName"/>, which the URL
        /// parser trims - or null when the segment carries no <c>($hash)</c>.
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

        /// <summary>Whether <paramref name="root"/> is filed under a name of <paramref name="store"/> (see the class remarks).</summary>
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

        private static string DescribeAmbiguity(IReadOnlyList<StoreScopeInfo> roots, IReadOnlyList<int> mine, IReadOnlyList<string> sharedWith)
        {
            string segments = Segments(mine.Select(r => roots[r]));
            if (sharedWith.Count > 0)
            {
                return "the index cannot tell this store apart from "
                    + string.Join(", ", sharedWith.Select(n => "'" + n + "'"))
                    + ": the index store " + segments
                    + " carries the name and hash of both, so its mail cannot be attributed to either. "
                    + "Renaming one of them (its data file name in Outlook) files it apart";
            }

            return "more than one index store carries this store's own name and hash (" + segments
                + "), so the index cannot say which holds its mail";
        }

        /// <summary>
        /// Why a store is tied to nothing, when there is more to say than "not in the index": what of it would not read, the
        /// near misses that a name lookup or a hash lookup alone would have taken, and what was never measured for its kind.
        /// Null for a PST with no near miss: not in the index, and nothing to add.
        /// </summary>
        private static string? DescribeUntied(StoreIndexIdentity store, IReadOnlyList<StoreScopeInfo> roots)
        {
            var parts = new List<string>();
            if (store.Candidates.Count == 0)
            {
                parts.Add("its store ID would not read, so its hash cannot be computed");
            }
            else if (store.NamesInIndex.Count == 0)
            {
                parts.Add("its own name (its root folder's) would not read, so it cannot be matched by name and hash");
            }
            else
            {
                string hashElsewhere = Segments(roots.Where(r => HashHit(store, r) != null));
                string nameElsewhere = Segments(roots.Where(r => HashHit(store, r) == null && NamesAgree(store, r)));
                if (hashElsewhere.Length > 0)
                {
                    parts.Add("the index carries this store's hash only under another name (" + hashElsewhere
                        + ") - what a rename leaves until the index files the store again - and that is not used");
                }

                if (nameElsewhere.Length > 0)
                {
                    parts.Add("the index store of its name (" + nameElsewhere + (store.HashIsKnown
                        ? ") carries another hash - another store's (another profile's, or this one's before its file was moved or made anew)"
                            + " - and is not used"
                        : ") may be its own or another store's, and is not used"));
                }
            }

            if (store.ExchangeStoreType == StoreTypes.PublicFolders)
            {
                parts.Add("under which name and hash the index files public folders was not measured");
            }
            else if (store.ExchangeStoreType == StoreTypes.NotExchange)
            {
                if (!store.IsPstFile)
                {
                    parts.Add("no index store carries its own name with its hash; for a store that is not a .pst file the hash "
                        + "input (its entry ID) is documented, not measured");
                }
            }
            else if (!store.HashIsKnown)
            {
                parts.Add("its mapping signature, of which the index makes an Exchange mailbox's hash, would not read");
            }

            return parts.Count == 0 ? null : string.Join("; ", parts);
        }
    }
}
