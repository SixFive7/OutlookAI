using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Pure logic behind fresh-mode merging (v3.MD D19): matching the words searched for in
    /// gap-swept items (the sweep has no CONTAINS engine, so <see cref="SearchWords"/> does it
    /// here, over the fields the index searches) and boundary de-duplication between index
    /// hits and swept items. Unit-tested in T1; no COM, no I/O.
    /// </summary>
    public static class FreshMerge
    {
        /// <summary>Sweep refusal: attachment CONTENT is matched by the index tier alone (D47).</summary>
        public const string AttachmentContentNotSweepable = "AttachmentContentNotSweepable";

        /// <summary>Freshness verdict: the sweep ran and covered everything it was asked to.</summary>
        public const string FreshnessLive = "live";

        /// <summary>Freshness verdict: the sweep ran but left at least one coverage hole.</summary>
        public const string FreshnessPartial = "partial";

        /// <summary>Freshness verdict: the sweep did not run at all, so nothing was checked live.</summary>
        public const string FreshnessIndexOnly = "index-only";

        /// <summary>
        /// Coverage hole: the sweep ran but swept no folder whatsoever, and at least one
        /// folder in its scope existed and went uncovered. A scope whose folders are all
        /// ABSENT sweeps nothing too and raises this not at all - see
        /// <see cref="DescribeCoverageGaps"/>.
        /// </summary>
        public const string GapNothingSwept = "nothing_swept";

        /// <summary>Coverage hole: Outlook would not enumerate one or more folders.</summary>
        public const string GapFoldersFailed = "folders_failed";

        /// <summary>
        /// Coverage hole: the per-folder item cap truncated a folder's window, newest-first,
        /// so what is missing is the OLDEST part of that folder's freshness window.
        /// <para>
        /// Raised only for folders whose table Outlook actually sorted. The rest raise
        /// <see cref="GapItemCapUnsorted"/>, and the split is what keeps this code's advice
        /// sentence true of every folder it names (see
        /// <see cref="SortedItemCappedFolders"/>).
        /// </para>
        /// </summary>
        public const string GapItemCap = "item_cap";

        /// <summary>
        /// Coverage hole: the per-folder item cap truncated a folder's window whose table
        /// Outlook would not sort, so the cap kept an ARBITRARY slice of the window and what
        /// is missing is unknown (gap H2).
        /// <para>
        /// Its own code rather than a qualifier on <see cref="GapItemCap"/>, because the two
        /// lead somewhere different. <c>item_cap</c> says the oldest end of the window is
        /// missing: an agent can narrow with <c>after</c>, page the bound, or tell the user
        /// which mail to expect to be absent. This one says none of that is available - the
        /// hole is a random 200-item slice - so the only remedy is to make the window
        /// small enough to fit under the cap.
        /// </para>
        /// <para>
        /// The failure it reports was previously swallowed with the note that an unsorted
        /// sweep still works. The SWEEP does; the sentence attached to the cap does not, and
        /// a sentence an agent relays to a human as fact is the thing this whole contract
        /// exists to keep honest.
        /// </para>
        /// </summary>
        public const string GapItemCapUnsorted = "item_cap_unsorted";

        /// <summary>Coverage hole: the subtree walk stopped at its folder cap.</summary>
        public const string GapFolderCap = "folder_cap";

        /// <summary>Coverage hole: the subtree walk stopped at its time budget.</summary>
        public const string GapTimeBudget = "time_budget";

        /// <summary>
        /// Coverage hole: the WHOLE freshness sweep stopped at its own time budget, so
        /// stores or folders it had not reached were never swept.
        /// <para>
        /// Its own code rather than <see cref="GapTimeBudget"/>, on the same rule that split
        /// <see cref="GapItemCap"/> from <see cref="GapItemCapUnsorted"/>: two bounds that
        /// point at different remedies need two codes. <c>time_budget</c> means one SUBTREE
        /// was too wide and the remedy is a narrower folder scope or
        /// <c>include_subfolders: false</c>; this one means the PROFILE was too big for the
        /// sweep's budget and the remedy is to name a store or a folder so there is less
        /// ground to cover. Telling a caller to drop <c>include_subfolders</c> over a
        /// default-folder sweep, which is shallow by construction, would be advice that
        /// cannot be acted on.
        /// </para>
        /// <para>
        /// New in 2026-08-19, and it replaces an outcome rather than adding one: the sweep
        /// had no budget of its own, so this state used to arrive as a gateway timeout, a
        /// killed COM host and a search with no freshness tier at all.
        /// </para>
        /// </summary>
        public const string GapSweepBudget = "sweep_time_budget";

        /// <summary>Coverage hole: the subtree walk refused folders past its depth guard.</summary>
        public const string GapDepthLimit = "depth_limit";

        /// <summary>
        /// Coverage hole: folders were skipped because they could not be resolved or
        /// enumerated. A default folder the store does not HAVE is not one of these - it is
        /// counted in <see cref="SweepInfo.FoldersAbsent"/> and raises nothing, because a
        /// folder that does not exist cannot be hiding mail.
        /// </summary>
        public const string GapFoldersSkipped = "folders_skipped";

        /// <summary>
        /// Coverage hole: the index holds NO mail at all for part of this search's scope, so
        /// there was no frontier to open the sweep window from and it fell back to a fixed
        /// span (<c>MailService.EmptyIndexSweepWindow</c>). Everything older than that span,
        /// in the store(s) named by <see cref="SweepInfo.StoresWithoutIndex"/>, is in NEITHER
        /// tier: not in the index, which has no rows for it, and not in the sweep, which
        /// starts after it.
        /// <para>
        /// A CODE rather than a fourth <see cref="FreshnessLive"/>/<see cref="FreshnessPartial"/>/
        /// <see cref="FreshnessIndexOnly"/> value, and the reasoning is the one the three-value
        /// contract was designed around. Those three answer "did the LIVE check run, and did it
        /// cover its scope", <c>degraded</c> is derived from them and is the single thing agents
        /// are taught to branch on, and a fourth value would be a token no caller has been
        /// taught - it would read as "unknown", i.e. as a reason to doubt an answer without
        /// saying what to do about it, and every existing `freshness == "live"` check would
        /// silently stop matching a state that is genuinely not live. The codes are the axis
        /// this contract already extends along: each one names ONE hole, each earns its own
        /// advice sentence, and each makes the search <see cref="FreshnessPartial"/> and
        /// <c>degraded: true</c> through machinery that already exists. This hole is simply the
        /// widest of them, so it sorts first.
        /// </para>
        /// <para>
        /// It is also the only code raised by something the sweep did not do: it describes the
        /// INDEX tier, and it therefore survives a sweep that never ran
        /// (<see cref="DescribeCoverageGaps"/>). "The sweep could not run" and "the index has
        /// nothing for this store" are independent facts and an answer missing both tiers must
        /// say both.
        /// </para>
        /// </summary>
        public const string GapNoIndexFrontier = "no_index_frontier";

        /// <summary>
        /// Coverage hole: a tier reached rows it could not turn into items - the row carried
        /// no usable EntryID, Outlook refused to open it, or its item class could not be
        /// read. Each one is a mail that matched the tier's own filter and is missing from
        /// the answer anyway.
        /// <para>
        /// The specific defect (gap H1): a swept row that failed to open was skipped AND did
        /// not count toward the per-folder cap, so a folder where EVERY row failed came back
        /// as <c>SweepOutcome.Complete</c> with zero items and was counted in
        /// <c>foldersSwept</c> - a folder reporting full coverage having produced nothing.
        /// The folder-level counters cannot express this, because the folder really was
        /// enumerated; only a row-level counter can.
        /// </para>
        /// </summary>
        public const string GapRowsUnreadable = "rows_unreadable";

        /// <summary>
        /// Coverage hole: a swept item was dropped because a property one of the caller's
        /// own filters needs could not be read from it - <c>unread_only</c> needs
        /// <c>IsRead</c>, <c>has_attachments</c> needs <c>HasAttachments</c>,
        /// <c>before</c>/<c>after</c> need <c>ReceivedTime</c> (gap I1).
        /// <para>
        /// DROPPING IS THE DELIBERATE CHOICE, and this code is the other half of it. A
        /// filter the caller asked for has to be honoured: admitting an item that cannot be
        /// shown to match would quietly corrupt the answer in the opposite direction, and an
        /// agent that asked for unread mail would relay read mail as unread. So the item
        /// stays out - and the count of what was dropped, plus which filters could not be
        /// evaluated, goes in the payload, because "we dropped some of your results" is
        /// exactly the class of fact this whole contract exists to stop being silent.
        /// </para>
        /// <para>
        /// The remedy is the caller's, which is why the filter NAMES travel with the code
        /// (<see cref="SweepInfo.FiltersUnevaluated"/>): re-running without the filter in
        /// question returns those items, and the caller can judge them.
        /// </para>
        /// <para>
        /// One honest caveat, carried here rather than settled here: a null
        /// <c>ReceivedTime</c> is ambiguous. Outlook reports 4501-01-01 for "no value" and
        /// the COM snapshot maps that to null exactly as it maps a failed read
        /// (<c>OutlookComSession.TryGetDateTime</c>), so a date filter dropping such an item
        /// cannot say which of the two happened. The advice sentence therefore says "no
        /// usable value", never "the read failed". Known to occur for real on drafts (the
        /// Phase-1 completeness oracle had to exclude them on both sides for that reason);
        /// whether Sent Items carry it too is the open question this deliberately leaves
        /// open - and reporting the drop is what will eventually answer it, since the code
        /// names the filter and counts the items each time it happens.
        /// </para>
        /// </summary>
        public const string GapFilterUnreadable = "filter_unreadable";

        /// <summary>
        /// Coverage hole: a swept item's BODY was cut before it crossed the COM-host pipe
        /// (<see cref="OutlookComSession.SweepBodyCharsCap"/> per item,
        /// <see cref="OutlookComSession.SweepBodyBytesBudget"/> across the sweep), AND that
        /// item then failed to match the query terms. A term sitting past the cut would not
        /// have been seen, so the item may be a hit this answer does not contain.
        /// <para>
        /// THE TRIGGER IS THE INTERSECTION, and that is the whole design of this code. A cut
        /// body on its own costs nothing: these bodies are shown to nobody - they exist only
        /// so <see cref="MatchesWords"/> can run over mail newer than the index - so an item
        /// that was cut and MATCHED anyway lost nothing at all, and raising a hole over it
        /// would be the cry-wolf trap <see cref="SweepInfo.ScopeShape"/> and
        /// <see cref="SweepInfo.AttachmentTextCovered"/> are both built to avoid. What the
        /// two facts can never say between them is whether the term really was past the cut,
        /// because settling that means reading the rest of the body, which is precisely what
        /// the bound refuses to move. So the wording is "may be missing", never "is".
        /// </para>
        /// <para>
        /// It cannot fire on a subject-only search, and does not: with <c>search_in</c> set
        /// to subject the body is never consulted, so a cut body cannot change the verdict.
        /// It cannot fire on a term-less search either, since every item matches.
        /// </para>
        /// <para>
        /// The remedy differs by which bound cut, so the advice reads
        /// <see cref="SweepInfo.BodyBudgetExhausted"/>: a per-item cut means one enormous mail
        /// is bigger than the sweep will carry, and <c>read</c> pages the whole of it; an
        /// exhausted budget means the sweep as a whole carried more text than one frame holds,
        /// and the remedy is a narrower store, folder or window.
        /// </para>
        /// </summary>
        public const string GapBodyCap = "body_cap";

        /// <summary>
        /// Coverage hole: the freshness sweep was served from the short-lived cache, so its
        /// live check of Outlook happened up to <see cref="SweepCache.DefaultTimeToLive"/>
        /// ago and mail that arrived in between is in NEITHER tier (gap E3).
        /// <para>
        /// THE READING IT WITHDRAWS. <c>sweep.cached</c> and <c>sweep.cacheAgeSeconds</c> have
        /// always been in the payload, and they were the only things saying so - beside
        /// <c>freshness: "live"</c>, which is the single word an agent reads as "nothing is
        /// missing". A caller had to know that the sweep reads up to the moment it RUNS, work
        /// out that a nine-second-old sweep therefore ends nine seconds ago, and overrule the
        /// verdict the payload gave them. The cache exists so that rapid iteration runs at
        /// index speed and the trade was always understood; what was missing is that the
        /// answer said it had made one.
        /// </para>
        /// <para>
        /// The hole is BOUNDED and NAMED, which is what makes this worth a code rather than a
        /// permanent qualifier: it is at most the TTL wide, <c>sweep.cacheAgeSeconds</c> says
        /// exactly how wide on this call, and it clears itself - the next search after the
        /// entry expires sweeps live. That is also why it does not cry wolf: it holds only for
        /// a repeat search inside a ten-second window, not for every search anyone runs, which
        /// is the test <see cref="SweepInfo.AttachmentTextCovered"/> is on the other side of.
        /// </para>
        /// </summary>
        public const string GapCachedSweep = "cached_sweep";

        /// <summary>
        /// Coverage hole: the live conversation walk stopped at the requested member cap,
        /// so it did not see the whole conversation. Unlike a search's <c>top</c>, which
        /// caps a date-SORTED match set, the walk reads the conversation table in Outlook's
        /// own order and stops - so the member it did not reach may be the newest one, which
        /// is exactly the member the live tier exists to find. Remedy: raise <c>top</c>.
        /// </summary>
        public const string ThreadGapMemberCap = "member_cap";

        /// <summary>
        /// Coverage hole: the conversation has members in a store the live walk did not
        /// cover. Outlook's Conversation object walks the store of the item it was opened
        /// from, so a conversation spanning two accounts gets a live check of one of them
        /// and index coverage of the rest - fine for anything already indexed, blind to a
        /// reply that arrived in the OTHER store moments ago. Remedy: pass an <c>id</c> from
        /// the store in question.
        /// </summary>
        public const string ThreadGapUnwalkedStore = "unwalked_store";

        /// <summary>
        /// Coverage hole: the profile holds a store the local index has no mail for, and the
        /// live walk did not cover it either - so whether this conversation reaches into it
        /// cannot be established by any tier this lookup has.
        /// <para>
        /// THE SILENT HALF OF GAP C4, and it is silent for a reason worth stating.
        /// <see cref="ThreadGapUnwalkedStore"/> is raised from the stores the INDEX ROWS for
        /// this conversation name, so it can only ever fire for a store the index knows.
        /// Point it at the unindexed-PST profile the A-group work is about and it says
        /// nothing at all: the index has no rows from that store to name, the walk covered
        /// one other store, and half a conversation can be missing with the payload reading
        /// <c>freshness: "live"</c>.
        /// </para>
        /// <para>
        /// It is deliberately a WEAKER claim than its sibling. <c>unwalked_store</c> says the
        /// conversation demonstrably has members elsewhere; this one says the question could
        /// not be asked, which is a different thing to relay and the reason it is a second
        /// code rather than a widening of the first. Both have the same remedy - call
        /// <c>thread</c> again with an <c>id</c> from the store in question - because both
        /// are answered by walking that store's own conversation graph.
        /// </para>
        /// <para>
        /// The verdict per store is the same pure <c>MailService.StoresMissingFromIndex</c>
        /// that closed A3 and A1's residue: only a PROBE's "no" counts, absence from the
        /// discovery catalog is never evidence, and a store that could not be settled is
        /// reported neither way. So this code means "there is a store here neither tier can
        /// see", never "a store we could not check".
        /// </para>
        /// </summary>
        public const string ThreadGapUnindexedStore = "unindexed_store";

        /// <summary>
        /// Coverage hole: the conversation's index query was NARROWED to one store, so the
        /// index could not be asked about the rest of the profile, and the live walk covered
        /// only the store it was anchored in - leaving whether this conversation reaches into
        /// any other store unestablished by either tier (gap C5).
        /// <para>
        /// THE OTHER SILENT HALF OF C4, and the one that is silent BECAUSE of a parameter
        /// rather than in spite of one. <see cref="ThreadGapUnwalkedStore"/> is computed from
        /// the stores the conversation's index rows name; a <c>store</c> scope narrows that
        /// query, so it narrows the evidence its own coverage code is read off. Point it at
        /// two INDEXED accounts and it says nothing at all: the query saw one of them by
        /// construction, the walk covered that same one, and a member in the second is both
        /// absent from the answer and unreported by it.
        /// </para>
        /// <para>
        /// It bites hardest where nobody asked for it. <c>thread</c> DERIVES the store from
        /// the referenced hit when the caller passes <c>id</c> without <c>conversation_id</c>,
        /// which is the shape every agent reaches for after a search - so the narrowing, and
        /// the silence it causes, arrive without the caller having chosen either.
        /// </para>
        /// <para>
        /// Its evidence is Outlook's own store list rather than the index rows, exactly as
        /// <see cref="ThreadGapUnindexedStore"/>'s is, and for the same reason: the thing the
        /// scope suppressed cannot be used to detect what the scope suppressed. Like that
        /// code it makes the WEAKER claim - the question could not be asked, not that members
        /// were found elsewhere - and it carries the remedy that clears it, which differs by
        /// how the store arrived: drop <c>store</c>, or pass <c>conversation_id</c> beside
        /// <c>id</c> so no store is derived.
        /// </para>
        /// </summary>
        public const string ThreadGapUnqueriedStore = "unqueried_store";

        /// <summary>Whether a search's window leaves the freshness sweep anything to find.</summary>
        public enum SweepWindowVerdict
        {
            /// <summary>Part of the requested window lies past the index frontier - sweep it.</summary>
            Needed = 0,

            /// <summary>
            /// The requested window ends at or before the sweep would start, so the index
            /// already covers all of it and a sweep could not add a single item.
            /// </summary>
            NotNeeded = 1,
        }

        /// <summary>
        /// Whether the freshness sweep has anything to do for this request - the same
        /// distinction <c>ClassifyDefaultFolder</c> makes between a folder that is ABSENT
        /// and one that is UNREADABLE, one level up.
        /// <para>
        /// A search bounded by <c>before</c> to mail older than the index frontier cannot
        /// be missing recent mail: there is no recent mail inside its window. Until this
        /// existed, that case set <c>performed = false</c> - the value that means "the
        /// sweep could not run" - so a search deliberately aimed at old mail was told it
        /// was <c>degraded</c> and <c>index-only</c>, i.e. that it might be missing exactly
        /// the mail its own bounds exclude.
        /// </para>
        /// <para>
        /// The boundary is inclusive on purpose: at <c>before == gapStart</c> the window is
        /// empty (<c>before</c> is exclusive), so there is still nothing to sweep.
        /// </para>
        /// </summary>
        public static SweepWindowVerdict DecideSweepWindow(DateTime gapStartUtc, DateTime? beforeUtc)
        {
            return beforeUtc.HasValue && beforeUtc.Value <= gapStartUtc
                ? SweepWindowVerdict.NotNeeded
                : SweepWindowVerdict.Needed;
        }

        /// <summary>
        /// The item-capped folders whose window really was cut newest-first: everything in
        /// <see cref="SweepInfo.ItemCappedFolders"/> that is not in
        /// <see cref="SweepInfo.ItemCappedFoldersUnsorted"/> (gap H2).
        /// <para>
        /// One split read by both renderings - the gap codes and the advice sentences - so
        /// neither can name a folder the other does not. Written as a difference rather than
        /// as a second list from the COM layer because the sweep result already carries the
        /// whole capped set and its exception; deriving the complement here keeps the two
        /// lists from drifting into disagreement about which folders were capped at all.
        /// </para>
        /// <para>
        /// Matched ordinally: both lists are built from the same
        /// <c>store/folder</c> labels in the same walk, so a case-insensitive compare would
        /// buy nothing and could collapse two folders a mailbox genuinely distinguishes.
        /// </para>
        /// </summary>
        public static IReadOnlyList<string> SortedItemCappedFolders(SweepInfo sweep)
        {
            if (sweep == null)
            {
                throw new ArgumentNullException(nameof(sweep));
            }

            IReadOnlyList<string>? capped = sweep.ItemCappedFolders;
            if (capped == null || capped.Count == 0)
            {
                return Array.Empty<string>();
            }

            IReadOnlyList<string>? unsorted = sweep.ItemCappedFoldersUnsorted;
            if (unsorted == null || unsorted.Count == 0)
            {
                return capped;
            }

            HashSet<string> arbitrary = new HashSet<string>(unsorted, StringComparer.Ordinal);
            List<string> sorted = new List<string>(capped.Count);
            foreach (string folder in capped)
            {
                if (!arbitrary.Contains(folder))
                {
                    sorted.Add(folder);
                }
            }

            return sorted;
        }

        /// <summary>
        /// Every way a sweep that RAN can still have covered less than its scope, decided
        /// in one pure place and pinned in T1 - the same shape as
        /// <see cref="SweepRefusalReason"/>.
        /// <para>
        /// Returns null for a sweep that covered everything, and for one that never ran:
        /// "did not run" is <see cref="FreshnessIndexOnly"/>, a different state with a
        /// different remedy, and reporting it as a partial sweep would blur the two.
        /// </para>
        /// <para>
        /// Order is severity-first (no coverage at all, then lost folders, then truncation)
        /// because it is also the order the matching advice sentences are emitted in.
        /// <see cref="GapFoldersSkipped"/> is deliberately suppressed once a BOUND stopped
        /// the walk: the folders past a cap, a budget or the depth guard are counted as
        /// skipped too, and reporting them a second time as unreadable would misattribute
        /// them - the bound's own code already says what happened.
        /// </para>
        /// <para>
        /// <see cref="SweepInfo.FoldersAbsent"/> RAISES no branch here and SUPPRESSES exactly
        /// one, and the difference between those two sentences is a fix and a regression.
        /// A default folder the store does not have is not a hole in the coverage: there is
        /// nothing behind it to cover. Counting absence as a skip made every non-folder-
        /// scoped search on a profile with such a store report <c>degraded: true</c> and
        /// <c>freshness: "partial"</c> - a flag that cries wolf is worse than no flag.
        /// </para>
        /// <para>
        /// The comment that stood here said absence was read by no branch at all, and while
        /// the counters were whole-sweep totals that was very nearly true: it took a profile
        /// with no arrival-path folder ANYWHERE for the absent count to be the whole story.
        /// Once the counters became per store (2026-08-18) it stopped being true for a far more
        /// ordinary shape - a PST, an archive-only store, a shared mailbox mounted without
        /// the four defaults - where <c>foldersSwept: 0, foldersAbsent: 4</c> is simply what
        /// a complete sweep of that store looks like. Reading only the zero re-created the
        /// very alarm the absent counter was introduced to remove, one scope down.
        /// </para>
        /// <para>
        /// So <see cref="GapNothingSwept"/> now asks WHY nothing was swept. Nothing to sweep
        /// is not a gap; nothing swept because folders failed or were skipped still is, and
        /// so is a sweep that reached a store it was asked about and covered none of it (all
        /// four counters zero - the store the sweep never got to). Absence only ever
        /// suppresses on its own: one absent folder next to one unreadable folder is still a
        /// hole, because that other folder exists and holds mail nobody read.
        /// </para>
        /// </summary>
        public static IReadOnlyList<string>? DescribeCoverageGaps(SweepInfo sweep)
        {
            // The one place the capped set is split, so the code list and the advice
            // sentences cannot end up describing different folders (gap H2).

            if (sweep == null)
            {
                throw new ArgumentNullException(nameof(sweep));
            }

            // FIRST, and before the "did it run" gate below: this one is a fact about the
            // INDEX tier, not about the sweep, so a sweep that could not run or had nothing
            // to do does not make it go away. It is also the widest hole here - a whole tier
            // contributed nothing to part of the scope - and the gap order is the order the
            // advice sentences are emitted in.
            List<string> gaps = new List<string>();
            if (sweep.IndexFrontierMissing == true)
            {
                gaps.Add(GapNoIndexFrontier);
            }

            if (!sweep.Performed)
            {
                return gaps.Count == 0 ? null : gaps;
            }

            // Next, and before every folder-level code: this hole is at the NEWEST end of the
            // window rather than anywhere in the folder set, and the newest end is what this
            // tier exists for (gap E3).
            if (sweep.Cached == true)
            {
                gaps.Add(GapCachedSweep);
            }

            // Everything the sweep meant to walk here turned out not to exist. That is a
            // complete answer about this scope, not an empty one.
            bool nothingExistedToSweep = sweep.FoldersAbsent > 0
                && sweep.FoldersSkipped == 0
                && sweep.FoldersFailed == 0;

            if (sweep.FoldersSwept == 0 && !nothingExistedToSweep)
            {
                gaps.Add(GapNothingSwept);
            }

            if (sweep.FoldersFailed > 0)
            {
                gaps.Add(GapFoldersFailed);
            }

            if (sweep.FolderCapReached == true)
            {
                gaps.Add(GapFolderCap);
            }

            // The whole sweep's budget first: it is the wider of the two holes (stores and
            // folders never reached at all) and the gap order is the order the advice
            // sentences come out in.
            if (sweep.SweepBudgetExpired == true)
            {
                gaps.Add(GapSweepBudget);
            }

            if (sweep.TimeBudgetExceeded == true)
            {
                gaps.Add(GapTimeBudget);
            }

            if (sweep.DepthLimitReached == true)
            {
                gaps.Add(GapDepthLimit);
            }

            if (sweep.FolderCapReached != true
                && sweep.TimeBudgetExceeded != true
                && sweep.DepthLimitReached != true
                && sweep.FoldersSkipped > 0)
            {
                gaps.Add(GapFoldersSkipped);
            }

            // Two codes over one cap, because "newest-first" is true of one set of folders
            // and false of the other, and a single code would have to carry both (gap H2).
            if (SortedItemCappedFolders(sweep).Count > 0)
            {
                gaps.Add(GapItemCap);
            }

            if (sweep.ItemCappedFoldersUnsorted != null && sweep.ItemCappedFoldersUnsorted.Count > 0)
            {
                gaps.Add(GapItemCapUnsorted);
            }

            // Row- and item-level holes last: they are the narrowest, and they sit INSIDE
            // folders the counters above already report as swept. That is exactly why they
            // need their own codes - no folder counter can express "this folder was read
            // and some of its mail was still lost".
            if (sweep.RowsUnreadable > 0)
            {
                gaps.Add(GapRowsUnreadable);
            }

            if (sweep.ItemsFilterUnreadable > 0)
            {
                gaps.Add(GapFilterUnreadable);
            }

            // Narrowest of them all, and last for that reason: this one sits inside an item
            // that WAS read and IS in the sweep's own result set. Gated on the intersection
            // rather than on the cut, because a body cut off an item that matched anyway cost
            // the answer nothing (see GapBodyCap).
            if (sweep.ItemsBodyCappedUnmatched > 0)
            {
                gaps.Add(GapBodyCap);
            }

            return gaps.Count == 0 ? null : gaps;
        }

        /// <summary>
        /// The freshness verdict for one search, from its sweep block alone: three states,
        /// not two (<see cref="FreshnessLive"/> / <see cref="FreshnessPartial"/> /
        /// <see cref="FreshnessIndexOnly"/>). <c>degraded</c> is derived from it - anything
        /// that is not <see cref="FreshnessLive"/> is degraded.
        /// <para>
        /// A null sweep means no sweep block exists at all, which only the internal
        /// index-only escape hatch produces (<c>SearchRequest.IndexOnly</c>, not exposed on
        /// the MCP tool). That caller asked for index rows and got exactly them, so nothing
        /// was withheld and the verdict stays <see cref="FreshnessLive"/> - unchanged from
        /// before this classification existed.
        /// </para>
        /// <para>
        /// A sweep that was NOT NEEDED (<see cref="SweepInfo.NotNeeded"/>) is
        /// <see cref="FreshnessLive"/> for the same reason: the answer is not missing
        /// anything a sweep could have found, which is precisely what these three values
        /// exist to say. It is deliberately not a fourth value - <c>degraded</c> is what
        /// the tool description tells an agent to relay and it must be absent here, while
        /// a value no agent has been taught would read as a reason to doubt the answer.
        /// The sweep block still says what happened: <c>performed: false</c> with
        /// <c>notNeeded: true</c>.
        /// </para>
        /// <para>
        /// ONE exception to that, and it is the whole of <see cref="GapNoIndexFrontier"/>:
        /// "not needed" is a claim that the INDEX already covers the requested window, and
        /// over a scope with no index rows that claim is simply false. A search bounded by
        /// <c>before</c> to mail older than the fallback window would otherwise return an
        /// empty list, out of a store the index has never seen, and call itself <c>live</c>.
        /// So a not-needed sweep is live only while the frontier it was measured against
        /// exists.
        /// </para>
        /// </summary>
        public static string ClassifyFreshness(SweepInfo? sweep)
        {
            if (sweep == null)
            {
                return FreshnessLive;
            }

            if (!sweep.Performed)
            {
                if (sweep.NotNeeded == true)
                {
                    return sweep.IndexFrontierMissing == true ? FreshnessPartial : FreshnessLive;
                }

                // Could not run. Still index-only - that value means exactly "the sweep
                // never ran" and callers pin it - and a missing frontier is reported
                // alongside it as a coverage code, not by renaming this state.
                return FreshnessIndexOnly;
            }

            IReadOnlyList<string>? gaps = DescribeCoverageGaps(sweep);
            return gaps == null || gaps.Count == 0 ? FreshnessLive : FreshnessPartial;
        }

        /// <summary>
        /// Every way a conversation walk that RAN can still have covered less than the
        /// conversation - the <c>thread</c> analogue of <see cref="DescribeCoverageGaps"/>,
        /// and pure for the same reason.
        /// <para>
        /// Returns null for a walk that covered everything and for one that never ran: "did
        /// not run" is <see cref="FreshnessIndexOnly"/>, a different state with a different
        /// remedy (pass <c>id</c>), and folding it in here would blur the two exactly as it
        /// would on a sweep.
        /// </para>
        /// <para>
        /// <paramref name="indexHitStores"/> is the set of stores the INDEX rows for this
        /// conversation came from, which is the only evidence available that the
        /// conversation reaches past the store Outlook walked. A store the walk covered
        /// raises nothing; a store neither tier could name (null or blank) raises nothing
        /// either, because "unknown" is not "uncovered" and a gap code that fires on missing
        /// metadata is a false alarm on every profile that has any.
        /// </para>
        /// </summary>
        public static IReadOnlyList<string>? DescribeThreadCoverageGaps(
            ThreadLiveInfo live,
            IReadOnlyCollection<string?>? indexHitStores)
        {
            if (live == null)
            {
                throw new ArgumentNullException(nameof(live));
            }

            if (!live.Performed)
            {
                return null;
            }

            List<string> gaps = new List<string>();
            if (live.MembersWalked > 0 && !string.IsNullOrEmpty(live.AnchorStore) && indexHitStores != null)
            {
                foreach (string? store in indexHitStores)
                {
                    if (!string.IsNullOrEmpty(store)
                        && !string.Equals(store, live.AnchorStore, StringComparison.OrdinalIgnoreCase))
                    {
                        gaps.Add(ThreadGapUnwalkedStore);
                        break;
                    }
                }
            }

            // Read off the block rather than recomputed here, exactly as the sweep's
            // no_index_frontier is read off SweepInfo.IndexFrontierMissing: establishing it
            // needs Outlook's store list and an index probe per store, neither of which
            // belongs in a pure classifier. The RULE that turns those into this list is pure
            // and lives in UnwalkedUnindexedStores.
            if (live.StoresWithoutIndex != null && live.StoresWithoutIndex.Count > 0)
            {
                gaps.Add(ThreadGapUnindexedStore);
            }

            // Read off the block for the same reason, and from the same kind of evidence:
            // Outlook's store list, which is the one source a store scope cannot suppress.
            // The rule is StoresScopedOutOfThreadLookup (gap C5).
            if (live.StoresNotQueried != null && live.StoresNotQueried.Count > 0)
            {
                gaps.Add(ThreadGapUnqueriedStore);
            }

            if (live.MemberCapReached)
            {
                gaps.Add(ThreadGapMemberCap);
            }

            return gaps.Count == 0 ? null : gaps;
        }

        /// <summary>
        /// Which of the stores the index holds no mail for were left OUTSIDE this
        /// conversation walk - the rule behind <see cref="ThreadGapUnindexedStore"/>, pure so
        /// T1 pins it without a profile, an index or a mailbox.
        /// <para>
        /// The anchor's own store is excluded, and that exclusion is the whole substance of
        /// the rule: Outlook enumerated the conversation THERE, member by member, so its
        /// coverage of that store is complete whatever the index does or does not hold. An
        /// unindexed store that happens to be the one walked is therefore not a hole, and
        /// reporting it would fire this code on every single-store PST profile - the
        /// cry-wolf failure that makes a completeness flag worthless.
        /// </para>
        /// <para>
        /// Nothing is claimed when the walk did not run, returned no members, or could not
        /// name the store it covered. All three leave <c>AnchorStore</c> unusable, so the
        /// exclusion above cannot be applied - and a list built without it would name the
        /// very store that WAS walked, which is worse than saying nothing. "Did not run" has
        /// its own state (<see cref="FreshnessIndexOnly"/>) with its own remedy, and a
        /// zero-member walk is judged the same way <see cref="DescribeThreadCoverageGaps"/>
        /// already judges it for <see cref="ThreadGapUnwalkedStore"/>.
        /// </para>
        /// </summary>
        public static IReadOnlyList<string> UnwalkedUnindexedStores(
            ThreadLiveInfo live,
            IReadOnlyList<string>? storesWithoutIndex)
        {
            if (live == null)
            {
                throw new ArgumentNullException(nameof(live));
            }

            if (!live.Performed
                || live.MembersWalked <= 0
                || string.IsNullOrEmpty(live.AnchorStore)
                || storesWithoutIndex == null
                || storesWithoutIndex.Count == 0)
            {
                return Array.Empty<string>();
            }

            List<string> unwalked = new List<string>(storesWithoutIndex.Count);
            foreach (string store in storesWithoutIndex)
            {
                if (string.IsNullOrEmpty(store)
                    || string.Equals(store, live.AnchorStore, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                unwalked.Add(store);
            }

            return unwalked;
        }

        /// <summary>
        /// Which of the profile's stores this conversation lookup ASKED NEITHER TIER about -
        /// the rule behind <see cref="ThreadGapUnqueriedStore"/> (gap C5), pure so T1 pins it
        /// without a profile, an index or a mailbox.
        /// <para>
        /// Two exclusions, and they are the whole substance. The store the index query was
        /// SCOPED to was asked. The store the walk was anchored in was walked member by
        /// member, so its coverage is complete whatever the index did. What is left is every
        /// other store the profile HAS, and about those this lookup holds no evidence in
        /// either direction - which is precisely what the scope took away.
        /// </para>
        /// <para>
        /// <paramref name="indexScopeStore"/> null or blank means the index query ran
        /// profile-wide, so nothing was suppressed and this claims nothing:
        /// <see cref="ThreadGapUnwalkedStore"/> is then computed from evidence that can
        /// actually name another store, and it makes the STRONGER claim. That is the reading
        /// to prefer wherever it is available, and the reason this rule is silent whenever it
        /// is.
        /// </para>
        /// <para>
        /// <paramref name="storesWithoutIndex"/> is subtracted rather than merged, and it must
        /// be the UNCAPPED list. A store the index holds nothing for is already named by
        /// <see cref="ThreadGapUnindexedStore"/>, whose remedy works; this code's remedy is to
        /// drop the scope, which cannot help where there is no index tier to widen to. Naming
        /// it under both would hand a caller a remedy that does nothing.
        /// </para>
        /// <para>
        /// A null or empty <paramref name="profileStores"/> claims nothing, for the reason
        /// every store rule in this server is built on: absence of a list is not evidence of
        /// a store. The walk guards are the same three
        /// <see cref="UnwalkedUnindexedStores"/> applies, and they are forced rather than
        /// chosen - <see cref="DescribeThreadCoverageGaps"/> returns before any code when the
        /// walk did not run, because "did not run" is <see cref="FreshnessIndexOnly"/> with
        /// its own remedy.
        /// </para>
        /// </summary>
        public static IReadOnlyList<string> StoresScopedOutOfThreadLookup(
            ThreadLiveInfo live,
            string? indexScopeStore,
            IReadOnlyList<string>? profileStores,
            IReadOnlyList<string>? storesWithoutIndex)
        {
            if (live == null)
            {
                throw new ArgumentNullException(nameof(live));
            }

            if (string.IsNullOrEmpty(indexScopeStore)
                || !live.Performed
                || live.MembersWalked <= 0
                || string.IsNullOrEmpty(live.AnchorStore)
                || profileStores == null
                || profileStores.Count == 0)
            {
                return Array.Empty<string>();
            }

            HashSet<string> excluded = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                indexScopeStore!,
                live.AnchorStore!,
            };

            foreach (string store in storesWithoutIndex ?? Array.Empty<string>())
            {
                if (!string.IsNullOrEmpty(store))
                {
                    excluded.Add(store);
                }
            }

            List<string> unqueried = new List<string>(profileStores.Count);
            foreach (string store in profileStores)
            {
                if (string.IsNullOrEmpty(store) || !excluded.Add(store))
                {
                    continue; // Blank, already excluded, or a duplicate of one already listed.
                }

                unqueried.Add(store);
            }

            return unqueried;
        }

        /// <summary>
        /// The freshness verdict for one <c>thread</c> lookup, from its live block alone -
        /// the same three values, with the same meanings, that a search carries.
        /// <para>
        /// <c>thread</c> had none of this: no <c>degraded</c>, no <c>freshness</c>, no
        /// staleness, and with a single index row for the conversation the COM walk never
        /// ran at all. So the tool that promises the FULL conversation was the only one with
        /// no way to say it had returned part of one, and a reply newer than the index
        /// frontier was absent from a payload that read as complete.
        /// </para>
        /// <para>
        /// <see cref="FreshnessIndexOnly"/> is reachable here and means what it always
        /// means - the live check did not run - but it has a remedy the sweep's version does
        /// not: the walk needs a concrete item to start from, so a caller who passed only
        /// <c>conversation_id</c> can fix it by passing <c>id</c> as well.
        /// </para>
        /// </summary>
        public static string ClassifyThreadFreshness(
            ThreadLiveInfo live,
            IReadOnlyCollection<string?>? indexHitStores)
        {
            if (live == null)
            {
                throw new ArgumentNullException(nameof(live));
            }

            if (!live.Performed)
            {
                return FreshnessIndexOnly;
            }

            // Recomputed from the same inputs rather than read off the block, so the verdict
            // and the codes cannot disagree about the same lookup - the shape ClassifyFreshness
            // already uses for the sweep.
            IReadOnlyList<string>? gaps = DescribeThreadCoverageGaps(live, indexHitStores);
            return gaps == null || gaps.Count == 0 ? FreshnessLive : FreshnessPartial;
        }

        /// <summary>
        /// Why the freshness sweep cannot answer this request at all, or null when it can
        /// (D47 - the rule stated in ONE place, and pinned in T1).
        /// <para>
        /// The sweep reads the fields of the mail itself through COM. It
        /// never opens an attachment, so every row it can produce is a MESSAGE row. That
        /// makes the two attachment flags asymmetric on purpose, and the asymmetry is the
        /// whole rule:
        /// </para>
        /// <list type="bullet">
        /// <item><description><b>attachment hits ONLY</b> - the caller asked for rows the
        /// sweep can never produce, so merging its message rows would return exactly what
        /// the filter excludes. The sweep is refused (and reported).</description></item>
        /// <item><description><b>attachment hits EXCLUDED</b> - the caller asked for
        /// message rows, which is all the sweep produces. It runs normally; nothing to
        /// filter.</description></item>
        /// <item><description><b>attachment hits INCLUDED</b> (the default) - the sweep
        /// contributes its message rows and simply adds no attachment ones.</description></item>
        /// </list>
        /// </summary>
        public static string? SweepRefusalReason(bool attachmentHitsOnly)
        {
            return attachmentHitsOnly ? AttachmentContentNotSweepable : null;
        }

        /// <summary>
        /// Whether this query's terms could match INSIDE an attachment, which is a thing
        /// only the index tier can do (gap B2).
        /// <para>
        /// The index tier's body scope is <c>System.Search.Contents</c>, which is body plus
        /// attachment content. The freshness sweep reads the mail's own fields, the names of its
        /// attachments among them, through COM and never opens an attachment. So for any
        /// query whose terms are matched against the body scope, attachment text is covered
        /// by exactly one of the two tiers - and the one that does not cover it is the one
        /// responsible for everything newer than the index frontier.
        /// </para>
        /// <para>
        /// The attachment-ONLY case was already refused and reported
        /// (<see cref="AttachmentContentNotSweepable"/>). This is the DEFAULT case, which
        /// said nothing at all: the sweep contributes its message rows, the merge succeeds,
        /// and the answer reports <c>freshness: "live"</c> while a term sitting inside a
        /// PDF that arrived four minutes ago is in neither tier. <c>live</c> is the reading
        /// an agent trusts most, so the shortfall belongs in the payload.
        /// </para>
        /// <para>
        /// It depends on <paramref name="searchIn"/> and on there being terms at all, and
        /// deliberately not on the attachment-hit flags: with attachment rows INCLUDED the
        /// index can return the attachment itself, with them EXCLUDED it can still match a
        /// message row on its attachment's text, and with attachment rows ONLY the sweep
        /// does not run. All three leave the sweep unable to see attachment text; only the
        /// third already says so.
        /// </para>
        /// </summary>
        public static bool AttachmentTextMatchable(SearchIn searchIn, bool hasTerms)
        {
            return hasTerms && searchIn != SearchIn.SubjectOnly;
        }

        /// <summary>
        /// Index tier: <c>System.Search.Contents</c>, the body stream PLUS the extracted text
        /// of every attachment an IFilter could read.
        /// </summary>
        public const string BodyScopeBodyAndAttachments = "body_and_attachments";

        /// <summary>
        /// Freshness sweep: <c>MailItem.Body</c> read through Outlook, which is the item's
        /// body as Outlook renders it to plain text (so an HTML mail HAS one) and nothing
        /// else - no attachment is ever opened.
        /// </summary>
        public const string BodyScopeItemBody = "item_body";

        /// <summary>
        /// Which text a tier matched this query's terms against, or null when the question
        /// does not arise - a subject-only search, or one with no terms at all (gap B4).
        /// <para>
        /// <c>search_in: "body"</c> named two different bodies and said so only in the
        /// README: the index matched body plus attachment content, the sweep matched
        /// <c>MailItem.Body</c>. A caller comparing the two tiers' results had no field to
        /// read it off.
        /// </para>
        /// <para>
        /// The GATE is shared with <see cref="AttachmentTextMatchable"/> deliberately: "did
        /// this query match anything against a body" is one rule, and two copies of it would
        /// be two things to keep true. What each tier's answer IS stays a constant on the tier,
        /// because that is a property of the code that reads the mail, not of the request.
        /// </para>
        /// </summary>
        public static string? BodyTextScope(string tierBodyScope, SearchIn searchIn, bool hasTerms)
        {
            return AttachmentTextMatchable(searchIn, hasTerms) ? tierBodyScope : null;
        }

        /// <summary>
        /// Whether a mail read through Outlook holds the words searched for, by the same rule and in the same fields
        /// as the index (<see cref="SearchWords"/>, <see cref="WsSqlBuilder.SearchedColumns"/>) - so a hit does not appear and
        /// then vanish once the index has taken the mail in, nor the other way round. The one field Outlook does
        /// not give is the text inside attachments (<see cref="AttachmentTextMatchable"/>).
        /// </summary>
        public static bool MatchesWords(ComMailBrief item, SearchWords? words, SearchIn searchIn)
        {
            if (item == null)
            {
                throw new ArgumentNullException(nameof(item));
            }

            if (words == null)
            {
                return true;
            }

            List<string?> fields = new List<string?>();
            if (searchIn != SearchIn.BodyOnly)
            {
                fields.Add(item.Subject);
            }

            if (searchIn != SearchIn.SubjectOnly)
            {
                fields.Add(item.Body);
            }

            if (searchIn == SearchIn.Everywhere)
            {
                fields.AddRange(SenderNames(item));
                fields.AddRange(SenderAddresses(item));
                fields.AddRange(item.SearchFields?.RecipientNames ?? Array.Empty<string>());
                fields.AddRange(item.SearchFields?.RecipientAddresses ?? Array.Empty<string>());
                fields.AddRange(item.SearchFields?.Others ?? Array.Empty<string>());
            }

            return words.MatchedBy(Folded(fields));
        }

        /// <summary>Whether a mail read through Outlook is from <paramref name="sender"/>, as the index is asked (<see cref="IndexQuery.Sender"/>).</summary>
        public static bool MatchesSender(ComMailBrief item, SearchWords? sender)
        {
            return sender == null || sender.MatchedByPeople(Folded(SenderNames(item)), Folded(SenderAddresses(item)));
        }

        /// <summary>Whether a mail read through Outlook is to <paramref name="recipient"/>, as the index is asked (<see cref="IndexQuery.Recipient"/>).</summary>
        public static bool MatchesRecipient(ComMailBrief item, SearchWords? recipient)
        {
            return recipient == null || recipient.MatchedByPeople(
                Folded(item.SearchFields?.RecipientNames ?? Array.Empty<string>()),
                Folded(item.SearchFields?.RecipientAddresses ?? Array.Empty<string>()));
        }

        private static IEnumerable<string?> SenderNames(ComMailBrief item)
        {
            return new[] { item.SenderName }.Concat(item.SearchFields?.SenderNames ?? Array.Empty<string>());
        }

        private static IEnumerable<string?> SenderAddresses(ComMailBrief item)
        {
            // An address without @ is Exchange's own form, which nobody searches for.
            string? address = item.SenderAddress != null && item.SenderAddress.IndexOf('@') >= 0 ? item.SenderAddress : null;
            return new[] { address }.Concat(item.SearchFields?.SenderAddresses ?? Array.Empty<string>());
        }

        private static IReadOnlyList<string> Folded(IEnumerable<string?> fields)
        {
            return fields.Where(field => !string.IsNullOrEmpty(field)).Select(SearchWords.Fold).ToList();
        }

        /// <summary>
        /// True when a swept item is the same message as an index hit: same store, same
        /// leaf folder (Sent vs Inbox copies of a self-send must stay distinct), same
        /// subject, received within <paramref name="toleranceSeconds"/>.
        /// </summary>
        public static bool IsDuplicate(ComMailBrief item, IndexHit hit, int toleranceSeconds)
        {
            if (item == null)
            {
                throw new ArgumentNullException(nameof(item));
            }

            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            if (!string.Equals(item.StoreDisplayName, ResolveHitStore(hit), StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string? hitFolderLeaf = hit.FolderSegments.Count > 0 ? hit.FolderSegments[hit.FolderSegments.Count - 1] : null;
            if (item.FolderName != null && hitFolderLeaf != null
                && !string.Equals(item.FolderName, hitFolderLeaf, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (!string.Equals(item.Subject ?? string.Empty, hit.Subject ?? string.Empty, StringComparison.Ordinal))
            {
                return false;
            }

            if (!hit.DateReceivedUtc.HasValue)
            {
                return item.ReceivedTime == null;
            }

            return OutlookComSession.ReceivedTimeMatches(item.ReceivedTime, hit.DateReceivedUtc.Value, toleranceSeconds);
        }

        /// <summary>
        /// Filters swept items down to the ones NOT already present among the index
        /// hits. <paramref name="duplicateCount"/> reports how many were dropped. A mail in the index stands for one mail
        /// and no more: a program that sends the same mail twice in a few seconds makes two, and when the index has one of
        /// them the other is new. The two closest in time belong together.
        /// </summary>
        public static IReadOnlyList<ComMailBrief> SelectFreshOnly(
            IReadOnlyList<ComMailBrief> sweptItems,
            IReadOnlyList<IndexHit> indexHits,
            int toleranceSeconds,
            out int duplicateCount)
        {
            if (sweptItems == null)
            {
                throw new ArgumentNullException(nameof(sweptItems));
            }

            if (indexHits == null)
            {
                throw new ArgumentNullException(nameof(indexHits));
            }

            HashSet<string> seenEntryIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<ComMailBrief> items = sweptItems.Where(item => seenEntryIds.Add(item.EntryId)).ToList();

            // The rows of a mail's attachments are that mail's.
            var pairs = items
                .SelectMany(item => indexHits
                    .Where(hit => IsDuplicate(item, hit, toleranceSeconds))
                    .Select(hit => (
                        Item: item,
                        Mail: hit.ParentItemUrl ?? hit.ItemUrl,
                        Apart: hit.DateReceivedUtc.HasValue ? HitLocator.SecondsApart(item.ReceivedTime, hit.DateReceivedUtc.Value) ?? 0 : 0)))
                .OrderBy(pair => pair.Apart);
            HashSet<ComMailBrief> indexed = new HashSet<ComMailBrief>();
            HashSet<string> taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach ((ComMailBrief item, string mail, _) in pairs)
            {
                if (!indexed.Contains(item) && taken.Add(mail))
                {
                    indexed.Add(item);
                }
            }

            List<ComMailBrief> fresh = items.Where(item => !indexed.Contains(item)).ToList();
            duplicateCount = sweptItems.Count - fresh.Count;
            return fresh;
        }

        /// <summary>
        /// Store display name a hit belongs to under the delegate rule (v3.MD section
        /// 0.8 fact 3: /1/ subtree items live in the store named by the first folder
        /// segment).
        /// </summary>
        public static string? ResolveHitStore(IndexHit hit)
        {
            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            if (hit.StoreType == 1 && hit.FolderSegments.Count > 0)
            {
                return hit.FolderSegments[0];
            }

            return hit.StoreDisplayName;
        }
    }
}
