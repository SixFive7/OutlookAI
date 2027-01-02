// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Searching: what a search is asked, how far back Outlook is read for recent mail, and what the answer says of
    /// it.
    /// </summary>
    public sealed partial class MailService
    {
        /// <summary>
        /// One search: what the index has and what Outlook has that the index lacks, each mail once. It answers only
        /// when the index is shown to hold all other mail of the folders searched. Otherwise it is refused with what is
        /// wrong and what helps (<see cref="SearchRefusedException"/>, <c>MailService.SearchFrame.cs</c>). What comes
        /// by itself it first waits for (<c>MailService.Waiting.cs</c>).
        /// </summary>
        public SearchOutcome Search(SearchRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            RefuseWhatNoMailFits(request);
            using HeldBackOnce.Attempt attempt = _heldBack.Begin(request.HeldBackCode, RequestToken());
            request.Attempt = attempt;
            return WaitingForWhatComes(() => SearchNow(request));
        }

        /// <summary>
        /// Refuses a search that finds nothing however much mail there is. An empty answer says that no mail was
        /// missed, and would be read as that.
        /// </summary>
        private static void RefuseWhatNoMailFits(SearchRequest request)
        {
            if (request.AfterUtc >= request.BeforeUtc)
            {
                throw new ArgumentException(
                    "after has to be earlier than before, and no mail is both. For one day give the day and the next one: "
                    + "after=2026-07-01 and before=2026-07-02.");
            }

            if (request.From != null && Address.Matches(request.From).Count > 1)
            {
                throw new ArgumentException(
                    "from takes one sender, and every word in it has to be the sender's: a mail from either of these addresses "
                    + "would not be found. Run one search for each. For what one sent on behalf of the other, give the address "
                    + "of one and the name of the other.");
            }
        }

        private static readonly Regex Address = new Regex("[^\\s@,;<>\"]+@[^\\s@,;<>\"]+", RegexOptions.CultureInvariant);

        private SearchOutcome SearchNow(SearchRequest request)
        {
            int top = Math.Clamp(request.Top, 1, SearchTopCap);
            int snippetChars = Math.Clamp(request.SnippetChars, 0, SnippetCharsCap);
            SearchWords? words = SearchWords.Parse(request.Query, "query");
            SearchWords? sender = SearchWords.Parse(request.From, "from");
            SearchWords? recipient = SearchWords.Parse(request.To, "to");

            request.HeldBackAs = SameSearch(request);
            SearchGround ground = FindGround(request);
            FolderScopeResolution? folderScope = ground.FolderScope;
            IndexQuery query = new IndexQuery
            {
                // The very place that is counted. Without a scope the query names the kinds of item, to stay off the
                // files on the disk, and an attachment of any other kind would match without being found.
                Scope = ground.Scope,

                // A list of folder names that is known to be short would leave mail out. Without one the whole mailbox
                // is asked, and what stands in other folders is no hit (SearchedPlaces).
                FolderPathsAnyOf = folderScope == null || folderScope.FolderTreeTruncated ? null : folderScope.FolderPaths,
                Words = words,
                SearchIn = request.SearchIn,
                // Every item class: a person also looks for meeting requests, bounces, receipts and posts by name, and
                // the check of recent mail gives them too. The row of an attachment has the file's name for a subject,
                // which nobody means who searches subjects.
                Kinds = request.IncludeAttachmentHits && request.SearchIn != SearchIn.SubjectOnly
                    ? KindFilter.MessagesAndAttachments
                    : KindFilter.MessagesOnly,
                Sender = sender,
                Recipient = recipient,
                ReceivedOnOrAfterUtc = request.AfterUtc,
                ReceivedBeforeUtc = request.BeforeUtc,
                IsRead = request.UnreadOnly == true ? false : (bool?)null,
                HasAttachments = request.HasAttachments,
                // One row more than asked: when it comes, there are more matches.
                Top = top + 1,
            };

            if (ground.IndexAddressable)
            {
                // Before anything is counted: more words than Windows takes is wrong with the request itself. With a
                // long list of folders it takes fewer, and then the whole mailbox is asked: what stands in other
                // folders is no hit here.
                OrRefuse("the index", () =>
                {
                    _index.MakeItFit(query);
                    return true;
                });
            }

            ProvenSearch proven = Prove(
                request, ground.IndexAddressable ? query : null, folderScope,
                leavingOut => CheckNewMail(request, words, sender, recipient, ground.Staleness, leavingOut));
            IndexSearchResult indexResult = proven.Index;
            UseOutlookStoreNames(indexResult.Hits, proven.ByTheIndex?.Mailboxes);
            string? notOnThisPc = GoThrough(request, proven);

            bool truncated = indexResult.Hits.Count > top;
            List<HitSummary> summaries = new List<HitSummary>(Math.Min(indexResult.Hits.Count, top));
            foreach (IndexHit hit in indexResult.Hits)
            {
                if (summaries.Count >= top)
                {
                    break; // The over-fetched row is evidence, not a result.
                }

                summaries.Add(RegisterIndexHit(hit, snippetChars));
            }

            IReadOnlyList<ComMailBrief> freshOnly = FreshMerge.SelectFreshOnly(
                proven.NewMail, indexResult.Hits, out int duplicates, proven.ReadFromOutlook);
            foreach (ComMailBrief item in freshOnly)
            {
                summaries.Add(RegisterLiveHit(item, snippetChars));
            }

            SweepInfo? sweep = proven.Sweep;
            if (sweep != null)
            {
                sweep.Duplicates = duplicates;
            }

            // A gap is a refusal. What is said here is about an answer that is complete.
            List<string> advice = new List<string>(proven.CameBack.Select(SearchRefusalTexts.BackInSearches));
            advice.AddRange(proven.StandingApart);
            advice.AddRange(proven.AsTheyWere);
            if (proven.NewMailWithAttachments > 0)
            {
                advice.Add(SearchRefusalTexts.AttachmentTextNotSearched(proven.NewMailWithAttachments, proven.AttachmentsPassedOver, proven.AttachmentsSoon));
            }

            SortNewestFirst(summaries);
            if (summaries.Count > top)
            {
                summaries.RemoveRange(top, summaries.Count - top);
                truncated = true;
            }

            if (truncated)
            {
                advice.Add(HowToGetTheRest(summaries, top));
            }

            AddTopClampAdvice(advice, request.Top, top);
            AddSnippetClampAdvice(advice, request.SnippetChars, snippetChars);

            // After sorting and cutting, because it is about the hits that are given.
            string? nonMailAdvice = DescribeNonMailHits(summaries);
            if (nonMailAdvice != null)
            {
                advice.Add(nonMailAdvice);
            }

            advice.AddRange(SearchRefusalTexts.OfWaitingMail(proven.WaitingInDoubt.Count, proven.WaitingNotRead, proven.NewMail.Any(WaitsToBeSent)));
            return new SearchOutcome
            {
                NotOnThisPc = notOnThisPc,
                Hits = summaries,
                Truncated = truncated,
                NotSearched = proven.NotSearched,
                IndexElapsedMs = indexResult.ElapsedMilliseconds,
                Sweep = sweep,
                Index = new IndexTierInfo
                {
                    RowsScanned = indexResult.RowsScanned,
                    RowsDropped = indexResult.RowsDropped,
                    StoreCopiesLeftOut = CopySegments(ground.CopiesLeftOut),
                },
                Scope = DescribeSearchScope(folderScope, request, ground.FolderFoundVia),
                Advice = advice.Count > 0 ? advice : null,
            };
        }

        /// <summary>What a search or a conversation is looked for in, and how far the index is there.</summary>
        private sealed class SearchGround
        {
            /// <summary>The mailbox or folder that was named; null for every mailbox.</summary>
            internal FolderScopeResolution? FolderScope { get; set; }

            /// <summary>How a folder was found in the index.</summary>
            internal string? FolderFoundVia { get; set; }

            /// <summary>
            /// False where the index has no place for the mailbox, or does not say which of several it is: there is nothing to
            /// query then, and it answers only when it holds no mail. It is never widened to the other mailboxes, whose mail
            /// would come back under a scope the caller chose.
            /// </summary>
            internal bool IndexAddressable { get; set; }

            /// <summary>
            /// The places in the index that carry an open mailbox's name and are not its own, to name in the answer.
            /// <see cref="SearchedPlaces"/> is what keeps them out, with every other place no open mailbox is tied to.
            /// </summary>
            internal IReadOnlyList<StoreIndexCopies> CopiesLeftOut { get; set; } = Array.Empty<StoreIndexCopies>();

            /// <summary>
            /// The newest mail the index has of the mailbox that is searched, or of all when none was named. It decides
            /// how far back the check of recent mail looks. A mailbox the index has no place for is not asked about,
            /// and gets the widest window.
            /// </summary>
            internal IndexStalenessReport Staleness { get; set; } = IndexStalenessReport.NoRows();

            internal string Scope => FolderScope?.Scope ?? IndexSearchService.CurrentUserMapiRoot();
        }

        /// <summary>
        /// Reads the IDs of <paramref name="request"/> and looks its mailboxes up in the index. It uses no list from
        /// before, because an answer says that it is complete: a mailbox opened a minute ago would be missing without a
        /// word.
        /// </summary>
        private SearchGround FindGround(SearchRequest request)
        {
            // The scope comes as IDs and is worked out below, so a request that is used twice carries nothing of its
            // first search.
            request.ScopeStoreName = null;
            request.ScopeStoreEntryId = null;
            request.ScopeFolderPath = null;
            request.ScopeFolderEntryId = null;
            request.ScopeFolderPathShared = false;
            ForgetMailboxLists();
            IReadOnlyList<ComStoreDetail> stores = OrRefuse("Outlook's list of mailboxes", () => AskOutlook(GetStoreListing, null));

            string? folderFoundVia = null;
            FolderScopeResolution? folderScope = OrRefuse("the index's list of mailboxes", () => ResolveSearchScope(request, stores, out folderFoundVia));
            bool indexAddressable = folderScope == null || folderScope.IndexAddressable;
            StoreIndexMap? map = request.ScopeStoreName == null ? TryGetStoreIndexMap(SearchIndexTimeoutSeconds) : null;
            return new SearchGround
            {
                FolderScope = folderScope,
                FolderFoundVia = folderFoundVia,
                IndexAddressable = indexAddressable,
                CopiesLeftOut = map?.Copies ?? Array.Empty<StoreIndexCopies>(),
                Staleness = indexAddressable
                    ? OrRefuse("the index's newest mail", () => _index.GetStaleness(StalenessScopeFor(folderScope), SearchIndexTimeoutSeconds))
                    : IndexStalenessReport.NoRows(),
            };
        }

        /// <summary>
        /// Where in the index the newest mail is looked up: the mailbox of the search, or null for the whole profile.
        /// <para>
        /// Not the whole profile for a search in one mailbox: a busy mailbox would give a quiet one that lags by hours
        /// a window of minutes, and its recent mail would be in neither part of the answer. In one profile the
        /// mailboxes were 45 hours apart.
        /// </para>
        /// <para>
        /// Not the folder either, when one was named. The newest mail says how far indexing has come only where mail
        /// arrives. In an archive folder it is old because nothing arrives there, and the check would read hundreds of
        /// mails that the index has.
        /// </para>
        /// </summary>
        public static string? StalenessScopeFor(FolderScopeResolution? folderScope)
        {
            return folderScope?.StoreScope;
        }

        /// <summary>
        /// How to get the hits that did not fit behind the <paramref name="newest"/>. <c>before</c> leaves out the moment it
        /// names, and mails often come in several in one second, of which the last places can hold some. So the next page
        /// begins with that second once more.
        /// </summary>
        private static string HowToGetTheRest(IReadOnlyList<HitSummary> newest, int top)
        {
            static DateTime? SecondOf(HitSummary hit) =>
                hit.ReceivedUtc is DateTime at ? new DateTime(at.Ticks - (at.Ticks % TimeSpan.TicksPerSecond), DateTimeKind.Utc) : (DateTime?)null;

            DateTime? last = SecondOf(newest[newest.Count - 1]);
            string most = SearchTopCap.ToString(CultureInfo.InvariantCulture);
            return "These are the newest " + top.ToString(CultureInfo.InvariantCulture) + " hits (top, at most " + most + "), and more match. "
                + (last == null || last == SecondOf(newest[0])
                    ? "before does not reach the rest, which can have the same moment as these, or none: raise top, or narrow with more words, "
                        + "store_id, folder_id or from."
                    : "For the older ones pass before=" + last.Value.AddSeconds(1).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture)
                        + ". That gives the hits of the last second again, because not all of them may have fitted: pass over the ones you have. "
                        + "Or narrow with store_id, folder_id, from or after.");
        }

        /// <summary>
        /// A <c>top</c> above <see cref="SearchTopCap"/> is lowered, and the answer says so: who asked for 500 hits and
        /// got 100 would take them for all.
        /// </summary>
        private static void AddTopClampAdvice(List<string> advice, int requestedTop, int effectiveTop)
        {
            if (requestedTop <= effectiveTop)
            {
                return;
            }

            advice.Add("top=" + requestedTop.ToString(CultureInfo.InvariantCulture) + " was reduced to "
                + effectiveTop.ToString(CultureInfo.InvariantCulture) + ", the most hits that one search gives.");
        }

        /// <summary>
        /// A <c>snippet_chars</c> outside the range is changed, and the answer says so: a text that was cut reads as a
        /// whole one. A number below 0 becomes 0, which gives no snippets.
        /// </summary>
        private static void AddSnippetClampAdvice(List<string> advice, int requestedChars, int effectiveChars)
        {
            if (requestedChars == effectiveChars)
            {
                return;
            }

            advice.Add("snippet_chars=" + requestedChars.ToString(CultureInfo.InvariantCulture) + " was "
                + (requestedChars > effectiveChars ? "reduced" : "raised") + " to "
                + effectiveChars.ToString(CultureInfo.InvariantCulture) + " (the accepted range is 0-"
                + SnippetCharsCap.ToString(CultureInfo.InvariantCulture)
                + "). A snippet is the first " + effectiveChars.ToString(CultureInfo.InvariantCulture)
                + " characters and may end in the middle of a sentence; read gives the whole text.");
        }

        /// <summary>
        /// One sentence when some of these hits are no ordinary mail; null when all are. A search finds bounces,
        /// receipts, meeting requests and, in the index, items of a calendar or contacts folder. An app that says "4
        /// mails about the invoice" while one is a receipt says something untrue.
        /// <para>
        /// It is made from the hits, so that it agrees with their <c>itemClass</c>.
        /// </para>
        /// </summary>
        public static string? DescribeNonMailHits(IReadOnlyList<HitSummary>? hits)
        {
            if (hits == null || hits.Count == 0)
            {
                return null;
            }

            int count = 0;
            bool omitted = false;
            List<string> classes = new List<string>();
            foreach (HitSummary hit in hits)
            {
                if (hit == null || hit.ItemClass == null)
                {
                    continue;
                }

                count++;
                if (classes.Contains(hit.ItemClass, StringComparer.OrdinalIgnoreCase))
                {
                    continue;
                }

                // "..." only where something was left out, which a full list alone does not say.
                if (classes.Count >= NonMailClassAdviceCap)
                {
                    omitted = true;
                    continue;
                }

                classes.Add(hit.ItemClass);
            }

            if (count == 0)
            {
                return null;
            }

            return count.ToString(CultureInfo.InvariantCulture)
                + " of these hits are not ordinary mail (" + string.Join(", ", classes)
                + (omitted ? ", ..." : string.Empty)
                + "): bounce reports, read receipts, meeting requests and posts are found with the mail. itemClass says which each is (a "
                + "'kind:' value is what the index made of it). Say so if you relay a count.";
        }

        /// <summary>
        /// What was covered, where that differs from what was asked: a search in a folder, and a mailbox that the index
        /// has no place for.
        /// </summary>
        private static SearchScopeInfo? DescribeSearchScope(FolderScopeResolution? folderScope, SearchRequest request, string? folderFoundVia)
        {
            // A whole mailbox is exactly what was asked, so nothing is said of it. Where the index has no place for it
            // no query was sent, and the answer rests on the mailbox being empty.
            if (folderScope == null
                || (folderScope.RequestedFolder == null && folderScope.Kind != FolderScopeKind.StoreNotIndexed))
            {
                return null;
            }

            string shape = folderScope.Kind switch
            {
                FolderScopeKind.PrimaryRecursive => "folder",
                FolderScopeKind.PrimaryNonRecursive => "folder_only",
                FolderScopeKind.DelegateFlat => "delegate_folders",
                FolderScopeKind.DelegateWidened => "delegate_store_widened",
                // Also when a folder was named: no scope of that folder was built, and "folder" would name a narrowing
                // that did not happen. The folder still bounds the check of recent mail, and is still named.
                FolderScopeKind.StoreNotIndexed => "store_not_indexed",
                _ => "store",
            };

            return new SearchScopeInfo
            {
                Store = request.ScopeStoreName,
                StoreId = request.StoreId != null
                    ? OutlookIds.Canonical(request.StoreId)
                    : OutlookIds.StoreIdOfEntryId(request.ScopeFolderEntryId),
                Folder = request.ScopeFolderPath,
                FolderId = request.FolderId == null ? null : OutlookIds.Canonical(request.FolderId),
                FolderFoundVia = folderFoundVia,
                PathShared = request.ScopeFolderPathShared ? true : (bool?)null,
                IncludeSubfolders = request.IncludeSubfolders,
                Shape = shape,
                FolderNamesMatched = folderScope.IsDelegateStore && folderScope.FolderPaths != null
                    ? folderScope.FolderPaths.Count
                    : (int?)null,
            };
        }

        /// <summary>From when on the check of recent mail reads, for each mailbox.</summary>
        private sealed class SweepWindowPlan
        {
            /// <summary>
            /// The start for a mailbox of which the index has no newest mail, before the safety margin.
            /// </summary>
            internal DateTime FallbackBaseUtc { get; set; }

            /// <summary>
            /// The start for each mailbox, by its entry id, before the safety margin; null when no mailbox has one of
            /// its own.
            /// </summary>
            internal Dictionary<string, DateTime>? PerStoreBaseUtc { get; set; }
        }

        /// <summary>
        /// For each mailbox its own window, from its own newest mail in the index. <paramref name="staleness"/> is the
        /// newest mail of the mailbox that was named, or of the whole profile when none was.
        /// <para>
        /// One window for the whole profile would start at the newest mail of the busiest mailbox, and what a slower
        /// one lacks before that would be missing without a word. Asking for each mailbox took 14 to 21 ms.
        /// </para>
        /// <para>
        /// A mailbox without a place in the index gets the widest window, <see cref="EmptyIndexSweepWindow"/>: too wide
        /// costs time, which the cap for each folder bounds, and too narrow loses mail.
        /// </para>
        /// </summary>
        private SweepWindowPlan ResolveSweepWindows(SearchRequest request, IndexStalenessReport staleness)
        {
            DateTime emptyIndexBase = DateTime.UtcNow - EmptyIndexSweepWindow;
            SweepWindowPlan plan = new SweepWindowPlan();

            if (request.ScopeStoreName != null)
            {
                // This mailbox was asked about already. Its entry says that the index has mail of it.
                plan.FallbackBaseUtc = staleness.NewestIndexedReceivedUtc ?? emptyIndexBase;
                if (staleness.NewestIndexedReceivedUtc is DateTime newest && request.ScopeStoreEntryId is string scopedTo)
                {
                    plan.PerStoreBaseUtc = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase) { [scopedTo] = newest };
                }

                return plan;
            }

            plan.FallbackBaseUtc = emptyIndexBase;
            if (!staleness.NewestIndexedReceivedUtc.HasValue)
            {
                // No mail of any mailbox in the index, as on a PC where Windows Search never indexed Outlook.
                return plan;
            }

            try
            {
                StoreIndexMap? map = TryGetStoreIndexMap(SearchIndexTimeoutSeconds);
                foreach ((string storeEntryId, IReadOnlyList<string> places) in StoreFrontierScopes(map))
                {
                    // Of a shared mailbox that two accounts opened, one place can be behind the other.
                    List<DateTime?> newest = places.Select(place => _index.GetStaleness(place, SearchIndexTimeoutSeconds).NewestIndexedReceivedUtc).ToList();
                    if (newest.Count == 0 || newest.Contains(null))
                    {
                        // The index has no mail of it there.
                        continue;
                    }

                    plan.PerStoreBaseUtc ??= new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
                    plan.PerStoreBaseUtc[storeEntryId] = newest.Min()!.Value;
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // What was not asked keeps the widest window, which reads more than it must. Failing here would make a
                // slow index into no answer at all.
            }

            return plan;
        }

        /// <summary>
        /// Reads from Outlook the mail that came in since the index last took something in, and says which of it the
        /// search is after. Every search asks anew: a mail that came in since the last one is in no number of the
        /// index, so what Outlook gave some seconds ago would miss it. When it fails, the search refuses
        /// (<see cref="NewMailCheck.Failure"/>).
        /// <para>
        /// Of the mailboxes in <paramref name="leavingOut"/>, by entry id, nothing is read. <paramref name="isMember"/>
        /// decides in place of the words and filters where the question is which mails are of one conversation.
        /// </para>
        /// </summary>
        private NewMailCheck CheckNewMail(
            SearchRequest request, SearchWords? words, SearchWords? sender, SearchWords? recipient, IndexStalenessReport staleness,
            IReadOnlyCollection<string> leavingOut, Func<ComMailBrief, bool?>? isMember = null)
        {
            SweepInfo info = new SweepInfo();
            NewMailCheck check = new NewMailCheck(info);

            SweepWindowPlan windows = ResolveSweepWindows(request, staleness);
            DateTime baseGapStart = windows.FallbackBaseUtc - SweepSafetyMargin;

            Dictionary<string, DateTime>? perStoreBase = null;
            if (windows.PerStoreBaseUtc != null)
            {
                perStoreBase = new Dictionary<string, DateTime>(windows.PerStoreBaseUtc.Count, StringComparer.OrdinalIgnoreCase);
                foreach (KeyValuePair<string, DateTime> entry in windows.PerStoreBaseUtc)
                {
                    perStoreBase[entry.Key] = entry.Value - SweepSafetyMargin;
                }
            }

            // All the time the index may lack, whatever period the search asks for: the numbers of a folder come out
            // only with every mail the index lacks. The period is a filter on the mails below.
            DateTime plannedGapStart = WidestWindow(baseGapStart, perStoreBase);
            info.GapStartUtc = plannedGapStart;

            // The folder that was named, with what is below it unless the caller said otherwise; else the default
            // folders of the mailboxes in scope.
            // The mailbox goes by its entry id, because two can have one name. One without a readable id is not read,
            // and the comparison of the numbers then says what is missing.
            SweptStore? onlyStore = request.ScopeStoreName == null ? null : new SweptStore(request.ScopeStoreEntryId ?? string.Empty);

            bool oneFolder = request.ScopeFolderEntryId != null;
            bool sweepRecursive = oneFolder && request.IncludeSubfolders;

            info.ScopeShape = ClassifySweepScope(oneFolder, request.IncludeSubfolders);
            info.Scope = DescribeSweepScope(info.ScopeShape);

            Stopwatch stopwatch = Stopwatch.StartNew();
            ComSweepResult sweepResult;
            try
            {
                // The inner time is shorter than the outer one by the way back, so a slow check ends with part of the
                // folders and not with a host that is ended.
                sweepResult = _gateway.Run(
                    s => s.SweepFoldersNewerThan(
                        baseGapStart, SweepPerFolderCap, includeBodies: true, onlyStore, sweepRecursive,
                        perStoreBase, SweepWorkBudgetMs, request.ScopeFolderEntryId, leavingOut),
                    SweepBudgetMs,
                    allowConnectFloor: true);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // Some failures of COM arrive as ordinary .NET exceptions, such as E_INVALIDARG as ArgumentException.
                info.Performed = false;
                info.Error = ComObjects.DescribeFailure(ex);
                check.Failure = ex;
                return check;
            }

            stopwatch.Stop();
            info.Performed = true;
            info.ElapsedMs = stopwatch.ElapsedMilliseconds;
            ApplySweepCounters(info, sweepResult);

            check.Read = NewMailRead.Of(sweepResult, store => WindowOf(store, perStoreBase, baseGapStart));
            check.DraftsNotRead.UnionWith(sweepResult.DraftsNotRead);

            // Of the mailboxes that were read. The planned start assumes that some mailbox needs the widest window, and
            // the answer would say "7 days" of a check that looked eleven minutes back.
            info.GapStartUtc = WindowActuallyUsed(sweepResult, baseGapStart, perStoreBase) ?? plannedGapStart;

            SiftNewMail(request, words, sender, recipient, sweepResult.Items, check, isMember);
            check.Sift = opened =>
            {
                NewMailCheck sifted = new NewMailCheck(new SweepInfo());
                SiftNewMail(request, words, sender, recipient, opened, sifted, isMember);
                return sifted;
            };
            return check;
        }

        /// <summary>
        /// Says of each of these mails whether the search is after it. <paramref name="isMember"/> decides for thread,
        /// which looks for no words; null is that it cannot be said.
        /// </summary>
        private static void SiftNewMail(
            SearchRequest request, SearchWords? words, SearchWords? sender, SearchWords? recipient,
            IReadOnlyList<ComMailBrief> sweptItems, NewMailCheck check, Func<ComMailBrief, bool?>? isMember)
        {
            SweepInfo info = check.Info;
            foreach (ComMailBrief item in sweptItems)
            {
                info.ItemsSeen++;
                check.Seen.Add(item);

                // OutlookComSession cuts long texts, so that the answer fits in one frame (SweepBodyCharsCap,
                // SweepBodyBytesBudget).
                if (item.BodyTruncated == true && item.FolderKind != OutlookComSession.WholeSweptFolderKind)
                {
                    info.ItemsBodyCapped = (info.ItemsBodyCapped ?? 0) + 1;
                }

                bool? isAsked = isMember != null ? isMember(item) : IsAsked(item, request, words, sender, recipient);
                if (isAsked != false)
                {
                    (isAsked == true ? check.Matching : check.Doubtful).Add(item);
                }

                if (words != null && request.SearchIn != SearchIn.SubjectOnly && item.HasAttachments != false
                    && IsAsked(item, request, null, sender, recipient) != false)
                {
                    check.WithAttachments.Add(item);
                }
            }
        }

        /// <summary>
        /// Whether a search is after this mail; null when what was read of it does not say. A mail that one filter
        /// rules out is no hit, whatever could not be read of it.
        /// </summary>
        private static bool? IsAsked(ComMailBrief item, SearchRequest request, SearchWords? words, SearchWords? sender, SearchWords? recipient)
        {
            DateTime? receivedUtc = item.ReceivedTime;
            if (!FreshMerge.MayMatch(item, words, request.SearchIn, sender, recipient)
                || (request.BeforeUtc.HasValue && receivedUtc >= request.BeforeUtc.Value)
                || (request.AfterUtc.HasValue && receivedUtc < request.AfterUtc.Value)
                || (request.UnreadOnly == true && item.IsRead == true)
                || (request.HasAttachments.HasValue && item.HasAttachments.HasValue && item.HasAttachments != request.HasAttachments))
            {
                return false;
            }

            bool everythingWasRead = !((request.BeforeUtc.HasValue || request.AfterUtc.HasValue) && receivedUtc == null)
                && !(request.UnreadOnly == true && item.IsRead == null)
                && !(request.HasAttachments.HasValue && item.HasAttachments == null);
            return everythingWasRead
                && FreshMerge.MatchesWords(item, words, request.SearchIn) == true
                && FreshMerge.MatchesSender(item, sender) == true
                && FreshMerge.MatchesRecipient(item, recipient) == true
                ? true
                : (bool?)null;
        }

        /// <summary>
        /// Puts the hits of the index and those of the recent mail into one order: the newest first, and last what has
        /// no date.
        /// </summary>
        public static void SortNewestFirst(List<HitSummary> summaries)
        {
            if (summaries == null)
            {
                throw new ArgumentNullException(nameof(summaries));
            }

            summaries.Sort((a, b) => DateTime.Compare(b.ReceivedUtc ?? DateTime.MinValue, a.ReceivedUtc ?? DateTime.MinValue));
        }

        /// <summary>
        /// The earliest start of these windows, <paramref name="fallbackUtc"/> included, which is the widest the check
        /// opens.
        /// </summary>
        public static DateTime WidestWindow(DateTime fallbackUtc, IReadOnlyDictionary<string, DateTime>? perStoreUtc)
        {
            DateTime widest = fallbackUtc;
            if (perStoreUtc != null)
            {
                foreach (KeyValuePair<string, DateTime> entry in perStoreUtc)
                {
                    if (entry.Value < widest)
                    {
                        widest = entry.Value;
                    }
                }
            }

            return widest;
        }

        /// <summary>
        /// The earliest start among the mailboxes that were read (<see cref="ComSweepResult.StoresRead"/>); null when
        /// none was.
        /// </summary>
        public static DateTime? WindowActuallyUsed(
            ComSweepResult result,
            DateTime fallbackUtc,
            IReadOnlyDictionary<string, DateTime>? perStoreUtc)
        {
            if (result == null)
            {
                throw new ArgumentNullException(nameof(result));
            }

            DateTime? widest = null;
            foreach (string store in result.StoresRead)
            {
                DateTime window = WindowOf(store, perStoreUtc, fallbackUtc);
                if (widest == null || window < widest.Value)
                {
                    widest = window;
                }
            }

            return widest;
        }

        /// <summary>
        /// From when on a mailbox was read: its own start, by its entry id, or the one for every mailbox without.
        /// </summary>
        private static DateTime WindowOf(string? storeEntryId, IReadOnlyDictionary<string, DateTime>? perStoreUtc, DateTime fallbackUtc)
        {
            return storeEntryId != null && perStoreUtc != null && perStoreUtc.TryGetValue(storeEntryId, out DateTime since) ? since : fallbackUtc;
        }

        /// <summary>The OlSearchScope value for a scope of show_search_results. Outlook takes all four.</summary>
        public static int MapSearchScope(string scope)
        {
            switch (NormalizeScopeName(scope))
            {
                case "current_folder":
                    return 0; // olSearchScopeCurrentFolder
                case "all_folders":
                    return 1; // olSearchScopeAllFolders (current store's mail folders)
                case "all_outlook":
                    return 2; // olSearchScopeAllOutlookItems (every store)
                case "subfolders":
                    return 3; // olSearchScopeSubfolders (current folder + children)
                default:
                    throw new ArgumentException(
                        "scope must be one of current_folder | subfolders | all_folders | all_outlook.", nameof(scope));
            }
        }

        private static string NormalizeScopeName(string scope)
        {
            return (scope ?? string.Empty).Trim().ToLowerInvariant();
        }

        /// <summary>
        /// Copies what the check of recent mail counted onto the answer. Whether the answer lacks a mail is not read
        /// from these: for that the numbers of mails are compared, and a search that lacks one is refused.
        /// </summary>
        public static void ApplySweepCounters(SweepInfo info, ComSweepResult result)
        {
            if (info == null)
            {
                throw new ArgumentNullException(nameof(info));
            }

            if (result == null)
            {
                throw new ArgumentNullException(nameof(result));
            }

            info.FoldersSwept = result.FoldersSwept;
            info.FoldersSkipped = result.FoldersSkipped;
            info.FoldersFailed = result.FoldersFailed;
            info.RowsUnreadable = result.RowsUnreadable;
            info.FoldersAbsent = result.FoldersAbsent > 0 ? result.FoldersAbsent : (int?)null;

            IReadOnlyList<string> swept = result.SweptFolders;
            info.Folders = swept.Count == 0 || swept.Count > SweptFolderListCap ? null : swept;
            info.FolderListOmitted = swept.Count > SweptFolderListCap ? true : (bool?)null;
            info.ItemCappedFolders = result.ItemCappedFolders.Count == 0 ? null : result.ItemCappedFolders;
            info.SortRefusedFolders = result.SortRefusedFolders > 0 ? result.SortRefusedFolders : (int?)null;
        }
    }
}
