// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What the MCP tools do, without any MCP type: searching, reading, drafts, sending, moving, accounts, folders and
    /// health. Each method asks the index, and Outlook through <see cref="IComGateway"/>.
    /// <para>
    /// What is kept, such as the hits that were handed out, is kept for this process alone: a server serves one session
    /// of an app.
    /// </para>
    /// </summary>
    public sealed partial class MailService : IDisposable
    {
        /// <summary>
        /// What the check of recent mail covers when no folder was named. It is
        /// <see cref="OutlookComSession.DefaultSweepFolderKinds"/> in words.
        /// </summary>
        public const string DefaultSweepScopeDescription =
            "default folders (Inbox, Sent Items, Deleted Items, Junk Email, Outbox, Drafts)";

        /// <summary>
        /// <see cref="SweepInfo.ScopeShape"/> when the check covered the default folders of each mailbox in scope,
        /// without what is below them.
        /// </summary>
        public const string SweepScopeDefaultFolders = "default_folders";

        /// <summary>
        /// <see cref="SweepInfo.ScopeShape"/> when the check followed a folder with what is below it. The same word as
        /// in <c>SearchScopeInfo.Shape</c>.
        /// </summary>
        public const string SweepScopeFolder = "folder";

        /// <summary>
        /// <see cref="SweepInfo.ScopeShape"/> when the check followed a folder with <c>include_subfolders: false</c>.
        /// The same word as in <c>SearchScopeInfo.Shape</c>.
        /// </summary>
        public const string SweepScopeFolderOnly = "folder_only";

        /// <summary>
        /// Which folders the check of recent mail set out to cover.
        /// <para>
        /// The default folders are read without what is below them, so mail that a rule on the server files in a
        /// subfolder is not read here while the index lacks it. The comparison of the numbers sees it missing and
        /// refuses the search until the index has it. With <c>folder_id</c> the folder and what is below it is read.
        /// </para>
        /// </summary>
        public static string ClassifySweepScope(bool folderScoped, bool includeSubfolders)
        {
            if (!folderScoped)
            {
                // The default folders are read by SweepFolder, which does not go below them: include_subfolders changes
                // nothing here.
                return SweepScopeDefaultFolders;
            }

            return includeSubfolders ? SweepScopeFolder : SweepScopeFolderOnly;
        }

        /// <summary>
        /// The sentence for a word of <see cref="ClassifySweepScope"/>, for <see cref="SweepInfo.Scope"/>.
        /// </summary>
        public static string DescribeSweepScope(string shape)
        {
            return shape switch
            {
                SweepScopeFolder => "folder",
                SweepScopeFolderOnly => "folder (no subfolders)",
                SweepScopeDefaultFolders => DefaultSweepScopeDescription,

                // Only a word that was added without a sentence gets here, and it must not read as a real scope.
                _ => "unknown sweep scope (" + shape + ")",
            };
        }

        /// <summary>With more folders than this the check says how many it read and leaves their names out.</summary>
        public const int SweptFolderListCap = 12;

        /// <summary>
        /// How many item classes the advice about hits that are no ordinary mail names. Each hit has its own
        /// <c>itemClass</c>.
        /// </summary>
        public const int NonMailClassAdviceCap = 4;

        /// <summary>
        /// How many mails of one folder a check of recent mail reads.
        /// <para>
        /// It reads the newest first, so beyond this number the oldest mail that the index may lack is left to the
        /// index (<see cref="SearchCheck.NewMailRead"/>). The numbers then say whether the index has it, and a search
        /// is refused where it does not. When Outlook refuses to sort the folder, what was read is an arbitrary part
        /// and none of it counts.
        /// </para>
        /// <para>
        /// No measurement stands behind the value.
        /// </para>
        /// </summary>
        public const int SweepPerFolderCap = 200;

        /// <summary>
        /// How old the newest mail in the index has to be, in minutes, before <c>outlook_health</c> mentions it. It is
        /// no alarm: in an ordinary mailbox the newest indexed mail was 6 minutes old in the middle case and about 30
        /// in one of ten (177 measurements).
        /// </summary>
        public const double StaleIndexNoticeMinutes = 30;

        /// <summary>
        /// The longest text that <c>show_search_results</c> puts in Outlook's search box, which takes no more.
        /// </summary>
        public const int ShowSearchQueryCharsCap = 256;

        private static readonly TimeSpan SweepSafetyMargin = TimeSpan.FromMinutes(10);

        /// <summary>How far back the check of recent mail looks in a mailbox of which the index has no mail.</summary>
        public static readonly TimeSpan EmptyIndexSweepWindow = TimeSpan.FromDays(7);

        /// <summary>How long Outlook's list of mailboxes is used before Outlook is asked again.</summary>
        private static readonly TimeSpan StoreDetailsCacheTtl = TimeSpan.FromMinutes(5);

        /// <summary>
        /// How long a list of mailboxes is used in which one would not open. The cause can go away while this server
        /// runs: a server comes back, a permission is given back. So health and the refusals ask again after half a
        /// minute. They do not ask at every call, because each reading opens every mailbox again, that one included.
        /// Chosen, not measured: no test machine has a mailbox that does not open.
        /// </summary>
        private static readonly TimeSpan StoreListingWithUnopenedCacheTtl = TimeSpan.FromSeconds(30);

        /// <summary>
        /// How long the list of a mailbox's folder paths is used. Only a folder in a delegate mailbox needs it, because
        /// the index has its folders by bare name. It is as long as for the mailboxes, so that a search never mixes a
        /// new list of the one with an old list of the other.
        /// </summary>
        private static readonly TimeSpan FolderPathCacheTtl = StoreDetailsCacheTtl;

        // ------------------------------------------------------------ payload caps
        // Every list a tool returns has a cap, and the answer says so when more was left out. T1 pins the values, so
        // that none grows unseen.

        /// <summary>The most hits one search gives.</summary>
        public const int SearchTopCap = 100;

        /// <summary>
        /// The hits a search gives when <c>top</c> is not set. Small, so that an app narrows its search and does not
        /// read on.
        /// </summary>
        public const int SearchTopDefault = 25;

        /// <summary>The longest snippet of one hit.</summary>
        public const int SnippetCharsCap = 1000;

        /// <summary>The length of a snippet when <c>snippet_chars</c> is not set.</summary>
        public const int SnippetCharsDefault = 200;

        /// <summary>The most mails of a conversation that one call gives.</summary>
        public const int ThreadTopCap = 200;

        /// <summary>The mails of a conversation that a call gives when <c>top</c> is not set.</summary>
        public const int ThreadTopDefault = 50;

        /// <summary>The most entries one audit_log call gives. For more, narrow the time or the operation.</summary>
        public const int AuditLogTopCap = 100;

        /// <summary>The entries audit_log gives when <c>top</c> is not set, the newest first.</summary>
        public const int AuditLogTopDefault = 25;

        /// <summary>The most characters of a body that one read gives.</summary>
        public const int BodyCharsCap = 500_000;

        /// <summary>The characters of a body that a read gives when nothing else is asked.</summary>
        public const int BodyCharsDefault = 20_000;

        /// <summary>
        /// The characters of the HTML that a read gives when nothing else is asked. More than for the text, because a
        /// mail written in Outlook begins with about 40 KB of style sheet: the first 20,000 characters would hold no
        /// word of the mail. The most is <see cref="BodyCharsCap"/>.
        /// </summary>
        public const int HtmlCharsDefault = 100_000;

        /// <summary>The least that can be asked of the headers.</summary>
        public const int HeaderCharsMin = 256;

        /// <summary>The most characters of the headers that one read gives.</summary>
        public const int HeaderCharsCap = 65_536;

        /// <summary>The characters of the headers that a read gives when nothing else is asked.</summary>
        public const int HeaderCharsDefault = 8_192;

        /// <summary>
        /// The most recipients an answer lists; it says so when there are more. What is done is always done for all.
        /// </summary>
        public const int RecipientsCap = 100;

        /// <summary>
        /// The most attachments a read lists; it says so when there are more, and those can be saved too.
        /// </summary>
        public const int AttachmentsCap = 100;

        /// <summary>The most addresses an answer lists that Outlook could not find.</summary>
        public const int UnresolvedRecipientsCap = 20;

        /// <summary>
        /// The longest subject the draft tools take. No measurement stands behind the value.
        /// <see cref="RequireSubjectWithinCap"/> checks it, and T1 <c>BudgetCompositionTests</c> holds the texts of the
        /// tools to it.
        /// </summary>
        public const int SubjectCharsCap = 255;

        /// <summary>
        /// The fewest hex digits that count as an EntryID: two for each byte of
        /// <see cref="Mapi.EntryIdCodec.MessageEntryIdLength"/>, which the flags, the store's UID and the id of the
        /// item take up.
        /// </summary>
        public const int MinRawEntryIdHexChars = Mapi.EntryIdCodec.MessageEntryIdLength * 2;

        /// <summary>The folders on one page of list_folders. An ordinary profile fits on one.</summary>
        public const int FoldersPerCallCap = 1000;

        /// <summary>Where a walk through a mailbox's folders stops.</summary>
        public const int FolderWalkAbsoluteCap = 10_000;

        /// <summary>
        /// What show_search_results adds when Outlook's own search asks the mail server (the registry value
        /// DisableServerAssistedSearch is missing or 0). search stays on this PC and without the server's limit, so the
        /// list a person sees can differ from what search found.
        /// </summary>
        public const string ServerAssistedUiSearchAdvice =
            "Outlook searches server-assisted now: the list it shows may diverge from what search finds, because the mail server cuts it "
            + "short and orders it in its own way. RECOMMENDED: the user turns on the Search tuning group in OutlookAI Settings, and "
            + "Outlook then searches on this PC.";

        private readonly IndexSearchService _index;
        private readonly IComGateway _gateway;
        private readonly ISendHistory _sendHistory;
        private readonly HeldBackOnce _heldBack = new HeldBackOnce();
        private readonly ServerDraftRegistry _draftRegistry = new ServerDraftRegistry();
        private readonly DraftUpdateIntents _updateIntents = new DraftUpdateIntents();

        private readonly BodyCache _bodies = new BodyCache();
        private readonly ConcurrentDictionary<string, CachedHit> _hits =
            new ConcurrentDictionary<string, CachedHit>(StringComparer.Ordinal);

        /// <summary>
        /// Guards the lists below, for as long as it takes to read or to store one. Nobody asks Outlook or the index
        /// while holding it: outlook_health needs these lists too, and within its 5 seconds it cannot wait for a lock.
        /// </summary>
        private readonly object _catalogLock = new object();
        private Dictionary<string, (ComFolderPathList Paths, DateTime FetchedUtc)> _folderPaths = NoFolderPaths();

        private IReadOnlyList<StoreScopeInfo>? _catalog;
        private StoreIndexMap? _storeIndexMap;

        /// <summary>
        /// When the last attempt at the store map began, and the <see cref="_listsForgotten"/> of that moment.
        /// </summary>
        private DateTime _storeIndexMapAskedUtc = DateTime.MinValue;
        private int _storeIndexMapForgotten = -1;
        private DateTime _storeIndexMapFailedUtc = DateTime.MinValue;

        /// <summary>
        /// Why the last attempt gave no store map although the index may hold mailboxes; null after one that gave a map, and
        /// when the index holds no mailbox of this user.
        /// </summary>
        private string? _noStoreIndexMapBecause;

        /// <summary>The Outlook profile name last read for the store map, for a rebuild while Outlook does not answer.</summary>
        private string? _lastProfileName;
        private StoreList? _storeList;

        /// <summary>The reading of Outlook's mailboxes that began last and has not ended; it ends well also when Outlook gave no list.</summary>
        private System.Threading.Tasks.Task? _storeListUnderWay;

        /// <summary>
        /// How often the lists of mailboxes were forgotten (<see cref="ForgetMailboxLists"/>). What was asked for under a
        /// smaller number is old, also when its answer came later.
        /// </summary>
        private int _listsForgotten;
        private int _nextHitId;

        /// <summary>
        /// Makes the service. Neither the index nor Outlook is touched before something is asked of it.
        /// </summary>
        public MailService(IComGateway gateway)
            : this(gateway, null)
        {
        }

        /// <summary>
        /// Makes the service with a <paramref name="sendHistory"/> of its own, which says what was sent of a draft
        /// before. Null is the audit log (<see cref="SendHistory"/>). Tests pass one for a send that a server left in
        /// the middle.
        /// </summary>
        public MailService(IComGateway gateway, ISendHistory? sendHistory)
            : this(gateway, sendHistory, null)
        {
        }

        /// <summary>
        /// Makes the service over an <paramref name="indexClient"/> of its own; null is the real index. Tests use it
        /// for an index that lacks a mailbox, as on a PC where indexing is off or not done yet.
        /// </summary>
        public MailService(IComGateway gateway, ISendHistory? sendHistory, IIndexClient? indexClient)
        {
            _gateway = gateway ?? throw new ArgumentNullException(nameof(gateway));
            _sendHistory = sendHistory ?? new SendHistory();
            _index = new IndexSearchService(indexClient ?? new WorkingIndexClient());

            _gateway.OutlookGone += ForgetOutlook;
        }

        /// <summary>The service as the server uses it, which may start Outlook.</summary>
        public static MailService CreateDefault()
        {
            return new MailService(new ComGateway(allowStartingOutlook: true));
        }

        /// <summary>
        /// How long the check of recent mail may take. The value and its reason stand at
        /// <see cref="ComOperationBudgets.FreshnessSweepBudgetMs"/>.
        /// <para>
        /// The time to connect comes on top (<c>allowConnectFloor</c>). Otherwise a first search would have to connect
        /// to Outlook and read the mail within this time, and where connecting takes long it would never succeed.
        /// </para>
        /// <para>
        /// More time means larger answers: the mail of one mailbox came to 10.2 MB.
        /// <c>OutlookComSession.SweepBodyBytesBudget</c> is what bounds them.
        /// </para>
        /// </summary>
        public const int SweepBudgetMs = ComOperationBudgets.FreshnessSweepBudgetMs;

        /// <summary>
        /// How long the check may work inside the COM host. It looks at this time at every mailbox and every folder,
        /// stops there, and gives back the folders it covered; the mail of the others counts as not read, and the
        /// search is refused with the reason <c>newMailNotRead</c>.
        /// <para>
        /// It has to be shorter than <see cref="SweepBudgetMs"/>: at the end of that one the host is ended, and
        /// everything that was read is lost. The clock starts after the connection is made.
        /// </para>
        /// </summary>
        public const int SweepWorkBudgetMs = ComOperationBudgets.FreshnessSweepWorkBudgetMs;

        /// <summary>
        /// How long outlook_health waits for Outlook. Short, because an Outlook that does not answer is what it is
        /// there to report.
        /// </summary>
        public const int HealthProbeBudgetMs = ComOperationBudgets.HealthProbeDeadlineMs;

        /// <summary>How long one query of outlook_health to the index may take.</summary>
        public const int HealthIndexTimeoutSeconds = 4;

        /// <summary>
        /// How long outlook_health takes over the index in all: the newest mail, the list of mailboxes and a query for
        /// each mailbox. With many mailboxes even a short limit for each adds up, and rows that are missing are better
        /// than minutes of waiting.
        /// </summary>
        public const int HealthPerStoreIndexBudgetMs = 8_000;

        /// <summary>
        /// How long one query of a search to the index may take. Healthy queries took 60 to 550 ms. On a PC with a
        /// large mailbox an index that is busy or still being built is an ordinary state, and waiting for the real
        /// answer is worth more than giving up. Past this the index counts as not answering, and the search is refused
        /// and says so.
        /// </summary>
        public const int SearchIndexTimeoutSeconds = 60;

        /// <summary>
        /// How long one search may take: a query to the index and the check of recent mail. Nothing is run with this
        /// number. T1 holds it below <c>ComOperationBudgets.FreshnessSweepDeadlineMs</c>, so that a search cannot
        /// outlast the deadline at which its own check counts as hanging.
        /// </summary>
        public const int SearchBudgetMs = (SearchIndexTimeoutSeconds * 1000) + SweepBudgetMs;

        /// <summary>
        /// Until when a move_mail or archive_mail call begins with another mail. What was not begun by then is reported
        /// as not tried, and the EntryIDs of what was moved are given all the same.
        /// <para>
        /// Each mail takes two or three calls to Outlook. What is left of this time bounds the reading and the wait for
        /// a turn, not the move itself: a move that Outlook has begun gets the whole deadline of an operation
        /// (<c>ComHostPolicy.DeadlineAfterQueue</c>), because at a deadline the host is ended, whatever it is doing. So
        /// only a move that hangs takes the call past this time.
        /// </para>
        /// <para>
        /// It is below <see cref="ComOperationBudgets.OperationDeadlineMs"/>, so that a long batch and an Outlook that
        /// hangs are told apart.
        /// </para>
        /// </summary>
        public const int MoveBatchBudgetMs = 240_000;

        /// <summary>
        /// The least time a mail of a batch is begun with. With less it is reported as not tried, with the advice to
        /// ask for the rest in a smaller batch. The COM host refuses a deadline shorter than this, which would come
        /// back as a bare timeout.
        /// </summary>
        public const int MinimumItemBudgetMs = 1_000;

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

            using HeldBackOnce.Attempt attempt = _heldBack.Begin(request.HeldBackCode, RequestToken());
            request.Attempt = attempt;
            return WaitingForWhatComes(() => SearchNow(request));
        }

        private SearchOutcome SearchNow(SearchRequest request)
        {
            int top = Clamp(request.Top, 1, SearchTopCap);
            int snippetChars = Clamp(request.SnippetChars, 0, SnippetCharsCap);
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
                advice.Add("These are the newest " + top.ToString(CultureInfo.InvariantCulture)
                    + " hits (top, at most " + SearchTopCap.ToString(CultureInfo.InvariantCulture)
                    + "), and more match. Narrow with store_id, folder_id, from or after, or move before back for older ones.");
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
                + effectiveTop.ToString(CultureInfo.InvariantCulture) + " (the hard cap): search returns at most "
                + SearchTopCap.ToString(CultureInfo.InvariantCulture)
                + " hits per call. Narrow with store_id, folder_id, from or after, or move before back for older ones.");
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
                // Each mailbox by the place in the index that is its own.
                StoreIndexMap? map = TryGetStoreIndexMap(SearchIndexTimeoutSeconds);
                foreach ((string storeEntryId, string storePrefix) in StoreFrontierScopes(map))
                {
                    IndexStalenessReport scoped =
                        _index.GetStaleness(storePrefix, SearchIndexTimeoutSeconds);
                    if (!scoped.NewestIndexedReceivedUtc.HasValue)
                    {
                        // It has a place in the index, and no mail there.
                        continue;
                    }

                    plan.PerStoreBaseUtc ??= new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
                    plan.PerStoreBaseUtc[storeEntryId] = scoped.NewestIndexedReceivedUtc.Value;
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
        /// The item did not open where it was looked for (<see cref="ComErrorTokens.ItemNotFound"/>). It is the one
        /// failure that another mailbox can repair, and nothing was changed yet.
        /// </summary>
        public const string ItemNotFoundToken = ComErrorTokens.ItemNotFound;

        /// <summary>
        /// Whether a call for a bare EntryID is to be repeated in the other mailboxes: only when no mailbox was known
        /// and the item did not open. After any other failure the call may have made a draft, and a repeat would leave
        /// one in every mailbox.
        /// </summary>
        public static bool ShouldSearchOtherStores(string? storeId, bool succeeded, string? error)
        {
            return !succeeded && storeId == null && string.Equals(error, ItemNotFoundToken, StringComparison.Ordinal);
        }

        /// <summary>
        /// Whether the next mailbox is to be tried. It ends with the first one that answers, also with a refusal: past
        /// the open a repeat would attach files again or leave another draft.
        /// </summary>
        public static bool KeepSearchingStores(bool succeeded, string? error)
        {
            return !succeeded && string.Equals(error, ItemNotFoundToken, StringComparison.Ordinal);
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

        /// <summary>
        /// Reads one item, by the id of a hit of search or thread or by an EntryID. A hit of the index is looked up in
        /// Outlook when it is first read, and its EntryID is kept as long as the server runs.
        /// </summary>
        public ReadOutcome Read(
            string id,
            int maxBodyChars = BodyCharsDefault,
            bool includeHeaders = false,
            int maxHeaderChars = HeaderCharsDefault,
            int bodyOffset = 0,
            bool includeHtml = false,
            int maxHtmlChars = HtmlCharsDefault)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required.", nameof(id));
            }

            maxBodyChars = Clamp(maxBodyChars, 0, BodyCharsCap);
            maxHtmlChars = Clamp(maxHtmlChars, 0, BodyCharsCap);
            maxHeaderChars = Clamp(maxHeaderChars, HeaderCharsMin, HeaderCharsCap);
            if (bodyOffset < 0)
            {
                bodyOffset = 0;
            }

            (string entryId, string? storeId, string? locatedVia, long locateMs, string? hitId) = ResolveToEntryId(id);

            // A read that goes on further into the body takes it from the cache and does not fetch it from Outlook
            // again. A read from the start always asks Outlook.
            string cachedBody = string.Empty;
            string cachedOrigin = "none";
            bool haveCachedBody = bodyOffset > 0 && _bodies.TryGet(entryId, out cachedBody, out cachedOrigin);

            ComItemDetail detail = _gateway.Run(s =>
            {
                ComItemDetail? d = s.TryReadItem(entryId, storeId, includeHeaders, includeBody: !haveCachedBody, out string? error, includeHtml);
                if (ShouldSearchOtherStores(storeId, d != null, error))
                {
                    // An EntryID without a known mailbox: try each one, and only while the item does not open. One that
                    // opened but could not be read would fail in the same way again.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        d = s.TryReadItem(entryId, store.StoreId, includeHeaders, includeBody: !haveCachedBody, out error, includeHtml);
                        if (!KeepSearchingStores(d != null, error))
                        {
                            break;
                        }
                    }
                }

                return d ?? throw new InvalidOperationException("The mail could not be opened. It may have been moved or deleted: search "
                    + "for it again. If Outlook does not answer, outlook_health says why. (Outlook: " + (error ?? "unknown") + ")."
                    + (error == ItemNotFoundToken ? DescribeUnopenedForNotFound(LastKnownStoreListing(), "item") : string.Empty));
            });

            string fullBody;
            string bodyOrigin;
            if (haveCachedBody)
            {
                fullBody = cachedBody;
                bodyOrigin = cachedOrigin;
            }
            else
            {
                fullBody = detail.Body;
                bodyOrigin = detail.BodyOrigin;
                if (bodyOrigin != ComItemDetail.BodyUnreadable)
                {
                    _bodies.Put(detail.EntryId, fullBody, bodyOrigin);
                    if (!string.Equals(detail.EntryId, entryId, StringComparison.OrdinalIgnoreCase))
                    {
                        _bodies.Put(entryId, fullBody, bodyOrigin);
                    }
                }
            }

            (int windowStart, string window, bool moreBeyondWindow) = ComputeBodyWindow(fullBody, bodyOffset, maxBodyChars);

            string? headers = detail.Headers;
            bool? headersTruncated = null;
            if (headers != null)
            {
                headersTruncated = headers.Length > maxHeaderChars;
                headers = TextCut.Start(headers, maxHeaderChars);
            }

            IReadOnlyList<RecipientView> recipients = CapRecipients(detail.Recipients, out int recipientTotal, out bool recipientsTruncated);
            IReadOnlyList<AttachmentView> attachments = CapAttachments(detail.Attachments, out int attachmentTotal, out bool attachmentsTruncated);

            // The start of the HTML and no paging: it is for looking at how the mail is built.
            string? bodyHtml = null;
            long? bodyHtmlTotalChars = null;
            bool? bodyHtmlTruncated = null;
            if (detail.HtmlBody is string html)
            {
                bodyHtmlTotalChars = html.Length;
                bodyHtmlTruncated = html.Length > maxHtmlChars;
                bodyHtml = TextCut.Start(html, maxHtmlChars);
            }

            return new ReadOutcome
            {
                Id = hitId,
                EntryId = detail.EntryId,
                Store = detail.StoreDisplayName,
                StoreId = OutlookIds.StoreIdOfEntryId(detail.FolderEntryId ?? detail.EntryId),
                Folder = DescribeReadFolder(detail.FolderPath, detail.StoreDisplayName),
                FolderId = OutlookIds.FolderIdFromEntryId(detail.FolderEntryId),
                Subject = detail.Subject,
                FromName = detail.SenderName,
                FromAddress = detail.SenderAddress,
                ReceivedUtc = detail.ReceivedTime,
                SentUtc = detail.SentTime,
                Recipients = recipients,
                RecipientsTruncated = recipientsTruncated || !detail.RecipientsComplete ? true : (bool?)null,
                RecipientsTotal = recipientsTruncated ? recipientTotal : (int?)null,
                Body = window,
                BodyOffset = windowStart > 0 || bodyOffset > 0 ? Math.Max(windowStart, 0) : (int?)null,
                BodyTotalChars = fullBody.Length,
                BodyTruncated = moreBeyondWindow,
                BodyOrigin = bodyOrigin,
                BodyHtml = bodyHtml,
                BodyHtmlTotalChars = bodyHtmlTotalChars,
                BodyHtmlTruncated = bodyHtmlTruncated,
                SizeBytes = detail.SizeBytes,
                IsRead = detail.IsRead,
                ConversationId = detail.ConversationId,
                InternetMessageId = detail.InternetMessageId,
                Headers = headers,
                HeadersTruncated = headersTruncated,
                Attachments = attachments,
                AttachmentsTruncated = attachmentsTruncated || !detail.AttachmentsComplete ? true : (bool?)null,
                AttachmentsTotal = attachmentsTruncated ? attachmentTotal : (int?)null,
                Advice = ReadAdvice(detail, bodyOrigin, includeHtml),
                LocatedVia = locatedVia,
                LocateMs = locateMs > 0 ? locateMs : (long?)null,
            };
        }

        /// <summary>
        /// What to do instead where this is no mail, or what of it Outlook did not give; null when there is nothing to
        /// say.
        /// </summary>
        private static string? ReadAdvice(ComItemDetail detail, string bodyOrigin, bool includeHtml)
        {
            if (detail.ItemClass == OutlookComSession.ContactWork.OlContact || detail.ItemClass == OutlookComSession.ContactWork.OlDistributionList)
            {
                return "This is a contact, not a mail: read_contacts gives its fields.";
            }

            if (bodyOrigin == ComItemDetail.BodyUnreadable)
            {
                return "Outlook did not give the text of this mail, so it can have text that is not in this answer. Read it again; "
                    + "open_in_outlook shows it in Outlook.";
            }

            return includeHtml && detail.HtmlBody == null ? "Outlook gave no HTML for this item, so there is no bodyHtml. Its text is in body." : null;
        }

        /// <summary>
        /// The folder a read names: the names from the top of its mailbox down, joined by <c>/</c> as the other tools
        /// do, from Outlook's <c>\\Store\Inbox\Projects</c>. Null when Outlook gave no path.
        /// </summary>
        public static string? DescribeReadFolder(string? outlookFolderPath, string? storeDisplayName)
        {
            return outlookFolderPath == null
                ? null
                : OutlookComSession.ToStoreRelativeFolderPath(outlookFolderPath, storeDisplayName);
        }

        /// <summary>
        /// Saves one attachment to disk and gives its full path. It goes into OutlookAI's download folder or a folder
        /// inside it, and nowhere else (<see cref="AttachmentFileWriter"/>).
        /// </summary>
        /// <param name="targetDirectory">Null is the download folder; a relative path is a folder inside it; a full
        /// path has to lead into it. Anything else is refused with <see cref="AttachmentFolderRefusedException"/>
        /// before Outlook is asked.</param>
        public SaveAttachmentOutcome SaveAttachment(string id, int attachmentIndex, string? targetDirectory = null)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required.", nameof(id));
            }

            if (attachmentIndex < 1)
            {
                throw new ArgumentException("attachment_index is 1-based.", nameof(attachmentIndex));
            }

            // The folder is checked here before Outlook is started, again by the COM host, and by the writer right
            // before it writes. What is passed on is the folder as it was asked: the final path of a download folder on
            // a network share would be refused.
            AttachmentFileWriter.CheckFolder(targetDirectory);

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            (string path, long size) = _gateway.Run(s =>
            {
                string? saved = s.TrySaveAttachment(
                    entryId, storeId, attachmentIndex, targetDirectory, out long sizeBytes, out string? left, out string? error);
                if (ShouldSearchOtherStores(storeId, saved != null, error))
                {
                    // Only while the item does not open. After that this writes to disk: an attachment number that does
                    // not exist or a save that fails would be repeated in every mailbox, and could leave a file each
                    // time.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        saved = s.TrySaveAttachment(
                            entryId, store.StoreId, attachmentIndex, targetDirectory, out sizeBytes, out left, out error);
                        if (!KeepSearchingStores(saved != null, error))
                        {
                            break;
                        }
                    }
                }

                if (saved == null)
                {
                    throw BuildAttachmentSaveFailure(error, left);
                }

                return (saved, sizeBytes);
            });

            // When the line for the audit log cannot be written, the call fails, and its message names the file that
            // was saved.
            try
            {
                Audit.AuditLog.Append(
                    "save_attachment",
                    ("entryId", entryId),
                    ("path", PathForTheLog(path)),
                    ("bytes", size.ToString(CultureInfo.InvariantCulture)));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "Attachment was saved to '" + path + "' but the audit line could not be written: " + ex.Message, ex);
            }

            return new SaveAttachmentOutcome
            {
                Id = hitId,
                EntryId = entryId,
                AttachmentIndex = attachmentIndex,
                FileName = Path.GetFileName(path),
                SavedPath = path,
                SizeBytes = size,
            };
        }

        /// <summary>
        /// The path of a saved file as the audit log holds it. Outlook and other mail programs name the file of an
        /// attached mail after its subject, which the log never holds, so of such a file it has the folder and the
        /// kind, <c>*.msg</c>. The time and size in the line tell which file it is.
        /// </summary>
        internal static string PathForTheLog(string savedPath)
        {
            string ending = Path.GetExtension(savedPath);
            bool isMail = string.Equals(ending, ".msg", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ending, ".eml", StringComparison.OrdinalIgnoreCase);
            return isMail ? Path.Combine(Path.GetDirectoryName(savedPath)!, "*" + ending) : savedPath;
        }

        /// <summary>
        /// What save_attachment answers when the write failed, and what may be on the disk. A <c>SaveAsFile</c> that
        /// fails half way leaves what it had written, under a name the caller does not know because a number is added
        /// when the name is taken. The writer looks for that file, and the answer names it.
        /// </summary>
        private static Exception BuildAttachmentSaveFailure(string? comError, string? leftPath)
        {
            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.SaveFolderRefused, out string refusal))
            {
                // Refused before anything was written.
                return new AttachmentFolderRefusedException(refusal);
            }

            if (leftPath == null)
            {
                bool askedForWhatIsNotThere =
                    string.Equals(comError, Com.ComErrorTokens.ItemNotFound, StringComparison.Ordinal)
                    || (comError != null && comError.StartsWith("AttachmentIndexOutOfRange", StringComparison.Ordinal));
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The attachment could not be saved (" + (comError ?? "unknown") + "). Nothing was written to disk."
                    + (askedForWhatIsNotThere ? " Re-run read for a current attachment list, or re-run search for a fresh id." : string.Empty));
            }

            return new OperationOutcomeException(
                Com.MutationOutcome.Unknown,
                "The attachment save failed (" + (comError ?? "unknown") + "). A PARTIAL OR COMPLETE FILE MAY EXIST at "
                + leftPath
                + " - check it before retrying, and delete it if it is truncated. Retrying writes to a NEW name rather "
                + "than replacing it, because this tool never overwrites.");
        }

        /// <summary>Opens a mail in a window of its own in Outlook, by the id of a hit or an EntryID.</summary>
        public OpenInOutlookOutcome OpenInOutlook(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required.", nameof(id));
            }

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            ComOpenResult displayed = _gateway.Run(s =>
            {
                ComOpenResult? d = s.TryDisplayItem(entryId, storeId, out string? error);
                if (ShouldSearchOtherStores(storeId, d != null, error))
                {
                    // Only while the item does not open. Display puts a window on the screen and can mark the mail as
                    // read, and a repeat would do that once for every mailbox.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        d = s.TryDisplayItem(entryId, store.StoreId, out error);
                        if (!KeepSearchingStores(d != null, error))
                        {
                            break;
                        }
                    }
                }

                return d ?? throw BuildDisplayFailure(error);
            });

            // It changes no mail, so the call goes through also when the log cannot be written.
            try
            {
                Audit.AuditLog.Append("open_in_outlook", ("entryId", displayed.EntryId));
            }
            catch (InvalidOperationException)
            {
            }

            return new OpenInOutlookOutcome
            {
                Id = hitId,
                EntryId = displayed.EntryId,
                Subject = displayed.Subject,
                Displayed = true,
            };
        }

        /// <summary>
        /// What open_in_outlook answers when it failed. <c>Display()</c> is its last step, so after a failure there the
        /// window can be on the screen and the mail marked as read.
        /// </summary>
        private static Exception BuildDisplayFailure(string? comError)
        {
            if (string.Equals(comError, Com.ComErrorTokens.ItemNotFound, StringComparison.Ordinal))
            {
                // Nothing was opened, so nothing was shown or marked as read.
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The item could not be opened, so nothing was displayed. Re-run search - it may have moved "
                    + "(EntryIDs change on moves).");
            }

            return new OperationOutcomeException(
                Com.MutationOutcome.Unknown,
                "Displaying the item failed (" + (comError ?? "unknown") + "). IT MAY STILL HAVE OPENED on the user's "
                + "screen and been MARKED READ - Display is the last step, so a failure reported here can follow it. "
                + "Ask the user what they can see rather than opening it again.");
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

        /// <summary>
        /// Refuses a subject longer than <see cref="SubjectCharsCap"/>; one of exactly that length is fine. The tool
        /// descriptions do not name the limit, because a longer subject is rare. So the message has to hold all an app
        /// needs to do it right the second time.
        /// </summary>
        private static void RequireSubjectWithinCap(string? subject, string parameterName)
        {
            if (subject != null && subject.Length > SubjectCharsCap)
            {
                throw new ArgumentException(BuildOverlongSubjectMessage(subject.Length), parameterName);
            }
        }

        /// <summary>
        /// What the refusal of a long subject says: the limit, the length that was given and not the subject itself,
        /// that nothing was written, and how to call again. T1 holds it to all four.
        /// </summary>
        public static string BuildOverlongSubjectMessage(int suppliedLength)
        {
            return "subject is too long: " + suppliedLength.ToString(CultureInfo.InvariantCulture)
                + " characters supplied, max " + SubjectCharsCap.ToString(CultureInfo.InvariantCulture)
                + " characters. Nothing was created or changed - call again with a subject of "
                + SubjectCharsCap.ToString(CultureInfo.InvariantCulture) + " characters or fewer.";
        }

        /// <summary>
        /// Makes a draft in the Drafts folder of <paramref name="account"/>, with the sender and the signature of that
        /// account, and shows it unless told otherwise. It never sends.
        /// </summary>
        public DraftOutcome NewDraft(
            string account,
            string? to,
            string? cc,
            string? subject,
            string? body,
            bool display = true,
            string? signature = null,
            string? bcc = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? bodyHtml = null,
            IReadOnlyList<string>? attachments = null)
        {
            if (string.IsNullOrWhiteSpace(account))
            {
                throw new ArgumentException("account is required (a sending account SMTP address from list_accounts).", nameof(account));
            }

            IReadOnlyList<string> toList = Text.HtmlBodyComposer.SplitRecipients(to);
            IReadOnlyList<string> ccList = Text.HtmlBodyComposer.SplitRecipients(cc);
            IReadOnlyList<string> bccList = Text.HtmlBodyComposer.SplitRecipients(bcc);
            if (toList.Count == 0)
            {
                throw new ArgumentException("to is required: one or more recipient addresses separated by ';' or ','.", nameof(to));
            }

            if (string.IsNullOrWhiteSpace(subject))
            {
                throw new ArgumentException("subject is required.", nameof(subject));
            }

            RequireSubjectWithinCap(subject, nameof(subject));

            ComDraftBody draftBody = ResolveDraftBody(body, bodyHtml, "the signature", out IReadOnlyList<string> htmlAdjustments);
            IReadOnlyList<DraftAttachmentFile> files = DraftAttachments.Validate(attachments);

            ComSignatureOverride? signatureOverride = ResolveSignatureOverride(signature, account, replyOrForward: false);
            ComDraftOptions options = new(
                ccList, bccList, subjectOverride: null, ParseImportance(importance), requestReadReceipt,
                files.Select(f => f.Path).ToList());
            ComDraftCreateResult created = _gateway.Run(s =>
            {
                ComDraftCreateResult? r = s.TryCreateNewDraft(
                    account, toList, subject!, draftBody, display, signatureOverride, options,
                    out string? savedEntryId, out string? error);

                // Before the failure is looked at: a draft is there as soon as it is saved, and steps follow that can
                // fail. discard_draft takes only drafts that are registered here. For a draft that was made well this
                // does no harm.
                RegisterWritten(savedEntryId, draftBody);
                return r ?? throw DraftNotAsAsked.OfACreatedDraft("new_draft", error, savedEntryId)
                    ?? BuildDraftCreationFailure(error, account, savedEntryId);
            });

            RegisterWritten(created.Draft.EntryId, draftBody);
            AuditDraft("new_draft", created, requestedAccount: account, sourceEntryId: null, draftBody, files);
            return ToDraftOutcome("new", created, hitId: null, sourceEntryId: null, draftBody, htmlAdjustments, files);
        }

        /// <summary>
        /// Reads the attachments of a draft that was just saved in a call of its own, and gives the better of the two
        /// readings. Within the call that makes the draft, Outlook gives the size of a picture it just put in, such as
        /// the logo of a signature, as 0 bytes, or does not list it at all. When this reading fails, the first one
        /// stands.
        /// </summary>
        private IReadOnlyList<Com.ComAttachmentInfo> VerifiedAttachments(
            Com.ComDraftInfo draft,
            IReadOnlyList<Com.ComAttachmentInfo> inHand)
        {
            if (!Com.AttachmentSnapshotMerge.HasUnsizedAttachment(inHand) && inHand.Count > 0)
            {
                return inHand;
            }

            try
            {
                IReadOnlyList<Com.ComAttachmentInfo> fresh =
                    _gateway.Run(s => s.SnapshotAttachmentsById(draft.EntryId, draft.StoreId));
                return Com.AttachmentSnapshotMerge.IsBetter(fresh, inHand) ? fresh : inHand;
            }
            catch (Exception)
            {
                // The draft is made; a list of its attachments is no reason to fail.
                return inHand;
            }
        }

        /// <summary>
        /// Takes the one body a call gave: <paramref name="body"/> as plain text or <paramref name="bodyHtml"/>. HTML
        /// goes through <see cref="Text.HtmlFragmentNormalizer"/> before Outlook is asked, and what was changed in it
        /// is told to the caller.
        /// </summary>
        private static ComDraftBody ResolveDraftBody(string? body, string? bodyHtml, string placementHint, out IReadOnlyList<string> htmlAdjustments)
        {
            htmlAdjustments = Array.Empty<string>();
            bool hasText = !string.IsNullOrWhiteSpace(body);
            bool hasHtml = !string.IsNullOrWhiteSpace(bodyHtml);

            if (hasText && hasHtml)
            {
                throw new ArgumentException(
                    "body and body_html are mutually exclusive - supply exactly one. Use body for plain text, body_html for formatted HTML.",
                    nameof(bodyHtml));
            }

            if (!hasText && !hasHtml)
            {
                throw new ArgumentException(
                    "A body is required: supply either body (plain text) or body_html (formatted HTML). Either one is placed above "
                    + placementHint + ".",
                    nameof(body));
            }

            if (!hasHtml)
            {
                return ComDraftBody.FromText(body!);
            }

            Text.HtmlNormalizationResult normalized = Text.HtmlFragmentNormalizer.Normalize(bodyHtml);
            if (!normalized.HasVisibleContent)
            {
                throw new ArgumentException(
                    "body_html holds no usable content: no text, only markup that is taken out. Send HTML with text in it, or use body "
                    + "for plain text.",
                    nameof(bodyHtml));
            }

            htmlAdjustments = normalized.Adjustments;
            return ComDraftBody.FromHtml(normalized.Html);
        }

        /// <summary>
        /// Registers a draft made here that holds <paramref name="written"/>, with the tables that came with it.
        /// </summary>
        private void RegisterWritten(string? entryId, ComDraftBody written)
        {
            _draftRegistry.Register(entryId);
            _draftRegistry.RememberTables(entryId, TableContent.InHtml(written.Html));
        }

        /// <summary>
        /// Makes a reply, or a reply to all, to a mail. Outlook keeps the conversation and the quoted text, and the new
        /// text stands above it. The draft is saved in the Drafts folder of the mailbox the mail is in. It never sends.
        /// </summary>
        public DraftOutcome ReplyDraft(
            string id,
            string? body,
            bool replyAll = false,
            bool display = true,
            string? signature = null,
            string? cc = null,
            string? bcc = null,
            string? subject = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? bodyHtml = null,
            IReadOnlyList<string>? attachments = null)
        {
            (string? hitId, string sourceEntryId, ComDraftCreateResult created, ComDraftBody draftBody, IReadOnlyList<string> htmlAdjustments, IReadOnlyList<DraftAttachmentFile> files) = CreateDerived(
                id,
                replyAll ? ComDerivedDraftKind.ReplyAll : ComDerivedDraftKind.Reply,
                to: null,
                body,
                display,
                signature,
                cc,
                bcc,
                subject,
                importance,
                requestReadReceipt,
                bodyHtml,
                attachments);
            string op = DerivedOperation(replyAll ? ComDerivedDraftKind.ReplyAll : ComDerivedDraftKind.Reply);
            RegisterWritten(created.Draft.EntryId, draftBody);
            AuditDraft(op, created, requestedAccount: null, sourceEntryId, draftBody, files);
            return ToDraftOutcome(replyAll ? "replyall" : "reply", created, hitId, sourceEntryId, draftBody, htmlAdjustments, files);
        }

        /// <summary>
        /// Forwards a mail as a draft. Outlook keeps the quoted text and the attachments, and the new text stands above
        /// them. The draft is saved in the Drafts folder of the mailbox the mail is in. It never sends.
        /// </summary>
        public DraftOutcome ForwardDraft(
            string id,
            string? body,
            string? to,
            bool display = true,
            string? signature = null,
            string? cc = null,
            string? bcc = null,
            string? subject = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? bodyHtml = null,
            IReadOnlyList<string>? attachments = null)
        {
            IReadOnlyList<string> toList = Text.HtmlBodyComposer.SplitRecipients(to);
            if (toList.Count == 0)
            {
                throw new ArgumentException("to is required for forward_draft: one or more recipient addresses separated by ';' or ','.", nameof(to));
            }

            (string? hitId, string sourceEntryId, ComDraftCreateResult created, ComDraftBody draftBody, IReadOnlyList<string> htmlAdjustments, IReadOnlyList<DraftAttachmentFile> files) = CreateDerived(
                id, ComDerivedDraftKind.Forward, toList, body, display, signature, cc, bcc, subject, importance, requestReadReceipt, bodyHtml, attachments);
            RegisterWritten(created.Draft.EntryId, draftBody);
            AuditDraft("forward_draft", created, requestedAccount: null, sourceEntryId, draftBody, files);
            return ToDraftOutcome("forward", created, hitId, sourceEntryId, draftBody, htmlAdjustments, files);
        }

        private (string? HitId, string SourceEntryId, ComDraftCreateResult Created, ComDraftBody Body, IReadOnlyList<string> HtmlAdjustments, IReadOnlyList<DraftAttachmentFile> Files) CreateDerived(
            string id,
            ComDerivedDraftKind kind,
            IReadOnlyList<string>? to,
            string? body,
            bool display,
            string? signature,
            string? cc,
            string? bcc,
            string? subject,
            string? importance,
            bool? requestReadReceipt,
            string? bodyHtml,
            IReadOnlyList<string>? attachments)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("id is required (a hit id from search/thread or a full EntryID).", nameof(id));
            }

            ComDraftBody draftBody = ResolveDraftBody(body, bodyHtml, "the quoted mail", out IReadOnlyList<string> htmlAdjustments);
            IReadOnlyList<DraftAttachmentFile> files = DraftAttachments.Validate(attachments);

            RequireSubjectWithinCap(subject, nameof(subject));

            // The account that sends a reply or forward is the one whose mailbox the mail is in. Only the COM host
            // knows it, and checks there that it can use the signature.
            ComSignatureOverride? signatureOverride = ResolveSignatureOverride(signature, knownSendingAccount: null, replyOrForward: true);
            ComDraftOptions options = new(
                Text.HtmlBodyComposer.SplitRecipients(cc),
                Text.HtmlBodyComposer.SplitRecipients(bcc),
                string.IsNullOrWhiteSpace(subject) ? null : subject!.Trim(),
                ParseImportance(importance),
                requestReadReceipt,
                files.Select(f => f.Path).ToList());
            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            IReadOnlyList<string> toList = to ?? Array.Empty<string>();
            ComDraftCreateResult created = _gateway.Run(s =>
            {
                ComDraftCreateResult? r = s.TryCreateDerivedDraft(
                    entryId, storeId, kind, toList, draftBody, display, signatureOverride, options,
                    out string? savedEntryId, out string? error);
                RegisterWritten(savedEntryId, draftBody);
                if (ShouldSearchOtherStores(storeId, r != null, error))
                {
                    // Only while the mail does not open. After any other failure a draft may have been saved, and a
                    // repeat would leave another one in every mailbox.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        r = s.TryCreateDerivedDraft(
                            entryId, store.StoreId, kind, toList, draftBody, display, signatureOverride, options,
                            out savedEntryId, out error);

                        // Also a draft that was saved before a failure is registered, so that discard_draft can take it
                        // away.
                        RegisterWritten(savedEntryId, draftBody);
                        if (!KeepSearchingStores(r != null, error))
                        {
                            break;
                        }
                    }
                }

                return r ?? throw DraftNotAsAsked.OfACreatedDraft(DerivedOperation(kind), error, savedEntryId)
                    ?? BuildDerivedDraftFailure(error, savedEntryId);
            });

            return (hitId, entryId, created, draftBody, htmlAdjustments, files);
        }

        /// <summary>
        /// Where the check of a <c>signature</c> argument reads the signatures, the policy and the roaming state of
        /// this PC. A test puts one of its own here.
        /// </summary>
        internal Func<SignatureEnvironment> ReadSignatureEnvironment { get; set; } = () => SignatureEnvironment.ReadCurrent();

        /// <summary>
        /// Checks the <c>signature</c> of a draft tool before Outlook is asked. Left out it gives null: the default of
        /// the sending account, which the COM host works out, and for update_draft the signature that is there. "none"
        /// is no signature. A name has to be installed and allowed by policy, and usable by
        /// <paramref name="knownSendingAccount"/> where that is known; the other tools learn the account only in the
        /// COM host, which checks it there. A refusal lists the signatures that can be used.
        /// </summary>
        private ComSignatureOverride? ResolveSignatureOverride(string? signature, string? knownSendingAccount, bool? replyOrForward)
        {
            SignatureRequest request = SignatureRequest.Parse(signature);
            if (request.Kind == SignatureRequestKind.AccountDefault)
            {
                return null;
            }

            SignatureInfo? resolved = SignatureSelector.Validate(
                ReadSignatureEnvironment(), request, knownSendingAccount, replyOrForward);
            return request.Kind == SignatureRequestKind.None
                ? ComSignatureOverride.NoSignature()
                : new ComSignatureOverride(resolved!.Name, resolved.PreferredFilePath!);
        }

        /// <summary>
        /// Reads the <c>importance</c> of a draft tool before Outlook is asked: nothing leaves Outlook's default, and
        /// "low", "normal" and "high" are 0, 1 and 2 of OlImportance. Anything else is refused with the values that are
        /// allowed.
        /// </summary>
        public static int? ParseImportance(string? importance)
        {
            if (string.IsNullOrWhiteSpace(importance))
            {
                return null;
            }

            switch (importance!.Trim().ToLowerInvariant())
            {
                case "low":
                    return 0;
                case "normal":
                    return 1;
                case "high":
                    return 2;
                default:
                    throw new ArgumentException(
                        "importance must be 'low', 'normal' or 'high' (got '" + importance.Trim() + "').",
                        nameof(importance));
            }
        }

        /// <summary>An OlImportance value as the word the tools use.</summary>
        private static string? ImportanceName(int? importance)
        {
            return importance switch
            {
                0 => "low",
                1 => "normal",
                2 => "high",
                _ => null,
            };
        }

        /// <summary>
        /// What new_draft answers when it failed, and whether a draft can be there. <c>Save()</c> makes the draft, and
        /// after it come closing the hidden window, moving it to Drafts, showing it and reading it back. After a
        /// failure in one of those the draft exists, and a repeat would make a second one. Each failure that is named
        /// here comes before anything that can save, so then no draft exists.
        /// </summary>
        private static Exception BuildDraftCreationFailure(string? error, string account, string? savedDraftEntryId)
        {
            if (error == "AccountNotFound")
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Account '" + account + "' was not found in the Outlook profile. Nothing was created. "
                    + "Use list_accounts for the exact account SMTP addresses.");
            }

            if (error == "AccountHasNoDeliveryStore")
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "Account '" + account + "' delivers its mail in no store of this profile, so there is no Drafts folder for it. "
                        + "Nothing was created. Use another account from list_accounts.");
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.DraftsFolderUnavailable, out string lookupFailure))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged, DescribeDraftsFolderFailure(account, lookupFailure));
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.DraftNotStarted, out string earlyFailure))
            {
                return new OperationOutcomeException(Com.MutationOutcome.Unchanged, DescribeDraftNotStarted(earlyFailure));
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.SignatureRefused, out string signatureRefusal))
            {
                // Before anything was saved.
                return new SignatureRefusedException("signature_not_usable", signatureRefusal + " No draft was created.");
            }

            return new OperationOutcomeException(Com.MutationOutcome.Unknown, DescribeDraftCreationOutcomeUnknown(error, savedDraftEntryId));
        }

        /// <summary>
        /// What new_draft answers when the Drafts folder could not be opened. That comes before Outlook is given
        /// anything to save, so no draft exists.
        /// </summary>
        public static string DescribeDraftsFolderFailure(string account, string? comError)
        {
            if (Com.ComGateway.DescribesOutlookEnded(comError))
            {
                return DescribeOutlookWentAway(comError) + " NO DRAFT WAS CREATED: the failure came at the Drafts folder of "
                    + "account '" + account + "', before Outlook was given anything to save, so there is nothing to look "
                    + "for in Drafts." + RetryOnceOutlookRunsAgainClause;
            }

            return "Outlook failed while opening the Drafts folder of account '" + account + "' ("
                + (comError ?? "unknown") + "), so NO DRAFT WAS CREATED: the failure came before Outlook was given "
                + "anything to save, so there is nothing to look for in Drafts." + RetryCannotDuplicateClause;
        }

        /// <summary>
        /// What a draft tool answers when it failed before anything that can save a draft: Outlook would not make the
        /// reply or forward, or would not take the account or the new item. No draft exists.
        /// </summary>
        public static string DescribeDraftNotStarted(string? comError)
        {
            if (Com.ComGateway.DescribesOutlookEnded(comError))
            {
                return DescribeOutlookWentAway(comError)
                    + " NO DRAFT WAS SAVED: the failure came before Outlook was given anything to save, so there is nothing "
                    + "to look for in Drafts." + RetryOnceOutlookRunsAgainClause;
            }

            return "The draft could not be created (" + (comError ?? "unknown") + "), and NO DRAFT WAS SAVED: the failure "
                + "came before Outlook was given anything to save, so there is nothing to look for in Drafts."
                + RetryCannotDuplicateClause;
        }

        /// <summary>What helps after a failure that left no draft.</summary>
        private const string RetryCannotDuplicateClause =
            " Retrying cannot leave a second draft; check outlook_health first if Outlook may be busy.";

        /// <summary>
        /// <see cref="RetryCannotDuplicateClause"/> after Outlook went away, which has to run again first.
        /// </summary>
        private const string RetryOnceOutlookRunsAgainClause =
            " Retrying cannot leave a second draft once Outlook runs again; check outlook_health first.";

        /// <summary>
        /// What to check after Outlook went away and may have left a draft. The sentence before it says where to look.
        /// </summary>
        private const string CheckOnceOutlookRunsAgainClause = " Outlook has to run again first; check outlook_health.";

        /// <summary>
        /// The first sentence of a draft failure that came because Outlook went away, with the failure as it was
        /// recorded. Outlook can crash while a reply or forward is made. A failed call cannot tell a crash from a
        /// close, so the sentence names both.
        /// <para>
        /// It is used for a failure inside the call (<see cref="Com.ComGateway.DescribesOutlookEnded"/>) and, by the
        /// tools of the server, for a draft whose connection was already let go
        /// (<see cref="Com.ComSessionOperations.MakesADraft"/>, <see cref="Com.ComGateway.IsDisconnectException"/>).
        /// </para>
        /// </summary>
        public static string DescribeOutlookWentAway(string? failure)
        {
            return "Outlook went away (it crashed or was closed) while the draft was being made (" + (failure ?? "unknown") + ").";
        }

        /// <summary>
        /// What reply_draft, replyall_draft and forward_draft answer when they failed, as
        /// <see cref="BuildDraftCreationFailure"/> does for new_draft.
        /// </summary>
        private static Exception BuildDerivedDraftFailure(string? error, string? savedDraftEntryId)
        {
            if (string.Equals(error, Com.ComErrorTokens.ItemNotFound, StringComparison.Ordinal))
            {
                // Nothing was made before the mail is open.
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The source mail could not be opened, so no draft was created. Re-run search - the item may have moved.");
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.SignatureRefused, out string signatureRefusal))
            {
                // The account that sends cannot use the signature, or policy forbids it. This comes before anything was
                // saved.
                return new SignatureRefusedException("signature_not_usable", signatureRefusal + " No draft was created.");
            }

            if (Com.ComErrorTokens.TryRead(error, Com.ComErrorTokens.DraftNotStarted, out string earlyFailure))
            {
                // Outlook did not make the reply or forward, or did not take the account. This comes before anything
                // was saved.
                return new OperationOutcomeException(Com.MutationOutcome.Unchanged, DescribeDraftNotStarted(earlyFailure));
            }

            if (Com.ComGateway.DescribesOutlookEnded(error))
            {
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unknown,
                    DescribeOutlookWentAway(error) + " " + DescribeSavedDraftResidue(savedDraftEntryId)
                    + CheckOnceOutlookRunsAgainClause);
            }

            return new OperationOutcomeException(
                Com.MutationOutcome.Unknown,
                "The source mail could not be opened or the draft could not be created ("
                + (error ?? "unknown") + "). " + DescribeSavedDraftResidue(savedDraftEntryId));
        }

        /// <summary>What a draft tool answers when a draft may have been saved before the failure.</summary>
        public static string DescribeDraftCreationOutcomeUnknown(string? comError, string? savedDraftEntryId)
        {
            if (Com.ComGateway.DescribesOutlookEnded(comError))
            {
                return DescribeOutlookWentAway(comError) + " "
                    + DescribeSavedDraftResidue(savedDraftEntryId) + CheckOnceOutlookRunsAgainClause;
            }

            return "The draft creation did not complete (" + (comError ?? "unknown") + "). "
                + DescribeSavedDraftResidue(savedDraftEntryId);
        }

        /// <summary>
        /// What is there after such a failure and what to do about it: a draft with a known id can be read and
        /// discarded, any other has to be looked for.
        /// </summary>
        private static string DescribeSavedDraftResidue(string? savedDraftEntryId)
        {
            return savedDraftEntryId != null
                ? "A DRAFT WAS ALREADY SAVED before the failure and it is still in Drafts, with entryId "
                    + savedDraftEntryId + " - read it to see what it holds, and discard_draft it if it is not wanted. "
                    + "Do NOT simply retry, or the mailbox ends up with two."
                : "A DRAFT MAY HAVE BEEN SAVED to Drafts before the failure - check Drafts before retrying, because "
                    + "retrying can leave a second one.";
        }

        /// <summary>
        /// Writes a line to the audit log for a draft that was made. When that fails, the call fails, and its message
        /// names the EntryID of the draft.
        /// </summary>
        private static void AuditDraft(
            string operation,
            ComDraftCreateResult created,
            string? requestedAccount,
            string? sourceEntryId,
            ComDraftBody body,
            IReadOnlyList<DraftAttachmentFile> attachments)
        {
            try
            {
                Audit.AuditLog.Append(
                    operation,
                    ("attachments", attachments.Count > 0 ? attachments.Count.ToString(CultureInfo.InvariantCulture) : null),
                    ("attachmentBytes", attachments.Count > 0
                        ? DraftAttachments.TotalBytes(attachments).ToString(CultureInfo.InvariantCulture)
                        : null),
                    ("entryId", created.Draft.EntryId),
                    ("store", created.Draft.StoreDisplayName),
                    ("account", created.Draft.SendUsingAccountSmtp ?? requestedAccount),
                    ("accountResolved", created.AccountResolved ? "true" : "false"),
                    ("signatureInjected", created.SignatureInjected ? "true" : "false"),
                    ("signature", created.SignatureOverrideName),
                    ("signatureApplied", created.SignatureOverrideName != null ? (created.SignatureOverrideApplied ? "true" : "false") : null),
                    ("signatureSource", created.SignatureOutcome?.Source),
                    ("signatureProfile", created.SignatureOutcome?.Profile),
                    ("bodyPlacement", created.BodyPlacedViaWordEditor ? "wordEditor" : "html"),
                    // On every draft, with the reason when Outlook's editor was not used.
                    ("composeSurface", created.BodyPlacedViaWordEditor
                        ? (created.ComposeSurfacePromoted ? "wordEditorPromoted" : "wordEditor")
                        : "htmlFallback"),
                    ("composeSurfaceError", created.BodyPlacedViaWordEditor ? null : created.ComposeSurfaceError),
                    ("bodyFormat", body.FormatName),
                    ("displayed", created.Displayed ? "true" : "false"),
                    ("recipients", created.Draft.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("unresolvedRecipients", CountOrNothing(created.UnresolvedRecipients.Count)),
                    ("conversationTopicPreserved", created.ConversationTopicPreserved?.ToString().ToLowerInvariant()),
                    ("movedToDrafts", created.MovedToDrafts ? "true" : "false"),
                    ("initialFolder", created.InitialSaveFolderName),
                    ("sourceEntryId", sourceEntryId));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The draft was created (EntryID " + created.Draft.EntryId
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }

        /// <summary>A count for the log, or null - and so no field - when there is none.</summary>
        private static string? CountOrNothing(int count)
        {
            return count > 0 ? count.ToString(CultureInfo.InvariantCulture) : null;
        }

        /// <summary>The tool that makes a draft of this kind, as the log names it.</summary>
        private static string DerivedOperation(ComDerivedDraftKind kind)
        {
            return kind switch
            {
                ComDerivedDraftKind.Forward => "forward_draft",
                ComDerivedDraftKind.ReplyAll => "replyall_draft",
                _ => "reply_draft",
            };
        }

        internal DraftOutcome ToDraftOutcome(
            string kind,
            ComDraftCreateResult created,
            string? hitId,
            string? sourceEntryId,
            ComDraftBody body,
            IReadOnlyList<string> htmlAdjustments,
            IReadOnlyList<DraftAttachmentFile> attachments)
        {
            IReadOnlyList<RecipientView> recipients = CapRecipients(created.Draft.Recipients, out int total, out bool truncated);
            IReadOnlyList<string>? unresolved = CapUnresolvedRecipients(
                created.UnresolvedRecipients, out int unresolvedTotal, out bool unresolvedTruncated);

            // From the draft as it was saved and not from the request.
            IReadOnlyList<AttachmentView> attachmentViews = CapAttachments(
                DraftAttachments.WithFileSizes(VerifiedAttachments(created.Draft, created.Attachments), attachments), out int _, out bool _);
            return new DraftOutcome
            {
                Attachments = attachmentViews.Count > 0 ? attachmentViews : null,
                AttachmentsTotalBytes = attachmentViews.Count > 0
                    ? attachmentViews.Sum(a => a.SizeBytes ?? 0)
                    : (long?)null,
                AttachmentsRequested = attachments.Count > 0 ? attachments.Count : (int?)null,
                Kind = kind,
                Id = hitId,
                SourceEntryId = sourceEntryId,
                EntryId = created.Draft.EntryId,
                Store = created.Draft.StoreDisplayName,
                Folder = created.Draft.ParentFolderName,
                Account = created.Draft.SendUsingAccountSmtp,
                AccountResolved = created.AccountResolved,
                Subject = created.Draft.Subject,
                SignatureInjected = created.SignatureInjected,
                Signature = created.SignatureOverrideName,
                SignatureApplied = created.SignatureOverrideName != null ? created.SignatureOverrideApplied : (bool?)null,
                SignatureError = created.SignatureOverrideName != null ? created.SignatureOverrideError : null,
                SignatureSource = created.SignatureOutcome?.Source,
                SignatureReason = DescribeSignatureOutcome(created),
                SignatureProfile = created.SignatureOutcome?.Profile,
                SignatureSuggestion = created.SignatureOutcome?.Suggestion,
                SignatureSuggestionReason = created.SignatureOutcome?.SuggestionReason,
                Displayed = created.Displayed,
                ConversationId = created.Draft.ConversationId,
                Recipients = recipients,
                RecipientsTruncated = truncated || !created.Draft.RecipientsComplete ? true : (bool?)null,
                RecipientsTotal = truncated ? total : (int?)null,
                UnresolvedRecipients = unresolved,
                UnresolvedRecipientsTruncated = unresolvedTruncated ? true : (bool?)null,
                UnresolvedRecipientsTotal = unresolvedTruncated ? unresolvedTotal : (int?)null,
                UnresolvedRecipientsAdvice = DescribeUnresolvedRecipientCap(unresolvedTotal, unresolvedTruncated),
                ConversationTopicPreserved = created.ConversationTopicPreserved,
                Importance = ImportanceName(created.Draft.Importance) is string name && name != "normal" ? name : null,
                ReadReceiptRequested = created.Draft.ReadReceiptRequested ? true : (bool?)null,
                BodyFormat = body.FormatName,
                BodyPlacement = created.BodyPlacedViaWordEditor ? "wordEditor" : "html",
                ComposeSurfacePromoted = created.ComposeSurfacePromoted ? true : (bool?)null,
                ComposeSurfaceError = created.BodyPlacedViaWordEditor ? null : created.ComposeSurfaceError,
                ComposeSurfaceAdvice = created.BodyPlacedViaWordEditor ? null : ComposeSurfaceDegradedAdvice,
                HtmlAdjustments = htmlAdjustments.Count > 0 ? htmlAdjustments : null,
            };
        }

        /// <summary>
        /// Why the draft has the signature it has. When the signature that was asked for could not be put in, it says
        /// that there is none and how to try again.
        /// </summary>
        private static string? DescribeSignatureOutcome(ComDraftCreateResult created)
        {
            string? reason = created.SignatureOutcome?.Reason;
            if (created.SignatureOverrideName == null || created.SignatureOverrideApplied)
            {
                return reason;
            }

            return (reason == null ? string.Empty : reason + "; ")
                + "it could not be inserted (" + (created.SignatureOverrideError ?? "unknown") + "), so the draft has NO signature - "
                + "update_draft with signature=\"" + created.SignatureOverrideName + "\" retries it";
        }

        /// <summary>
        /// What is told when a draft was written without Outlook's editor: everything that it lacks for that reason.
        /// </summary>
        internal const string ComposeSurfaceDegradedAdvice =
            "Outlook's editor did not open, or did not keep the text (EditNotKept), so this draft was written without it. The draft is "
            + "there and none of your text is lost, but it does not have the message's own style, a signature named in the call was not "
            + "put in, and pictures of a signature that are linked to a file are missing. To make it anew: discard_draft it first, "
            + "because the same call again makes a second draft, open an Outlook window with goto_folder, and make the draft while that "
            + "window is open.";

        /// <summary>
        /// The drafts this server made or changed last, which are the ones <c>discard_draft</c> takes. For tests.
        /// </summary>
        public ServerDraftRegistry DraftRegistry => _draftRegistry;

        /// <summary>
        /// Changes a draft that is there and was not sent. What is not given stays as it is.
        /// <para>
        /// Recipients that are given replace the ones of the draft, other than with the tools that make a draft: a
        /// caller has to be able to take one out, and names the whole list for that.
        /// </para>
        /// <para>
        /// Attachments are added, and <paramref name="removeAttachments"/> names those to take out. To replace a file,
        /// name it in both. Adding goes first, and only the copies the draft already had are taken out.
        /// </para>
        /// </summary>
        public UpdateDraftOutcome UpdateDraft(
            string id,
            string? body = null,
            string? bodyHtml = null,
            string? subject = null,
            string? to = null,
            string? cc = null,
            string? bcc = null,
            string? importance = null,
            bool? requestReadReceipt = null,
            string? signature = null,
            IReadOnlyList<string>? attachments = null,
            IReadOnlyList<string>? removeAttachments = null,
            bool display = true,
            IReadOnlyList<string>? removeObjects = null)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException(
                    "id is required (the entryId a draft tool returned, or a hit id of a saved unsent draft).", nameof(id));
            }

            IReadOnlyList<string> objectsToRemove = removeObjects ?? Array.Empty<string>();
            if (objectsToRemove.Any(string.IsNullOrWhiteSpace))
            {
                throw new ArgumentException(
                    "remove_objects holds an empty name. Name each object as the draft tools do, such as \"table:1\".", nameof(removeObjects));
            }

            // A body is not needed here, but never both.
            ComDraftBody? draftBody = null;
            IReadOnlyList<string> htmlAdjustments = Array.Empty<string>();
            if (!string.IsNullOrWhiteSpace(body) || !string.IsNullOrWhiteSpace(bodyHtml))
            {
                draftBody = ResolveDraftBody(body, bodyHtml, "the signature", out htmlAdjustments);
            }

            if (subject != null && subject.Trim().Length == 0)
            {
                throw new ArgumentException(
                    "subject must not be blank - omit it to keep the draft's current subject.", nameof(subject));
            }

            RequireSubjectWithinCap(subject, nameof(subject));

            IReadOnlyList<string>? toList = to == null ? null : Text.HtmlBodyComposer.SplitRecipients(to);
            IReadOnlyList<string>? ccList = cc == null ? null : Text.HtmlBodyComposer.SplitRecipients(cc);
            IReadOnlyList<string>? bccList = bcc == null ? null : Text.HtmlBodyComposer.SplitRecipients(bcc);
            if (toList != null && toList.Count == 0)
            {
                throw new ArgumentException(
                    "to was supplied but holds no usable address. update_draft REPLACES the To list, so an empty value would "
                    + "leave the draft with no recipient - omit to to keep the current list.",
                    nameof(to));
            }

            int? parsedImportance = ParseImportance(importance);
            ComSignatureOverride? signatureOverride = ResolveSignatureOverride(signature, knownSendingAccount: null, replyOrForward: null);
            IReadOnlyList<DraftAttachmentFile> files = DraftAttachments.Validate(attachments);
            IReadOnlyList<string> removeNames = DraftAttachments.ValidateRemoveNames(removeAttachments);

            if (draftBody == null && subject == null && toList == null && ccList == null && bccList == null
                && parsedImportance == null && requestReadReceipt == null && signatureOverride == null
                && files.Count == 0 && removeNames.Count == 0 && objectsToRemove.Count == 0)
            {
                throw new ArgumentException(
                    "Nothing to update: supply at least one of body / body_html / subject / to / cc / bcc / importance / "
                    + "request_read_receipt / signature / attachments / remove_attachments / remove_objects.",
                    nameof(id));
            }

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);
            IReadOnlyList<string> attachmentPaths = files.Select(f => f.Path).ToList();
            if (draftBody != null || objectsToRemove.Count > 0)
            {
                // An earlier body of this server can have put tables in the draft. A new body replaces those with the
                // text. Whatever else the draft holds goes only when the caller names it.
                DraftWriteOptions options = new DraftWriteOptions(
                    objectsToRemove, draftBody == null ? Array.Empty<string>() : _draftRegistry.TablesOf(entryId));
                draftBody = draftBody == null ? ComDraftBody.NoText(options) : draftBody.With(options);
            }

            // What tells a repeat of the same request from a new change. It is made from the request
            // (DraftUpdateIntents.KeyFor).
            string intentKey = DraftUpdateIntents.KeyFor(
                entryId, draftBody, subject?.Trim(), toList, ccList, bccList, parsedImportance,
                requestReadReceipt, signatureOverride, attachmentPaths, removeNames, display);
            ComDraftUpdateResume? resume = _updateIntents.Resume(intentKey, entryId);
            bool resumed = resume != null;
            string? resolvedStoreId = storeId;
            if (resumed && draftBody is { IsHtml: true })
            {
                // The call that did not answer may have written its tables already: then those are the ones to replace.
                draftBody = draftBody.With(new DraftWriteOptions(
                    objectsToRemove, draftBody.Options.OwnTables.Concat(TableContent.InHtml(draftBody.Html)).ToList()));
            }

            ComDraftUpdateResult updated;
            string? lastComError = null;
            try
            {
                updated = _gateway.Run(s =>
                {
                    // Kept before the first change, so that it is there when the process that makes the change is
                    // ended. Nothing is kept of a call that takes objects out: they are named by their number, and
                    // after the first try the same number names another object.
                    if (!resumed && objectsToRemove.Count == 0)
                    {
                        ComDraftUpdateResume? preImage = CapturePreImage(
                            s, entryId, ref resolvedStoreId, subject, attachmentPaths);
                        if (preImage != null)
                        {
                            _updateIntents.Begin(intentKey, entryId, preImage);
                        }
                    }

                    string? error = null;
                    ComDraftUpdateResult? r = s.TryUpdateDraft(
                        entryId, resolvedStoreId, draftBody, subject?.Trim(), toList, ccList, bccList,
                        parsedImportance, requestReadReceipt, signatureOverride,
                        attachmentPaths, removeNames, resume, display, out error);

                    if (ShouldSearchOtherStores(resolvedStoreId, r != null, error))
                    {
                        // Only while the draft does not open. update_draft adds files and can put a signature in, and a
                        // repeat would do that twice. The reading above has found the mailbox already unless no mailbox
                        // could read the draft.
                        foreach (ComStoreDetail store in GetStoreDetails(s))
                        {
                            r = s.TryUpdateDraft(
                                entryId, store.StoreId, draftBody, subject?.Trim(), toList, ccList, bccList,
                                parsedImportance, requestReadReceipt, signatureOverride,
                                attachmentPaths, removeNames, resume, display, out error);
                            if (!KeepSearchingStores(r != null, error))
                            {
                                break;
                            }
                        }
                    }

                    lastComError = error;
                    return r ?? throw DraftNotAsAsked.OfAnUpdatedDraft(error, entryId)
                        ?? BuildDraftRefusal("update_draft", error, entryId);
                });
            }
            catch (Exception) when (string.Equals(lastComError, ComErrorTokens.ItemNotFound, StringComparison.Ordinal))
            {
                // The draft opened in no mailbox, so nothing was changed and there is nothing to finish.
                _updateIntents.Settle(intentKey);
                throw;
            }
            catch (DraftRefusedException refusal) when (string.Equals(refusal.Reason, ComFailureRefusal, StringComparison.Ordinal))
            {
                // The one refusal that does not say that the draft was left alone: it can come after the body was saved
                // or an attachment was taken out. So the record of this change stays, for the repeat that can finish
                // it, and the message says what is known.
                throw new DraftRefusedException(
                    refusal.Reason, AuditUpdateOutcomeUnknown(intentKey, entryId, hitId, resumed, refusal));
            }
            catch (DraftRefusedException refusal)
            {
                // Every other refusal comes before anything is written, or after a body that could not be replaced was
                // thrown away with its window (BuildDraftRefusal). A draft that reads back otherwise than asked
                // (DraftNotAsAsked) went through every step. So nothing is left to finish.
                _updateIntents.Settle(intentKey);
                if (refusal.Reason == DraftNotAsAsked.Reason && draftBody is { LeavesText: false } saved)
                {
                    // It was changed and saved all the same, so the tables that went in are the next call's to replace.
                    RegisterWritten(entryId, saved);
                }

                throw;
            }
            catch (Exception ex) when (
                ex is OutlookNotReadyException || ex is OutlookUnavailableException || ex is OperationCanceledException
                || SaysNothingChanged(ex))
            {
                // The change never reached Outlook: it was starting, stuck, busy or closed for an update of OutlookAI,
                // or the client gave up first. A record this call made has nothing to finish; one of an earlier call
                // still has.
                if (!resumed)
                {
                    _updateIntents.Settle(intentKey);
                }

                throw;
            }
            catch (Exception ex) when (ex is not ArgumentException)
            {
                // Everything else, such as a deadline at which the COM host is ended, leaves the record. Nobody can say
                // what was done, so it has to be there for the repeat that can finish it.
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unknown, AuditUpdateOutcomeUnknown(intentKey, entryId, hitId, resumed, ex), ex);
            }

            _updateIntents.Settle(intentKey);

            // An EntryID can change. The registry follows, so that discard_draft still knows this draft.
            _draftRegistry.Replace(entryId, updated.Draft.EntryId);
            ComDraftBody? written = draftBody is { LeavesText: false } ? draftBody : null;
            if (written != null)
            {
                RegisterWritten(updated.Draft.EntryId, written);
            }

            if (!string.Equals(entryId, updated.Draft.EntryId, StringComparison.OrdinalIgnoreCase))
            {
                // The record goes by the EntryID, and the draft is no longer at the old one.
                _updateIntents.Forget(entryId);
            }

            AuditUpdate(updated, written, hitId, resumed);
            return ToUpdateOutcome(updated, hitId, written, htmlAdjustments, files, removeNames, resumed);
        }

        /// <summary>
        /// The one refusal that does not say that the draft was left alone. It comes from anywhere in the steps of a
        /// change, and not from a check before the first one. The tools read it too: every other refusal comes with the
        /// advice that nothing was changed.
        /// </summary>
        public const string ComFailureRefusal = "com_failure";

        /// <summary>
        /// Reads, before the first change, what a repeat of this call could not find out later. Null when it could not
        /// be read; then no record is made.
        /// <para>
        /// The index and the topic of the conversation are needed when the subject changes, because Outlook makes a new
        /// index then. The names of the attachments are needed when files are added: by name, a copy from the first try
        /// and one that was always there are the same.
        /// </para>
        /// <para>
        /// It also finds the mailbox of a draft, so that the change goes straight to the right one.
        /// </para>
        /// </summary>
        private ComDraftUpdateResume? CapturePreImage(
            IOutlookSession session,
            string entryId,
            ref string? storeId,
            string? subject,
            IReadOnlyList<string> attachmentPaths)
        {
            if (subject == null && attachmentPaths.Count == 0)
            {
                // Every step of this request can be repeated without harm, so there is nothing to keep.
                return new ComDraftUpdateResume();
            }

            string? error = null;
            ComDraftInfo? info = session.TryGetMailInfo(entryId, storeId, out error);
            if (info == null && ShouldSearchOtherStores(storeId, false, error))
            {
                foreach (ComStoreDetail store in GetStoreDetails(session))
                {
                    info = session.TryGetMailInfo(entryId, store.StoreId, out error);
                    if (!KeepSearchingStores(info != null, error))
                    {
                        if (info != null)
                        {
                            storeId = store.StoreId;
                        }

                        break;
                    }
                }
            }

            if (info == null)
            {
                return null;
            }

            storeId ??= info.StoreId;

            // An empty list can also mean that the attachments could not be read. Only a repeat uses this list, and
            // with a name missing it leaves that file out, which the answer shows; the other mistake would be a file
            // attached twice without a word.
            IReadOnlyList<string> attachmentNames = attachmentPaths.Count == 0
                ? Array.Empty<string>()
                : session.SnapshotAttachmentsById(info.EntryId, storeId)
                    .Select(a => a.FileName ?? string.Empty)
                    .ToList();

            return new ComDraftUpdateResume(
                attachmentNames,
                subject == null ? null : info.ConversationIndex,
                subject == null ? null : info.ConversationTopic);
        }

        /// <summary>
        /// Writes down a change of which nobody can say what was done, and makes the message for it. The line in the
        /// log for a change is written after it, so without this one a change that was cut off would leave no trace.
        /// That the log cannot be written does not take the place of the message.
        /// </summary>
        private string AuditUpdateOutcomeUnknown(string intentKey, string entryId, string? hitId, bool wasResume, Exception cause)
        {
            bool resumable = _updateIntents.Resume(intentKey, entryId) != null;
            try
            {
                Audit.AuditLog.Append(
                    "update_draft_outcome_unknown",
                    ("entryId", entryId),
                    ("hitId", hitId),
                    ("resumable", resumable ? "true" : "false"),
                    ("wasResume", wasResume ? "true" : null),
                    ("reason", cause.GetType().Name));
            }
            catch (InvalidOperationException)
            {
                // outlook_health reports a log that cannot be written.
            }

            return DescribeUpdateOutcomeUnknown(cause.Message, resumable);
        }

        /// <summary>
        /// What a caller is told when a change did not answer. With <paramref name="resumable"/> the same call again is
        /// what helps: it finishes the first one, and no file is attached twice. Without it, the caller has to look at
        /// the draft first.
        /// </summary>
        public static string DescribeUpdateOutcomeUnknown(string causeMessage, bool resumable)
        {
            string opening = "The update did not answer, so WHETHER IT WAS APPLIED IS UNKNOWN: some of its steps may be done and others "
                + "not. ";
            string remedy = resumable
                ? "RE-ISSUE THIS EXACT CALL, same id and same arguments: it FINISHES what the first one started, and a file that is "
                + "attached already is not attached twice. With any other argument it is a NEW update, so read the draft first if you "
                + "want something else. "
                : "Do NOT simply retry it: read the draft, and decide by what it holds now. ";

            return opening + remedy + "(Underlying failure: " + causeMessage + ")";
        }

        /// <summary>
        /// Throws away a draft that this server made or changed last. It moves to Deleted Items, as with the Delete key
        /// in Outlook. It has to stand in a Drafts folder and not be sent. Nothing is deleted for good, and nothing in
        /// Deleted Items is touched. Every refusal is told and written to the audit log.
        /// </summary>
        public DiscardDraftOutcome DiscardDraft(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException(
                    "id is required (the entryId a draft tool returned for a draft created or revised in THIS session).", nameof(id));
            }

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);

            // Only drafts of this server process, checked before Outlook is asked. The id as given counts as well as
            // the EntryID, so the id of a hit for such a draft works too.
            if (!_draftRegistry.Contains(entryId) && !_draftRegistry.Contains(id))
            {
                throw RefuseDraft(
                    "not_created_by_this_server",
                    "discard_draft",
                    entryId,
                    "This draft was not made or revised by this server session, so discard_draft cannot throw it away. It takes only a "
                    + "draft that a draft tool returned in THIS session: not another draft of the user's, no received or sent mail, and "
                    + "no draft of an earlier session. Ask the user to delete it in Outlook.");
            }

            ComDraftDiscardResult discarded = _gateway.Run(s =>
            {
                string? error = null;
                ComDraftDiscardResult? r = s.TryDiscardDraft(entryId, storeId, out error);
                if (ShouldSearchOtherStores(storeId, r != null, error))
                {
                    // Only while the draft does not open. A mailbox that opened it and refused has answered.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        r = s.TryDiscardDraft(entryId, store.StoreId, out error);
                        if (!KeepSearchingStores(r != null, error))
                        {
                            break;
                        }
                    }
                }

                return r ?? throw BuildDraftRefusal("discard_draft", error, entryId);
            });

            AuditDiscard(discarded, hitId);
            _draftRegistry.Forget(entryId);

            // The draft is in Deleted Items under another EntryID, so a record of a change to it can finish nothing.
            _updateIntents.Forget(entryId);
            _draftRegistry.Register(discarded.NewEntryId);
            return new DiscardDraftOutcome
            {
                Status = "discarded",
                Discarded = true,
                Id = hitId,
                EntryId = discarded.OldEntryId,
                NewEntryId = discarded.NewEntryId,
                Store = discarded.StoreDisplayName,
                FromFolder = discarded.FromFolder,
                FromFolderId = OutlookIds.FolderIdFromEntryId(discarded.FromFolderEntryId),
                ToFolder = discarded.ToFolder,
                Subject = discarded.Subject,
                Advice = discarded.NewEntryId != null && discarded.FromFolderEntryId != null
                    ? "Soft delete only - the draft is in " + (discarded.ToFolder ?? "Deleted Items")
                        + " and can be restored with move_mail using newEntryId and folder_id='"
                        + OutlookIds.FolderIdFromEntryId(discarded.FromFolderEntryId) + "'."
                    : "Soft delete only - the draft was moved to " + (discarded.ToFolder ?? "Deleted Items")
                        + " and can be restored from there in Outlook.",
            };
        }

        /// <summary>
        /// The refusal of a discard that failed before the delete was given to Outlook: the draft is still there.
        /// <see cref="ComFailureRefusal"/> cannot say that, because it also stands for a delete that failed.
        /// </summary>
        public const string DiscardNotStartedRefusal = "outlook_failed_before_delete";

        /// <summary>
        /// What discard_draft answers when Outlook failed while the draft, its folder or its mailbox was read, before
        /// the delete.
        /// </summary>
        public static string DescribeDiscardNotStarted(string? comError)
        {
            return "Outlook failed while preparing to discard the draft (" + (comError ?? "unknown") + "), BEFORE the "
                + "delete was issued - so the draft was NOT deleted: it is still where it was, unchanged, and there is "
                + "nothing to look for in Deleted Items. Retrying is safe; check outlook_health first if Outlook may be busy.";
        }

        /// <summary>
        /// The refusal for a code that the COM side gives update_draft or discard_draft. Every code that is named here
        /// comes before the first change, so nothing was changed or deleted.
        /// <para>
        /// The last one, for all else, cannot say that. With discard_draft the failure can be that of
        /// <c>MailItem.Delete()</c>, and an error such as RPC_S_CALL_FAILED does not tell whether Outlook has done it.
        /// </para>
        /// </summary>
        private static Exception BuildDraftRefusal(string operation, string? comError, string entryId)
        {
            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotStarted, out string earlyFailure))
            {
                // TryDiscardDraft gives this only before its Delete().
                return RefuseDraft(DiscardNotStartedRefusal, operation, entryId, DescribeDiscardNotStarted(earlyFailure));
            }

            // The code carries the failure of the editor behind it, and the refusal quotes it whole.
            string? refusal = Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NoWordEditor, out _)
                || Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.ActivateFailed, out _)
                ? Com.ComErrorTokens.NoWordEditor
                : comError;
            switch (refusal)
            {
                case "NotAMailItem":
                    return RefuseDraft("not_a_mail_item", operation, entryId,
                        "That id is not a mail item (it may be an appointment, contact or task). "
                        + (operation == "discard_draft" ? "discard_draft" : "update_draft") + " works on mail drafts only.");
                case "AlreadySent":
                    return RefuseDraft("not_an_unsent_draft", operation, entryId,
                        "That item has already been sent, so it is no longer a draft and cannot be "
                        + (operation == "discard_draft" ? "discarded" : "revised")
                        + ". Only saved, UNSENT drafts can be. A sent mail can never be changed or deleted by this server.");
                case Com.ComErrorTokens.OpenWithUnsavedChanges:
                    return RefuseDraft("open_with_unsaved_changes", operation, entryId,
                        "The user has this draft open in Outlook with changes that are not saved: they are working in it. Nothing "
                        + "was deleted. Ask them whether it may go; if so, they save the draft or close its window, and then the call "
                        + "goes through.");
                case "NotInDraftsFolder":
                    return RefuseDraft("not_in_drafts_folder", operation, entryId,
                        "That item does not stand in a Drafts folder, so it is not a draft this server may touch. "
                        + (operation == "discard_draft"
                            ? "Ask the user to delete it in Outlook."
                            : "If it really is an unfinished message, move it to the Drafts folder of its mailbox first, with "
                            + "move_mail, and go on with its newEntryId."));
                case SpecialFolderGuards.ItemFolderUnreadable:
                    return RefuseDraft("item_folder_unreadable", operation, entryId,
                        "Whether that item lives in its mailbox's Drafts folder could not be checked - Outlook did not give the "
                        + "folder it stands in, or one above that - so it was refused, as an item outside Drafts is. Retry when "
                        + "Outlook is responsive (see outlook_health).");
                case SpecialFolderGuards.DraftsFolderUnreadable:
                    return RefuseDraft("drafts_folder_unreadable", operation, entryId,
                        "Whether that item lives in its mailbox's Drafts folder could not be checked - Outlook would not say which "
                        + "folder that is - so it was refused, as an item outside Drafts is. Retry when Outlook is responsive (see "
                        + "outlook_health).");
                case "NoInspector":
                case Com.ComErrorTokens.NoWordEditor:
                    return RefuseDraft("compose_surface_unavailable", operation, entryId,
                        "Outlook would not open the draft's editor (" + comError + "), so the body could not be replaced. The draft is "
                        + "unchanged. Ask the user to close the window that has this draft open and any message Outlook waits on, and "
                        + "call again. outlook_health says whether Outlook answers.");
                case string unmarked when Com.ComErrorTokens.TryRead(unmarked, Com.ComErrorTokens.PartNotInEditor, out string part):
                    return RefuseDraft("compose_surface_unavailable", operation, entryId,
                        "Outlook's editor does not show where the draft's " + part + " begins, so a new text would have taken its place. "
                        + "The draft is unchanged. It can only be changed in Outlook itself: ask the user to do it, or make a new draft.");
                case Com.ComErrorTokens.EditNotKept:
                    return RefuseDraft("edit_not_kept", operation, entryId,
                        "The new text was written in Outlook's editor, but the saved draft, opened again, still holds what it held "
                        + "before. The draft is unchanged. Call again: the next call takes another way into the editor. If it keeps "
                        + "happening, check outlook_health.");
                case "SignatureFileMissing":
                    return RefuseDraft("signature_file_missing", operation, entryId,
                        "The requested signature's file is missing on disk. The draft is unchanged; see list_signatures.");
                case string refused when Com.ComErrorTokens.TryRead(refused, Com.ComErrorTokens.SignatureRefused, out string why):
                    // Before the editor was touched.
                    return RefuseDraft("signature_not_usable", operation, entryId, why + " The draft is unchanged.");
                case string unsaved when Com.ComErrorTokens.TryRead(unsaved, Com.ComErrorTokens.RevisionNotSaved, out string cause):
                    return RefuseDraft("revision_not_applied", operation, entryId, DescribeRevisionNotSaved(cause));
                case "ItemNotFound":
                    return new InvalidOperationException(
                        "The draft could not be opened - it may have been deleted, moved or already sent. "
                        + "Re-check with read, or re-run search for a fresh id.");
                default:
                    // A failure without a name can come in the middle, after the body was saved or an attachment was
                    // taken out. What helps differs: for update_draft the same call again, for discard_draft a look in
                    // Deleted Items.
                    return RefuseDraft(ComFailureRefusal, operation, entryId,
                        operation == "discard_draft"
                            ? "Outlook failed while discarding the draft (" + (comError ?? "unknown")
                                + "). WHETHER THE DRAFT WAS DELETED IS UNKNOWN. LOOK IN DELETED ITEMS for it before you do anything "
                                + "else: if it is there, move_mail can put it back. Check outlook_health too."
                            : "Outlook failed in the middle of the update (" + (comError ?? "unknown")
                                + "). Check outlook_health.");
            }
        }

        /// <summary>What update_draft says when its edit ended before anything was saved.</summary>
        public static string DescribeRevisionNotSaved(string cause)
        {
            string why = (cause ?? string.Empty).Trim().TrimEnd('.');
            return "NOTHING OF THIS CALL WAS SAVED: the draft's text and everything else in the mailbox are as they were. Why: "
                + (why.Length == 0 ? "unknown" : why) + ".";
        }

        /// <summary>
        /// Writes a refusal to the audit log and makes the exception. Whether the draft was left alone is in the reason
        /// (<see cref="BuildDraftRefusal"/>).
        /// </summary>
        private static DraftRefusedException RefuseDraft(string reason, string operation, string? entryId, string message)
        {
            try
            {
                Audit.AuditLog.Append(
                    operation + "_refused",
                    ("entryId", entryId),
                    ("reason", reason));
            }
            catch (InvalidOperationException)
            {
                // Nothing was changed, so the refusal is what the caller has to see, also without its line.
            }

            return new DraftRefusedException(reason, message);
        }

        private static void AuditUpdate(ComDraftUpdateResult updated, ComDraftBody? body, string? hitId, bool resumed)
        {
            try
            {
                Audit.AuditLog.Append(
                    "update_draft",
                    ("entryId", updated.Draft.EntryId),
                    ("hitId", hitId),
                    ("resumed", resumed ? "true" : null),
                    ("store", updated.Draft.StoreDisplayName),
                    ("folder", updated.Draft.ParentFolderName),
                    ("account", updated.Draft.SendUsingAccountSmtp),
                    ("changed", updated.ChangedFields.Count > 0 ? string.Join("+", updated.ChangedFields) : "none"),
                    ("bodyFormat", body?.FormatName),
                    ("bodyPlacement", updated.BodyReplaced ? (updated.BodyPlacedViaWordEditor ? "wordEditor" : "html") : null),
                    ("objectsKept", CountOrNothing(updated.Objects?.Kept.Count ?? 0)),
                    ("objectsRemoved", CountOrNothing(updated.Objects?.Removed.Count ?? 0)),
                    ("signature", updated.SignatureOverrideName),
                    ("signatureRemoved", updated.SignatureOutcome?.Removed?.ToString().ToLowerInvariant()),
                    ("attachmentsAdded", CountOrNothing(updated.AttachmentsAdded.Count)),
                    ("attachmentsRemoved", CountOrNothing(updated.AttachmentsRemoved.Count)),
                    ("attachmentsFailed", CountOrNothing(updated.AttachmentsFailed.Count)),
                    ("attachmentsTotal", updated.Attachments.Count.ToString(CultureInfo.InvariantCulture)),
                    ("recipients", updated.Draft.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("unresolvedRecipients", CountOrNothing(updated.UnresolvedRecipients.Count)),
                    ("conversationTopicPreserved", updated.ConversationTopicPreserved?.ToString().ToLowerInvariant()),
                    ("inlineImagesDropped", updated.InlineImagesDropped > 0
                        ? updated.InlineImagesDropped.ToString(CultureInfo.InvariantCulture)
                        : null),
                    ("displayed", updated.Displayed ? "true" : "false"));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The draft was updated (EntryID " + updated.Draft.EntryId
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }

        private static void AuditDiscard(ComDraftDiscardResult discarded, string? hitId)
        {
            try
            {
                Audit.AuditLog.Append(
                    "discard_draft",
                    ("entryId", discarded.OldEntryId),
                    ("newEntryId", discarded.NewEntryId),
                    ("hitId", hitId),
                    ("store", discarded.StoreDisplayName),
                    ("fromFolder", discarded.FromFolder),
                    ("toFolder", discarded.ToFolder),
                    ("mode", "soft"));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The draft was discarded (EntryID " + discarded.OldEntryId
                    + ", now in " + (discarded.ToFolder ?? "Deleted Items")
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }

        internal UpdateDraftOutcome ToUpdateOutcome(
            ComDraftUpdateResult updated,
            string? hitId,
            ComDraftBody? body,
            IReadOnlyList<string> htmlAdjustments,
            IReadOnlyList<DraftAttachmentFile> files,
            IReadOnlyList<string> requestedRemovals,
            bool resumed)
        {
            IReadOnlyList<RecipientView> recipients = CapRecipients(updated.Draft.Recipients, out int total, out bool truncated);
            IReadOnlyList<string>? unresolved = CapUnresolvedRecipients(
                updated.UnresolvedRecipients, out int unresolvedTotal, out bool unresolvedTruncated);
            IReadOnlyList<AttachmentView> attachmentViews = CapAttachments(
                DraftAttachments.WithFileSizes(VerifiedAttachments(updated.Draft, updated.Attachments), files), out int _, out bool _);
            IReadOnlyList<string> notRemoved = requestedRemovals
                .Where(n => !updated.AttachmentsRemoved.Any(r => string.Equals(r, n, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            IReadOnlyList<string> kept = notRemoved
                .Where(n => updated.AttachmentsFailed.Contains(n, StringComparer.OrdinalIgnoreCase)
                    && updated.Attachments.Any(a => string.Equals(a.FileName, n, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            IReadOnlyList<string> notFound = notRemoved.Except(kept).ToList();

            return new UpdateDraftOutcome
            {
                Status = "updated",
                Resumed = resumed ? true : (bool?)null,
                ResumedAdvice = resumed ? ResumedUpdateAdvice : null,
                Id = hitId,
                EntryId = updated.Draft.EntryId,
                Store = updated.Draft.StoreDisplayName,
                Folder = updated.Draft.ParentFolderName,
                Account = updated.Draft.SendUsingAccountSmtp,
                Subject = updated.Draft.Subject,
                Changed = updated.ChangedFields.Count > 0 ? updated.ChangedFields : null,
                Displayed = updated.Displayed,
                ConversationId = updated.Draft.ConversationId,
                Recipients = recipients,
                RecipientsTruncated = truncated || !updated.Draft.RecipientsComplete ? true : (bool?)null,
                RecipientsTotal = truncated ? total : (int?)null,
                UnresolvedRecipients = unresolved,
                UnresolvedRecipientsTruncated = unresolvedTruncated ? true : (bool?)null,
                UnresolvedRecipientsTotal = unresolvedTruncated ? unresolvedTotal : (int?)null,
                UnresolvedRecipientsAdvice = DescribeUnresolvedRecipientCap(unresolvedTotal, unresolvedTruncated),
                ConversationTopicPreserved = updated.ConversationTopicPreserved,
                Importance = ImportanceName(updated.Draft.Importance) is string name && name != "normal" ? name : null,
                ReadReceiptRequested = updated.Draft.ReadReceiptRequested ? true : (bool?)null,
                Signature = updated.SignatureOverrideName,
                SignatureApplied = updated.SignatureOverrideName != null && updated.SignatureOutcome?.Removed == null
                    ? updated.SignatureOverrideApplied
                    : (bool?)null,
                SignatureRemoved = updated.SignatureOutcome?.Removed,
                SignatureReason = updated.SignatureOutcome?.Reason,
                SignatureSuggestion = updated.SignatureOutcome?.Suggestion,
                BodyFormat = body?.FormatName,
                BodyPlacement = updated.BodyReplaced ? (updated.BodyPlacedViaWordEditor ? "wordEditor" : "html") : null,
                HtmlAdjustments = htmlAdjustments.Count > 0 ? htmlAdjustments : null,
                ObjectsKept = updated.Objects is { Kept: { Count: > 0 } stayed } ? stayed : null,
                ObjectsRemoved = updated.Objects is { Removed: { Count: > 0 } gone } ? gone : null,
                ObjectsAdvice = DescribeObjects(updated.Objects),
                Attachments = attachmentViews.Count > 0 ? attachmentViews : null,
                AttachmentsTotalBytes = attachmentViews.Count > 0 ? attachmentViews.Sum(a => a.SizeBytes ?? 0) : (long?)null,
                AttachmentsAdded = updated.AttachmentsAdded.Count > 0 ? updated.AttachmentsAdded : null,
                AttachmentsRemoved = updated.AttachmentsRemoved.Count > 0 ? updated.AttachmentsRemoved : null,
                AttachmentsNotFound = notFound.Count > 0 ? notFound : null,
                AttachmentsFailed = updated.AttachmentsFailed.Count > 0 ? updated.AttachmentsFailed : null,
                AttachmentsKept = kept.Count > 0 ? kept : null,
                InlineImagesDropped = updated.InlineImagesDropped > 0 ? updated.InlineImagesDropped : (int?)null,
                InlineImagesAdvice = updated.InlineImagesDropped > 0 ? InlineImagesDroppedAdvice : null,
            };
        }

        /// <summary>
        /// What a caller is told about the pictures, tables and other objects its update left in the draft: that they
        /// are there on purpose, how to take one out, and which of its markers did nothing. Null when there is nothing
        /// to say.
        /// </summary>
        public static string? DescribeObjects(DraftWriteReport? objects)
        {
            if (objects == null || objects.Kept.Count + objects.OutOfOrder.Count + objects.UnknownTokens.Count == 0)
            {
                return null;
            }

            List<string> advice = new List<string>();
            if (objects.Kept.Count > 0)
            {
                advice.Add("The draft still holds what objectsKept lists: update_draft never takes out something it did not put in "
                    + "itself. If your new body takes the place of one of them, or the user wants it gone, call update_draft with "
                    + "remove_objects and its marker.");
            }

            if (objects.OutOfOrder.Count > 0)
            {
                advice.Add("The text around " + string.Join(", ", objects.OutOfOrder.Select(n => "number " + n.ToString(CultureInfo.InvariantCulture)))
                    + " is not where your body put it: an object is not moved, and above a table at the top of the draft there may be "
                    + "no room for text.");
            }

            if (objects.UnknownTokens.Count > 0)
            {
                advice.Add("These markers name nothing in the draft, or one thing twice, and were left out of the text: "
                    + string.Join(", ", objects.UnknownTokens) + ".");
            }

            return string.Join(" ", advice);
        }

        /// <summary>
        /// What is told when this call finished an earlier one. Then "changed" lists how the draft is now, and not only
        /// what this call wrote itself.
        /// </summary>
        internal const string ResumedUpdateAdvice =
            "This call FINISHED an earlier update_draft that never answered. The draft is now as that call asked for: nothing was "
            + "applied twice, no file was attached twice, and it is still in its conversation.";

        /// <summary>
        /// What helps when a change lost a picture in the text: with <c>signature</c> given, the file of the signature
        /// is put in again, and its pictures are embedded with it.
        /// </summary>
        internal const string InlineImagesDroppedAdvice =
            "The draft lost pictures in the text with this update. Mostly they belong to the signature: call update_draft again with "
            + "signature set, and it is put in anew with its pictures. A picture the user pasted does not come back that way: tell the "
            + "user, who has to paste it again.";

        /// <summary>
        /// How much of the text a preview shows: enough for a mail, not for a whole conversation. An answer with less
        /// than all says so, and read gives the rest.
        /// </summary>
        public const int SendPreviewBodyChars = 4_000;

        /// <summary>What a preview tells the AI. It names no way around the question to the user.</summary>
        public const string SendPreviewWarning =
            "NOT SENT. Unless the user has already told you to send without asking, show them the recipients, the subject "
            + "and the text below, ask whether to send it, and wait for the answer. Then call send again with this id and "
            + "confirm_token. It has no time limit, fits the draft as it is now, and works once.";

        /// <summary>What a preview adds when its text was cut.</summary>
        public const string SendPreviewBodyCutNote =
            " The text below is only the start of the mail (bodyTotalChars is its length): read the draft for the rest.";

        /// <summary>What a call gets whose code was for this draft before it changed.</summary>
        internal const string DraftChangedSinceCodeMessage =
            "The draft has changed since this confirm_token was given, so it no longer fits. Nothing was sent. Call send "
            + "with only the id: that shows the mail as it is now, with a new confirm_token.";

        /// <summary>What a call gets whose code was not for this draft.</summary>
        internal const string WrongConfirmCodeMessage =
            "This confirm_token was not given for this draft. Nothing was sent. Call send with only the id: that shows the "
            + "mail with the confirm_token that fits it.";

        /// <summary>
        /// Sends a saved draft that was not sent yet.
        /// <para>
        /// Without <paramref name="confirmToken"/> and <paramref name="userDirection"/> nothing is sent. The answer
        /// shows the recipients, the subject, the text and the attachments, with the code that sends them
        /// (<see cref="SendApproval"/>). The code fits for as long as the draft is unchanged.
        /// </para>
        /// <para>
        /// With <paramref name="userDirection"/>, the user's own words to send without asking, one call sends, and the
        /// words go into the audit log. A code beside them that does not fit is set aside and not refused
        /// (<c>confirmTokenIgnored</c>).
        /// </para>
        /// <para>
        /// Either way the account that sends is the one whose mailbox holds the draft, set and read back right before
        /// <c>Send()</c>. The content is compared again in that same call to Outlook. An item that reads as sent is
        /// never sent, and <c>send_started</c> is written before Outlook is asked. So a call that is repeated after an
        /// answer was lost never sends twice. Refusals come as <see cref="SendRefusedException"/>.
        /// </para>
        /// <para>
        /// A draft in Deleted Items was thrown away once. The preview says so, and who did it. A call with the user's
        /// words is held back once (<see cref="HeldBackOnce"/>), so that the AI finds out why, and goes through with
        /// <paramref name="heldBackCode"/> from that answer. A confirm code that fits needs no other: its preview said
        /// the same, and the user said yes after it. The preview does not give the held-back code, which would be a way
        /// past its own question.
        /// </para>
        /// </summary>
        public SendOutcome Send(
            string id, string? confirmToken = null, string? sentOnBehalfOf = null, string? userDirection = null, string? heldBackCode = null)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException(
                    "id is required (the draft EntryID returned by a draft tool, or a hit id of a saved unsent draft).", nameof(id));
            }

            sentOnBehalfOf = string.IsNullOrWhiteSpace(sentOnBehalfOf) ? null : sentOnBehalfOf!.Trim();
            string? code = string.IsNullOrWhiteSpace(confirmToken) ? null : confirmToken!.Trim();
            string? direction = SendApproval.NormaliseUserDirection(userDirection);

            (string entryId, string? storeId, string? _, long _, string? hitId) = ResolveToEntryId(id);

            // The state of the draft that is sent or shown.
            string? openError = null;
            string? windowNotSaved = null;
            bool heldUnsaved = false;
            ComSendableDraftState? found = _gateway.Run(s =>
            {
                string? error = null;
                ComSendableDraftState? st = s.TryGetSendableDraftState(entryId, storeId, out error);
                if (ShouldSearchOtherStores(storeId, st != null, error))
                {
                    // Only while the draft does not open. "Not a mail item" is about the draft that was found, and
                    // another mailbox would put "not found" in its place.
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        st = s.TryGetSendableDraftState(entryId, store.StoreId, out error);
                        if (!KeepSearchingStores(st != null, error))
                        {
                            break;
                        }
                    }
                }

                openError = error;
                if (st == null || st.IsSent || !s.TrySaveOpenDraft(st.EntryId, st.StoreId, out windowNotSaved))
                {
                    return st;
                }

                // The user had unsaved changes in the window of this draft. They are saved now, so what is shown and
                // sent is what stands there. That it differs from what was saved cannot be found out: Outlook LTSC 2024
                // gives the text of the window also for the draft opened by its id.
                heldUnsaved = true;
                AuditSavedWindow(st);
                return s.TryGetSendableDraftState(st.EntryId, st.StoreId, out openError);
            });

            // Before anything else decides: a draft with a "send" line went out, whatever the item reads as now. So a
            // repeat cannot send it again, not even before Outlook marks it as submitted. On Exchange the EntryID of a
            // sent draft no longer opens at all.
            SendHistoryEntry? earlier = _sendHistory.Latest(found?.EntryId ?? entryId);
            if (earlier != null && earlier.WasSent)
            {
                return AlreadySent(found?.EntryId ?? entryId, found?.StoreDisplayName, found?.ResolvedAccountSmtp, found, hitId, earlier);
            }

            if (found == null)
            {
                if (earlier != null && string.Equals(openError, ItemNotFoundToken, StringComparison.Ordinal))
                {
                    AuditSendNotDone(entryId, null, null, hitId, "earlier_send_unconfirmed");
                    throw new OperationOutcomeException(Com.MutationOutcome.Unchanged, DescribeEarlierSendUnconfirmed(earlier));
                }

                throw new InvalidOperationException(
                    "The draft could not be opened (" + (openError ?? "unknown")
                    + "). It may have been deleted, moved, or already sent - re-check with read or re-run search.");
            }

            ComSendableDraftState state = found;
            if (state.IsSent)
            {
                // When an earlier call gave this draft to Outlook, that is the mail the caller asks about, and it went
                // once.
                if (earlier != null)
                {
                    return AlreadySent(state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp, state, hitId, earlier);
                }

                throw RefuseSend("not_an_unsent_draft", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                    "This item has already been sent, is waiting in the Outbox, or is not a saved draft. Only saved, unsent "
                    + "drafts can be sent.");
            }

            if (state.ResolvedAccountSmtp == null)
            {
                throw RefuseSend("no_sending_account", state.EntryId, state.StoreDisplayName, null,
                    "No profile account delivers into the store holding this draft ('" + (state.StoreDisplayName ?? "unknown")
                    + "'), so there is no account to send it from. Nothing was sent. Make the mail anew with new_draft, in an account "
                    + "from list_accounts.");
            }

            if (windowNotSaved != null)
            {
                throw RefuseUnsavedWindow(windowNotSaved, state, sendStarted: false);
            }

            string? unread = state.UnreadPart();
            if (unread != null)
            {
                throw RefuseUnreadDraft(unread, state, sendStarted: false);
            }

            string contentHash = SendContentHash.Compute(
                state.Subject, state.Recipients, state.BodyText, sentOnBehalfOf, state.Attachments, state.BodyHtmlDigest);

            string? thrownAway = state.InDeletedItems ? DescribeDraftInDeletedItems(state) : null;
            if (code == null && direction == null)
            {
                return PreviewSend(state, contentHash, hitId, sentOnBehalfOf, thrownAway, heldUnsaved);
            }

            // A code that does not fit refuses the call only when it comes alone. With the user's words beside it, they
            // decide: the draft is sent as it is now, and both lines in the audit log say why the code was set aside.
            string? codeSetAside = null;
            if (code != null)
            {
                SendCodeFit fit = SendApproval.Check(code, state.EntryId, contentHash);
                if (fit != SendCodeFit.Fits)
                {
                    string reason = fit == SendCodeFit.DraftChanged ? "draft_changed" : "wrong_confirm_token";
                    if (direction == null)
                    {
                        throw RefuseSend(
                            reason, state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                            fit == SendCodeFit.DraftChanged ? DraftChangedSinceCodeMessage : WrongConfirmCodeMessage);
                    }

                    codeSetAside = reason;
                }
            }

            bool codeApproved = code != null && codeSetAside == null;
            string heldBackAs = HeldBackAs(state, contentHash);
            using HeldBackOnce.Attempt attempt = _heldBack.Begin(heldBackCode);
            if (thrownAway != null && !codeApproved && attempt.HoldBack(heldBackAs) is string codeNeeded)
            {
                try
                {
                    Audit.AuditLog.Append(
                        "send_held_back",
                        ("entryId", state.EntryId),
                        ("store", state.StoreDisplayName),
                        ("account", state.ResolvedAccountSmtp),
                        ("reason", "in_deleted_items"),
                        ("hitId", hitId),
                        ("userDirection", direction));
                }
                catch (InvalidOperationException)
                {
                    // Nothing was sent, and the code to go on with is in this answer alone, so the answer has to come
                    // through.
                }

                throw new HeldBackException(
                    "the mail was not sent, because the draft " + thrownAway + " Find out why it was thrown away, and ask "
                    + "the user if their words do not clearly mean this mail.", codeNeeded);
            }

            string approvedBy = codeApproved && direction != null ? "confirm_token+user_direction"
                : codeApproved ? "confirm_token"
                : "user_direction";
            AuditSendStarted(state, hitId, sentOnBehalfOf, approvedBy, direction, codeSetAside);

            // One call to Outlook: compare the content, set and check the account, send.
            string? sendError = null;
            ComSendResult? sent;
            try
            {
                sent = _gateway.Run(s => s.TrySendDraft(state.EntryId, state.StoreId, contentHash, sentOnBehalfOf, out sendError));
            }
            catch (Exception ex) when (IsSendRoundTripFailure(ex))
            {
                // The deadline can end the COM host after Outlook took the mail and before the answer came. A host that
                // dies, or an answer that cannot be read, leaves the same doubt.
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unknown, AuditSendOutcomeUnknown(state, hitId, ex.GetType().Name, ex.Message), ex);
            }
            catch (Exception)
            {
                // It failed before Outlook was asked. Nothing was sent, and this line says so, so that a later call
                // does not read the start above as a mail that may be on its way.
                AuditSendNotDone(
                    state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp, hitId, "send_not_dispatched", sendStarted: true);
                throw;
            }

            if (sent == null)
            {
                throw MapSendFailure(sendError, state, hitId);
            }

            attempt.WentThrough(heldBackAs);
            AuditSend(sent, hitId, approvedBy, direction, codeSetAside);
            IReadOnlyList<RecipientView> sentRecipients = CapRecipients(sent.Recipients, out int sentTotal, out bool sentTruncated);
            return new SendOutcome
            {
                Status = "sent",
                Sent = true,
                Warning = heldUnsaved ? WindowHeldChanges + "The mail went out with those changes: tell the user." : null,
                Id = hitId,
                EntryId = sent.EntryIdAtSend,
                Store = sent.StoreDisplayName,
                Account = sent.AccountSmtp,
                AccountVerified = true,
                SentOnBehalfOf = sent.SentOnBehalfOfName,
                Subject = sent.Subject,
                Recipients = sentRecipients,
                RecipientsTruncated = sentTruncated ? true : (bool?)null,
                RecipientsTotal = sentTruncated ? sentTotal : (int?)null,
                UserDirection = direction,
                ConfirmTokenIgnored = codeSetAside,
            };
        }

        /// <summary>
        /// What a caller is told when a send was given to Outlook and no answer came back. It says to call with the
        /// same id, which never sends twice, and never to write the mail again, which would.
        /// </summary>
        public static string DescribeSendOutcomeUnknown(string causeMessage)
        {
            return "WHETHER THE MAIL WAS SENT IS UNKNOWN: the send was handed to Outlook and its answer never came back. "
                + "It may have gone out, or MAY BE SITTING IN THE OUTBOX and go out when Outlook next runs. Call send again "
                + "with the SAME id: if the mail went out, or is in the Outbox, that call says so and sends nothing; if the "
                + "draft is still unsent, it sends it, once. If that call cannot tell either, look in Sent Items and the "
                + "Outbox. Never write the mail again as a new draft. (Underlying failure: " + causeMessage + ")";
        }

        /// <summary>
        /// What a caller is told when Outlook answered <c>Send()</c> with an error and the draft still reads as not
        /// sent. It names the causes that can stop a mail the user asked for.
        /// </summary>
        public static string DescribeRefusedSendCall(string failure)
        {
            return "Outlook refused to send the mail (" + failure + "). The draft still reads as unsent - neither sent nor "
                + "waiting in the Outbox - so the mail most probably did not go out, though that is not certain. The usual "
                + "causes: a recipient Outlook cannot resolve to an address; Outlook's own warning that a program is trying "
                + "to send mail, denied or left unanswered at this PC; or another add-in that stops the send. Tell the user, "
                + "fix what you can, and then call send again with the SAME id: if the mail did go out, that call says so "
                + "and sends nothing. Do not write the mail again.";
        }

        /// <summary>
        /// What a repeated call is told when the draft is gone and an earlier send of it never got its answer.
        /// </summary>
        public static string DescribeEarlierSendUnconfirmed(SendHistoryEntry earlier)
        {
            if (earlier == null)
            {
                throw new ArgumentNullException(nameof(earlier));
            }

            return "Nothing was sent by this call. An earlier send call handed this draft to Outlook at "
                + UtcText(earlier.TimestampUtc)
                + " and its answer never came back, and the draft can no longer be found, as happens to a draft once "
                + "it is sent: the mail very probably went out. Look for it in Sent Items and the Outbox (search) and tell "
                + "the user what you find. Do not write or send the mail again.";
        }

        /// <summary>
        /// Whether after this failure of the one call that sends nobody knows if the mail went. Left out is what is
        /// decided before that call reaches Outlook: an update of OutlookAI, Outlook not ready
        /// (<see cref="OutlookNotReadyException"/>), a refusal, a client that gave up.
        /// </summary>
        private static bool IsSendRoundTripFailure(Exception ex)
        {
            return !(ex is OperationCanceledException
                || ex is OutlookUnavailableException
                || ex is OutlookNotReadyException
                || ex is SendRefusedException
                || SaysNothingChanged(ex)
                || ex is ArgumentException);
        }

        /// <summary>Where a draft in Deleted Items lies and who put it there, as far as the audit log knows.</summary>
        private string DescribeDraftInDeletedItems(ComSendableDraftState state)
        {
            string who = !_sendHistory.TryFindDiscard(state.EntryId, out DateTime? discardedUtc) ? "."
                : discardedUtc is DateTime at ? ": discard_draft put it there at " + UtcText(at) + "."
                : ", and OutlookAI has no record of putting it there: most probably the user or another program did.";
            return "lies in Deleted Items (folder '" + (state.ParentFolderName ?? "unknown") + "')" + who;
        }

        /// <summary>
        /// What <see cref="HeldBackOnce"/> knows a send by: the draft and its content. The user's words are not part of
        /// it, so the same code also goes with new words.
        /// </summary>
        private static string HeldBackAs(ComSendableDraftState state, string contentHash) => "send " + state.EntryId + " " + contentHash;

        private SendOutcome PreviewSend(
            ComSendableDraftState state, string contentHash, string? hitId, string? sentOnBehalfOf, string? thrownAway, bool heldUnsaved)
        {
            string code = SendApproval.CodeFor(state.EntryId, contentHash);
            try
            {
                Audit.AuditLog.Append(
                    "send_token_issued",
                    ("entryId", state.EntryId),
                    ("store", state.StoreDisplayName),
                    ("account", state.ResolvedAccountSmtp),
                    ("recipients", state.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("onBehalfOf", sentOnBehalfOf),
                    ("token", code));
            }
            catch (InvalidOperationException ex)
            {
                // No code is given that the log does not have.
                throw new InvalidOperationException(
                    "The send confirmation code could not be audit-logged and was NOT given: " + ex.Message, ex);
            }

            string text = state.BodyText ?? string.Empty;
            (int _, string window, bool cut) = ComputeBodyWindow(text, 0, SendPreviewBodyChars);
            IReadOnlyList<AttachmentView> attachments = CapAttachments(state.Attachments, out int attachmentTotal, out bool attachmentsCut);
            string warning = cut ? SendPreviewWarning + SendPreviewBodyCutNote : SendPreviewWarning;
            if (heldUnsaved)
            {
                warning += " " + WindowHeldChanges + "This is the mail with those changes: say so when you ask.";
            }

            if (thrownAway != null)
            {
                warning += " This draft " + thrownAway + " Find out why it was thrown away, and tell the user when you ask.";
            }

            return new SendOutcome
            {
                Status = "confirmation_required",
                Sent = false,
                Warning = warning,
                ConfirmToken = code,
                Id = hitId,
                EntryId = state.EntryId,
                Store = state.StoreDisplayName,
                Folder = state.ParentFolderName,
                Account = state.ResolvedAccountSmtp,
                SentOnBehalfOf = sentOnBehalfOf,
                Subject = state.Subject,
                Recipients = CapRecipients(state.Recipients, out int total, out bool truncated),
                RecipientsTruncated = truncated ? true : (bool?)null,
                RecipientsTotal = truncated ? total : (int?)null,
                Body = window,
                BodyTotalChars = text.Length,
                BodyTruncated = cut ? true : (bool?)null,
                Attachments = attachments.Count > 0 ? attachments : null,
                AttachmentsTruncated = attachmentsCut ? true : (bool?)null,
                AttachmentsTotal = attachmentsCut ? attachmentTotal : (int?)null,
            };
        }

        private static string UtcText(DateTime utc) => utc.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " UTC";

        /// <summary>
        /// The answer to a call for a draft that an earlier one sent: when it went, as the audit log has it. Nothing is
        /// sent, so the call does not fail when its own line cannot be written.
        /// </summary>
        private static SendOutcome AlreadySent(
            string entryId, string? store, string? account, ComSendableDraftState? state, string? hitId, SendHistoryEntry earlier)
        {
            AuditSendNotDone(entryId, store, account, hitId, "already_sent");
            int total = 0;
            bool truncated = false;
            string when = UtcText(earlier.TimestampUtc);
            return new SendOutcome
            {
                Status = "already_sent",
                Sent = true,
                Warning = earlier.WasSent
                    ? "ALREADY SENT: this draft went out at " + when + ", by an earlier send call. Nothing was sent by this "
                        + "call. Do not write or send the mail again."
                    : "ALREADY SENT: an earlier send call handed this draft to Outlook at " + when + ", and it now reads as "
                        + "sent or waiting in the Outbox. Nothing was sent by this call. Do not write or send the mail again.",
                Id = hitId,
                EntryId = entryId,
                Store = store,
                Account = account,
                Subject = state?.Subject,
                Recipients = state == null ? null : CapRecipients(state.Recipients, out total, out truncated),
                RecipientsTruncated = truncated || state?.RecipientsComplete == false ? true : (bool?)null,
                RecipientsTotal = truncated ? total : (int?)null,
                SentAtUtc = earlier.WasSent ? earlier.TimestampUtc : (DateTime?)null,
            };
        }

        /// <summary>
        /// Writes a refusal to the audit log and makes the exception. Nothing was sent. <paramref name="sendStarted"/>
        /// is for a refusal after <c>send_started</c>: the send was stopped before Outlook was asked, and
        /// <see cref="SendHistory"/> reads it as the end of that start.
        /// </summary>
        private static SendRefusedException RefuseSend(
            string reason, string? entryId, string? store, string? account, string message, bool sendStarted = false)
        {
            AuditSendNotDone(entryId, store, account, hitId: null, reason, sendStarted);
            return new SendRefusedException(reason, message);
        }

        /// <summary>
        /// The refusal of a draft Outlook did not give whole, in the preview and at the send itself: the user's yes, or
        /// words given up front, cannot cover a recipient, a file or a text that was not read.
        /// </summary>
        private static SendRefusedException RefuseUnreadDraft(string unread, ComSendableDraftState state, bool sendStarted)
        {
            return RefuseSend("draft_not_read_whole", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                "Outlook did not give " + unread + " of this draft, so nothing was sent: call send again, or have the user "
                + "look at the draft in Outlook.",
                sendStarted);
        }

        /// <summary>
        /// What the preview and the answer of a send say when the window of the draft had unsaved changes, by the user
        /// or by the pane beside it.
        /// </summary>
        internal const string WindowHeldChanges =
            "The user has this draft open in Outlook with changes that were not saved, so they were saved first. ";

        /// <summary>
        /// The line for a draft that was saved in the user's window before it was shown or sent. Without it the call
        /// goes on.
        /// </summary>
        private static void AuditSavedWindow(ComSendableDraftState state)
        {
            try
            {
                Audit.AuditLog.Append("draft_window_saved", ("entryId", state.EntryId), ("store", state.StoreDisplayName));
            }
            catch (InvalidOperationException)
            {
                // The send writes lines of its own and stops when it cannot.
            }
        }

        /// <summary>
        /// The refusal when Outlook would not save what the window of the draft holds: the stored text is not the one
        /// the user sees.
        /// </summary>
        private static SendRefusedException RefuseUnsavedWindow(string reason, ComSendableDraftState state, bool sendStarted)
        {
            return RefuseSend("open_window_not_saved", state.EntryId, state.StoreDisplayName, state.ResolvedAccountSmtp,
                "The user has this draft open in Outlook with changes that are not saved, and Outlook would not save them ("
                + reason + "). What would go out is not what they see, so nothing was sent. Ask them to save the draft with "
                + "Ctrl+S, or to close its window, and then call send again.",
                sendStarted);
        }

        /// <summary>
        /// The line for a call that sent nothing. That it cannot be written does not fail the call.
        /// <paramref name="sendStarted"/> as for <see cref="RefuseSend"/>.
        /// </summary>
        private static void AuditSendNotDone(
            string? entryId, string? store, string? account, string? hitId, string reason, bool sendStarted = false)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.Refused,
                    ("entryId", entryId),
                    ("store", store),
                    ("account", account),
                    ("reason", reason),
                    ("hitId", hitId),
                    (SendHistory.SendStartedField, sendStarted ? "true" : null));
            }
            catch (InvalidOperationException)
            {
                // That nothing was sent is true also without this line. outlook_health reports a log that cannot be
                // written, and the next send refuses on it.
            }
        }

        /// <summary>
        /// The line before Outlook is asked to send; without it nothing is sent. It says how the send was approved, by
        /// the code, the user's words or both, and holds the words. A repeated call reads it when the answer to this
        /// one was lost. <paramref name="codeSetAside"/> is why a code beside the words did not fit
        /// (<c>draft_changed</c> or <c>wrong_confirm_token</c>), written as <c>confirmTokenIgnored</c>; null when there
        /// was none or it fitted.
        /// </summary>
        private static void AuditSendStarted(
            ComSendableDraftState state, string? hitId, string? sentOnBehalfOf, string approvedBy, string? direction,
            string? codeSetAside)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.Started,
                    ("entryId", state.EntryId),
                    ("store", state.StoreDisplayName),
                    ("account", state.ResolvedAccountSmtp),
                    ("recipients", state.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("onBehalfOf", sentOnBehalfOf),
                    ("approvedBy", approvedBy),
                    ("confirmTokenIgnored", codeSetAside),
                    ("userDirection", direction),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The send could not be audit-logged, so it was not started: " + ex.Message + " Nothing was sent. "
                    + "outlook_health shows the audit log's state.",
                    ex);
            }
        }

        private static Exception MapSendFailure(string? sendError, ComSendableDraftState state, string? hitId)
        {
            string entryId = state.EntryId;
            string? store = state.StoreDisplayName;
            string? account = state.ResolvedAccountSmtp;
            if (sendError != null && sendError.StartsWith(OutlookComSession.DraftNotReadWholePrefix, StringComparison.Ordinal))
            {
                return RefuseUnreadDraft(sendError.Substring(OutlookComSession.DraftNotReadWholePrefix.Length), state, sendStarted: true);
            }

            if (Com.ComErrorTokens.TryRead(sendError, Com.ComErrorTokens.OpenWindowNotSaved, out string notSaved))
            {
                return RefuseUnsavedWindow(notSaved, state, sendStarted: true);
            }

            if (sendError == "ContentChangedSinceToken")
            {
                return RefuseSend("draft_changed", entryId, store, account,
                    "The draft changed while it was being sent, so the send was stopped before Outlook was asked. Nothing was "
                    + "sent. Call send with only the id: that shows the mail as it is now.",
                    sendStarted: true);
            }

            if (sendError == "AlreadySent" || sendError == "NotAMailItem")
            {
                return RefuseSend("not_an_unsent_draft", entryId, store, account,
                    "The item is no longer a saved, unsent draft: it has been sent, is waiting in the Outbox, or is not a "
                    + "mail. Nothing was sent by this call.",
                    sendStarted: true);
            }

            if (sendError == "NoSendingAccountForStore")
            {
                return RefuseSend("no_sending_account", entryId, store, null,
                    "No profile account delivers into the store holding this draft, so there is no account to send it from. Nothing was "
                        + "sent. Make the mail anew with new_draft, in an account from list_accounts.",
                    sendStarted: true);
            }

            if (sendError == "SendIdentityVerificationFailed")
            {
                // The account is written to the draft before it is read back, and nothing puts the old one back. So the
                // draft can be changed although nothing was sent.
                return RefuseSend("identity_verification_failed", entryId, store, account,
                    "Outlook did not take over the account this draft has to go out from, so the send was stopped before it could leave "
                    + "from another one. Nothing was sent. This attempt may have CHANGED the account the draft is sent from: open it "
                    + "with open_in_outlook and ask the user to check From before you do anything else with it.",
                    sendStarted: true);
            }

            if (sendError != null && sendError.StartsWith(OutlookComSession.SendCallFailedDraftUnsentPrefix, StringComparison.Ordinal))
            {
                // Outlook gave an error and the draft reads as not sent. That is how a refused send looks, but it is no
                // proof. The same id again settles it.
                string failure = sendError.Substring(OutlookComSession.SendCallFailedDraftUnsentPrefix.Length);
                _ = AuditSendOutcomeUnknown(state, hitId, "SendCallFailed", failure);
                return new OperationOutcomeException(Com.MutationOutcome.Unknown, DescribeRefusedSendCall(failure));
            }

            if (sendError != null && sendError.StartsWith(OutlookComSession.SendCallFailedPrefix, StringComparison.Ordinal))
            {
                string failure = sendError.Substring(OutlookComSession.SendCallFailedPrefix.Length);
                _ = AuditSendOutcomeUnknown(state, hitId, "SendCallFailed", failure);
                return new OperationOutcomeException(
                    Com.MutationOutcome.Unknown,
                    "Outlook's Send call failed (" + failure + "), and the draft no longer reads as unsent. The mail MAY be "
                    + "sitting in the Outbox or already sent. Call send again with the SAME id: if the mail went out, that "
                    + "call says so and sends nothing. Do not write the mail again.");
            }

            // Any other failure, between opening the draft and <c>Send()</c>. That one is caught by itself, so nothing
            // was sent.
            AuditSendNotDone(entryId, store, account, hitId, "send_abandoned", sendStarted: true);
            return new OperationOutcomeException(
                Com.MutationOutcome.Unchanged,
                "The send was abandoned before Outlook was asked to send (" + (sendError ?? "unknown")
                + "). Nothing was sent. The attempt may have CHANGED the account the draft is sent from: open it with open_in_outlook "
                + "and ask the user to check From before you try again.");
        }

        /// <summary>
        /// Writes down a send of which nobody can say how it ended, and makes the message for it. Together with the
        /// <c>send_started</c> before it, this is what a repeated call reads. That the log cannot be written does not
        /// take the place of the message: the mail may have gone already.
        /// </summary>
        private static string AuditSendOutcomeUnknown(ComSendableDraftState state, string? hitId, string reason, string causeMessage)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.OutcomeUnknown,
                    ("entryId", state.EntryId),
                    ("store", state.StoreDisplayName),
                    ("account", state.ResolvedAccountSmtp),
                    ("recipients", state.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("reason", reason),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException)
            {
                // outlook_health reports a log that cannot be written.
            }

            return DescribeSendOutcomeUnknown(causeMessage);
        }

        /// <summary>
        /// The line for a mail that was sent. When it cannot be written the call fails, and its message says that the
        /// mail went.
        /// </summary>
        private static void AuditSend(ComSendResult sent, string? hitId, string approvedBy, string? direction, string? codeSetAside)
        {
            try
            {
                Audit.AuditLog.Append(
                    SendHistory.Sent,
                    ("entryId", sent.EntryIdAtSend),
                    ("store", sent.StoreDisplayName),
                    ("account", sent.AccountSmtp),
                    ("accountVerified", "true"),
                    ("recipients", sent.Recipients.Count.ToString(CultureInfo.InvariantCulture)),
                    ("onBehalfOf", sent.SentOnBehalfOfName),
                    ("approvedBy", approvedBy),
                    ("confirmTokenIgnored", codeSetAside),
                    ("userDirection", direction),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The mail WAS SENT (draft EntryID " + sent.EntryIdAtSend
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }
        }

        /// <summary>What an id of a batch gets that the time left no longer covers.</summary>
        internal const string BatchBudgetExhaustedMessage =
            "Not attempted: the batch ran out of its time budget. The items above were processed - re-issue the rest "
            + "as a smaller batch.";

        /// <summary>The most ids one move_mail or archive_mail call takes.</summary>
        public const int MoveIdsCap = 50;

        /// <summary>What an answer says when a mail was moved.</summary>
        public const string MoveEntryIdAdvice =
            "Each mail has a new EntryID now: use newEntryId from now on, not the old one. To undo a move, call move_mail with "
            + "newEntryId and folder_id = its fromFolderId.";

        /// <summary>
        /// Archives 1 to 50 mails, each to the Archive folder of its own mailbox: the one that Outlook's own Archive
        /// button uses, whatever it is called (<see cref="ArchiveFolderResolution"/>). Where a mailbox has none, as
        /// with a POP or IMAP account or a data file, Outlook makes one, and
        /// <see cref="ArchiveMailOutcome.CreatedFolders"/> says so. The rest is as for <see cref="MoveMail"/>.
        /// </summary>
        public ArchiveMailOutcome ArchiveMail(IReadOnlyList<string>? ids)
        {
            IReadOnlyList<string> requestIds = ValidateMoveIds(ids);

            // By each store's own id: two mailboxes can have one name.
            Dictionary<string, (ComArchiveFolderInfo? Info, string? Error, string? Created)> archiveByStore =
                new Dictionary<string, (ComArchiveFolderInfo?, string?, string?)>(StringComparer.OrdinalIgnoreCase);
            List<MoveItemView> items = MoveBatch(
                requestIds,
                (string id, int itemBudgetMs, out bool auditFailed) => ArchiveOne(id, archiveByStore, itemBudgetMs, out auditFailed));

            int archivedCount = items.Count(i => i.Ok);
            List<ArchiveFolderView> resolved = archiveByStore.Values
                .Where(v => v.Info != null)
                .Select(v => new ArchiveFolderView
                {
                    Store = v.Info!.StoreDisplayName,
                    StoreId = OutlookIds.StoreIdOfEntryId(v.Info!.EntryId),
                    Folder = v.Info!.StoreRelativePath,
                    FolderId = OutlookIds.FolderIdFromEntryId(v.Info!.EntryId),
                    Via = v.Info!.Via,
                })
                .OrderBy(v => v.Store, StringComparer.OrdinalIgnoreCase)
                .ToList();

            // Every folder a resolution CREATED, whether that mailbox's mail then moved or not.
            List<string> created = archiveByStore.Values
                .Where(v => v.Created != null)
                .Select(v => v.Created!)
                .OrderBy(label => label, StringComparer.OrdinalIgnoreCase)
                .ToList();

            return new ArchiveMailOutcome
            {
                Requested = requestIds.Count,
                Archived = archivedCount,
                Failed = items.Count - archivedCount,
                ArchiveFolders = resolved.Count > 0 ? resolved : null,
                CreatedFolders = created.Count > 0 ? created : null,
                Items = items,
                Advice = archivedCount > 0 ? new[] { MoveEntryIdAdvice } : null,
            };
        }

        /// <summary>
        /// How archive_mail names a folder it made: <c>mailbox/path</c>, because the mails of one call can be in
        /// several mailboxes.
        /// </summary>
        public static string CreatedArchiveFolderLabel(string store, string storeRelativePath)
        {
            return store + "/" + storeRelativePath;
        }

        /// <summary>
        /// Moves one mail of a batch: its result, and whether its line in the audit log could not be written.
        /// </summary>
        private delegate MoveItemView MoveOneItem(string id, int itemBudgetMs, out bool auditFailed);

        /// <summary>
        /// Goes through the ids of a move_mail or archive_mail call with <paramref name="moveOne"/>. An id that the
        /// time left does not cover is reported and not tried. After a line that could not be written to the audit log
        /// nothing more is moved, because every move has to be in it.
        /// </summary>
        private static List<MoveItemView> MoveBatch(IReadOnlyList<string> requestIds, MoveOneItem moveOne)
        {
            List<MoveItemView> items = new List<MoveItemView>(requestIds.Count);
            bool auditBroken = false;
            Stopwatch batchClock = Stopwatch.StartNew();
            foreach (string id in requestIds)
            {
                if (auditBroken)
                {
                    items.Add(FailedItem(id, "Not attempted: the audit log is unavailable (every move must be audited)."));
                    continue;
                }

                int itemBudgetMs = RemainingBatchBudgetMs(batchClock);
                if (itemBudgetMs < MinimumItemBudgetMs)
                {
                    items.Add(FailedItem(id, BatchBudgetExhaustedMessage));
                    continue;
                }

                MoveItemView item;
                try
                {
                    item = moveOne(id, itemBudgetMs, out bool auditFailed);
                    auditBroken |= auditFailed;
                }
                catch (OutlookUnavailableException ex) when (items.Count > 0)
                {
                    // Outlook closed and setup began between two mails. This one was not asked for, and the answer has
                    // to keep what became of the ones before it.
                    item = FailedItem(id, ex.Message);
                }

                items.Add(item);
            }

            return items;
        }

        /// <summary>
        /// What is left of <see cref="MoveBatchBudgetMs"/>. The next mail is begun with it, so that it cannot take a
        /// whole deadline of its own past the end of the batch.
        /// </summary>
        private static int RemainingBatchBudgetMs(Stopwatch batchClock)
        {
            long remaining = MoveBatchBudgetMs - batchClock.ElapsedMilliseconds;
            return remaining > 0 ? (int)remaining : 0;
        }

        /// <summary>
        /// What an id gets whose time ran out while the mail was being moved. The COM host was ended, so nobody knows
        /// whether the mail moved.
        /// </summary>
        internal static string BatchItemTimedOutMessage(string detail)
        {
            return "The move did not answer in time (" + detail
                + "). Whether it took effect is UNKNOWN. Look where the mail is now (search for it, or read it) before you move it "
                + "again, and pass the rest as a smaller batch.";
        }

        /// <summary>
        /// What an id gets whose time ran out before the move: while the mail was read or the Archive folder was looked
        /// up, which can make that folder.
        /// </summary>
        internal static string NotMovedInTimeMessage(string detail, bool archiveFolderAsked)
        {
            return "Outlook did not answer in time (" + detail + "), before it was asked to move the item. The item was not moved."
                + (archiveFolderAsked ? " Outlook was looking up the mailbox's Archive folder, and may have made one where there was none." : string.Empty)
                + " Re-issue it, in a smaller batch when there were more.";
        }

        private MoveItemView ArchiveOne(
            string id,
            Dictionary<string, (ComArchiveFolderInfo? Info, string? Error, string? Created)> archiveByStore,
            int itemBudgetMs,
            out bool auditFailed)
        {
            // Up to four calls share the item's budget, so each gets what the ones before it left.
            Stopwatch itemClock = Stopwatch.StartNew();
            int TimeLeft() => (int)Math.Max(0, itemBudgetMs - itemClock.ElapsedMilliseconds);
            auditFailed = false;
            MoveItemView? unresolved = ResolveMoveId(id, itemBudgetMs, out string entryId, out string? storeId, out string? hitId);
            if (unresolved != null)
            {
                return unresolved;
            }

            if (TimeLeft() < MinimumItemBudgetMs)
            {
                return FailedItem(id, BatchBudgetExhaustedMessage);
            }

            bool archiveFolderAsked = false;
            bool moveAsked = false;
            try
            {
                // First the mailbox of the mail, then the Archive folder of that mailbox, which is looked up once for
                // each call.
                ComDraftInfo? info = _gateway.Run(
                    s =>
                {
                    ComDraftInfo? r = s.TryGetMailInfo(entryId, storeId, out string? infoError);
                    if (ShouldSearchOtherStores(storeId, r != null, infoError))
                    {
                        // Only while the item does not open.
                        foreach (ComStoreDetail candidate in GetStoreDetails(s))
                        {
                            r = s.TryGetMailInfo(entryId, candidate.StoreId, out infoError);
                            if (!KeepSearchingStores(r != null, infoError))
                            {
                                break;
                            }
                        }
                    }

                    return r;
                },
                    TimeLeft(),
                    allowConnectFloor: true);
                if (info?.StoreDisplayName == null)
                {
                    return FailedItem(id, "The item could not be opened. Re-run search - it may have moved (EntryIDs change on moves).");
                }

                string store = string.IsNullOrEmpty(info.StoreId) ? info.StoreDisplayName : info.StoreId!;
                if (!archiveByStore.TryGetValue(store, out (ComArchiveFolderInfo? Info, string? Error, string? Created) archive))
                {
                    if (TimeLeft() < MinimumItemBudgetMs)
                    {
                        return FailedItem(id, BatchBudgetExhaustedMessage);
                    }

                    // This may make the Archive folder, because mail is moved into it.
                    archiveFolderAsked = true;
                    string? madePath = null;
                    archive = _gateway.Run(
                        s =>
                        {
                            ComArchiveFolderInfo? resolvedInfo = s.TryResolveOrCreateArchiveFolder(
                                info.StoreDisplayName, info.StoreId, out string? createdPath, out string? resolveError);
                            madePath = createdPath;
                            return (resolvedInfo, resolveError, createdPath == null ? null : CreatedArchiveFolderLabel(info.StoreDisplayName, createdPath));
                        },
                        TimeLeft(),
                        allowConnectFloor: true);
                    archiveByStore[store] = archive;
                    if (archive.Created != null)
                    {
                        try
                        {
                            AuditCreatedFolder(
                                info.StoreDisplayName, StoreIdForEntries(info.StoreId, archive.Info?.EntryId), null, null, madePath, archive.Info?.EntryId);
                        }
                        catch (InvalidOperationException ex)
                        {
                            auditFailed = true;
                            return FailedItem(
                                id, "The item was not moved, because the audit log is unavailable: " + ex.Message + DescribeCreatedFolderResidue(new[] { archive.Created }));
                        }
                    }
                }

                if (archive.Info == null)
                {
                    return FailedItem(
                        id,
                        DescribeArchiveResolutionFailure(info.StoreDisplayName, archive.Error)
                            + DescribeCreatedFolderResidue(
                                archive.Created == null ? null : new[] { archive.Created }));
                }

                if (TimeLeft() < MinimumItemBudgetMs)
                {
                    return FailedItem(id, BatchBudgetExhaustedMessage);
                }

                ComArchiveFolderInfo target = archive.Info;
                moveAsked = true;
                (ComMoveItemResult? moved, string? moveError) = _gateway.Run(
                    s =>
                    {
                        ComMoveItemResult? r = s.TryMoveItemToFolderId(entryId, info.StoreId ?? storeId, target.EntryId, target.StoreId, out string? e);
                        return (r, e);
                    },
                    TimeLeft(),
                    allowConnectFloor: true);
                if (moved == null)
                {
                    return FailedItem(
                        id,
                        DescribeMoveFailure(moveError, target.StoreRelativePath),
                        MoveFailureOutcome(moveError));
                }

                return CompleteMove("archive_mail", id, hitId, moved, out auditFailed);
            }
            catch (OutlookUnavailableException)
            {
                throw;
            }
            catch (OutlookNotReadyException ex)
            {
                // Not asked for: Outlook was starting, stuck, or busy with an earlier request until this item's time
                // was up.
                return FailedItem(id, ex.Message);
            }
            catch (TimeoutException ex)
            {
                // The time of this one mail ran out, so the rest is still worth trying. Once the move was asked for,
                // nobody knows whether it was done.
                return moveAsked
                    ? FailedItem(id, BatchItemTimedOutMessage(ex.Message), Com.MutationOutcome.Unknown)
                    : FailedItem(id, NotMovedInTimeMessage(ex.Message, archiveFolderAsked));
            }
            catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException)
            {
                // Whatever it was, it is this mail's: ending the call here would lose what became of the mails before it.
                return FailedItem(id, ex.Message, moveAsked ? OutcomeOf(ex) : Com.MutationOutcome.Unchanged);
            }
        }

        /// <summary>
        /// After a move: writes its line to the audit log, and makes the id of a hit go on to the new EntryID. When the
        /// line cannot be written the mail has moved all the same: the result says so and holds the new EntryID, and
        /// the caller stops the batch.
        /// </summary>
        private MoveItemView CompleteMove(string operation, string id, string? hitId, ComMoveItemResult moved, out bool auditFailed)
        {
            auditFailed = false;
            try
            {
                Audit.AuditLog.Append(
                    operation,
                    ("entryId", moved.OldEntryId),
                    ("newEntryId", moved.NewEntryId),
                    ("store", moved.StoreDisplayName),
                    ("fromFolder", moved.FromFolderPath),
                    ("fromFolderId", OutlookIds.FolderIdFromEntryId(moved.FromFolderEntryId)),
                    ("toFolder", moved.ToFolderPath),
                    ("toFolderId", OutlookIds.FolderIdFromEntryId(moved.ToFolderEntryId)),
                    ("hitId", hitId));
            }
            catch (InvalidOperationException ex)
            {
                auditFailed = true;

                // The mail moved although Ok is false here; Outcome says so.
                return FailedItem(
                    id,
                    "The item WAS moved (newEntryId " + moved.NewEntryId + ", fromFolder '" + moved.FromFolderPath
                    + "') but the audit line could not be written: " + ex.Message,
                    Com.MutationOutcome.Applied);
            }

            if (hitId != null && _hits.TryGetValue(hitId, out CachedHit? cached))
            {
                cached.LocatedEntryId = moved.NewEntryId;
                cached.LocatedVia = "cached";
            }

            return new MoveItemView
            {
                Id = id,
                Ok = true,
                Store = moved.StoreDisplayName,
                StoreId = OutlookIds.StoreIdOfEntryId(moved.ToFolderEntryId ?? moved.NewEntryId),
                FromFolder = moved.FromFolderPath,
                FromFolderId = OutlookIds.FolderIdFromEntryId(moved.FromFolderEntryId),
                ToFolder = moved.ToFolderPath,
                ToFolderId = OutlookIds.FolderIdFromEntryId(moved.ToFolderEntryId),
                OldEntryId = moved.OldEntryId,
                NewEntryId = moved.NewEntryId,
            };
        }

        /// <summary>
        /// Finds the mail an id of a batch names. Gives the failed result for this id when it names none or Outlook did
        /// not find it: nothing was moved yet, and the mails before it keep their results. Looking for the mail of a
        /// hit takes from the time of this item.
        /// </summary>
        private MoveItemView? ResolveMoveId(string id, int itemBudgetMs, out string entryId, out string? storeId, out string? hitId)
        {
            entryId = string.Empty;
            storeId = null;
            hitId = null;
            try
            {
                (entryId, storeId, _, _, hitId) = ResolveToEntryId(id, itemBudgetMs);
                return null;
            }
            catch (TimeoutException ex) when (ex is not OutlookNotReadyException)
            {
                return FailedItem(id, NotMovedInTimeMessage(ex.Message, archiveFolderAsked: false));
            }
            catch (Exception ex) when (ex is not OutlookUnavailableException && ex is not OperationCanceledException && ex is not OutOfMemoryException)
            {
                return FailedItem(id, ex.Message);
            }
        }

        /// <summary>
        /// The result of a mail that did not go well. <c>Ok</c> is false as well for a mail that moved without its line
        /// in the audit log, and for one of which nobody knows; <paramref name="outcome"/> tells these apart.
        /// </summary>
        private static MoveItemView FailedItem(string id, string error, string outcome = Com.MutationOutcome.Unchanged)
        {
            return new MoveItemView { Id = id, Ok = false, Error = error, Outcome = outcome };
        }

        /// <summary>
        /// What may be said of a mail after this failure. An <see cref="OperationOutcomeException"/> knows; after any
        /// other, nobody does.
        /// </summary>
        private static string OutcomeOf(Exception ex)
        {
            return ex is OperationOutcomeException stated ? stated.Outcome : Com.MutationOutcome.Unknown;
        }

        /// <summary>
        /// Whether a failure says itself that nothing was changed, as a COM host that would not start does.
        /// </summary>
        private static bool SaysNothingChanged(Exception ex) => OutcomeOf(ex) == Com.MutationOutcome.Unchanged;

        /// <summary>
        /// Whether a move that failed left the mail where it was. That is so for every code named here: each comes
        /// before <c>Move()</c>, or from a look at the mail after it (<see cref="Com.ComErrorTokens.NotMoved"/>). For
        /// anything else nobody knows.
        /// </summary>
        public static string MoveFailureOutcome(string? comError)
        {
            if (comError == null)
            {
                return Com.MutationOutcome.Unknown;
            }

            if (comError.StartsWith("CrossStoreTarget:", StringComparison.Ordinal)
                || Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotStarted, out _)
                || Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotMoved, out _))
            {
                return Com.MutationOutcome.Unchanged;
            }

            switch (comError)
            {
                case "ItemNotFound":
                case "NotAMailItem":
                case "TargetFolderNotFound":
                case "TargetIsStoreRoot":
                case "TargetNotAMailFolder":
                case "TargetIsDeletedItems":
                case "TargetIsOutbox":
                case SpecialFolderGuards.TargetGuardUnreadable:
                case SpecialFolderGuards.TargetPathUnreadable:
                case "AlreadyInTargetFolder":
                case "RootFolderUnavailable":
                    return Com.MutationOutcome.Unchanged;
                default:
                    return Com.MutationOutcome.Unknown;
            }
        }

        /// <summary>
        /// Checks the ids of a move_mail or archive_mail call before Outlook is asked: 1 to <see cref="MoveIdsCap"/>,
        /// none empty, none twice.
        /// </summary>
        public static IReadOnlyList<string> ValidateMoveIds(IReadOnlyList<string>? ids)
        {
            if (ids == null || ids.Count == 0)
            {
                throw new ArgumentException(
                    "ids is required: 1-" + MoveIdsCap + " hit ids (from search/thread) or EntryID hex strings.", nameof(ids));
            }

            if (ids.Count > MoveIdsCap)
            {
                throw new ArgumentException(
                    "Too many ids (" + ids.Count + "): at most " + MoveIdsCap + " items per call - split the batch.", nameof(ids));
            }

            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<string> cleaned = new List<string>(ids.Count);
            foreach (string? id in ids)
            {
                if (string.IsNullOrWhiteSpace(id))
                {
                    throw new ArgumentException("ids must not contain blank entries.", nameof(ids));
                }

                string trimmed = id!.Trim();
                if (!seen.Add(trimmed))
                {
                    throw new ArgumentException(
                        "Duplicate id '" + trimmed + "' - each item can be moved once per call.", nameof(ids));
                }

                cleaned.Add(trimmed);
            }

            return cleaned;
        }

        /// <summary>What a move that failed or was refused tells the caller, by the code of the COM side.</summary>
        public static string DescribeMoveFailure(string? comError, string targetFolder)
        {
            return DescribeMoveRefusal(comError, targetFolder);
        }

        /// <summary>What is added when the call had made folders before it failed; empty when it had not.</summary>
        private static string DescribeCreatedFolderResidue(IReadOnlyList<string>? createdFolderPaths)
        {
            if (createdFolderPaths == null || createdFolderPaths.Count == 0)
            {
                return string.Empty;
            }

            return " NOTE: " + createdFolderPaths.Count.ToString(CultureInfo.InvariantCulture)
                + (createdFolderPaths.Count == 1 ? " folder was" : " folders were")
                + " CREATED before this failed and " + (createdFolderPaths.Count == 1 ? "it is" : "they are")
                + " still there: " + string.Join(", ", createdFolderPaths)
                + ". Delete " + (createdFolderPaths.Count == 1 ? "it" : "them")
                + " in Outlook if unwanted - this server cannot remove folders.";
        }

        private static string DescribeMoveRefusal(string? comError, string targetFolder)
        {
            if (comError != null && comError.StartsWith("CrossStoreTarget:", StringComparison.Ordinal))
            {
                string itemStore = comError.Substring("CrossStoreTarget:".Length);
                return "Cross-store move refused: the item lives in store '" + itemStore + "' and the target folder '"
                    + targetFolder + "' is in another store. Mail moves only within its own store: pick a folder there. find_folder "
                    + "gives the store of every folder it finds.";
            }

            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotStarted, out string earlyFailure))
            {
                return "Outlook failed before the move began (" + earlyFailure + "). The item was not moved. Retry when Outlook is "
                    + "responsive (see outlook_health).";
            }

            if (Com.ComErrorTokens.TryRead(comError, Com.ComErrorTokens.NotMoved, out string refusedMove))
            {
                return "Outlook answered the move with an error (" + refusedMove + "). Nothing was moved: the mail is still in its folder, with "
                    + "the same EntryID. The same call can be sent again. When it fails again, ask the user to move that mail in Outlook, "
                    + "which says why it cannot be moved.";
            }

            switch (comError)
            {
                case "ItemNotFound":
                    return "The item could not be opened. Re-run search - it may have moved (EntryIDs change on moves).";
                case "NotAMailItem":
                    return "Only mail items can be moved by this tool.";
                case "TargetFolderNotFound":
                    return "The target folder '" + targetFolder + "' could not be opened - it may have been deleted. Get a "
                        + "current folderId from find_folder or list_folders.";
                case "TargetIsStoreRoot":
                    return "Refused: the target is the top of the store's folder tree, which is not a folder mail lives in. "
                        + "Pick a folder under it, or make one there with create_folder.";
                case "TargetNotAMailFolder":
                    return "Target folder '" + targetFolder + "' is not a mail folder.";
                case "TargetIsDeletedItems":
                    return "Refused: this server cannot delete mail, so it moves none to Deleted Items or a folder in it. Ask the user "
                        + "to delete it in Outlook.";
                case "TargetIsOutbox":
                    return "Refused: mail is not moved to the Outbox. A draft is sent with send.";
                case SpecialFolderGuards.TargetGuardUnreadable:
                    return "Refused: whether '" + targetFolder + "' is the store's Deleted Items (or a folder in it) or its Outbox could "
                        + "not be checked - Outlook would not say which folders those are - so the move was refused. Nothing was moved. "
                        + "Retry when Outlook is responsive (see outlook_health).";
                case SpecialFolderGuards.TargetPathUnreadable:
                    return "Refused: whether '" + targetFolder + "' stands in Deleted Items could not be checked - Outlook did not give "
                        + "every folder above it - so the move was refused. Nothing was moved. Retry when Outlook is responsive (see "
                        + "outlook_health).";
                case "AlreadyInTargetFolder":
                    return "The item is already in the target folder - nothing to move.";
                case "RootFolderUnavailable":
                    return "The item's store root could not be opened; retry when Outlook is responsive (see outlook_health).";
                default:
                    // The mail was seen neither in its old folder nor in the new one, so it may have moved. A plain
                    // advice to try again would be wrong: after a move the old EntryID opens nothing.
                    return "The move failed (" + (comError ?? "unknown") + "). WHETHER THE MOVE TOOK EFFECT IS UNKNOWN - find the mail "
                        + "before you move it again (search for it), because a move that did happen has changed its EntryID. Check "
                        + "outlook_health too.";
            }
        }

        /// <summary>
        /// What an id gets when the Archive folder of its mailbox was not had. Nothing was moved. The caller adds a
        /// folder that was made on the way.
        /// </summary>
        public static string DescribeArchiveResolutionFailure(string store, string? resolveError)
        {
            if (resolveError == ArchiveFolderResolution.NoDesignatedArchiveFolder)
            {
                return "Store '" + store + "' has no designated Archive folder. Nothing was created. The user can set one up with "
                    + "Outlook's Archive button; until then move_mail takes the mail to a folder they choose.";
            }

            if (resolveError == ArchiveFolderResolution.ArchiveFolderStateUnreadable)
            {
                return "Store '" + store + "': its top-level folders could not be listed, so whether archiving would "
                    + "CREATE an Archive folder there could not be checked. Nothing was moved or created - retry when "
                    + "Outlook is responsive (see outlook_health).";
            }

            if (resolveError == ArchiveFolderResolution.ArchiveDesignationUnreadable)
            {
                return "Store '" + store + "': whether it has a designated Archive folder could not be read without asking Outlook to "
                    + "create one. Nothing was moved or created. Move the mail with move_mail to a folder the user names.";
            }

            if (resolveError == ArchiveFolderResolution.ArchiveFolderCreationUnverified)
            {
                return "Store '" + store + "': Outlook returned no Archive folder, and its top-level folders no longer "
                    + "list as they did before it was asked (or could not be listed again), so it may have CREATED one. "
                    + "Nothing was moved - check the store's top-level folders in Outlook before retrying.";
            }

            if (resolveError == StoreTwins.NameNotUnique)
            {
                return "More than one open mailbox is called '" + store + "', and Outlook did not say which one the mail is in. Nothing was "
                    + "moved. Move the mail with move_mail, with the folderId of a folder in that mailbox.";
            }

            if (resolveError != null && resolveError.StartsWith("ArchiveFolderVerificationFailed", StringComparison.Ordinal))
            {
                return "Store '" + store + "': the folder Outlook gave as its Archive folder did not pass the check ("
                    + resolveError + "), so nothing was moved. Move the mail with move_mail to a folder the user names.";
            }

            return "Store '" + store + "': Outlook did not give its Archive folder ("
                + (resolveError ?? "unknown") + "). Nothing was moved. See outlook_health and try again.";
        }

        /// <summary>
        /// The recipients for an answer, at most <see cref="RecipientsCap"/>. Only the answer is cut: sending and its
        /// checks use all of them.
        /// </summary>
        public static IReadOnlyList<RecipientView> CapRecipients(
            IReadOnlyList<ComRecipientInfo> recipients, out int total, out bool truncated)
        {
            if (recipients == null)
            {
                throw new ArgumentNullException(nameof(recipients));
            }

            total = recipients.Count;
            truncated = total > RecipientsCap;
            return recipients
                .Take(truncated ? RecipientsCap : total)
                .Select(r => new RecipientView { Kind = r.Kind, Name = r.Name, Address = r.Address })
                .ToList();
        }

        /// <summary>
        /// The addresses for an answer that Outlook could not find, at most <see cref="UnresolvedRecipientsCap"/>; null
        /// when there are none. <paramref name="total"/> says how many there are: each has to be put right, and a list
        /// that is cut without a word would hide the rest.
        /// </summary>
        public static IReadOnlyList<string>? CapUnresolvedRecipients(
            IReadOnlyList<string>? unresolved, out int total, out bool truncated)
        {
            total = unresolved?.Count ?? 0;
            truncated = total > UnresolvedRecipientsCap;
            if (total == 0)
            {
                return null;
            }

            return unresolved!.Take(truncated ? UnresolvedRecipientsCap : total).ToList();
        }

        /// <summary>
        /// What is said when the list of addresses that Outlook could not find was cut; null when it was not.
        /// </summary>
        public static string? DescribeUnresolvedRecipientCap(int total, bool truncated)
        {
            if (!truncated)
            {
                return null;
            }

            return "Outlook could not resolve " + total.ToString(CultureInfo.InvariantCulture)
                + " of this draft's addresses, and unresolvedRecipients names only the first "
                + UnresolvedRecipientsCap.ToString(CultureInfo.InvariantCulture) + " - the other "
                + (total - UnresolvedRecipientsCap).ToString(CultureInfo.InvariantCulture)
                + " are on the draft and are NOT listed here. Do not tell the user this list is all of them. "
                + "Every one of them stays on the draft and will fail on send; open_in_outlook shows the user "
                + "the whole recipient line, and re-setting the recipients with update_draft in batches of "
                + UnresolvedRecipientsCap.ToString(CultureInfo.InvariantCulture)
                + " or fewer names each batch's failures in full.";
        }

        /// <summary>
        /// The part of a body that a read gives: at most <paramref name="maxChars"/> characters from
        /// <paramref name="offset"/>, and whether more comes after it. It ends before an emoji that does not fit whole,
        /// except when it would then be empty: the next part begins where this one ended, and has to get past it.
        /// </summary>
        public static (int Start, string Window, bool MoreBeyondWindow) ComputeBodyWindow(string fullBody, int offset, int maxChars)
        {
            if (fullBody == null)
            {
                throw new ArgumentNullException(nameof(fullBody));
            }

            // An offset past the end counts as the end, and a negative length as 0.
            PageWindow window = PageWindow.Of(fullBody.Length, offset, maxChars);
            string rest = fullBody.Substring(window.Start);
            string text = TextCut.Start(rest, window.Count);
            if (text.Length == 0 && window.Count > 0)
            {
                text = TextCut.Start(rest, 2);
            }

            return (window.Start, text, text.Length < rest.Length);
        }

        /// <summary>
        /// The attachments for an answer, at most <see cref="AttachmentsCap"/>. Each keeps its number, so those that
        /// are left out can still be saved.
        /// </summary>
        public static IReadOnlyList<AttachmentView> CapAttachments(
            IReadOnlyList<ComAttachmentInfo> attachments, out int total, out bool truncated)
        {
            if (attachments == null)
            {
                throw new ArgumentNullException(nameof(attachments));
            }

            total = attachments.Count;
            truncated = total > AttachmentsCap;
            return attachments
                .Take(truncated ? AttachmentsCap : total)
                .Select(a => new AttachmentView { Index = a.Index, FileName = a.FileName, SizeBytes = a.SizeBytes })
                .ToList();
        }

        /// <summary>Whether Outlook runs, for <see cref="Health"/>; a test has one that is not there.</summary>
        internal Func<bool> OutlookRuns { get; set; } = ComGateway.IsOutlookRunning;

        /// <summary>What Windows says of that Outlook.</summary>
        internal Func<OutlookStartObservation> LookAtOutlook { get; set; } = () => OutlookStartObserver.Observe();

        /// <summary>
        /// What outlook_health answers: Outlook and its mailboxes, the index as a whole and for each mailbox, the
        /// service of Windows Search, the audit log, the tuning values in the registry, and a running setup of
        /// OutlookAI. It asks Outlook only when Outlook runs, so it never starts it. It always answers; what is wrong
        /// is in the answer.
        /// </summary>
        public HealthOutcome Health()
        {
            bool outlookRunning = OutlookRuns();
            bool mutexHeld = ComGateway.IsInstallerMutexHeld();
            List<string> problems = new List<string>();

            // What Windows says of Outlook, without asking Outlook: it takes no time and is true also when Outlook
            // hangs. OutlookStartPolicy tells an Outlook that is still starting, or has been for too long, from one
            // that is up. A hung Outlook without a window gets a report of its own, because the user can neither see
            // nor close it.
            OutlookStartObservation startObservation = LookAtOutlook();

            // Read once, for the start block and the sessions block.
            OutlookProcessNote? startedNote = OutlookStartRecord.ReadNote(OutlookStartRecord.StartedValueName);
            OutlookStartVerdict start = OutlookStartPolicy.Decide(startObservation.ToFacts());
            OutlookStartRecord.NoteWhatWasSeen(startObservation, start);
            OutlookLivenessState liveness = startObservation.Windows.State;
            if (start.State == OutlookStartState.NotResponding)
            {
                problems.Add(OutlookHangReport.DescribeNow(start, startObservation));
            }
            else if (start.State == OutlookStartState.Settling)
            {
                problems.Add("Outlook is still starting up (" + start.Reason + "). A call that needs it waits for it by itself.");
            }

            // Reported first among the registry problems, because it explains the others.
            string? outlookVersion = HealthReporting.TryGetOutlookVersion();
            if (HealthReporting.UnsupportedOutlook(outlookVersion) is string unsupported)
            {
                problems.Add(unsupported);
            }

            // Only when Outlook has settled: before that nothing may open its mailboxes, and a connection in this
            // process would wait for it inside this report.
            string? outlookBusy = null;

            // Has a value once Outlook has answered. Without one nothing below asks for its mailboxes again: not an
            // Outlook that Windows reports as hung, nor one that is starting, nor one that did not answer here in its 5
            // seconds.
            int? storesReachable = null;
            List<string>? storeNames = null;
            IReadOnlyList<StoreNotOpenedView>? storesNotOpened = null;

            // The mailboxes the index has to hold. A second view of a mailbox is covered by the other one, so it is
            // never named as missing.
            List<string>? indexedStoreNames = null;
            if (outlookRunning && start.State == OutlookStartState.Ready)
            {
                try
                {
                    // With a short time: an Outlook that does not answer is what health has to report. Past it this
                    // part of the report is missing, not the report.
                    IReadOnlyList<ComStoreDetail> listing = _gateway.Run(GetStoreListing, HealthProbeBudgetMs);
                    IReadOnlyList<ComStoreDetail> stores = StoreOpenFailures.Opened(listing);
                    storesReachable = stores.Count;
                    storeNames = stores.Select(s => s.DisplayName).ToList();
                    indexedStoreNames = WithoutSecondViews(stores).Select(s => s.DisplayName).ToList();

                    // Outlook answered, and one of its mailboxes did not open. That is told by itself: which one, what
                    // Outlook said and, when it can be found out, whose it is. The accounts are asked for only for
                    // this.
                    if (stores.Count != listing.Count)
                    {
                        IReadOnlyList<ComAccountInfo>? accounts = TryGetAccounts(HealthProbeBudgetMs);
                        problems.AddRange(StoreOpenFailures.DescribeUnopened(listing, accounts));
                        storesNotOpened = DescribeStoresNotOpened(listing, accounts);
                    }
                    else if (stores.Count == 0)
                    {
                        problems.Add("Outlook is running but reports no stores.");
                    }
                }
                catch (OutlookNotRespondingException ex)
                {
                    // The connection found Outlook not responding while it waited: its report is the problem.
                    problems.Add(ex.Message);
                }
                catch (Com.OutlookBusyException ex)
                {
                    // Outlook is at work on an earlier call of this server and was not asked. That is no failure and no
                    // problem: "degraded" would be passed on to the user for an Outlook that is well.
                    outlookBusy = DescribeStoreProbeFailure(ex, HealthProbeBudgetMs);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // An Outlook that Windows reports as hung or starting was not waited for, and is named above
                    // already. "Did not answer within 5s" would be untrue.
                    if (liveness == OutlookLivenessState.Responsive || liveness == OutlookLivenessState.NotRunning)
                    {
                        problems.Add(DescribeStoreProbeFailure(ex, HealthProbeBudgetMs));
                    }
                }
            }

            // After the question to Outlook above, which may have started a new helper process. Read before it, this
            // would call the helper faulted beside the mailboxes the new one just gave.
            ComHostDiagnostics comHost = _gateway.GetDiagnostics();
            if (comHost.RestartCount > 0)
            {
                problems.Add("The helper process that drives Outlook was restarted "
                    + comHost.RestartCount.ToString(CultureInfo.InvariantCulture)
                    + " time(s) this session.");
            }

            if (!string.IsNullOrEmpty(comHost.LastFailure))
            {
                problems.Add("What the helper process that drives Outlook last failed on: " + comHost.LastFailure);
            }

            if (comHost.FramesRefusedTooLarge > 0)
            {
                // A problem although nothing is broken: the call got no answer and gets none when it is repeated.
                problems.Add("An answer from Outlook was too large to pass on, "
                    + comHost.FramesRefusedTooLarge.Value.ToString(CultureInfo.InvariantCulture)
                    + " time(s) this session (limit "
                    + (comHost.FrameLimitBytes / (1024 * 1024))?.ToString(CultureInfo.InvariantCulture)
                    + " MB). The same call is refused again: ask for less in it - fewer ids, fewer folders or a shorter time.");
            }

            if (!string.IsNullOrEmpty(comHost.InjectedFault))
            {
                problems.Add("A TEST FAULT is injected into the COM host (" + comHost.InjectedFault
                    + "). This is not a real failure; unset OUTLOOKAI_COMHOST_FAULT to clear it.");
            }

            if (mutexHeld)
            {
                problems.Add("OutlookAI's setup is running and keeps Outlook closed: tools that need Outlook answer again when it is "
                    + "done.");
            }

            List<string> advice = new List<string>();
            string provider;
            DateTime? newestIndexed = null;
            double? ageMinutes = null;
            List<StoreStaleness>? perStore = null;
            List<string>? storesNotInProfile = null;
            try
            {
                IndexSearchService index = _index;

                // One clock for all questions to the index, begun before the first.
                System.Diagnostics.Stopwatch indexClock = System.Diagnostics.Stopwatch.StartNew();

                // A short time for each: a busy index is what health is asked about, and with the usual 30 s this part
                // could take minutes.
                IndexStalenessReport staleness = index.GetStaleness(commandTimeoutSeconds: HealthIndexTimeoutSeconds);
                provider = index.Provider.ToString();
                newestIndexed = staleness.NewestIndexedReceivedUtc;
                ageMinutes = staleness.Age?.TotalMinutes;

                // Each of Outlook's mailboxes with its own place in the index, when Outlook answered above. A place can
                // be there without mail, as after a rename. The other places in the index, of other profiles or of
                // mailboxes that were renamed or moved, are listed apart.
                StoreIndexMap? storeMap = storesReachable.HasValue
                    ? TryGetStoreIndexMap(HealthIndexTimeoutSeconds, HealthProbeBudgetMs)
                    : null;
                if (storeMap != null)
                {
                    perStore = new List<StoreStaleness>();
                    AddPerStoreFromMap(storeMap, index, perStore, indexClock, advice, problems);
                    storesNotInProfile = storeMap.Unclaimed.Select(r => r.StoreSegment).ToList();
                }

                // Without that map: the sample by which the index is asked for its mailboxes misses small quiet ones,
                // and Outlook's list fills them in. Left out when Outlook did not answer above, because asking again
                // costs the same time again.
                if (storeMap == null)
                {
                    if (storesReachable.HasValue)
                    {
                        try
                        {
                            EnsureCatalogCoverageFromCom(indexClock);
                        }
                        catch (Exception ex) when (ex is not OutOfMemoryException)
                        {
                            // The list stays as the sample gave it.
                        }
                    }

                    bool perStoreComplete = true;
                    perStore = new List<StoreStaleness>();
                    foreach (StoreScopeInfo scopeInfo in GetCatalog(HealthIndexTimeoutSeconds))
                    {
                        // With many mailboxes even a short time for each adds up, and fewer rows are better than
                        // minutes.
                        if (indexClock.ElapsedMilliseconds > HealthPerStoreIndexBudgetMs)
                        {
                            perStoreComplete = false;
                            advice.Add("The newest indexed mail is not given for every store, because the index was slow to answer. The "
                                + "figure for all stores together is right.");
                            break;
                        }

                        IndexStalenessReport scoped = index.GetStaleness(
                            scopeInfo.StorePrefix, commandTimeoutSeconds: HealthIndexTimeoutSeconds);
                        perStore.Add(new StoreStaleness
                        {
                            Store = scopeInfo.StoreDisplayName,
                            NewestIndexedUtc = scoped.NewestIndexedReceivedUtc,

                            // It is in the list, so the index has rows of it. Without a time beside it, none of them is
                            // mail.
                            InLocalIndex = true,
                        });
                    }

                    // A mailbox that Outlook has and the index lacks is one whose searches are refused.
                    AddStoresMissingFromIndex(perStore, indexedStoreNames, perStoreComplete, indexClock, problems);
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                provider = "unavailable: " + ex.GetType().Name;
                problems.Add("The Windows Search index is unreachable, so searches are refused.");
            }

            IndexCurrency currency = ClassifyIndexCurrency(provider, newestIndexed);
            if (currency == IndexCurrency.NoMailAtAll)
            {
                // The index has no mail at all. That is no delay and no quiet mailbox, so the status is "degraded".
                problems.Add("The local index holds NO mail at all, so a search is refused wherever there is mail - check that "
                    + "Windows Search indexes Outlook (WSearch running, Microsoft Outlook ticked in Indexing Options), and leave Outlook running until the index has "
                    + "caught up. When nothing comes in, this helps. " + SearchRefusalTexts.RestartFirst);
            }

            if (!outlookRunning)
            {
                advice.Add("Outlook is not running: the index stops advancing, and a search has to start Outlook"
                    + (mutexHeld ? " - but OutlookAI's setup is running, so searches are refused until it is done." : "."));
            }
            else if (ageMinutes.HasValue && ageMinutes.Value > StaleIndexNoticeMinutes)
            {
                advice.Add("Newest indexed mail is " + ageMinutes.Value.ToString("F0", CultureInfo.InvariantCulture)
                    + " minutes old. That is no fault when no mail came in since: searchCheck says whether a mail is missing.");
            }

            // Only when the newest mail is known. Without it the index may hold no mail at all.
            if (advice.Count == 0 && currency == IndexCurrency.Measured && ageMinutes.HasValue)
            {
                advice.Add("Index is current (newest mail "
                    + ageMinutes.Value.ToString("F1", CultureInfo.InvariantCulture)
                    + " min ago).");
            }

            int? wsearchStart = HealthReporting.TryReadWSearchStartValue();
            bool? indexerRunning = HealthReporting.TryIsProcessRunning(LiveWindowsSearch.IndexerProcessName);
            if (wsearchStart == 4)
            {
                problems.Add("The Windows Search service (WSearch) is disabled - the index cannot advance.");
            }
            else if (indexerRunning == false)
            {
                problems.Add("SearchIndexer.exe is not running - index updates are paused until the WSearch service runs.");
            }

            // Without it, the tools that write refuse.
            AuditHealthView audit = DescribeAuditLog(out string? auditProblem);
            if (auditProblem != null)
            {
                problems.Add(auditProblem);
            }

            // The servers of OutlookAI that use this Outlook, and the hidden window that keeps it open. This comes from
            // the registry and not from Outlook, so it is there also when Outlook hangs.
            OutlookSessionsHealthView? sessions = null;
            if (outlookRunning)
            {
                sessions = HealthReporting.DescribeOutlookSessions(
                    OutlookSessionRegistry.Default.TryRead(),
                    HealthReporting.TryGetRunningOutlook(),
                    ComposeSurface.OutlookShowsAWindow(),
                    ProcessStamp.IsRunning,
                    comHost.ProcessId,
                    startedNote,
                    out string? sessionsProblem);
                if (sessionsProblem != null)
                {
                    problems.Add(sessionsProblem);
                }
            }

            string? missingRuntime = HealthReporting.MissingRuntime(McpClientRegistrar.InstalledDirectory(), ServerDotnetRuntime.IsAvailable);
            if (missingRuntime != null)
            {
                problems.Add(missingRuntime);
            }

            // The program that runs here, and what RegisterAI says each app has.
            string? runningFrom = Environment.ProcessPath;
            var registration = new McpRegistrationHealthView
            {
                RunningFrom = runningFrom,
                RegisterAi = HealthReporting.ReadRegisterAi(runningFrom),
            };

            return new HealthOutcome
            {
                Status = problems.Count == 0 ? "ok" : "degraded",
                Problems = problems.Count > 0 ? problems : null,
                Outlook = new OutlookHealthView
                {
                    Running = outlookRunning,
                    // After Outlook was asked above, because it can have got a window since.
                    Headless = outlookRunning ? HealthReporting.TryGetOutlookHeadless() : null,
                    Version = outlookVersion,
                    InstallerMutexHeld = mutexHeld,
                    // This asks the connection. One that is dead is let go and not reported as connected.
                    ComConnected = outlookBusy == null ? _gateway.ProbeConnected() : null,
                    Busy = outlookBusy,
                    Responding = liveness == OutlookLivenessState.NotRunning
                        ? (bool?)null
                        : liveness == OutlookLivenessState.Responsive && start.State != OutlookStartState.NotResponding,
                    // An Outlook still without windows past the starting limit is stuck. One whose windows do not
                    // answer before that is starting.
                    State = OutlookLiveness.Describe(
                        start.State == OutlookStartState.NotResponding ? OutlookLivenessState.Hung
                        : liveness == OutlookLivenessState.Hung ? OutlookLivenessState.Starting
                        : liveness),
                    StoresReachable = storesReachable,
                    StoresNotOpened = storesNotOpened,
                    Stores = storeNames,
                    ComHost = comHost,
                    Start = DescribeStart(startObservation, start, startedNote),
                    Sessions = sessions,
                },
                Index = new IndexHealthView
                {
                    Provider = provider,
                    NewestIndexedUtc = newestIndexed,
                    AgeMinutes = ageMinutes,
                    PerStore = perStore,
                    StoresNotInProfile = storesNotInProfile,
                    WSearchStartMode = HealthReporting.DescribeServiceStartMode(wsearchStart),
                    IndexerProcessRunning = indexerRunning,
                },
                SearchCheck = storesReachable.HasValue ? CheckSearch() : null,
                Advice = advice.Count > 0 ? advice : null,
                Audit = audit,
                Tuning = HealthReporting.ReadTuningStateFromRegistry(),
                Registration = registration,
            };
        }

        /// <summary>
        /// What one look at Outlook's start saw, for outlook_health, with the notes that OutlookAI keeps of it. It
        /// comes from Windows and the registry, so it is there also when Outlook hangs. <paramref name="startedNote"/>
        /// says who started Outlook; the caller reads it once, for the sessions too.
        /// </summary>
        internal static OutlookStartHealthView DescribeStart(OutlookStartObservation observation, OutlookStartVerdict start, OutlookProcessNote? startedNote)
        {
            OutlookHangFacts facts = OutlookHangReport.FactsFor(
                start,
                observation,
                startedNote,
                OutlookStartRecord.ReadNote(OutlookStartRecord.NotRespondingValueName),
                OutlookStartRecord.ReadNote(OutlookStartRecord.WindowSeenValueName),
                OutlookStartLog.EffectivePath);
            int? pid = observation.Windows.ProcessId;
            OutlookConnectRecord? connect = observation.Connect;
            bool connectIsAboutThis = connect != null && (pid == null || connect.OutlookProcessId == null || connect.OutlookProcessId == pid);
            return new OutlookStartHealthView
            {
                State = start.State switch
                {
                    OutlookStartState.Settling => "settling",
                    OutlookStartState.Ready => "ready",
                    OutlookStartState.NotResponding => "not-responding",
                    _ => "not-running",
                },
                Detail = start.Reason,
                ProcessId = pid,
                StartedUtc = observation.ProcessStartUtc,
                StartedBy = pid == null ? null : facts.StartedByServerProcessId != null ? "outlookai" : "unknown",
                StartedByServerProcessId = facts.StartedByServerProcessId,
                HasWindow = pid == null ? (bool?)null : observation.Windows.HasVisibleWindow,
                EverShowedWindow = pid == null ? (bool?)null : facts.EverShowedWindow,
                NotRespondingSinceUtc = facts.NotRespondingSinceUtc,
                StartStep = connectIsAboutThis ? connect!.Step : null,
                StartStepSinceUtc = connectIsAboutThis ? connect!.StepSinceUtc : (DateTime?)null,
                StartStepServerProcessId = connectIsAboutThis ? connect!.ServerProcessId : (int?)null,
                AddInStarted = pid == null ? (bool?)null : observation.AddIn.AsFact,
                LogPath = OutlookStartLog.EffectivePath,
            };
        }

        /// <summary>
        /// The audit log in outlook_health, and the problem when it cannot be written, else null. It is the log this
        /// process writes to, <c>AuditLog.EffectiveDirectory</c>: in a test process that is a folder of its own, and
        /// the log of the user is not touched.
        /// </summary>
        internal static AuditHealthView DescribeAuditLog(out string? problem)
        {
            bool writable = Audit.AuditLog.TryProbeWritable(Audit.AuditLog.EffectiveDirectory, out string? error);
            problem = writable
                ? null
                : "The audit log is not writable (" + (error ?? "unknown") + ") - draft/save/send operations will fail.";

            long unavailable = Audit.AuditLog.WriterLockUnavailable;
            long abandoned = Audit.AuditLog.WriterLockAbandoned;
            return new AuditHealthView
            {
                Path = Audit.AuditLog.EffectiveLogPath,
                Writable = writable,
                Error = error,
                LockTimeouts = Audit.AuditLog.WriterLockTimeouts,
                LockUnavailable = unavailable > 0 ? unavailable : (long?)null,
                LockAbandoned = abandoned > 0 ? abandoned : (long?)null,
            };
        }

        /// <summary>
        /// The kind in the <see cref="Paging"/> tokens of audit_log, which tells them from those of another tool.
        /// </summary>
        internal const string AuditLogTokenKind = "audit_log";

        /// <summary>How many gaps in the log the answer describes; missingLines counts all.</summary>
        internal const int AuditLogGapsShown = 10;

        /// <summary>
        /// What audit_log answers: the newest lines of the log that this process writes to, as filtered, and what could
        /// not be read of it. <paramref name="resumeToken"/> goes on where the page before ended, by the place in the
        /// file. By time it could skip or repeat lines that have the same millisecond.
        /// <para>
        /// It asks Outlook nothing and needs no service, so it works also when Outlook hangs or is not there. The
        /// arguments are checked before the log is opened.
        /// </para>
        /// <para>
        /// Only <c>AuditLog.EffectiveLogPath</c> is read. A token from before that file was moved away is refused, and
        /// an older log beside it is never opened. Reading does not hold up what the server writes
        /// (<see cref="Audit.AuditLogReader"/>).
        /// </para>
        /// </summary>
        public static AuditLogOutcome ReadAuditLog(
            DateTime? afterUtc = null,
            DateTime? beforeUtc = null,
            string? operation = null,
            string? entryId = null,
            int top = AuditLogTopDefault,
            string? resumeToken = null)
        {
            if (afterUtc.HasValue && beforeUtc.HasValue && afterUtc.Value >= beforeUtc.Value)
            {
                throw new ArgumentException(
                    "'after' must be earlier than 'before': no entry can be at or after "
                    + afterUtc.Value.ToString("o", CultureInfo.InvariantCulture) + " and before "
                    + beforeUtc.Value.ToString("o", CultureInfo.InvariantCulture) + ".");
            }

            IReadOnlyList<string>? operations = ParseAuditOperations(operation);
            string? entryIdFilter = ParseAuditEntryId(entryId);
            int effectiveTop = Clamp(top, 1, AuditLogTopCap);
            string fingerprint = AuditLogFingerprint(afterUtc, beforeUtc, operations, entryIdFilter);
            Audit.AuditLogPosition? resumeFrom = string.IsNullOrWhiteSpace(resumeToken)
                ? null
                : ResolveAuditResumeToken(resumeToken!.Trim(), fingerprint);

            string path = Audit.AuditLog.EffectiveLogPath;
            Audit.AuditLogScan scan = Audit.AuditLogReader.Read(
                path, new Audit.AuditLogFilter(afterUtc, beforeUtc, operations, entryIdFilter), effectiveTop, resumeFrom);
            if (resumeFrom != null && scan.Resume != Audit.AuditLogResumeStatus.Resumed)
            {
                throw new ArgumentException(DescribeAuditResumeRefusal(scan.Resume));
            }

            string? nextToken = scan.NextPosition == null ? null : IssueAuditResumeToken(fingerprint, scan.NextPosition);
            return DescribeAuditLogScan(path, scan, top, operations != null, nextToken);
        }

        /// <summary>
        /// The arguments that decide which lines a listing goes through (<see cref="PagingFingerprint"/>), written so
        /// that what filters the same is the same: operations in any order and any case, the EntryID in any case, times
        /// to the tick. <c>top</c> is not part of it, because it can change from page to page.
        /// </summary>
        internal static string AuditLogFingerprint(
            DateTime? afterUtc, DateTime? beforeUtc, IReadOnlyList<string>? operations, string? entryId)
        {
            List<string>? normalized = operations?
                .Select(o => o.ToLowerInvariant())
                .Distinct(StringComparer.Ordinal)
                .OrderBy(o => o, StringComparer.Ordinal)
                .ToList();
            return new PagingFingerprint()
                .Add("after", afterUtc?.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture))
                .Add("before", beforeUtc?.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture))
                .AddList("operation", normalized)
                .Add("entry_id", entryId?.ToUpperInvariant())
                .ToString();
        }

        /// <summary>The nextToken for a page that stopped at <paramref name="next"/>.</summary>
        internal static string IssueAuditResumeToken(string fingerprint, Audit.AuditLogPosition next)
        {
            return Paging.IssueToken(AuditLogTokenKind, fingerprint, new[]
            {
                next.FileIdentity ?? string.Empty,
                next.Offset.ToString(CultureInfo.InvariantCulture),
                Audit.AuditCrc32.ToHex(next.Anchor),
            });
        }

        /// <summary>
        /// The place a resume_token stands for, or an <see cref="ArgumentException"/> that says why it stands for none.
        /// The log is not opened for it. The filters have to be those of the first page; top can differ.
        /// </summary>
        internal static Audit.AuditLogPosition ResolveAuditResumeToken(string token, string fingerprint)
        {
            PageTokenDecision decision = Paging.ResolveToken(
                token, AuditLogTokenKind, fingerprint, out IReadOnlyList<string> position, out IReadOnlyList<string> changed);
            if (decision == PageTokenDecision.RequestChanged)
            {
                throw new ArgumentException(
                    "resume_token continues an audit_log listing made with different filters: "
                    + (changed.Count > 0 ? string.Join(", ", changed) : "a filter") + " changed. Repeat every filter of the "
                    + "call that returned it (top may differ), or leave resume_token out to start again from the newest entry.");
            }

            if (decision == PageTokenDecision.Valid && position.Count == 3
                && long.TryParse(position[1], NumberStyles.None, CultureInfo.InvariantCulture, out long offset)
                && Audit.AuditCrc32.TryParseHex(position[2], out uint anchor))
            {
                return new Audit.AuditLogPosition(position[0].Length > 0 ? position[0] : null, offset, anchor);
            }

            throw new ArgumentException(
                "resume_token is not a token audit_log issued"
                + (decision == PageTokenDecision.OtherKind
                    ? " - it belongs to another tool's paging"
                    : string.Empty)
                + ". Pass the nextToken of a previous audit_log result exactly as it was returned, or leave resume_token "
                + "out to start from the newest entry.");
        }

        /// <summary>Why a token that reads well has nothing to go on with.</summary>
        internal static string DescribeAuditResumeRefusal(Audit.AuditLogResumeStatus status)
        {
            const string StartAgain = " Leave resume_token out to read the live log again from its newest entry.";
            switch (status)
            {
                case Audit.AuditLogResumeStatus.FileMissing:
                    return "The audit log was archived after this resume_token was issued and no new log has been started "
                        + "since, so there is nothing left to continue - an archived log is not readable through this tool."
                        + StartAgain;
                case Audit.AuditLogResumeStatus.FileReplaced:
                    return "The audit log was archived or replaced after this resume_token was issued: the live log is now "
                        + "a different file, and the entries the token pointed into are not in it - an archived log is not "
                        + "readable through this tool." + StartAgain;
                default:
                    return "The audit log no longer matches this resume_token - it was truncated or edited after the token "
                        + "was issued, so where the next page starts is unknown." + StartAgain;
            }
        }

        /// <summary>
        /// What audit_log answers for one reading of the log, with the advice. It stands by itself so that a test can
        /// give it a reading of every kind.
        /// </summary>
        internal static AuditLogOutcome DescribeAuditLogScan(
            string path, Audit.AuditLogScan scan, int requestedTop, bool operationFiltered, string? nextToken = null)
        {
            List<string> advice = new List<string>();
            if (requestedTop > AuditLogTopCap)
            {
                advice.Add("top=" + requestedTop.ToString(CultureInfo.InvariantCulture) + " was reduced to "
                    + AuditLogTopCap.ToString(CultureInfo.InvariantCulture) + ", the most one answer gives. Page through the rest with "
                    + "resume_token=nextToken, or narrow with after/before/operation/entry_id.");
            }

            bool resumed = scan.Resume == Audit.AuditLogResumeStatus.Resumed;
            if (!scan.FileFound)
            {
                advice.Add("There is no audit log at this path yet, so nothing has been recorded since it was started "
                    + "(or since it was last archived). Every change this server makes adds a line.");
            }
            else if (scan.OlderMatches > 0)
            {
                string older = scan.OlderMatches.ToString(CultureInfo.InvariantCulture);
                advice.Add((resumed
                        ? "This page continues the previous one with " + scan.Entries.Count.ToString(CultureInfo.InvariantCulture)
                            + " older matching entries; " + older + " older still remain."
                        : "These are the newest " + scan.Entries.Count.ToString(CultureInfo.InvariantCulture) + " of "
                            + scan.Matched.ToString(CultureInfo.InvariantCulture) + " matching entries; " + older
                            + " older ones remain.")
                    + " For the next page call again with resume_token=nextToken and the same filters, and page until "
                    + "nextToken is absent.");
            }
            else if (resumed)
            {
                advice.Add("This is the last page: no older entry matches.");
            }
            else if (scan.Matched == 0 && scan.LinesScanned > 0)
            {
                advice.Add(operationFiltered && scan.OperationsSeen.Count > 0
                    ? "No entry matched. Operations this log does contain: " + string.Join(", ", scan.OperationsSeen) + "."
                    : "No entry matched these filters.");
            }

            long unparsable = scan.MalformedLines - scan.ChecksumFailures;
            if (unparsable > 0)
            {
                advice.Add(unparsable.ToString(CultureInfo.InvariantCulture) + " line(s) of the log are not in the "
                    + "format this server writes and were skipped - an older version's unstructured lines, or a line "
                    + "damaged by a crash. They are counted, never guessed at.");
            }

            if (scan.ChecksumFailures > 0)
            {
                advice.Add(scan.ChecksumFailures.ToString(CultureInfo.InvariantCulture) + " line(s) failed their checksum - "
                    + "cut short by a crash and joined to the next line, overwritten, or edited - and were left out "
                    + "(damagedLines). Whatever they recorded cannot be trusted.");
            }

            if (scan.MissingLines > 0)
            {
                advice.Add(scan.MissingLines.ToString(CultureInfo.InvariantCulture) + " line(s) are MISSING from the log by "
                    + "the writers' own numbering (sequenceGaps): every writer numbers its lines in this file from 1, and "
                    + "these numbers never arrived - a write that failed, or a crash. Whatever they recorded is not in this "
                    + "answer, so do not read an absence here as proof that something did not happen.");
            }

            if (scan.UnverifiedLines > 0)
            {
                advice.Add(scan.UnverifiedLines.ToString(CultureInfo.InvariantCulture) + " line(s) were written before lines "
                    + "carried a checksum, so they are returned unverified.");
            }

            if (scan.LinesWithoutWriterLock > 0)
            {
                advice.Add(scan.LinesWithoutWriterLock.ToString(CultureInfo.InvariantCulture) + " line(s) were written "
                    + "without the writers' lock (it timed out or could not be taken), so their place in the order is not "
                    + "guaranteed; their content is checksummed like any other line.");
            }

            if (scan.IncompleteLastLine)
            {
                advice.Add("The log's last line was still being written when it was read (or a crash cut it short), so it "
                    + "was left out. Call again to include it.");
            }

            List<AuditLogEntryView> entries = new List<AuditLogEntryView>(scan.Entries.Count);
            foreach (Audit.AuditLogEntry entry in scan.Entries)
            {
                Dictionary<string, string> fields = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (KeyValuePair<string, string> field in entry.Fields)
                {
                    // The first one counts. The server never writes a field twice in a line.
                    if (!fields.ContainsKey(field.Key))
                    {
                        fields.Add(field.Key, field.Value);
                    }
                }

                entries.Add(new AuditLogEntryView
                {
                    Utc = entry.TimestampUtc,
                    Operation = entry.Operation,
                    Pid = entry.Pid,
                    Fields = fields,
                });
            }

            return new AuditLogOutcome
            {
                Path = path,
                Entries = entries,
                Returned = entries.Count,
                Matched = scan.Matched,
                Truncated = scan.OlderMatches > 0,
                OlderMatches = scan.OlderMatches > 0 ? scan.OlderMatches : (long?)null,
                NextToken = nextToken,
                LinesScanned = scan.LinesScanned,
                MalformedLines = scan.MalformedLines > 0 ? scan.MalformedLines : (long?)null,
                DamagedLines = scan.ChecksumFailures > 0 ? scan.ChecksumFailures : (long?)null,
                MissingLines = scan.MissingLines > 0 ? scan.MissingLines : (long?)null,
                SequenceGaps = DescribeAuditGaps(scan),
                UnverifiedLines = scan.UnverifiedLines > 0 ? scan.UnverifiedLines : (long?)null,
                LinesWithoutWriterLock = scan.LinesWithoutWriterLock > 0 ? scan.LinesWithoutWriterLock : (long?)null,
                IncompleteLastLine = scan.IncompleteLastLine ? true : (bool?)null,
                LogMissing = scan.FileFound ? (bool?)null : true,
                Advice = advice.Count > 0 ? advice : null,
            };
        }

        /// <summary>
        /// The gaps in words, such as "pid 4242 run 0a1b2c3d: seq 17-19 (3 lines)", at most
        /// <see cref="AuditLogGapsShown"/>, and a last line when there are more. Null when there are none.
        /// </summary>
        internal static IReadOnlyList<string>? DescribeAuditGaps(Audit.AuditLogScan scan)
        {
            if (scan.Gaps.Count == 0)
            {
                return null;
            }

            List<string> gaps = new List<string>();
            foreach (Audit.AuditLogGap gap in scan.Gaps.Take(AuditLogGapsShown))
            {
                gaps.Add("pid " + gap.Pid.ToString(CultureInfo.InvariantCulture) + " run " + gap.Run + ": seq "
                    + gap.FirstMissing.ToString(CultureInfo.InvariantCulture)
                    + (gap.Count > 1 ? "-" + gap.LastMissing.ToString(CultureInfo.InvariantCulture) : string.Empty)
                    + " (" + gap.Count.ToString(CultureInfo.InvariantCulture) + (gap.Count == 1 ? " line)" : " lines)"));
            }

            if (scan.Gaps.Count > AuditLogGapsShown || scan.Gaps.Count >= Audit.AuditLogReader.GapsCap)
            {
                gaps.Add("more runs are missing than are listed here; missingLines counts every missing line");
            }

            return gaps;
        }

        /// <summary>
        /// Reads the <c>operation</c> of audit_log: names with commas between them, each with <c>*</c> at its end for a
        /// family. Null when there is none. A name that no line can have is refused, so that a typing mistake is not
        /// taken for an operation without lines.
        /// </summary>
        internal static IReadOnlyList<string>? ParseAuditOperations(string? operation)
        {
            if (string.IsNullOrWhiteSpace(operation))
            {
                return null;
            }

            List<string> patterns = new List<string>();
            foreach (string part in operation!.Split(','))
            {
                string pattern = part.Trim();
                if (pattern.Length == 0)
                {
                    continue;
                }

                string name = pattern.EndsWith("*", StringComparison.Ordinal) ? pattern.Substring(0, pattern.Length - 1) : pattern;
                foreach (char c in name)
                {
                    if (!char.IsLetterOrDigit(c) && c != '_' && c != '-')
                    {
                        throw new ArgumentException(
                            "operation '" + pattern + "' is not an operation name: names are letters, digits, '_' and '-', "
                            + "with an optional trailing * for a family (send* matches every send step). Separate several "
                            + "with commas.");
                    }
                }

                patterns.Add(pattern);
            }

            return patterns.Count > 0 ? patterns : null;
        }

        /// <summary>
        /// Reads the <c>entry_id</c> of audit_log: a whole EntryID in hex, or null when there is none. The id of a hit
        /// is refused: to follow it, Outlook can be needed, which this tool never asks.
        /// </summary>
        internal static string? ParseAuditEntryId(string? entryId)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return null;
            }

            string id = entryId!.Trim();
            if (id.Length > 1 && (id[0] == 'h' || id[0] == 'H') && id.Skip(1).All(char.IsDigit))
            {
                throw new ArgumentException(
                    "entry_id takes an EntryID, not a hit id: '" + id + "' names a search result of one session, and the "
                    + "audit log records EntryIDs. read the hit (or take entryId from the result that created the item) "
                    + "and pass that.");
            }

            if (id.Length < MinRawEntryIdHexChars || id.Length % 2 != 0 || !Hex.IsAllDigits(id))
            {
                throw new ArgumentException(
                    "entry_id must be a full EntryID in hex (at least "
                    + MinRawEntryIdHexChars.ToString(CultureInfo.InvariantCulture)
                    + " hex digits), as read, the draft tools and move results return it.");
            }

            return id;
        }

        /// <summary>The accounts, and every mailbox with whether it is shared and whether the index holds it.</summary>
        public AccountsOutcome ListAccounts()
        {
            (IReadOnlyList<ComAccountInfo> accounts, IReadOnlyList<ComStoreDetail> stores) = _gateway.Run(s =>
                (s.GetAccounts(), s.GetStoreDetails()));
            string? mailboxOfUnopened = StoreOpenFailures.AccountOfUnopenedStore(stores, accounts);

            // Of the mailboxes as they are now, like the list itself. An index that does not answer leaves the flag unknown.
            ForgetMailboxLists();
            StoreIndexMap? map = null;
            bool indexAnswered = true;
            try
            {
                map = ReadStoreIndexMap(SearchIndexTimeoutSeconds, null);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                indexAnswered = false;
            }

            HashSet<string?> deliveryStores = new HashSet<string?>(accounts.Select(account => DeliveryStoreIdOf(account, stores)).Where(id => id != null));

            List<StoreView> storeViews = new List<StoreView>(stores.Count);
            IReadOnlyList<LeftOutMailbox> leftOut = LeftOut.Read();
            int[] keptEntryOf = StoreTwins.KeptEntryOf(stores);
            for (int position = 0; position < stores.Count; position++)
            {
                ComStoreDetail store = stores[position];
                if (store.OpenFailure != null)
                {
                    // A mailbox that did not open is listed too, so that it can be told about: by its label, without an
                    // ID, and with what Outlook said.
                    storeViews.Add(new StoreView
                    {
                        DisplayName = store.DisplayName,
                        NameUnreadable = true,
                        OpenFailure = StoreOpenFailures.Describe(store.OpenFailure),
                        MailboxOfAccount = mailboxOfUnopened,
                        LeftOutOfSearches = MarkIn(leftOut, store),
                    });
                    continue;
                }

                // Outlook calls a shared mailbox type 1 and "not cached" also when its mail is on this PC and in the
                // index. So whether the index has it says whether it can be searched, and not that flag. A mailbox of
                // another account of the profile is type 4.
                bool isDelegate = store.ExchangeStoreType == StoreTypes.DelegateMailbox && !deliveryStores.Contains(StoreIdOf(store));

                bool? inLocalIndex = null;
                if (indexAnswered)
                {
                    try
                    {
                        // The mail of a second view is in the index under the mailbox itself.
                        StoreIndexMatch? match = MatchOf(keptEntryOf[position] >= 0 ? stores[keptEntryOf[position]] : store, map);
                        inLocalIndex = map == null ? false : match == null ? null : IsInIndex(match, map, stores, SearchIndexTimeoutSeconds);
                    }
                    catch (Exception ex) when (ex is not OutOfMemoryException)
                    {
                        // The index did not answer, so this stays unknown.
                    }
                }

                bool onlineOnly = IsOnlineOnly(store.ExchangeStoreType, store.IsCachedExchange, inLocalIndex);

                storeViews.Add(new StoreView
                {
                    StoreId = StoreIdOf(store),
                    RootFolderId = OutlookIds.FolderIdFromEntryId(store.RootFolderEntryId),
                    DisplayName = store.DisplayName,

                    // The name here is only a label, and an app would read it as the name of the mailbox.
                    NameUnreadable = store.NameUnreadable ? true : (bool?)null,
                    IsDelegate = isDelegate,
                    IsCachedExchange = store.IsCachedExchange,
                    ExchangeStoreType = store.ExchangeStoreType,
                    OnlineOnly = onlineOnly,
                    LocallySearchable = inLocalIndex ?? !onlineOnly,
                    InLocalIndex = inLocalIndex,
                    LeftOutOfSearches = MarkIn(leftOut, store),

                    // A second view says whose it is. It is no mailbox of its own to search, and its storeId is that of
                    // the mailbox.
                    SecondViewOf = keptEntryOf[position] >= 0 ? stores[keptEntryOf[position]].DisplayName : null,
                });
            }

            return new AccountsOutcome
            {
                Accounts = accounts.Select(a => new AccountView
                {
                    SmtpAddress = a.SmtpAddress,
                    DisplayName = a.DisplayName,
                    DeliveryStore = a.DeliveryStoreDisplayName,
                    DeliveryStoreId = DeliveryStoreIdOf(a, stores),
                }).ToList(),
                Stores = storeViews,
            };
        }

        /// <summary>
        /// Whether a store is read from its server and not kept on this PC. A data file never is, nor a store Outlook
        /// calls cached, though the index may hold nothing of either - a file without mail, or a new account that
        /// Windows Search has not taken in yet. Of the rest, a store the index holds is on this PC whatever Outlook
        /// says, because it says "not cached" of a shared mailbox that is; and one of type 1 stays undecided, so not
        /// online only, while the index does not answer.
        /// </summary>
        internal static bool IsOnlineOnly(int? exchangeStoreType, bool? isCachedExchange, bool? inLocalIndex)
        {
            if (exchangeStoreType == StoreTypes.NotExchange || isCachedExchange == true)
            {
                return false;
            }

            return inLocalIndex.HasValue ? !inLocalIndex.Value : isCachedExchange == false && exchangeStoreType != StoreTypes.DelegateMailbox;
        }

        /// <summary>
        /// What list_signatures answers: each Outlook profile with its accounts and their default signatures, the
        /// folder of the signatures, the policy, roaming, and every signature with its formats and pictures, or with
        /// <paramref name="name"/> that one in full. It comes from the disk and the registry. Outlook is asked only for
        /// the name of its profile, and only when it runs.
        /// </summary>
        public SignaturesOutcome ListSignatures(string? name = null)
        {
            SignatureEnvironment environment = SignatureEnvironment.ReadCurrent();
            string? running = TryReadRunningProfile(out string? runningNote);
            return SignatureListing.Build(environment, running, runningNote, name);
        }

        /// <summary>
        /// The profile that Outlook has open, or null and the reason. Outlook is asked only when it runs, and only for
        /// a short time.
        /// </summary>
        private string? TryReadRunningProfile(out string? note)
        {
            if (!ComGateway.IsOutlookRunning())
            {
                note = "Outlook is not running, so no profile is open: the draft tools will use the profile it starts with - "
                    + "the default profile, unless it is started on another.";
                return null;
            }

            try
            {
                string profile = _gateway.Run(s => s.GetProfileName(), HealthProbeBudgetMs);
                note = null;
                return string.IsNullOrWhiteSpace(profile) ? null : profile;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                note = "Outlook is running but did not say which profile it has open (" + Com.OutlookBusyException.ShortReason(ex) + "); the draft tools "
                    + "read it again when they compose.";
                return null;
            }
        }

        /// <summary>
        /// What manage_signature does: makes, changes and deletes a signature and sets defaults, each after a backup
        /// and where policy and roaming allow it. It uses the disk and the registry and never Outlook. When the line
        /// for the audit log cannot be written the call fails, and its message says what was done. A change that
        /// stopped half way has its line too.
        /// </summary>
        public ManageSignatureOutcome ManageSignature(ManageSignatureRequest request)
        {
            return ManageSignature(() => SignatureManager.Manage(request));
        }

        /// <summary>The same for a change that is given, so that a test can write in a folder of its own.</summary>
        internal static ManageSignatureOutcome ManageSignature(Func<ManageSignatureOutcome> change)
        {
            ManageSignatureOutcome outcome;
            try
            {
                outcome = change();
            }
            catch (SignatureChangeException stopped)
            {
                try
                {
                    AuditSignatureChange(stopped.Done, stopped);
                }
                catch (InvalidOperationException ex)
                {
                    throw new OperationOutcomeException(
                        stopped.Outcome, stopped.Message + " And the audit line could not be written: " + ex.Message, stopped);
                }

                throw;
            }

            try
            {
                AuditSignatureChange(outcome, null);
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The signature operation succeeded (" + outcome.Action + " '" + outcome.Name + "'"
                    + (outcome.BackupPath != null ? ", backup at " + outcome.BackupPath : string.Empty)
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }

            return outcome;
        }

        /// <summary>The line for one change: what it did, and where it stopped when it did not end well.</summary>
        private static void AuditSignatureChange(ManageSignatureOutcome outcome, SignatureChangeException? stopped)
        {
            Audit.AuditLog.Append(
                "manage_signature",
                ("action", outcome.Action),
                ("name", outcome.Name),
                ("filesWritten", outcome.FilesWritten?.Count.ToString(CultureInfo.InvariantCulture)),
                ("formatsWritten", outcome.FormatsWritten != null ? string.Join("+", outcome.FormatsWritten) : null),
                ("picturesAdded", outcome.PicturesAdded?.Count.ToString(CultureInfo.InvariantCulture)),
                ("picturesReplaced", outcome.PicturesReplaced?.Count.ToString(CultureInfo.InvariantCulture)),
                ("picturesRemoved", outcome.PicturesRemoved?.Count.ToString(CultureInfo.InvariantCulture)),
                ("replacements", outcome.Replacements?.Count.ToString(CultureInfo.InvariantCulture)),
                ("filesDeleted", outcome.FilesDeleted?.Count.ToString(CultureInfo.InvariantCulture)),
                ("backupPath", outcome.BackupPath),
                ("profile", outcome.Profile),
                ("defaultAccount", outcome.DefaultSetForAccount),
                ("defaultScope", outcome.DefaultSetScope),
                ("defaultsChanged", Describe(outcome.DefaultsChanged)),
                ("defaultsCleared", Describe(outcome.DefaultsCleared)),
                ("stoppedPartWay", stopped?.InnerException?.GetType().Name),
                ("outcome", stopped?.Outcome));
        }

        /// <summary>Default changes for the audit line: account@profile:scope=value, ';'-separated.</summary>
        private static string? Describe(IReadOnlyList<SignatureDefaultChange>? changes)
        {
            return changes == null || changes.Count == 0
                ? null
                : string.Join(";", changes.Select(c => c.Account + "@" + c.Profile + ":" + c.Scope + "=" + (c.Now ?? "(none)")));
        }

        /// <summary>
        /// One page of list_folders: the folders from <paramref name="offset"/> on, at most
        /// <see cref="FoldersPerCallCap"/>, and whether more come after them.
        /// </summary>
        public static FoldersOutcome PageFolders(ComFolderTree tree, int offset, IReadOnlyList<ComStoreDetail>? stores = null)
        {
            if (tree == null)
            {
                throw new ArgumentNullException(nameof(tree));
            }

            if (offset < 0)
            {
                offset = 0;
            }

            IReadOnlyList<ComFolderInfo> folders = tree.Folders;
            PageWindow window = PageWindow.Of(folders.Count, offset, FoldersPerCallCap);
            List<ComFolderInfo> page = new List<ComFolderInfo>(window.Count);
            for (int i = window.Start; i < window.End; i++)
            {
                page.Add(folders[i]);
            }

            // One block for each mailbox, by its id: two can have one name.
            List<StoreFoldersView> byStore = page
                .GroupBy(f => (Name: f.StoreDisplayName, Id: StoreIdForWalkedFolder(f, tree, stores)))
                .Select(g => new StoreFoldersView
                {
                    StoreId = g.Key.Id,
                    RootFolderId = RootFolderIdForWalkedStore(g.First(), tree),
                    Store = g.Key.Name,

                    // The name here is only a label, and an app would read it as the name of the mailbox.
                    NameUnreadable = StoreNaming.IsUnnamedStoreLabel(g.Key.Name) ? true : (bool?)null,
                    Folders = g.Select(f => new FolderView
                    {
                        FolderId = OutlookIds.FolderIdFromEntryId(f.EntryId),
                        Path = f.Path,
                        Items = f.ItemCount,
                        Unread = f.UnreadCount,
                    }).ToList(),
                })
                .ToList();

            // More pages is one reason for folders to be missing here. The walk itself can also have stopped early, and
            // then no page holds the rest.
            bool morePages = window.HasMore;
            return new FoldersOutcome
            {
                Stores = byStore,
                FolderTotal = folders.Count,
                Offset = offset > 0 ? offset : (int?)null,
                Truncated = morePages || tree.WalkCapReached || tree.NotRead.Count > 0,

                // No next page for folders the walk did not reach: the next call would stop at the same place.
                NextOffset = window.NextOffset,
                WalkCapReached = tree.WalkCapReached ? true : (bool?)null,
                FoldersNotRead = NotReadView.Of(tree.NotRead),
                StoresUnnamed = tree.StoresUnnamed > 0 ? tree.StoresUnnamed : (int?)null,
                StoresUnopened = UnopenedStoreLines(tree.StoresUnopened),
                Advice = DescribeFolderListingCoverage(
                    tree.WalkCapReached, tree.NotRead.Count, tree.StoresUnnamed, UnopenedStoreLines(tree.StoresUnopened)),
            };
        }

        /// <summary>
        /// Each store of <paramref name="unopened"/> as its label and what it answered; null for none.
        /// </summary>
        internal static IReadOnlyList<string>? UnopenedStoreLines(IReadOnlyList<ComStoreRoot>? unopened)
        {
            return unopened == null || unopened.Count == 0
                ? null
                : unopened.Select(s => StoreOpenFailures.Line(s.DisplayName, s.OpenFailure)).ToList();
        }

        /// <summary>
        /// What list_folders says of folders it could not list: a sentence for each reason, with what helps.
        /// </summary>
        public static IReadOnlyList<string>? DescribeFolderListingCoverage(
            bool walkCapReached, int foldersNotRead, int storesUnnamed, IReadOnlyList<string>? storesUnopened = null)
        {
            List<string> advice = new List<string>();
            if (storesUnopened != null && storesUnopened.Count > 0)
            {
                advice.Add("INCOMPLETE LISTING - " + storesUnopened.Count.ToString(CultureInfo.InvariantCulture)
                    + " store(s) would not open, so their folders are not in this tree: " + string.Join("; ", storesUnopened)
                    + ". outlook_health names them; list again once Outlook can open them.");
            }

            if (walkCapReached)
            {
                advice.Add("INCOMPLETE LISTING - the folder walk stopped at its "
                    + FolderWalkAbsoluteCap.ToString(CultureInfo.InvariantCulture)
                    + "-folder cap, so folders (and possibly whole stores, which are walked one after another) are "
                    + "missing from this tree. Paging cannot reach them - the next call re-walks and stops in the "
                    + "same place - so list one store at a time with store_id.");
            }

            if (foldersNotRead > 0)
            {
                advice.Add("INCOMPLETE LISTING - Outlook did not open "
                    + (foldersNotRead == 1 ? "a folder" : foldersNotRead.ToString(CultureInfo.InvariantCulture) + " folders")
                    + ", so what is in " + (foldersNotRead == 1 ? "it" : "them") + " is missing from this tree. foldersNotRead says where and "
                    + "why. List again later; if it stays, tell the user.");
            }

            if (storesUnnamed > 0)
            {
                advice.Add(storesUnnamed.ToString(CultureInfo.InvariantCulture)
                    + " store(s) would not report a display name and are listed under '" + StoreNaming.UnnamedStorePrefix
                    + "N)' labels (nameUnreadable: true). Their folders are real and are listed, and each store's "
                    + "storeId addresses it like any other - the LABEL is only something to read.");
            }

            return advice.Count == 0 ? null : advice;
        }

        private HitSummary RegisterIndexHit(IndexHit hit, int snippetChars)
        {
            string hitId = NextHitId();
            _hits[hitId] = new CachedHit { IndexHit = hit, ConversationId = hit.ConversationId };
            string? snippet = hit.AutoSummary;
            if (snippet != null)
            {
                snippet = snippetChars == 0 ? null : TextCut.Start(snippet, snippetChars);
            }

            return new HitSummary
            {
                Id = hitId,
                Source = "index",
                Subject = hit.Subject,
                FromName = hit.FromName,
                FromAddress = hit.FromAddress,
                ReceivedUtc = hit.DateReceivedUtc,
                Store = FreshMerge.ResolveHitStore(hit),

                // The EntryID in the address of a hit in a shared mailbox names the mailbox of its owner.
                StoreId = hit.StoreType == 1 ? hit.StoreId : OutlookIds.StoreIdOfEntryId(hit.EntryIdHex),
                Folder = DescribeHitFolder(hit),
                Snippet = snippet,
                SizeBytes = hit.SizeBytes,
                IsRead = hit.IsRead,
                HasAttachments = hit.HasAttachments,
                IsAttachmentHit = hit.IsAttachmentHit,
                AttachmentFileName = hit.AttachmentFileName,
                ConversationId = hit.ConversationId,
                // Only when this is no ordinary mail. The index does not open the item, so this is its kind
                // (System.Kind), marked as such.
                ItemClass = MailItemAdmission.DescribeIndexRowClass(hit.Kinds, hit.IsAttachmentHit),
            };
        }

        private HitSummary RegisterLiveHit(ComMailBrief item, int snippetChars, string source = "live")
        {
            string hitId = NextHitId();
            _hits[hitId] = new CachedHit
            {
                ConversationId = item.ConversationId,
                WaitsToBeSent = WaitsToBeSent(item),
                LocatedEntryId = item.EntryId,
                LocatedStoreId = item.StoreId,
                LocatedVia = source == "live" ? "sweep" : "conversation",
            };

            string? snippet = null;
            if (snippetChars > 0 && item.Body != null)
            {
                snippet = TextCut.Start(item.Body.Replace("\r", " ").Replace("\n", " ").Trim(), snippetChars);
            }

            return new HitSummary
            {
                Id = hitId,
                Source = source,
                Subject = item.Subject,
                FromName = item.SenderName,
                FromAddress = item.SenderAddress,
                ReceivedUtc = item.ReceivedTime,
                Store = item.StoreDisplayName,
                StoreId = OutlookIds.StoreIdOfEntryId(item.FolderEntryId ?? item.EntryId),

                // The whole path in the mailbox, as for a hit of the index; the bare name only where the path is not
                // known.
                Folder = item.FolderPath ?? item.FolderName,
                FolderId = OutlookIds.FolderIdFromEntryId(item.FolderEntryId),
                FolderKind = item.FolderKind,
                Snippet = snippet,
                SizeBytes = item.SizeBytes,
                IsRead = item.IsRead,
                HasAttachments = item.HasAttachments,
                IsAttachmentHit = false,
                ConversationId = item.ConversationId,
                // Only when this is no ordinary mail. Outlook opened the item, so this is its real class.
                ItemClass = MailItemAdmission.DescribeComItemClass(item.MessageClass),
            };
        }

        /// <summary>The index's own entry of the mail an attachment is in; null when it has none, or no longer.</summary>
        private IndexHit? MailOf(IndexHit attachment)
        {
            if (attachment.StorePrefix == null || attachment.ParentItemUrl == null)
            {
                return null;
            }

            IndexHit? mail;
            try
            {
                mail = _index.FindItem(attachment.StorePrefix, attachment.ParentItemUrl, SearchIndexTimeoutSeconds);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // An error of its own: this runs inside a call to Outlook, which would take one of the index for an
                // Outlook that went away.
                throw new InvalidOperationException(
                    "The search index did not say which mail this attachment is in (" + ex.GetType().Name + "). Check outlook_health and retry.");
            }

            if (mail != null)
            {
                mail.StoreDisplayName = attachment.StoreDisplayName;
                mail.StoreEntryId = attachment.StoreEntryId;
                mail.StoreId = attachment.StoreId;
            }

            return mail;
        }

        /// <param name="budgetMs">The time finding the mail of a hit may take, for a caller with a time of its own; null for that of any call.</param>
        private (string EntryId, string? StoreId, string? LocatedVia, long LocateMs, string? HitId) ResolveToEntryId(string id, int? budgetMs = null)
        {
            if (_hits.TryGetValue(id, out CachedHit? cached))
            {
                if (cached.LocatedEntryId != null)
                {
                    // Outlook is not asked. What is reported is how this call found the mail; LocatedVia keeps how it
                    // was found first.
                    return (cached.LocatedEntryId, cached.LocatedStoreId, "cached", 0, id);
                }

                // Looked up only now, because it takes about 2 s for a hit.
                IndexHit hit = cached.IndexHit
                    ?? throw new InvalidOperationException("Hit cache entry is unlocatable.");
                Stopwatch stopwatch = Stopwatch.StartNew();
                HitLocationResult Locate(IOutlookSession s) => HitLocator.Locate(s, hit, () => MailOf(hit));
                HitLocationResult location = budgetMs.HasValue
                    ? _gateway.Run(Locate, budgetMs.Value, allowConnectFloor: true)
                    : _gateway.Run(Locate);
                stopwatch.Stop();
                if (location.EntryId == null)
                {
                    // What helps depends on the reason: for a folder that is gone, a new search gives the same hit
                    // again.
                    throw new InvalidOperationException(LocateFailureAdvice.Describe(location.Error));
                }

                // The mailbox it was found in. Null when Outlook did not say; then a later call looks in each mailbox,
                // as for a bare EntryID.
                string? storeId = string.IsNullOrEmpty(location.StoreId) ? null : location.StoreId;

                cached.LocatedEntryId = location.EntryId;
                cached.LocatedStoreId = storeId;
                cached.LocatedVia = location.Tier switch
                {
                    HitLocationTier.EntryId => "entryId",
                    HitLocationTier.UrlSegments => "urlSegments",
                    HitLocationTier.DelegateLeafName => "delegateLeafName",
                    _ => "itemPathDisplay",
                };
                return (cached.LocatedEntryId, storeId, cached.LocatedVia, stopwatch.ElapsedMilliseconds, id);
            }

            // An EntryID. Anything of this length that is hex goes to Outlook, which says whether it opens. Most are
            // far longer.
            if (id.Length >= MinRawEntryIdHexChars && id.Length % 2 == 0 && Hex.IsAllDigits(id))
            {
                return (id, null, "directEntryId", 0, null);
            }

            throw new ArgumentException(
                "Unknown id '" + id + "'. Pass a hit id from a previous search/thread call in this session, or a full EntryID hex string.");
        }

        /// <summary>
        /// Why outlook_health did not get Outlook's list of mailboxes: that Outlook did not answer in time, or what
        /// else went wrong.
        /// </summary>
        public static string DescribeStoreProbeFailure(Exception ex, int budgetMs)
        {
            if (ex is Com.OutlookBusyException busy)
            {
                return "Outlook's stores were not read: " + busy.Message + " Nothing is wrong: a call that needs Outlook "
                    + "waits for its turn, search too.";
            }

            switch (SortStoreListFailure(ex, out string cause))
            {
                case StoreListFailure.NoAnswer:
                    return "Outlook is running but did not answer within "
                        + (budgetMs / 1000).ToString(CultureInfo.InvariantCulture)
                        + "s when asked for its stores (" + cause + "). It may be busy, showing a dialog, or not "
                        + "responding. A search is refused until it answers.";
                case StoreListFailure.NotAttached:
                    return "Outlook is running but OutlookAI could not attach to it to read its store list (" + cause
                        + "). A search is refused until that works.";
                default:
                    return "Outlook is running but OutlookAI could not read its store list: " + cause
                        + ". A search is refused until that works.";
            }
        }

        /// <summary>The stores of <paramref name="listing"/> that would not open, for outlook_health.</summary>
        internal static IReadOnlyList<StoreNotOpenedView>? DescribeStoresNotOpened(
            IReadOnlyList<ComStoreDetail> listing, IReadOnlyList<ComAccountInfo>? accounts)
        {
            IReadOnlyList<ComStoreDetail> unopened = StoreOpenFailures.Unopened(listing);
            if (unopened.Count == 0)
            {
                return null;
            }

            string? account = StoreOpenFailures.AccountOfUnopenedStore(listing, accounts);
            return unopened.Select(s => new StoreNotOpenedView
            {
                Position = s.ProfilePosition,
                Store = s.DisplayName,
                Failure = s.OpenFailure!,
                Reason = StoreOpenFailures.Describe(s.OpenFailure),
                MailboxOfAccount = account,
            }).ToList();
        }

        /// <summary>The profile's accounts within <paramref name="budgetMs"/>, or null when Outlook would not say.</summary>
        private IReadOnlyList<ComAccountInfo>? TryGetAccounts(int budgetMs)
        {
            try
            {
                return _gateway.Run(s => s.GetAccounts(), budgetMs);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>What is known of the index as a whole.</summary>
        public enum IndexCurrency
        {
            /// <summary>It holds mail, and how old the newest is.</summary>
            Measured = 0,

            /// <summary>It answers and holds no mail at all, so it can serve no search.</summary>
            NoMailAtAll = 1,

            /// <summary>It did not answer, so nothing is known.</summary>
            Unavailable = 2,
        }

        /// <summary>
        /// What is known of the index as a whole. An index without mail and one that did not answer both give no newest
        /// mail, and have to be told apart: only the first one answers.
        /// </summary>
        public static IndexCurrency ClassifyIndexCurrency(string provider, DateTime? newestIndexedUtc)
        {
            if (provider == null || provider.StartsWith("unavailable", StringComparison.Ordinal))
            {
                return IndexCurrency.Unavailable;
            }

            return newestIndexedUtc.HasValue ? IndexCurrency.Measured : IndexCurrency.NoMailAtAll;
        }

        /// <summary>
        /// The mailboxes of Outlook that the index holds nothing of. <paramref name="probe"/> says of one whether the
        /// index holds it, with null for not known; only a plain no counts.
        /// <para>
        /// That a mailbox is not in <paramref name="indexKnownStores"/> says nothing. That list comes from a sample
        /// that misses small mailboxes, and a shared mailbox is filed under its owner.
        /// </para>
        /// </summary>
        public static IReadOnlyList<string> StoresMissingFromIndex(
            IReadOnlyList<string>? comStoreNames,
            IReadOnlyCollection<string>? indexKnownStores,
            Func<string, bool?> probe)
        {
            if (probe == null)
            {
                throw new ArgumentNullException(nameof(probe));
            }

            if (comStoreNames == null || comStoreNames.Count == 0)
            {
                return Array.Empty<string>();
            }

            HashSet<string> known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string store in indexKnownStores ?? Array.Empty<string>())
            {
                known.Add(store);
            }

            List<string> missing = new List<string>();
            foreach (string store in comStoreNames)
            {
                if (store == null || known.Contains(store) || missing.Contains(store, StringComparer.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (probe(store) == false)
                {
                    missing.Add(store);
                }
            }

            return missing;
        }

        /// <summary>
        /// Adds a row for each mailbox that Outlook has and the index holds nothing of, and a problem that names them.
        /// This is for a report without a store map (<see cref="AddPerStoreFromMap"/> is for one with). A plain no is
        /// then known in one case only: the index lists no mailbox of this user at all. Nothing is said when the list
        /// did not read.
        /// <para>
        /// Left out when the rows are not complete (<paramref name="perStoreComplete"/>) or Outlook gave no list,
        /// because mailboxes would then be called missing that are not.
        /// </para>
        /// </summary>
        private void AddStoresMissingFromIndex(
            List<StoreStaleness> perStore,
            IReadOnlyList<string>? comStoreNames,
            bool perStoreComplete,
            System.Diagnostics.Stopwatch indexClock,
            List<string> problems)
        {
            if (!perStoreComplete || comStoreNames == null || comStoreNames.Count == 0)
            {
                return;
            }

            List<string> indexed = new List<string>(perStore.Count);
            foreach (StoreStaleness row in perStore)
            {
                indexed.Add(row.Store);
            }

            bool? any = NoStoreIndexMapBecause() == null ? false : (bool?)null;
            IReadOnlyList<string> missing = StoresMissingFromIndex(comStoreNames, indexed, _ => any);

            foreach (string store in missing)
            {
                perStore.Add(new StoreStaleness { Store = store, InLocalIndex = false });
            }

            if (missing.Count > 0)
            {
                problems.Add(DescribeStoresMissingFromIndex(missing));
            }
        }

        /// <summary>outlook_health's problem for stores the index holds nothing for.</summary>
        private static string DescribeStoresMissingFromIndex(IReadOnlyList<string> missing)
        {
            return "Outlook has " + missing.Count.ToString(CultureInfo.InvariantCulture)
                + " store(s) the local index holds nothing for (" + string.Join(", ", missing)
                + "). A search that covers one is refused while it holds mail. To have it indexed, tick Microsoft Outlook in "
                + "Windows' Indexing Options and leave Outlook running until index.perStore shows it as inLocalIndex. When it does not come in, this helps. "
                + SearchRefusalTexts.RestartFirst + " "
                + "Until then show_search_results, which searches with Outlook itself, still finds its mail.";
        }

        /// <summary>The problem for mailboxes that the index cannot tell from another one.</summary>
        internal static string DescribeUnmatchableStores(IReadOnlyList<string> stores)
        {
            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            return "The local index cannot tell " + stores.Count.ToString(CultureInfo.InvariantCulture)
                + " store(s) of this profile apart from another store (" + string.Join(", ", stores)
                + "): each shares both the name and the hash of an index store with another, so the index cannot "
                + "say whose mail it holds, and a search that covers one is refused while it holds mail. Rename one store of each "
                + "pair in Outlook (File > Account Settings > Data Files > Settings) so the index files it apart.";
        }

        /// <summary>
        /// The index stores of <paramref name="copies"/>, one <c>name($hash)</c> each, capped at
        /// <see cref="SweptFolderListCap"/>, or null when there are none.
        /// </summary>
        internal static IReadOnlyList<string>? CopySegments(IReadOnlyList<StoreIndexCopies> copies)
        {
            List<string> segments = (copies ?? Array.Empty<StoreIndexCopies>())
                .SelectMany(c => c.Copies)
                .Select(r => r.StoreSegment)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            return segments.Count == 0 ? null : segments.Take(SweptFolderListCap).ToList();
        }

        /// <summary>
        /// What outlook_health says of the places in the index that carry the name of a mailbox which is tied to
        /// another place (<see cref="StoreIndexCopies"/>).
        /// </summary>
        internal static string DescribeStoreCopiesLeftOut(IReadOnlyList<StoreIndexCopies> copies)
        {
            if (copies == null)
            {
                throw new ArgumentNullException(nameof(copies));
            }

            string each = string.Join("; ", copies.Select(c =>
                "'" + c.Store.Store.DisplayName + "' is searched through " + c.Live.StoreSegment
                + ", and " + string.Join(", ", c.Copies.Select(r => r.StoreSegment)) + " left out"));
            return "Searches leave out index stores that carry the name of a store of this profile and not its hash - " + each
                + ". Windows Search keeps such an old copy after an Outlook data file is moved or made anew, and another Outlook "
                + "profile's store of the same name looks the same. A rebuild of the index removes an old copy: " + SearchRefusalTexts.RebuildSteps;
        }

        /// <summary>
        /// The rows of outlook_health with a store map: one for each mailbox of the profile, by the name Outlook gives
        /// it, with how it was tied to the index (<see cref="StoreStaleness.MatchedBy"/>) and whether its place holds
        /// anything. A place can be there and hold nothing, and then the mailbox counts as not in the index. One that
        /// the index cannot tell from another is neither in nor out, and a problem names it.
        /// <para>
        /// After <see cref="HealthPerStoreIndexBudgetMs"/> the rest is left out, and then no mailbox is called missing.
        /// </para>
        /// </summary>
        private void AddPerStoreFromMap(
            StoreIndexMap map,
            IndexSearchService index,
            List<StoreStaleness> perStore,
            System.Diagnostics.Stopwatch indexClock,
            List<string> advice,
            List<string> problems)
        {
            var unmatchable = new List<string>();
            var secondViewRows = new List<(StoreStaleness Row, string? Kept)>();
            bool complete = true;
            foreach (StoreIndexMatch match in map.Stores)
            {
                if (indexClock.ElapsedMilliseconds > HealthPerStoreIndexBudgetMs)
                {
                    complete = false;
                    advice.Add("The newest indexed mail is not given for every store, because the index was slow to answer. The figure "
                        + "for all stores together is right.");
                    break;
                }

                StoreStaleness row = DescribeStoreMatch(match);
                perStore.Add(row);
                if (match.Kind == StoreIndexMatchKind.SecondView)
                {
                    // Not looked up and never missing: its mail is in the index under the mailbox itself, whose row
                    // says so.
                    secondViewRows.Add((row, match.Store.SecondViewOf));
                    continue;
                }

                // The other places of its name, which belong to no mailbox here.
                row.StoreCopies = CopySegments(map.Copies.Where(c => ReferenceEquals(c.Store, match)).ToList());
                if (match.Root != null)
                {
                    row.NewestIndexedUtc = index.GetStaleness(match.Root.StorePrefix, commandTimeoutSeconds: HealthIndexTimeoutSeconds)
                        .NewestIndexedReceivedUtc;
                }

                row.InLocalIndex = row.NewestIndexedUtc.HasValue
                    ? true
                    : IsInIndex(match, map, LastKnownStoreListing() ?? Array.Empty<ComStoreDetail>(), HealthIndexTimeoutSeconds);
                if (match.Kind == StoreIndexMatchKind.Ambiguous)
                {
                    unmatchable.Add(match.Store.DisplayName);
                }
            }

            if (unmatchable.Count > 0)
            {
                problems.Add(DescribeUnmatchableStores(unmatchable));
            }

            // A second view has what the row of the mailbox says.
            foreach ((StoreStaleness viewRow, string? kept) in secondViewRows)
            {
                viewRow.InLocalIndex = perStore.FirstOrDefault(r => r.MatchedBy != "secondView"
                    && string.Equals(r.Store, kept, StringComparison.Ordinal))?.InLocalIndex;
            }

            List<StoreIndexMatch> secondViews = map.Stores.Where(m => m.Kind == StoreIndexMatchKind.SecondView).ToList();
            if (secondViews.Count > 0)
            {
                advice.Add(string.Join(" ", secondViews.Select(m =>
                    "'" + m.Store.DisplayName + "' is " + DescribeSecondView(m.Store.SecondViewOf) + ".")));
            }

            // Of all mailboxes, also of those the time was not enough for.
            if (map.Copies.Count > 0)
            {
                advice.Add(DescribeStoreCopiesLeftOut(map.Copies));
            }

            if (complete)
            {
                List<string> missing = perStore
                    .Where(r => r.InLocalIndex == false && r.MatchedBy != "secondView")
                    .Select(r => r.Store)
                    .ToList();
                if (missing.Count > 0)
                {
                    problems.Add(DescribeStoresMissingFromIndex(missing));
                }
            }
        }

        /// <summary>
        /// Whether the index holds anything of a mailbox: at the place it is tied to, or below an account that opened
        /// it where it is a shared one. Null when the index cannot tell its mail from that of another mailbox.
        /// </summary>
        private bool? IsInIndex(StoreIndexMatch mailbox, StoreIndexMap map, IReadOnlyList<ComStoreDetail> open, int timeoutSeconds)
        {
            if (map.CannotTell(mailbox))
            {
                return null;
            }

            if (mailbox.Root != null)
            {
                return _index.ScopeHasAnyItem(mailbox.Root.StorePrefix, timeoutSeconds);
            }

            List<IReadOnlyList<string>?> places = mailbox.Store.SharedNames.Select(name => SharedPlacesOf(mailbox, name, map, open, timeoutSeconds)).ToList();
            return places.Any(p => p?.Count > 0) ? true : places.Contains(null) ? (bool?)null : false;
        }

        /// <summary>
        /// Where the index has a shared mailbox: under its name, below each account of this profile that opened it. A
        /// place that belongs to no mailbox here is of another profile or an old copy, and is left out. Where another
        /// open mailbox has the same name, both are counted as the check of a search does; null when the numbers do not
        /// say whose it is.
        /// </summary>
        private IReadOnlyList<string>? SharedPlacesOf(
            StoreIndexMatch mailbox, string sharedName, StoreIndexMap map, IReadOnlyList<ComStoreDetail> open, int timeoutSeconds)
        {
            if (MailboxesCalled(sharedName, map).Count > 1)
            {
                return AccountsHolding(mailbox, sharedName, open, map, CountIndex(IndexStoresOf(map), timeoutSeconds), timeoutSeconds * 1000, out _)
                    ?.Select(account => DelegateScope(account, sharedName)).ToList();
            }

            return map.Tied
                .Select(account => DelegateScope(account, sharedName))
                .Where(scope => _index.ScopeHasAnyItem(scope, timeoutSeconds))
                .ToList();
        }

        /// <summary>
        /// What a row of outlook_health says about how a mailbox was tied to the index, and why it was not. The index
        /// is not asked.
        /// </summary>
        public static StoreStaleness DescribeStoreMatch(StoreIndexMatch match)
        {
            if (match == null)
            {
                throw new ArgumentNullException(nameof(match));
            }

            string matchedBy;
            switch (match.Kind)
            {
                case StoreIndexMatchKind.NameAndHash:
                    matchedBy = "nameAndHash";
                    break;
                case StoreIndexMatchKind.Ambiguous:
                    matchedBy = "ambiguous";
                    break;
                case StoreIndexMatchKind.Delegate:
                    matchedBy = "delegateFolder";
                    break;
                case StoreIndexMatchKind.SecondView:
                    matchedBy = "secondView";
                    break;
                default:
                    matchedBy = "none";
                    break;
            }

            return new StoreStaleness
            {
                StoreId = match.Store.StoreId,
                Store = match.Store.DisplayName,
                MatchedBy = matchedBy,
                MatchedInput = match.Input.HasValue ? DescribeMatchInput(match.Input.Value) : null,
                IndexStore = match.Kind == StoreIndexMatchKind.Ambiguous
                    ? string.Join(", ", match.Contested.Select(r => r.StoreSegment))
                    : match.Root?.StoreSegment,
                MatchNote = match.Kind == StoreIndexMatchKind.SecondView ? DescribeSecondView(match.Store.SecondViewOf) : match.Note,
            };
        }

        /// <summary>
        /// What outlook_health says of a second view of a mailbox. It is no fault: the mail is in the index under the
        /// mailbox itself, and searches cover it once.
        /// </summary>
        internal static string DescribeSecondView(string? keptEntry)
        {
            return "a second view of an indexed mailbox: the same mailbox is the store '" + keptEntry + "', which holds its "
                + "mail in the index, and list_folders, find_folder, every ID and every search cover it once, through that store";
        }

        /// <summary>The word for a <see cref="StoreHashInput"/> (<see cref="StoreStaleness.MatchedInput"/>).</summary>
        internal static string DescribeMatchInput(StoreHashInput input)
        {
            switch (input)
            {
                case StoreHashInput.ProfileMappingSignature:
                    return "profileMappingSignature";
                case StoreHashInput.MappingSignature:
                    return "mappingSignature";
                case StoreHashInput.EntryIdAndPath:
                    return "entryIdAndPath";
                default:
                    return "entryId";
            }
        }

        /// <summary>
        /// Adds to the mailboxes that the index was seen to have those that Outlook has, because the sample misses
        /// small quiet ones. Only for outlook_health: Outlook is asked for a short time, and it stops when the time for
        /// the index is used up.
        /// </summary>
        private void EnsureCatalogCoverageFromCom(System.Diagnostics.Stopwatch indexClock)
        {
            IReadOnlyList<ComStoreDetail> stores = _gateway.Run(GetStoreDetails, HealthProbeBudgetMs);
            foreach (ComStoreDetail store in stores)
            {
                if (indexClock.ElapsedMilliseconds > HealthPerStoreIndexBudgetMs)
                {
                    return;
                }

                if (store.DisplayName.IndexOf('@') < 0)
                {
                    continue;
                }

                bool known = GetCatalog(HealthIndexTimeoutSeconds).Any(s =>
                    string.Equals(s.StoreDisplayName, store.DisplayName, StringComparison.OrdinalIgnoreCase));
                if (known)
                {
                    continue;
                }

                StoreScopeInfo? targeted = _index.TryDiscoverStoreScopeByAddress(
                    store.DisplayName, HealthIndexTimeoutSeconds);
                if (targeted != null)
                {
                    InvalidateCatalog(targeted);
                }
            }
        }

        /// <summary>
        /// Where the index has a delegate mailbox: below the place of its owner, then the store type <c>/1/</c>, then
        /// its name as the index writes a name (<see cref="MapiUrlSegment.Encode"/>).
        /// </summary>
        internal static string DelegateScope(StoreScopeInfo owner, string delegateDisplayName)
        {
            return owner.StorePrefix + "/1/" + MapiUrlSegment.Encode(delegateDisplayName);
        }

        /// <summary>
        /// The mailboxes that a search, the index and outlook_health have to cover: all but the second views of a
        /// mailbox (<see cref="StoreTwins"/>), so each one once.
        /// </summary>
        internal static IReadOnlyList<ComStoreDetail> WithoutSecondViews(IReadOnlyList<ComStoreDetail> stores)
        {
            int[] keptEntryOf = StoreTwins.KeptEntryOf(stores);
            return stores.Where((d, i) => keptEntryOf[i] < 0).ToList();
        }

        /// <summary>
        /// The folder paths of one mailbox from Outlook, kept for <see cref="FolderPathCacheTtl"/>. Null when Outlook
        /// gave none; the caller then searches the whole mailbox.
        /// <para>
        /// Whether the walk stopped early comes and is kept with them: a search in a delegate folder goes by the names
        /// in this list, and a short list would leave mail out without a word.
        /// </para>
        /// </summary>
        private ComFolderPathList? TryGetFolderPaths(string store, string? storeEntryId)
        {
            string key = string.IsNullOrEmpty(storeEntryId) ? store : storeEntryId!;
            Dictionary<string, (ComFolderPathList Paths, DateTime FetchedUtc)> kept;
            lock (_catalogLock)
            {
                // After Outlook went away another list stands here, so what this Outlook answers is then kept nowhere.
                kept = _folderPaths;

                // MonotonicClock, because only the time between two readings counts.
                if (kept.TryGetValue(key, out (ComFolderPathList Paths, DateTime FetchedUtc) cached)
                    && MonotonicClock.UtcNow - cached.FetchedUtc <= FolderPathCacheTtl)
                {
                    return cached.Paths;
                }
            }

            ComFolderPathList paths;
            try
            {
                paths = _gateway.Run(s => s.ListFolderPaths(store, storeEntryId, FolderWalkAbsoluteCap));
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }

            if (paths.Paths.Count == 0)
            {
                return null;
            }

            lock (_catalogLock)
            {
                kept[key] = (paths, MonotonicClock.UtcNow);
            }

            return paths;
        }

        /// <summary>
        /// The mailboxes that the index was seen to have, asked for once in this process.
        /// <paramref name="commandTimeoutSeconds"/> is for the call that asks; each caller gives its own, because the
        /// usual 30 s is longer than outlook_health may take in all.
        /// </summary>
        private IReadOnlyList<StoreScopeInfo> GetCatalog(int? commandTimeoutSeconds)
        {
            lock (_catalogLock)
            {
                if (_catalog != null)
                {
                    return _catalog;
                }
            }

            IReadOnlyList<StoreScopeInfo> discovered = _index.DiscoverStoreScopes(StoreDiscoverySampleSize, commandTimeoutSeconds);
            lock (_catalogLock)
            {
                return _catalog ??= discovered;
            }
        }

        /// <summary>
        /// Each mailbox of the profile with its own place in the index (<see cref="StoreIndexMatcher"/>: by name and
        /// hash, never by a guess). It is the one way a mailbox is found in the index. Null when there is no map
        /// (<see cref="NoStoreIndexMapBecause"/>).
        /// <para>
        /// It is made from Outlook's list of mailboxes, the last one when Outlook does not answer now, and a new
        /// listing of the index. It is kept for <see cref="StoreDetailsCacheTtl"/>. After a failure it is not tried
        /// again for <see cref="StoreIndexMapRetryInterval"/>, so that an Outlook that hangs costs one try a minute,
        /// unless <paramref name="retryNow"/> is set by a caller that can decide nothing without it.
        /// <paramref name="comBudgetMs"/> is how long Outlook is waited for, when the caller has little time.
        /// </para>
        /// </summary>
        private StoreIndexMap? TryGetStoreIndexMap(int? commandTimeoutSeconds, int? comBudgetMs = null, bool retryNow = false)
        {
            DateTime askedUtc;
            int forgotten;
            lock (_catalogLock)
            {
                askedUtc = MonotonicClock.UtcNow;
                forgotten = _listsForgotten;
                if (_storeIndexMapForgotten == forgotten)
                {
                    if (_storeIndexMap != null && askedUtc - _storeIndexMapAskedUtc <= StoreDetailsCacheTtl)
                    {
                        return _storeIndexMap;
                    }

                    if (!retryNow && askedUtc - _storeIndexMapFailedUtc < StoreIndexMapRetryInterval)
                    {
                        return null;
                    }
                }
            }

            StoreIndexMap? map = BuildStoreIndexMap(commandTimeoutSeconds, comBudgetMs, out string? noMapBecause);
            lock (_catalogLock)
            {
                // Two callers can build one at the same time: the one that began last is kept.
                if (askedUtc >= _storeIndexMapAskedUtc)
                {
                    _storeIndexMap = map;
                    _noStoreIndexMapBecause = noMapBecause;
                    _storeIndexMapAskedUtc = askedUtc;
                    _storeIndexMapForgotten = forgotten;
                    if (map == null)
                    {
                        _storeIndexMapFailedUtc = MonotonicClock.UtcNow;
                    }
                }
            }

            return map;
        }

        private StoreIndexMap? BuildStoreIndexMap(int? commandTimeoutSeconds, int? comBudgetMs, out string? noMapBecause)
        {
            noMapBecause = null;
            IReadOnlyList<ComStoreDetail>? stores;
            try
            {
                stores = comBudgetMs.HasValue
                    ? _gateway.Run(GetStoreDetails, comBudgetMs.Value)
                    : _gateway.Run(s => GetStoreDetails(s));
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // Outlook did not answer. Its last list is still right: the id and the name of a mailbox do not change
                // while it is open.
                stores = LastKnownStoreDetails();
                if (stores == null)
                {
                    noMapBecause = "Outlook gave no list of its mailboxes";
                    return null;
                }
            }

            string? profile = null;
            if (stores.Any(d => d.ExchangeProfileSectionHex != null))
            {
                try
                {
                    profile = comBudgetMs.HasValue
                        ? _gateway.Run(s => s.GetProfileName(), comBudgetMs.Value)
                        : _gateway.Run(s => s.GetProfileName());
                    lock (_catalogLock)
                    {
                        _lastProfileName = profile;
                    }
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    lock (_catalogLock)
                    {
                        profile = _lastProfileName;
                    }
                }

                // Without it the hash of an Exchange mailbox is not known, and the map would say for minutes that a
                // mailbox is missing which the index has.
                if (string.IsNullOrEmpty(profile))
                {
                    noMapBecause = "Outlook did not say which profile it runs with, and where the index files an Exchange mailbox cannot be told without it";
                    return null;
                }
            }

            IReadOnlyList<StoreScopeInfo> roots;
            try
            {
                roots = _index.ListStoreRoots(IndexSearchService.CurrentUserMapiRoot(), commandTimeoutSeconds);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                noMapBecause = "the index did not give its list of mailboxes";
                return null;
            }

            // Outlook never gave the index anything, so it holds no mailbox of this user.
            if (roots.Count == 0)
            {
                return null;
            }

            // A second view of a mailbox is matched as one, and takes no place of its own.
            int[] keptEntryOf = StoreTwins.KeptEntryOf(stores);
            return StoreIndexMatcher.Match(
                stores.Select((d, i) => ToIndexIdentity(
                    d, profile, keptEntryOf[i] >= 0 ? stores[keptEntryOf[i]].DisplayName : null, SharedNamesOf(d, stores))).ToList(),
                roots);
        }

        /// <summary>
        /// The mailboxes of Outlook's last list that opened, whatever its age, or null when Outlook has not answered
        /// since this server started.
        /// </summary>
        private IReadOnlyList<ComStoreDetail>? LastKnownStoreDetails()
        {
            lock (_catalogLock)
            {
                return _storeList?.Opened;
            }
        }

        /// <summary>
        /// Outlook's last list, with the mailboxes that did not open (<see cref="GetStoreListing"/>), or null when
        /// Outlook has not answered since this server started.
        /// </summary>
        private IReadOnlyList<ComStoreDetail>? LastKnownStoreListing()
        {
            lock (_catalogLock)
            {
                return _storeList?.All;
            }
        }

        /// <summary>
        /// What the hash of a mailbox in the index can be made of, as Microsoft documents it
        /// (<see cref="StoreHash.Candidates"/>): its StoreID for every store, and for an Exchange store, or one whose
        /// kind would not read, also its mapping signature - from the store object, and from the profile section
        /// Outlook keeps the account's copy in - and its offline-store path.
        /// </summary>
        internal static StoreIndexIdentity ToIndexIdentity(
            ComStoreDetail detail, string? profileName, string? secondViewOf = null, IReadOnlyList<string>? sharedNames = null)
        {
            bool exchange = detail.ExchangeStoreType != StoreTypes.NotExchange;
            string? profileSignature = exchange && detail.ExchangeProfileSectionHex != null
                ? OutlookProfileSections.TryReadMappingSignatureHex(profileName, detail.ExchangeProfileSectionHex)
                : null;
            return new StoreIndexIdentity(
                detail.DisplayName,
                detail.ExchangeStoreType,
                StoreHash.Candidates(
                    detail.StoreId,
                    exchange,
                    publicStore: detail.ExchangeStoreType == StoreTypes.PublicFolders,
                    detail.MappingSignatureHex,
                    profileSignature,
                    exchange ? detail.FilePath : null),
                detail.NameUnreadable,
                detail.FilePath,
                detail.OwnName,
                detail.StoreId,
                StoreIdOf(detail),
                secondViewOf,
                sharedNames);
        }

        /// <summary>
        /// The names a mailbox has in the index below an account that opened it: its own when it is shared, and for an
        /// account that the profile also lists as a shared mailbox the name it has there.
        /// </summary>
        internal static IReadOnlyList<string> SharedNamesOf(ComStoreDetail store, IReadOnlyList<ComStoreDetail> stores)
        {
            return (store.ExchangeStoreType == StoreTypes.DelegateMailbox ? new[] { store.DisplayName } : Array.Empty<string>())
                .Concat(stores
                    .Where(other => !ReferenceEquals(other, store) && other.ExchangeStoreType == StoreTypes.DelegateMailbox && StoreTwins.SameMailbox(store, other))
                    .Select(other => other.DisplayName))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        /// <summary>Why there is no store map although the index may hold mailboxes; null when it holds none of this user.</summary>
        private string? NoStoreIndexMapBecause()
        {
            lock (_catalogLock)
            {
                return _noStoreIndexMapBecause;
            }
        }

        /// <summary>
        /// The places in the index whose newest mail says from when on a search in all mailboxes reads each one from
        /// Outlook, with the entry id of the mailbox. A mailbox without a place of its own is not in it, and keeps the
        /// widest window.
        /// </summary>
        private static IEnumerable<(string StoreEntryId, string Prefix)> StoreFrontierScopes(StoreIndexMap? map)
        {
            return (map?.Stores ?? Array.Empty<StoreIndexMatch>())
                .Where(m => m.Root != null && !string.IsNullOrEmpty(m.Store.StoreEntryId))
                .Select(m => (m.Store.StoreEntryId!, m.Root!.StorePrefix));
        }

        /// <summary>
        /// Gives each hit the name and the ids that Outlook has for its mailbox. The index can have another name for
        /// it: one that is set in the profile only, or one with <c>% * ?</c> in it. Under that name the hit would not
        /// open, and the same mail read from Outlook would count as another one. Without a map the hits keep the names
        /// of the index.
        /// <para>
        /// A hit in a shared mailbox (store type 1) keeps its name, which is the first folder in its address;
        /// <paramref name="searched"/> says whose mail it is.
        /// </para>
        /// </summary>
        private void UseOutlookStoreNames(IReadOnlyList<IndexHit> hits, IReadOnlyList<MailboxStanding>? searched)
        {
            if (hits.Count == 0)
            {
                return;
            }

            StoreIndexMap? map = TryGetStoreIndexMap(SearchIndexTimeoutSeconds);
            if (map == null)
            {
                return;
            }

            foreach (IndexHit hit in hits)
            {
                if (hit.StoreType == 1)
                {
                    MailboxToJudge? shared = SharedMailboxOf(hit, searched);
                    hit.StoreEntryId = shared?.StoreEntryId;
                    hit.StoreId = shared?.StoreId;
                }
                else if (map.StoreForPrefix(hit.StorePrefix) is StoreIndexIdentity store)
                {
                    hit.StoreDisplayName = store.DisplayName;
                    hit.StoreEntryId = store.StoreEntryId;
                    hit.StoreId = store.StoreId;
                }
            }
        }

        /// <summary>
        /// The one mailbox a shared mailbox's hit is of: the one that was compared with Outlook at that very place. Null when two of one
        /// name were.
        /// </summary>
        private static MailboxToJudge? SharedMailboxOf(IndexHit hit, IReadOnlyList<MailboxStanding>? searched)
        {
            List<MailboxToJudge> there = (searched ?? Array.Empty<MailboxStanding>())
                .Where(m => m.Compared.Mailbox.FiledAs != null
                    && string.Equals(m.Compared.Mailbox.FiledAs, hit.FolderSegments.FirstOrDefault(), StringComparison.OrdinalIgnoreCase)
                    && string.Equals(m.Compared.Mailbox.IndexStore?.StorePrefix, hit.StorePrefix, StringComparison.OrdinalIgnoreCase))
                .Select(m => m.Compared.Mailbox)
                .GroupBy(m => m.StoreEntryId, StringComparer.OrdinalIgnoreCase)
                .Select(entries => entries.First())
                .ToList();
            return there.Count == 1 ? there[0] : null;
        }

        /// <summary>
        /// How long a store map that could not be made is not tried again, so that an Outlook that hangs or a busy
        /// index costs one try a minute and not one for each call.
        /// </summary>
        private static readonly TimeSpan StoreIndexMapRetryInterval = TimeSpan.FromSeconds(60);

        /// <summary>
        /// How many items are looked at to find the mailboxes in the index. 2000 took 552 ms; in a smaller sample a
        /// busy mailbox hides the others.
        /// </summary>
        private const int StoreDiscoverySampleSize = 2000;

        private void InvalidateCatalog(StoreScopeInfo addition)
        {
            lock (_catalogLock)
            {
                if (_catalog == null)
                {
                    return;
                }

                List<StoreScopeInfo> updated = _catalog.ToList();
                if (!updated.Any(s => string.Equals(s.StorePrefix, addition.StorePrefix, StringComparison.OrdinalIgnoreCase)))
                {
                    updated.Add(addition);
                }

                _catalog = updated;
            }
        }

        /// <summary>
        /// The mailboxes of the profile that opened, kept for <see cref="StoreDetailsCacheTtl"/>. One that did not open
        /// has no id to search or open anything with (<see cref="GetStoreListing"/>).
        /// </summary>
        private IReadOnlyList<ComStoreDetail> GetStoreDetails(IOutlookSession session)
        {
            return ReadStoreList(session).Opened;
        }

        /// <summary>
        /// Every mailbox of the profile in its order, with those that did not open and what Outlook said of them. From
        /// the same list as <see cref="GetStoreDetails(IOutlookSession)"/>.
        /// </summary>
        private IReadOnlyList<ComStoreDetail> GetStoreListing(IOutlookSession session)
        {
            return ReadStoreList(session).All;
        }

        /// <summary>
        /// Has the next reader ask Outlook for its mailboxes and the index for its places again, for a search and for a
        /// repair that looks for itself. The last lists stay known for when neither answers. Asking again takes 2 to 3
        /// ms for each mailbox, and as long for the index.
        /// </summary>
        private void ForgetMailboxLists()
        {
            lock (_catalogLock)
            {
                _listsForgotten++;
            }
        }

        /// <summary>
        /// Outlook has gone, and the next one can run with another profile: what it said of its mailboxes and folders
        /// is asked again.
        /// </summary>
        private void ForgetOutlook()
        {
            lock (_catalogLock)
            {
                ForgetMailboxLists();
                _folderPaths = NoFolderPaths();
            }
        }

        private static Dictionary<string, (ComFolderPathList Paths, DateTime FetchedUtc)> NoFolderPaths()
        {
            return new Dictionary<string, (ComFolderPathList, DateTime)>(StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>One answer of Outlook to which mailboxes it has.</summary>
        private sealed class StoreList
        {
            internal StoreList(IReadOnlyList<ComStoreDetail> all, DateTime askedUtc, int forgotten)
            {
                All = all;
                Opened = StoreOpenFailures.Opened(all);
                AskedUtc = askedUtc;
                Forgotten = forgotten;
            }

            /// <summary>Every mailbox, one that would not open included.</summary>
            internal IReadOnlyList<ComStoreDetail> All { get; }

            internal IReadOnlyList<ComStoreDetail> Opened { get; }

            /// <summary>When it was asked for, by the <see cref="MonotonicClock"/>.</summary>
            internal DateTime AskedUtc { get; }

            /// <summary>The <see cref="_listsForgotten"/> it was asked for under.</summary>
            internal int Forgotten { get; }

            internal TimeSpan KeptFor => All.Count != Opened.Count ? StoreListingWithUnopenedCacheTtl : StoreDetailsCacheTtl;
        }

        /// <summary>
        /// How long a caller waits for a list that another one is reading before it asks itself. A list takes 2 to 3 ms
        /// for each mailbox, so one that is not there by now waits for other work, or Outlook does not answer. A test
        /// sets its own.
        /// </summary>
        internal int StoreListWaitMs { get; set; } = 1_000;

        /// <summary>
        /// Outlook's list of mailboxes: the kept one while it is neither old nor forgotten, or Outlook is asked. The lock is not
        /// held while it is, because an Outlook that hangs gives the list minutes later or never.
        /// <para>
        /// A caller that comes while another reads the list waits <see cref="StoreListWaitMs"/> for it, so that searches of one
        /// moment ask once. Past that it asks itself: the gateway gives it a turn and ends its wait at the caller's own limit,
        /// which nothing here knows.
        /// </para>
        /// </summary>
        private StoreList ReadStoreList(IOutlookSession session)
        {
            Stopwatch waiting = Stopwatch.StartNew();
            System.Threading.Tasks.TaskCompletionSource<bool> reading;
            DateTime askedUtc;
            int forgotten;
            int? wanted = null;
            while (true)
            {
                System.Threading.Tasks.Task other;
                int patience = StoreListWaitMs - (int)waiting.ElapsedMilliseconds;
                lock (_catalogLock)
                {
                    askedUtc = MonotonicClock.UtcNow;
                    forgotten = _listsForgotten;

                    // What others forget while this one waits is theirs to ask for again.
                    wanted ??= forgotten;
                    if (_storeList != null && _storeList.Forgotten >= wanted && askedUtc - _storeList.AskedUtc <= _storeList.KeptFor)
                    {
                        return _storeList;
                    }

                    if (_storeListUnderWay == null || patience <= 0)
                    {
                        reading = new System.Threading.Tasks.TaskCompletionSource<bool>();
                        _storeListUnderWay = reading.Task;
                        break;
                    }

                    other = _storeListUnderWay;
                }

                _ = other.Wait(patience);
            }

            try
            {
                StoreList list = new StoreList(session.GetStoreDetails(), askedUtc, forgotten);
                lock (_catalogLock)
                {
                    if (_storeList == null || askedUtc >= _storeList.AskedUtc)
                    {
                        _storeList = list;
                    }
                }

                return list;
            }
            finally
            {
                lock (_catalogLock)
                {
                    if (_storeListUnderWay == reading.Task)
                    {
                        _storeListUnderWay = null;
                    }
                }

                reading.SetResult(true);
            }
        }

        private string NextHitId()
        {
            int n = System.Threading.Interlocked.Increment(ref _nextHitId);
            return "h" + n.ToString(CultureInfo.InvariantCulture);
        }

        private static string? DescribeHitFolder(IndexHit hit)
        {
            if (hit.StoreType == 1 && hit.FolderSegments.Count > 1)
            {
                return string.Join("/", hit.FolderSegments.Skip(1));
            }

            return hit.FolderSegments.Count > 0 ? string.Join("/", hit.FolderSegments) : null;
        }

        private static int Clamp(int value, int min, int max)
        {
            return value < min ? min : value > max ? max : value;
        }

        private sealed class CachedHit
        {
            /// <summary>
            /// The index's entry; null for a mail that was read from Outlook. Of that only what is below is kept: a hit
            /// stays as long as the server runs, and the mail's text can be half a million characters.
            /// </summary>
            public IndexHit? IndexHit { get; set; }

            public string? ConversationId { get; set; }

            /// <summary>Whether it stood in the Outbox.</summary>
            public bool WaitsToBeSent { get; set; }

            public string? LocatedEntryId { get; set; }

            public string? LocatedStoreId { get; set; }

            public string? LocatedVia { get; set; }
        }

        /// <summary>Ends the connection to Outlook. Outlook itself keeps running.</summary>
        public void Dispose()
        {
            _looker.Dispose();
            _gateway.Dispose();
        }
    }
}
