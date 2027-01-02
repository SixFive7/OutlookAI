// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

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
        /// How long the list of a mailbox's folder paths is used. Only a folder or a mail in a delegate mailbox needs it,
        /// because the index has its folders by bare name. It is as long as for the mailboxes, so that a search never mixes a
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

        /// <summary>The most characters of the headers that a read gives.</summary>
        public const int HeaderCharsCap = 8_192;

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

        /// <summary>
        /// Said with a page that is cut from another list than the page before, because that one is not kept any more
        /// (<see cref="KeptForPages{TAsked, TList}"/>).
        /// </summary>
        internal const string ReadAnewAdvice =
            "The list the page before came from is not kept any more, so this page is from a new one. What was added or removed in between shifts the "
            + "places: something can be on no page, or on two. To be sure of everything, start again at offset 0.";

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

        /// <summary>
        /// The folders of each mailbox as Outlook listed them last. After Outlook went away another object stands here, so what that
        /// Outlook still answers is kept nowhere.
        /// </summary>
        private volatile FolderPathLists _folderPaths = new FolderPathLists(FolderPathCacheTtl);
        private readonly ConcurrentDictionary<string, CachedHit> _hits =
            new ConcurrentDictionary<string, CachedHit>(StringComparer.Ordinal);

        /// <summary>
        /// Guards the lists below, for as long as it takes to read or to store one. Nobody asks Outlook or the index
        /// while holding it: outlook_health needs these lists too, and within its 5 seconds it cannot wait for a lock.
        /// </summary>
        private readonly object _catalogLock = new object();
        private StoreIndexMap? _storeIndexMap;

        /// <summary>
        /// The mailboxes that map was made of. It goes with them: a mailbox that did not open and now does is in the next list,
        /// and not in a map that is older.
        /// </summary>
        private IReadOnlyList<ComStoreDetail>? _storeIndexMapOf;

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

        /// <summary>
        /// What every id of this server begins with: an h and six digits that it draws when it starts. An id of the server
        /// before this one can still stand in the chat, and must not name another mail here. All of them have six, so two
        /// servers that drew another number have no id in common, however many they give.
        /// </summary>
        private readonly string _hitIdsBeginWith = "h"
            + System.Security.Cryptography.RandomNumberGenerator.GetInt32(100_000, 1_000_000).ToString(CultureInfo.InvariantCulture);

        /// <summary>How many ids were given out. It stands behind <see cref="_hitIdsBeginWith"/> in each of them.</summary>
        private int _hitIdsGiven;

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
        /// The same for the check of whether a search would answer, and for its questions to Windows Search. A test that is about a late
        /// answer sets less, so that it does not wait that long.
        /// </summary>
        internal int CheckIndexSeconds { get; set; } = HealthIndexTimeoutSeconds;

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
        /// call again with it. The COM host refuses a deadline shorter than this, which would come back as a bare timeout.
        /// </summary>
        public const int MinimumItemBudgetMs = 1_000;

        /// <summary>Ends the connection to Outlook. Outlook itself keeps running.</summary>
        public void Dispose()
        {
            _looker.Dispose();
            _gateway.Dispose();
        }
    }
}
