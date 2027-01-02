// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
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

        private static int Clamp(int value, int min, int max)
        {
            return value < min ? min : value > max ? max : value;
        }

        /// <summary>Ends the connection to Outlook. Outlook itself keeps running.</summary>
        public void Dispose()
        {
            _looker.Dispose();
            _gateway.Dispose();
        }
    }
}
