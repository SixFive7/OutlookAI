// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// Builds Windows Search SQL for SystemIndex queries. Every emitted statement honors
    /// the v3.MD section-12 anti-pattern checklist:
    /// <list type="bullet">
    /// <item>Scoping only via <c>SCOPE='mapi...'</c> - never LIKE on System.ItemPathDisplay.
    /// Non-recursive narrowing adds <c>System.ItemFolderPathDisplay=</c> equality
    /// (index-backed) - never the shallow <c>DIRECTORY=</c> predicate, which silently
    /// drops every attachment-content row.</item>
    /// <item>String literals escape a single quote by doubling it, in EVERY position -
    /// a folder named <c>O'Brien</c> must be searchable, not an exception.</item>
    /// <item>Never selects System.Message.MessageId (0x80040E55 in combined queries),
    /// System.Search.Contents (query-only) or System.Search.EntryID (not the MAPI id).</item>
    /// <item>Every CONTAINS names where it looks: the group of the 17 properties of Outlook's own search box
    /// (<see cref="SearchedColumns"/>), or one column. A bare CONTAINS('word') reads System.Search.Contents alone,
    /// which carries no subject. What a word asks for is <see cref="SearchWords"/>'s; this file only writes it.</item>
    /// <item>One CONTAINS a word, ANDed, never one CONTAINS for all of them in one column: the words may stand in
    /// different properties.</item>
    /// <item>Every CONTAINS names a language, its third argument (<see cref="IndexQuery.WordLanguage"/>), which decides
    /// where Windows cuts the words asked for. Outlook sends that of its window's keyboard and misses mail by it; without
    /// one Windows takes the user's regional format, which finds the mail with 3,5 for <c>3.5</c>. A word of letters is asked in
    /// the system's language, and one with a digit or a mark in more than that (<see cref="LanguagesOf"/>).</item>
    /// <item>Nothing asks for other forms of a word. Outlook's box does, with an English or a Dutch keyboard
    /// (<c>FORMSOF(INFLECTIONAL,"invoices")</c>), and finds nothing by it: in 24 of 24 cases the box, the beginning of the word,
    /// and the beginning or its forms gave one list, and <c>invoices</c> did not find <c>invoice</c> (question 260, QF).</item>
    /// <item>How deep the conditions lie is counted (<see cref="MaxDepth"/>): past what Windows takes it answers
    /// "Catastrophic failure", which tells nobody to search for fewer words.</item>
    /// <item>Kind: only the store-DISCOVERY shape narrows on it ('email'); every
    /// search shape emits NO Kind predicate under a mapi SCOPE (the namespace is the
    /// guard) and an enumerated kind list without one, because an attachment row carries
    /// the ATTACHMENT's kind - 'document' alone dropped 22.6% of them - and since gap B3
    /// a message row is admitted whatever its class. Admission is decided by
    /// IndexRowFilter after the rows come back (v3.MD section 0.8 block (q)).</item>
    /// <item>ORDER BY ranks the rows BEFORE the TOP cut, so a row the ordering column
    /// cannot rank competes for that cut on terms nothing in this file controls (the
    /// provider's NULL ordering). <see cref="BuildOrderKeyPresence"/> is the predicate that
    /// keeps such rows out of a statement; <see cref="IndexOrderGuard"/> owns the decision
    /// to emit it, and the reasoning.</item>
    /// <item>No aggregates, no JOINs (unsupported in WS-SQL).</item>
    /// <item>Sender/recipient filters use per-column CONTAINS - Phase-1 probes measured
    /// equality/LIKE on FromAddress at 1-10 s (property scan) vs ~60 ms for CONTAINS.</item>
    /// </list>
    /// </summary>
    public static class WsSqlBuilder
    {
        /// <summary>Columns selected for hit mapping. Keep in sync with <see cref="IndexRowMapper"/>.</summary>
        public static readonly IReadOnlyList<string> SelectColumns = new[]
        {
            "System.ItemUrl",
            "System.Subject",
            "System.Message.FromAddress",
            "System.Message.FromName",
            "System.Message.ToAddress",
            "System.Message.DateReceived",
            "System.ItemPathDisplay",
            "System.ItemNameDisplay",
            "System.Kind",
            "System.Search.AutoSummary",
            "System.Size",
            "System.IsRead",
            "System.Message.HasAttachments",
            "System.Message.ConversationID",
        };

        /// <summary>
        /// Columns that must never appear in a SELECT list (v3.MD sections 4/12): MessageId
        /// errors combined queries, Contents is query-only, Search.EntryID is a recyclable
        /// catalog-internal int32 unrelated to the MAPI EntryID.
        /// </summary>
        public static readonly IReadOnlyList<string> ForbiddenSelectColumns = new[]
        {
            "System.Message.MessageId",
            "System.Search.Contents",
            "System.Search.EntryID",
        };

        /// <summary>Hard ceiling on the emitted <c>SELECT TOP</c> (also bounds the post-filter over-fetch).</summary>
        public const int MaxTop = 5000;

        /// <summary>
        /// How deep the conditions of a statement may lie in one another. Windows reads <c>a AND b AND c</c> as
        /// <c>(a AND b) AND c</c>, so the first of a hundred conditions lies a hundred deep, and at a hundred it fails
        /// with 0x8000FFFF. That one limit explains every probe of the review of 2026-12-28 on a PC with some 270,000 mails:
        /// with a scope 98 words ran and 99 failed; with four filters more 94 and 95; words with one mark in them 96 and
        /// 97; one word of 97 pieces ran and one of 98 failed; 40 folder paths went with 30 words and not with 60, and 95 of them
        /// alone where 100 failed. So 99 is what Windows takes, and the nine below it are room for a mistake in that reading.
        /// How many conditions there are side by side does not count: 96 words of three each ran.
        /// </summary>
        public const int MaxDepth = 90;

        /// <summary>The non-recursive folder column (see <see cref="IndexQuery.FolderPathsAnyOf"/>).</summary>
        private const string FolderPathColumn = "System.ItemFolderPathDisplay";

        /// <summary>Subject column.</summary>
        private const string SubjectColumn = "System.Subject";

        /// <summary>The text: a mail's own, and on an attachment's row the attachment's. Query-only - never appears in a SELECT list.</summary>
        private const string ContentsColumn = "System.Search.Contents";

        /// <summary>The text of a mail's attachments, on the mail's own row.</summary>
        private const string AttachmentContentsColumn = "System.Message.AttachmentContents";

        /// <summary>
        /// The properties Outlook's search box looks in, read out of the statements it sends (question 260). It
        /// names eight more without a name of their own - a voice mail's notes, a shared folder's, the extension of an
        /// attachment, which its name holds too - and gave the same lists without them.
        /// </summary>
        public static readonly IReadOnlyList<string> SearchedColumns = new[]
        {
            SubjectColumn,
            "System.Message.FromName", "System.Message.FromAddress", "System.Message.SenderName", "System.Message.SenderAddress",
            "System.Message.BccName", "System.Message.CcName", "System.Message.ToName",
            AttachmentContentsColumn,
            "System.Message.ToAddress", "System.Message.CcAddress", "System.Message.BccAddress",
            ContentsColumn,
            "System.Message.AttachmentNames", "System.Keywords", "System.Calendar.Location", "System.Message.ToDoTitle",
        };

        /// <summary>The four sender properties Outlook's <c>from:</c> looks in: From, and Sender where somebody sent on another's behalf.</summary>
        public static readonly IReadOnlyList<string> SenderColumns = new[]
        {
            "System.Message.FromName", "System.Message.FromAddress", "System.Message.SenderName", "System.Message.SenderAddress",
        };

        /// <summary>The recipients: Outlook's <c>to:</c> looks in the first two; this product's <c>to</c> has always meant Cc as well.</summary>
        public static readonly IReadOnlyList<string> RecipientColumns = new[]
        {
            "System.Message.ToName", "System.Message.ToAddress", "System.Message.CcName", "System.Message.CcAddress",
            "System.Message.BccName", "System.Message.BccAddress",
        };

        /// <summary>The name <see cref="SearchedColumns"/> get in a statement.</summary>
        private const string SearchedGroup = "#G0";

        /// <summary>Received-date column: the default ORDER BY key and the date-range filter column.</summary>
        private const string DateReceivedColumn = "System.Message.DateReceived";

        /// <summary>Item size column: the ORDER BY key of <see cref="IndexOrder.SizeDescending"/>.</summary>
        private const string SizeColumn = "System.Size";

        /// <summary>
        /// Lower bound of <see cref="BuildOrderKeyPresence"/>'s date predicate: 1601-01-01
        /// UTC, the FILETIME epoch, which is the lowest instant a MAPI date property can
        /// hold. It is chosen to exclude EXACTLY the rows that carry no received date at
        /// all and nothing else, including the zero-FILETIME dates a damaged item can
        /// carry: a floor of a later year would quietly turn a NULL-exclusion into a date
        /// filter, which is the kind of narrowing this codebase keeps having to undo.
        /// </summary>
        public static readonly DateTime OrderKeyFloorUtc = new DateTime(1601, 1, 1, 0, 0, 0, DateTimeKind.Utc);

        /// <summary>Builds the search statement for <paramref name="query"/>.</summary>
        public static string Build(IndexQuery query)
        {
            return Build(query, null);
        }

        /// <summary>
        /// Builds the search statement, optionally emitting a different <c>TOP</c> than
        /// <see cref="IndexQuery.Top"/>. The override exists for the post-filter over-fetch
        /// (<see cref="IndexRowFilter.ComputeSqlTop"/>): the caller still wants
        /// <c>query.Top</c> ADMITTED rows, but the statement must offer more candidates.
        /// </summary>
        public static string Build(IndexQuery query, int? topOverride)
        {
            return Build(query, topOverride, false);
        }

        /// <summary>
        /// Builds the search statement, optionally requiring that every row carry the
        /// ORDER BY column (<see cref="BuildOrderKeyPresence"/>).
        /// <para>
        /// <paramref name="requireOrderKeyPresent"/> is set only by
        /// <see cref="IndexSearchService"/>, and only for the second statement of a
        /// displacement refetch. It NARROWS the result set, so it must never be set on the
        /// statement that answers the search: it is the recovery query, not the query.
        /// </para>
        /// </summary>
        public static string Build(IndexQuery query, int? topOverride, bool requireOrderKeyPresent)
        {
            Condition all = ConditionsOf(query, requireOrderKeyPresent);
            if (!Fits(all, requireOrderKeyPresent))
            {
                throw new ArgumentException(TooMuchAsked);
            }

            if (query.Top < 1 || query.Top > MaxTop)
            {
                throw new ArgumentException(
                    string.Format(CultureInfo.InvariantCulture, "Top must be between 1 and {0}.", MaxTop),
                    nameof(query));
            }

            int effectiveTop = topOverride ?? query.Top;
            if (effectiveTop < 1 || effectiveTop > MaxTop)
            {
                throw new ArgumentException(
                    string.Format(CultureInfo.InvariantCulture, "Top must be between 1 and {0}.", MaxTop),
                    nameof(topOverride));
            }

            StringBuilder sql = new StringBuilder();
            sql.Append("SELECT TOP ").Append(effectiveTop.ToString(CultureInfo.InvariantCulture));
            sql.Append(' ').Append(string.Join(", ", SelectColumns));
            sql.Append(" FROM SystemIndex WHERE ");
            if (query.Words != null && query.SearchIn == SearchIn.Everywhere)
            {
                // The group has to stand before every condition: Windows Search accepts it nowhere else.
                sql.Append("WITH (").Append(string.Join(", ", SearchedColumns)).Append(") AS " + SearchedGroup + " ");
            }

            sql.Append(all.Sql);
            sql.Append(query.OrderBy == IndexOrder.SizeDescending
                ? " ORDER BY " + SizeColumn + " DESC"
                : " ORDER BY " + DateReceivedColumn + " DESC");
            return sql.ToString();
        }

        /// <summary>Whether Windows takes a statement for <paramref name="query"/>, by <see cref="MaxDepth"/>.</summary>
        public static bool Fits(IndexQuery query)
        {
            return Fits(ConditionsOf(query, requireOrderKeyPresent: false), withOrderKey: false);
        }

        /// <summary>One more is counted for the order key, so that a statement that runs can also be asked again with it.</summary>
        private static bool Fits(Condition all, bool withOrderKey)
        {
            return all.Depth + (withOrderKey ? 0 : 1) <= MaxDepth;
        }

        /// <summary>Everything a statement asks of a row.</summary>
        private static Condition ConditionsOf(IndexQuery query, bool requireOrderKeyPresent)
        {
            if (query == null)
            {
                throw new ArgumentNullException(nameof(query));
            }

            if (query.ReceivedOnOrAfterUtc.HasValue && query.ReceivedBeforeUtc.HasValue
                && query.ReceivedOnOrAfterUtc.Value >= query.ReceivedBeforeUtc.Value)
            {
                throw new ArgumentException("ReceivedOnOrAfterUtc must lie before ReceivedBeforeUtc.", nameof(query));
            }

            List<Condition> where = new List<Condition>();

            if (query.Scope != null)
            {
                where.Add(new Condition("SCOPE='" + ValidateScope(query.Scope) + "'"));
            }

            if (query.FolderPathsAnyOf != null && query.FolderPathsAnyOf.Count > 0)
            {
                where.Add(BuildFolderPathPredicate(query.FolderPathsAnyOf));
            }

            switch (query.Kinds)
            {
                case KindFilter.MailKindOnly:
                    // Store discovery only: 'email' is exactly the message-level mail kind.
                    where.Add(new Condition("System.Kind='email'"));
                    break;
                case KindFilter.MessagesAndAttachments:
                case KindFilter.MessagesOnly:
                    // Shapes that must not be narrowed by kind. An attachment-content row
                    // carries the ATTACHMENT's kind (picture / communication / calendar /
                    // music / video, not just document) and a message-level row carries its
                    // ITEM CLASS's kind (a meeting request is 'calendar'), so no kind list
                    // can be both complete and future-proof - IndexRowFilter decides
                    // admission on the URL instead. Under a mapi SCOPE the namespace already
                    // fences the statement, so no Kind predicate is emitted at all; without
                    // one the enumerated kinds keep the provider from offering the whole
                    // file system.
                    if (query.Scope == null)
                    {
                        where.Add(BuildUnscopedKindPredicate());
                    }

                    break;
                default:
                    throw new ArgumentException("Unknown KindFilter value.", nameof(query));
            }

            int language = query.Words == null && query.Sender == null && query.Recipient == null ? 0 : LanguageOf(query);
            if (query.Words != null)
            {
                IReadOnlyList<string> columns = SearchedIn(query.SearchIn);
                where.AddRange(query.Words.Words.Select(word =>
                    Ask(LanguagesOf(word, language), number => BuildWord(word, columns, number))));
            }

            if (query.Sender != null)
            {
                where.AddRange(query.Sender.Words.Select(word =>
                    Ask(LanguagesOf(word, language), number => BuildPerson(word, SenderColumns, number))));
            }

            if (query.Recipient != null)
            {
                where.AddRange(query.Recipient.Words.Select(word =>
                    Ask(LanguagesOf(word, language), number => BuildPerson(word, RecipientColumns, number))));
            }

            if (query.ReceivedOnOrAfterUtc.HasValue)
            {
                where.Add(new Condition(DateReceivedColumn + " >= '" + DaslDateLiteral.FormatUtc(query.ReceivedOnOrAfterUtc.Value) + "'"));
            }

            if (query.ReceivedBeforeUtc.HasValue)
            {
                where.Add(new Condition(DateReceivedColumn + " < '" + DaslDateLiteral.FormatUtc(query.ReceivedBeforeUtc.Value) + "'"));
            }

            if (requireOrderKeyPresent)
            {
                where.Add(new Condition(BuildOrderKeyPresence(query.OrderBy)));
            }

            if (query.IsRead.HasValue)
            {
                where.Add(new Condition("System.IsRead=" + (query.IsRead.Value ? "TRUE" : "FALSE")));
            }

            if (query.HasAttachments.HasValue)
            {
                where.Add(new Condition("System.Message.HasAttachments=" + (query.HasAttachments.Value ? "TRUE" : "FALSE")));
            }

            if (query.ConversationIdEquals != null)
            {
                where.Add(new Condition("System.Message.ConversationID='"
                    + ValidateConversationId(query.ConversationIdEquals).Replace("'", "''") + "'"));
            }

            if (where.Count == 0)
            {
                // Cannot happen through the shipped paths (an unscoped query always keeps
                // the enumerated kind predicate), but an empty WHERE would be invalid SQL.
                throw new ArgumentException("A search statement needs at least one predicate.", nameof(query));
            }

            return Condition.Of(where, " AND ");
        }

        /// <summary>
        /// Predicate that admits only rows carrying a value in <paramref name="order"/>'s
        /// ORDER BY column, expressed as a comparison: three-valued logic does the work, a row
        /// with no value fails it. A null test works too (<see cref="ArrivedIn"/>, measured 2026-12-31).
        /// <para>
        /// The date bound is <see cref="OrderKeyFloorUtc"/>, below every instant a MAPI date
        /// can hold, and the size bound is zero, below every size a row can carry - so
        /// neither predicate narrows anything except the rows with nothing there. The date
        /// shape is the SAME comparison the range filter above emits, which is the one shape
        /// already proven against this provider on every date-filtered search.
        /// </para>
        /// </summary>
        public static string BuildOrderKeyPresence(IndexOrder order)
        {
            switch (order)
            {
                case IndexOrder.SizeDescending:
                    return SizeColumn + " >= 0";
                case IndexOrder.DateReceivedDescending:
                    return DateReceivedColumn + " >= '" + DaslDateLiteral.FormatUtc(OrderKeyFloorUtc) + "'";
                default:
                    throw new ArgumentException("Unknown IndexOrder value.", nameof(order));
            }
        }

        private static string ValidateConversationId(string conversationId)
        {
            string trimmed = conversationId.Trim();
            if (trimmed.Length == 0 || trimmed.Length > 512)
            {
                throw new ArgumentException("ConversationIdEquals must be 1-512 characters.", nameof(conversationId));
            }

            foreach (char c in trimmed)
            {
                // Observed values are opaque id strings; reject anything that could
                // break out of the SQL literal beyond the escaped single quote.
                if (char.IsControl(c))
                {
                    throw new ArgumentException("ConversationIdEquals contains control characters.", nameof(conversationId));
                }
            }

            return trimmed;
        }

        /// <summary>
        /// Statement for the staleness probe: newest indexed DateReceived, optionally scoped. Up to <paramref name="nowUtc"/>: new mail is
        /// read from Outlook from that moment on, so that one mail with a date to come would have none read any more.
        /// </summary>
        public static string BuildNewestReceivedProbe(string? scope, DateTime nowUtc)
        {
            string where = scope != null ? "SCOPE='" + ValidateScope(scope) + "' AND " : string.Empty;
            return "SELECT TOP 1 System.Message.DateReceived FROM SystemIndex WHERE " + where
                + "System.Kind='email' AND " + DateReceivedColumn + " < '" + DaslDateLiteral.FormatUtc(nowUtc) + "' ORDER BY System.Message.DateReceived DESC";
        }

        /// <summary>
        /// Statement sampling email item URLs for store-scope discovery (URL prefixes are
        /// grouped client-side; WS-SQL has no DISTINCT/GROUP BY).
        /// </summary>
        public static string BuildStoreDiscoverySample(int top)
        {
            if (top < 1 || top > 100000)
            {
                throw new ArgumentException("Discovery sample size out of range.", nameof(top));
            }

            return "SELECT TOP " + top.ToString(CultureInfo.InvariantCulture)
                + " System.ItemUrl FROM SystemIndex WHERE System.Kind='email'";
        }

        /// <summary>
        /// Statement listing the store roots one Windows user's index holds: a SHALLOW traversal
        /// (<c>DIRECTORY</c>) of the user's MAPI root, <c>mapi16://{SID}/</c>, which returns
        /// exactly one row per store - <c>mapi16://{SID}/&lt;name&gt;($hash)</c> - whatever the
        /// store holds (Q92/Q99: 2-3 ms on a 20,000-row index, stores without a single mail item
        /// included). It replaces sampling mail rows, which a big store dominates: the 2000-row
        /// sample saw one of three stores on the test guest, every time.
        /// <para>
        /// Microsoft documents DIRECTORY as "a shallow traversal of only the folder specified"
        /// and the URL grammar as <c>Mapi://SID/StoreDisplayName ($HashNumber)/...</c>, so the
        /// children of the SID root are the stores by construction.
        /// </para>
        /// </summary>
        public static string BuildStoreRootListing(string userRoot)
        {
            return "SELECT System.ItemUrl FROM SystemIndex WHERE DIRECTORY='" + ValidateScope(userRoot) + "'";
        }

        /// <summary>
        /// Statement sampling up to <paramref name="top"/> row URLs under a scope, unordered - how the
        /// folder-ID route reads which store UID an index store's items carry (Q132 (i)).
        /// </summary>
        public static string BuildScopeUrlSample(string scope, int top)
        {
            if (top < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(top));
            }

            return "SELECT TOP " + top.ToString(CultureInfo.InvariantCulture) + " System.ItemUrl FROM SystemIndex WHERE SCOPE='"
                + ValidateScope(scope) + "'";
        }

        /// <summary>Statement for all the index has of one item, by its address (<see cref="IndexHit.ItemUrl"/>), in the store it is in.</summary>
        public static string BuildItemLookup(string storeScope, string itemUrl)
        {
            return "SELECT " + string.Join(", ", SelectColumns) + " FROM SystemIndex WHERE SCOPE='" + ValidateScope(storeScope)
                + "' AND System.ItemUrl='" + ValidateScope(itemUrl) + "'";
        }

        /// <summary>
        /// Statement finding the rows under a scope whose <c>System.ProviderItemID</c> is
        /// <paramref name="providerItemId"/> - <c>N</c> and a node id in ten decimal digits, the only
        /// shape accepted (Q132 (i): a PST folder's own row, by the node id its ID carries).
        /// </summary>
        public static string BuildProviderItemIdLookup(string scope, string providerItemId, int top)
        {
            if (providerItemId == null || providerItemId.Length != 11 || providerItemId[0] != 'N')
            {
                throw new ArgumentException("A provider item id is N and ten decimal digits.", nameof(providerItemId));
            }

            for (int i = 1; i < providerItemId.Length; i++)
            {
                if (providerItemId[i] < '0' || providerItemId[i] > '9')
                {
                    throw new ArgumentException("A provider item id is N and ten decimal digits.", nameof(providerItemId));
                }
            }

            if (top < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(top));
            }

            return "SELECT TOP " + top.ToString(CultureInfo.InvariantCulture) + " System.ItemUrl FROM SystemIndex WHERE SCOPE='"
                + ValidateScope(scope) + "' AND System.ProviderItemID='" + providerItemId + "'";
        }

        /// <summary>The column <see cref="BuildFolderCounts"/> returns each folder's number of items in.</summary>
        public const string FolderCountColumn = "Total";

        private const string GroupOn = "GROUP ON ";

        /// <summary>Whether the answer to a statement holds a column of rows, each group's own: only that of <see cref="BuildFolderCounts"/> does.</summary>
        internal static bool AnswersInGroups(string sql) => sql.StartsWith(GroupOn, StringComparison.Ordinal);

        /// <summary>
        /// Statement counting the items under a scope per folder, one row per folder path
        /// (<c>System.ItemFolderPathDisplay</c>), in one pass over the index: measured at 0.16 to 0.30 s for
        /// some 270,000 mails (question 260). An attachment is a row of its own without a message class, so the
        /// class is what keeps a mail counted once. The grouping column has to be in the inner SELECT.
        /// With <paramref name="arrivedBeforeUtc"/> - a whole second - it leaves out what arrived from then on; an item
        /// without an arrival time counts either way.
        /// </summary>
        public static string BuildFolderCounts(string scope, DateTime? arrivedBeforeUtc = null)
        {
            string older = arrivedBeforeUtc == null
                ? string.Empty
                : " AND (" + DateReceivedColumn + " < '" + DaslDateLiteral.FormatUtc(arrivedBeforeUtc.Value) + "' OR " + DateReceivedColumn + " IS NULL)";
            return GroupOn + FolderPathColumn + " AGGREGATE COUNT() AS '" + FolderCountColumn + "' OVER (SELECT " + FolderPathColumn
                + ", System.ItemUrl FROM SystemIndex WHERE SCOPE='" + ValidateScope(scope) + "' AND " + MessageClassPresent + older + ")";
        }

        /// <summary>
        /// Statement listing the items of ONE folder, by its whole folder path, with what pairs a mail with
        /// Outlook's own row of it: arrival time, size, subject and last change (question 260). With
        /// <paramref name="arrived"/> only those.
        /// </summary>
        public static string BuildFolderRows(string scope, string folderPath, Arrivals? arrived = null)
        {
            return "SELECT System.ItemUrl, " + SubjectColumn + ", System.Message.DateReceived, System.Size, System.DateModified"
                + " FROM SystemIndex WHERE SCOPE='" + ValidateScope(scope) + "' AND " + BuildFolderPathPredicate(new[] { folderPath }).Sql
                + " AND " + MessageClassPresent
                + (arrived == null ? string.Empty : " AND " + ArrivedIn(arrived).Sql);
        }

        /// <summary>
        /// How many periods one statement can ask for. By <see cref="MaxDepth"/>: the first of them lies as deep as there are periods, its two ends one
        /// deeper, and what has no time of arrival and the rest of the statement put it down one more each.
        /// </summary>
        internal const int MostPeriods = MaxDepth - 3;

        private static Condition ArrivedIn(Arrivals arrived)
        {
            static Condition At(string sign, DateTime moment) => new Condition(DateReceivedColumn + " " + sign + " '" + DaslDateLiteral.FormatUtc(moment) + "'");
            return Condition.Either(arrived.Periods
                .Select(p => p.BeforeUtc == null ? At(">=", p.FromUtc) : Condition.Every(new[] { At(">=", p.FromUtc), At("<", p.BeforeUtc.Value) }))
                .Concat(arrived.Undated ? new[] { new Condition(DateReceivedColumn + " IS NULL") } : Array.Empty<Condition>())
                .ToList());
        }

        /// <summary>True for an item and false for an attachment, which the index files as a row of its own.</summary>
        private const string MessageClassPresent = "System.Message.MessageClass IS NOT NULL";

        /// <summary>Statement probing whether any item exists under a scope (TOP 1, URL only).</summary>
        public static string BuildScopeExistenceProbe(string scope)
        {
            return "SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE SCOPE='" + ValidateScope(scope) + "'";
        }

        /// <summary>
        /// Statement probing whether the index holds ANY row for a folder scope. Deliberately
        /// carries no term/date/sender predicates: it answers "does this folder scope
        /// resolve at all", never "does the search match".
        /// </summary>
        public static string BuildFolderScopeExistenceProbe(string? scope, IReadOnlyList<string>? folderPaths)
        {
            List<Condition> where = new List<Condition>();
            if (scope != null)
            {
                where.Add(new Condition("SCOPE='" + ValidateScope(scope) + "'"));
            }

            if (folderPaths != null && folderPaths.Count > 0)
            {
                where.Add(BuildFolderPathPredicate(folderPaths));
            }

            if (where.Count == 0)
            {
                throw new ArgumentException("A folder-scope probe needs a scope or a folder path.", nameof(scope));
            }

            // No kind predicate: the question is "does this folder scope resolve", and a
            // folder holding only meeting requests or only attachment rows resolves just as
            // well as one holding mail. Filtering here would re-create the silent zero the
            // guard exists to prevent.
            Condition all = Condition.Of(where, " AND ");
            return all.Depth <= MaxDepth
                ? "SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE " + all.Sql
                : throw new ArgumentException(TooMuchAsked, nameof(folderPaths));
        }

        /// <summary>
        /// Kind predicate for a statement with no SCOPE. Enumerates the kinds actually seen
        /// on message-level and attachment-content rows (v3.MD block (q)); it keeps the
        /// provider selective, while <see cref="IndexRowFilter"/> supplies correctness.
        /// </summary>
        private static Condition BuildUnscopedKindPredicate()
        {
            return Condition.Either(IndexRowFilter.UnscopedKinds.Select(kind => new Condition("System.Kind='" + kind + "'")).ToList());
        }

        /// <summary>
        /// Non-recursive folder predicate: <c>System.ItemFolderPathDisplay</c> equality,
        /// ORed over the requested paths. Under <c>=</c> nothing but the single quote
        /// needs escaping - <c>%</c>, <c>_</c>, <c>[</c>, <c>]</c>, <c>{</c>, <c>}</c> and
        /// <c>"</c> are literal (proved live: '/store/Inbo_' and '/store/Inbox%' both
        /// return 0 against a real Inbox, so '=' is not LIKE), and spaces must stay
        /// literal (a %20-encoded space returns 0 - the MAPI handler already encoded its
        /// URLs at index time).
        /// <para>
        /// The value is a path of NAMES, never the URL's spelling of them: a folder called
        /// <c>50% off</c> reads <c>.../50% off</c> here and <c>.../50%25 off</c> in its URL
        /// (measured for all five percent-encoded characters, <c>McpServer/README.md</c>
        /// load-bearing fact 17). <c>MapiItemUrl.TryBuildFolderPathDisplay</c> decodes
        /// accordingly; nothing here encodes or decodes.
        /// </para>
        /// </summary>
        private static Condition BuildFolderPathPredicate(IReadOnlyList<string> folderPaths)
        {
            List<Condition> equalities = new List<Condition>(folderPaths.Count);
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string path in folderPaths)
            {
                string validated = ValidateFolderPath(path);
                if (!seen.Add(validated))
                {
                    continue; // Duplicate leaf names collapse to one equality.
                }

                equalities.Add(new Condition(FolderPathColumn + "='" + EscapeSqlLiteral(validated) + "'"));
            }

            if (equalities.Count == 0)
            {
                throw new ArgumentException("Folder paths must contain at least one usable value.", nameof(folderPaths));
            }

            return Condition.Either(equalities);
        }

        private static string ValidateFolderPath(string folderPath)
        {
            if (folderPath == null)
            {
                throw new ArgumentException("Folder path must not be null.", nameof(folderPath));
            }

            if (folderPath.Trim().Length == 0)
            {
                throw new ArgumentException("Folder path must not be blank.", nameof(folderPath));
            }

            // Leading whitespace only: the value ENDS with a folder name, and a name may end with a
            // space that the index keeps (section 8 item 30) - trimming it matched no row at all.
            string trimmed = folderPath.TrimStart();
            if (trimmed[0] != '/')
            {
                throw new ArgumentException(
                    "Folder path must be a System.ItemFolderPathDisplay value starting with '/' (e.g. '/account/Inbox').",
                    nameof(folderPath));
            }

            if (trimmed.Length > 512)
            {
                // The property-store limit; real paths here top out around 47 characters.
                throw new ArgumentException("Folder path is too long.", nameof(folderPath));
            }

            foreach (char c in trimmed)
            {
                if (char.IsControl(c))
                {
                    throw new ArgumentException("Folder path contains control characters.", nameof(folderPath));
                }
            }

            return trimmed;
        }

        private static IReadOnlyList<string> SearchedIn(SearchIn searchIn)
        {
            switch (searchIn)
            {
                case SearchIn.Everywhere:
                    return new[] { SearchedGroup };
                case SearchIn.SubjectOnly:
                    return new[] { SubjectColumn };
                case SearchIn.BodyOnly:
                    // The attachments' text as well: on a mail's row it is not in the contents, so a mail was found by a
                    // word of its attachment only through the attachment's own row, or not at all without those.
                    return new[] { ContentsColumn, AttachmentContentsColumn };
                default:
                    throw new ArgumentException("Unknown SearchIn value.", nameof(searchIn));
            }
        }

        /// <summary>What a search is told that asks more than Windows takes: its words, as the callers let a list of folders give way to them.</summary>
        internal const string TooMuchAsked = "This search has more words than Windows Search takes in one question, query, from and to "
            + "together, so it was not run. Search for fewer words: the rarest ones find the mail.";

        /// <summary>The number of the language the words are asked in; a query with words and without one is the caller's mistake.</summary>
        private static int LanguageOf(IndexQuery query)
        {
            return query.WordLanguage > 0
                ? query.WordLanguage.Value
                : throw new ArgumentException("A query with words needs the language they are asked in.", nameof(query));
        }

        /// <summary>
        /// The numbers <paramref name="word"/> is asked in: always <paramref name="language"/>, the system's, and a word of letters in
        /// that alone. A word with a digit or a mark is cut in the language the mail was cut in, which Windows chooses for each mail,
        /// by <c>lang</c> in its HTML or else by the language of its text, and no single number finds it in all of them
        /// (question 260, QL: <c>1.234,56</c>, <c>2,75</c>, <c>v1.2.3</c>, <c>3.5</c> and <c>28.12.2026</c> in 19 mails). So it is asked
        /// also without a number, which is the user's regional format, in English, and with 0. Those found every one of the 19, on a PC
        /// with an English Windows and a Dutch regional format, in English, German and Dutch mail. Of a word with an apostrophe
        /// (question 260, QA, 26 mails) English finds <c>O'Brien</c> and <c>l'école</c> in English and Dutch mail, with the apostrophe the
        /// mail has, and 0 finds them in German, French and Italian mail, where both apostrophes are one.
        /// </summary>
        private static IEnumerable<int?> LanguagesOf(SearchWord word, int language)
        {
            yield return language;
            if (!word.HoldsDigitOrMark)
            {
                yield break;
            }

            yield return null;
            if (language != SearchLanguage.English)
            {
                yield return SearchLanguage.English;
            }

            // What the others missed: v1.2.3 in a German mail, and O'Brien whole in a German, French or Italian one. There its pieces find it
            // too, with any number, but of an address in from and to only the whole is asked for.
            yield return 0;
        }

        /// <summary><paramref name="build"/>'s condition in any of these languages.</summary>
        private static Condition Ask(IEnumerable<int?> languages, Func<int?, Condition> build)
        {
            return Condition.Either(languages.Select(build).ToList());
        }

        /// <summary>
        /// The condition that a row holds <paramref name="word"/> anywhere in <paramref name="columns"/>: every piece of
        /// it, or the whole as typed. What it asks for comes from <see cref="SearchWord"/>.
        /// </summary>
        private static Condition BuildWord(SearchWord word, IReadOnlyList<string> columns, int? language)
        {
            Condition pieces = Condition.Every(word.AllOf.Select(asked => Contains(columns, asked, language)).ToList());
            return word.OrInOnePiece == null ? pieces : Condition.Either(new[] { pieces, Contains(columns, word.OrInOnePiece, language) });
        }

        /// <summary>
        /// The condition that the people in <paramref name="columns"/> hold <paramref name="word"/>, as Outlook asks for its
        /// <c>from:</c>: the word whole in one name or address, or its pieces in the names. Pieces free over names and
        /// addresses would find <c>Alice &lt;bob@example.com&gt;</c> by <c>alice@example.com</c>.
        /// </summary>
        private static Condition BuildPerson(SearchWord word, IReadOnlyList<string> columns, int? language)
        {
            Condition whole = Contains(columns, word.InOnePlace, language);
            if (word.IsPhrase)
            {
                return word.OrInOnePiece == null ? whole : Condition.Either(new[] { Contains(columns, word.AllOf[0], language), whole });
            }

            if (word.Pieces.Count == 1)
            {
                return whole;
            }

            IReadOnlyList<string> names = columns.Where(column => column.EndsWith("Name", StringComparison.Ordinal)).ToList();
            return Condition.Either(new[] { whole, Condition.Every(word.AllOf.Select(piece => Contains(names, piece, language)).ToList()) });
        }

        /// <summary>
        /// The condition that one of the <paramref name="columns"/> holds <paramref name="asked"/>. A word with an apostrophe is asked with
        /// both: in English, <c>O'Brien</c> does not find the name as Word writes it, with a curly one, nor the other way round
        /// (question 260, Q8 and QA).
        /// </summary>
        private static Condition Contains(IReadOnlyList<string> columns, string asked, int? language)
        {
            string number = language == null ? string.Empty : ", " + language.Value.ToString(CultureInfo.InvariantCulture);
            IEnumerable<string> spellings = asked.IndexOfAny(SearchWords.Apostrophes) < 0
                ? new[] { asked }
                : SearchWords.Apostrophes.Select(one => string.Join(one.ToString(), asked.Split(SearchWords.Apostrophes)));
            return Condition.Either(spellings.SelectMany(spelling => columns.Select(column =>
                new Condition("CONTAINS(" + column + ", '\"" + EscapeSqlLiteral(spelling) + "\"'" + number + ")"))).ToList());
        }

        /// <summary>
        /// A condition of a statement, with how deep the single ones in it lie in one another: what <see cref="MaxDepth"/> is
        /// held against. A statement is put together from these alone, so none goes uncounted.
        /// </summary>
        private sealed class Condition
        {
            internal Condition(string sql, int depth = 1)
            {
                Sql = sql;
                Depth = depth;
            }

            internal string Sql { get; }

            internal int Depth { get; }

            /// <summary>All of them, in brackets.</summary>
            internal static Condition Every(IReadOnlyList<Condition> conditions) => InBrackets(conditions, " AND ");

            /// <summary>One of them or more, in brackets.</summary>
            internal static Condition Either(IReadOnlyList<Condition> conditions) => InBrackets(conditions, " OR ");

            private static Condition InBrackets(IReadOnlyList<Condition> conditions, string joint)
            {
                Condition joined = Of(conditions, joint);
                return conditions.Count == 1 ? joined : new Condition("(" + joined.Sql + ")", joined.Depth);
            }

            /// <summary>The conditions one after another, without brackets: Windows pairs the first two, then those with the third.</summary>
            internal static Condition Of(IReadOnlyList<Condition> conditions, string joint)
            {
                int depth = conditions[0].Depth;
                for (int i = 1; i < conditions.Count; i++)
                {
                    depth = 1 + Math.Max(depth, conditions[i].Depth);
                }

                return new Condition(string.Join(joint, conditions.Select(one => one.Sql)), depth);
            }
        }

        /// <summary>
        /// Validates a SCOPE value and returns it as a READY-TO-EMBED SQL literal body
        /// (single quotes doubled).
        /// <para>
        /// This used to THROW on any scope containing <c>'</c>, which made a folder named
        /// <c>O'Brien</c> un-searchable by hard exception. Measured (2026-07-27): a raw
        /// <c>'</c> yields 0x80040E14 (syntax error) in both the SCOPE and the folder-path
        /// literal, while <c>''</c> parses in both - so doubling is the correct and only
        /// required escape. Nothing else needs escaping: <c>%</c>, <c>_</c>, <c>[</c>,
        /// <c>]</c>, <c>{</c>, <c>}</c> and <c>"</c> are literal under <c>=</c>, and
        /// spaces must stay literal (<c>%20</c> matches nothing).
        /// </para>
        /// </summary>
        private static string ValidateScope(string scope)
        {
            if (scope.Trim().Length == 0)
            {
                throw new ArgumentException("Scope must not be empty.", nameof(scope));
            }

            // Leading whitespace only, for the same reason as ValidateFolderPath: a folder scope
            // ends with a folder's name, which may end with a space (section 8 item 30).
            string trimmed = scope.TrimStart();

            int schemeEnd = trimmed.IndexOf("://", StringComparison.Ordinal);
            if (schemeEnd <= 0 || !trimmed.Substring(0, schemeEnd).StartsWith("mapi", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException(
                    "Scope must be a mapi URL (mapi16://...). Path filtering outside SCOPE is a property scan (v3.MD section 12).",
                    nameof(scope));
            }

            foreach (char c in trimmed)
            {
                if (char.IsControl(c))
                {
                    throw new ArgumentException("Scope contains control characters.", nameof(scope));
                }
            }

            return EscapeSqlLiteral(trimmed);
        }

        /// <summary>Doubles single quotes - the only escape a WS-SQL string literal needs.</summary>
        private static string EscapeSqlLiteral(string value)
        {
            return value.IndexOf('\'') < 0 ? value : value.Replace("'", "''");
        }
    }
}
