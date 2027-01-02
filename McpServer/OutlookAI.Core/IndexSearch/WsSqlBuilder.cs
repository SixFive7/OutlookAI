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
    /// Builds the statements for the Windows Search index. Their rules:
    /// <list type="bullet">
    /// <item>A store or a folder is given by <c>SCOPE='mapi...'</c>, and a folder without those below it by
    /// <c>System.ItemFolderPathDisplay=</c>, which is indexed. Not by LIKE on System.ItemPathDisplay, which reads every row, nor by
    /// <c>DIRECTORY=</c>, which leaves every attachment out.</item>
    /// <item>A single quote in a text is doubled, everywhere: a folder may be called <c>O'Brien</c>.</item>
    /// <item>System.Message.MessageId (0x80040E55 in combined queries), System.Search.Contents (can only be asked) and
    /// System.Search.EntryID (not the MAPI id) are never selected.</item>
    /// <item>Every CONTAINS names where it looks: the group of the 17 properties of Outlook's own search box
    /// (<see cref="SearchedColumns"/>), or one column. A bare CONTAINS('word') reads System.Search.Contents alone,
    /// which has no subject. What a word asks for is <see cref="SearchWords"/>'s; this file only writes it.</item>
    /// <item>One CONTAINS a word, joined by AND, because the words may stand in different properties.</item>
    /// <item>Every CONTAINS names a language, its third argument (<see cref="IndexQuery.WordLanguage"/>), which decides
    /// where Windows cuts the words asked for. Outlook sends that of its window's keyboard and misses mail by it; without
    /// one Windows takes the user's regional format, which finds the mail with 3,5 for <c>3.5</c>. A word of letters is asked in
    /// the system's language, and one with a digit or a mark in more than that (<see cref="LanguagesOf"/>).</item>
    /// <item>Nothing asks for other forms of a word. Outlook's box does, with an English or a Dutch keyboard
    /// (<c>FORMSOF(INFLECTIONAL,"invoices")</c>), and finds nothing by it: in 24 of 24 cases the list was the same without it, and
    /// <c>invoices</c> did not find <c>invoice</c>.</item>
    /// <item>How deep the conditions lie is counted (<see cref="MaxDepth"/>): past what Windows takes it answers
    /// "Catastrophic failure", which tells nobody to search for fewer words.</item>
    /// <item>No search narrows by kind: with a scope the statement has no condition on it, and without one a list
    /// (<see cref="IndexRowFilter.UnscopedKinds"/>). <see cref="IndexRowFilter"/> decides on the rows that come back, and says why.</item>
    /// <item>ORDER BY comes before the cut of TOP, also for rows without a value to sort by: <see cref="IndexOrderGuard"/>.</item>
    /// <item>WS-SQL has no JOIN, no DISTINCT and no GROUP BY. Items are counted per folder with its own GROUP ON
    /// (<see cref="BuildFolderCounts"/>).</item>
    /// <item>A sender or a recipient is asked by CONTAINS on each column, about 60 ms; <c>=</c> or LIKE on FromAddress reads every row
    /// and takes 1 to 10 s.</item>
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
        /// Columns no statement may select: MessageId breaks a combined query, Contents can only be asked, and Search.EntryID is a number of
        /// the index's own that is used again, not the MAPI id.
        /// </summary>
        public static readonly IReadOnlyList<string> ForbiddenSelectColumns = new[]
        {
            "System.Message.MessageId",
            "System.Search.Contents",
            "System.Search.EntryID",
        };

        /// <summary>The most rows a statement asks for.</summary>
        public const int MaxTop = 5000;

        /// <summary>
        /// How deep the conditions of a statement may lie in one another. Windows reads <c>a AND b AND c</c> as <c>(a AND b) AND c</c>, so the
        /// first of a hundred conditions lies a hundred deep, and at a hundred it fails with 0x8000FFFF: with a scope 98 words ran and 99
        /// failed, and 95 folder paths ran where 100 failed. So 99 is what Windows takes, and the nine below it are room for a mistake in that
        /// reading. How many conditions stand side by side does not count: 96 words of three each ran.
        /// </summary>
        public const int MaxDepth = 90;

        /// <summary>The path of the folder a row is in (<see cref="IndexQuery.FolderPathsAnyOf"/>).</summary>
        private const string FolderPathColumn = "System.ItemFolderPathDisplay";

        /// <summary>The subject.</summary>
        private const string SubjectColumn = "System.Subject";

        /// <summary>The text: a mail's own, and on an attachment's row the attachment's. It can be asked but not selected.</summary>
        private const string ContentsColumn = "System.Search.Contents";

        /// <summary>The text of a mail's attachments, on the mail's own row.</summary>
        private const string AttachmentContentsColumn = "System.Message.AttachmentContents";

        /// <summary>
        /// The properties Outlook's search box looks in, read out of the statements it sends. It names eight more that have no name of their
        /// own, such as a voice mail's notes and the extension of an attachment, which its name holds too, and gave the same lists without them.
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

        /// <summary>The recipients. Outlook's <c>to:</c> looks in the first two only; the <c>to</c> of the tools takes in Cc and Bcc as well.</summary>
        public static readonly IReadOnlyList<string> RecipientColumns = new[]
        {
            "System.Message.ToName", "System.Message.ToAddress", "System.Message.CcName", "System.Message.CcAddress",
            "System.Message.BccName", "System.Message.BccAddress",
        };

        /// <summary>The name <see cref="SearchedColumns"/> get in a statement.</summary>
        private const string SearchedGroup = "#G0";

        /// <summary>When a mail arrived: what the newest first and the dates of a search go by.</summary>
        private const string DateReceivedColumn = "System.Message.DateReceived";

        /// <summary>The size: what <see cref="IndexOrder.SizeDescending"/> sorts by.</summary>
        private const string SizeColumn = "System.Size";

        /// <summary>
        /// The date of <see cref="BuildOrderKeyPresence"/>: 1601-01-01 UTC, the lowest a MAPI date can hold. So it leaves out the rows without
        /// a date and no other, also not a damaged mail whose date is zero.
        /// </summary>
        public static readonly DateTime OrderKeyFloorUtc = new DateTime(1601, 1, 1, 0, 0, 0, DateTimeKind.Utc);

        /// <summary>Builds the search statement for <paramref name="query"/>.</summary>
        public static string Build(IndexQuery query)
        {
            return Build(query, null);
        }

        /// <summary>
        /// Builds the search statement, with another <c>TOP</c> than <see cref="IndexQuery.Top"/> when <paramref name="topOverride"/> is given:
        /// some rows fall away afterwards, so a statement asks for more than the caller wants (<see cref="IndexRowFilter.ComputeSqlTop"/>).
        /// </summary>
        public static string Build(IndexQuery query, int? topOverride)
        {
            return Build(query, topOverride, false);
        }

        /// <summary>
        /// The same, and with <paramref name="requireOrderKeyPresent"/> only for rows that have a value to sort by. That leaves rows out, so
        /// it is for the second statement of <see cref="IndexOrderGuard"/> alone, never for the one that answers a search.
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

        /// <summary>One more is counted for the value to sort by, so that a statement that runs can also be asked again with it.</summary>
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
                    // Only where the row has to be a mail.
                    where.Add(new Condition("System.Kind='email'"));
                    break;
                case KindFilter.MessagesAndAttachments:
                case KindFilter.MessagesOnly:
                    // The kind of an attachment's row is the attachment's and that of an item its class's, so no list of kinds is complete
                    // and IndexRowFilter decides. With a scope only Outlook's rows come back; without one the list keeps most files out.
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
                // An empty WHERE is no statement. It does not happen: a query without a scope always asks for the kinds.
                throw new ArgumentException("A search statement needs at least one predicate.", nameof(query));
            }

            return Condition.Of(where, " AND ");
        }

        /// <summary>
        /// The condition that a row has a value to sort by. A row without one fails any comparison, and the date
        /// (<see cref="OrderKeyFloorUtc"/>) and the size 0 are below every value there is, so no other row is left out.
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
                // A conversation's id holds none of these. The single quote is doubled where the id is used.
                if (char.IsControl(c))
                {
                    throw new ArgumentException("ConversationIdEquals contains control characters.", nameof(conversationId));
                }
            }

            return trimmed;
        }

        /// <summary>
        /// The statement for the newest mail in the index, in a scope or in all of it, that arrived before <paramref name="nowUtc"/>. A mail can
        /// have a date that is still to come, and new mail is read from Outlook from the newest on: with that one counted, none would be.
        /// </summary>
        public static string BuildNewestReceivedProbe(string? scope, DateTime nowUtc)
        {
            string where = scope != null ? "SCOPE='" + ValidateScope(scope) + "' AND " : string.Empty;
            return "SELECT TOP 1 System.Message.DateReceived FROM SystemIndex WHERE " + where
                + "System.Kind='email' AND " + DateReceivedColumn + " < '" + DaslDateLiteral.FormatUtc(nowUtc) + "' ORDER BY System.Message.DateReceived DESC";
        }

        /// <summary>The statement for the URLs of a number of mails, out of which the stores are read: WS-SQL has no DISTINCT.</summary>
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
        /// The statement for the stores one Windows user's index holds: <c>DIRECTORY</c>, which goes one level down, on
        /// <c>mapi16://{SID}/</c>, where every store has one row, <c>&lt;name&gt;($hash)</c>, also a store without mail. It takes 2 to 3 ms with
        /// 20,000 rows in the index.
        /// </summary>
        public static string BuildStoreRootListing(string userRoot)
        {
            return "SELECT System.ItemUrl FROM SystemIndex WHERE DIRECTORY='" + ValidateScope(userRoot) + "'";
        }

        /// <summary>The statement for up to <paramref name="top"/> URLs of a scope, in no order, of which the store id of its items is read.</summary>
        public static string BuildScopeUrlSample(string scope, int top)
        {
            if (top < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(top));
            }

            return "SELECT TOP " + top.ToString(CultureInfo.InvariantCulture) + " System.ItemUrl FROM SystemIndex WHERE SCOPE='"
                + ValidateScope(scope) + "'";
        }

        /// <summary>The statement for all the index has of one item, by its address (<see cref="IndexHit.ItemUrl"/>), in the store it is in.</summary>
        public static string BuildItemLookup(string storeScope, string itemUrl)
        {
            return "SELECT " + string.Join(", ", SelectColumns) + " FROM SystemIndex WHERE SCOPE='" + ValidateScope(storeScope)
                + "' AND System.ItemUrl='" + ValidateScope(itemUrl) + "'";
        }

        /// <summary>
        /// The statement for the rows of a scope whose <c>System.ProviderItemID</c> is <paramref name="providerItemId"/>: <c>N</c> and ten
        /// digits, a PST's node id. For a folder's it gives the folder's own row.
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
        /// The statement that counts the items of a scope per folder (<c>System.ItemFolderPathDisplay</c>) in one go: 0.16 to 0.30 s for
        /// some 270,000 mails. An attachment's row has no message class, so the class keeps a mail counted once. The column of the groups has
        /// to be in the inner SELECT. With <paramref name="arrivedBeforeUtc"/>, a whole second, it leaves out what arrived from then on; an
        /// item without an arrival time counts either way.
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
        /// The statement for the items of one folder, by its whole path, with what a mail is paired with Outlook's own row of it by: arrival
        /// time, size, subject and last change. With <paramref name="arrived"/> only those.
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

        /// <summary>The statement that asks whether anything is in a scope.</summary>
        public static string BuildScopeExistenceProbe(string scope)
        {
            return "SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE SCOPE='" + ValidateScope(scope) + "'";
        }

        /// <summary>The statement that asks whether the index holds anything of a folder at all, whatever the search is for.</summary>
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

            // No condition on the kind: a folder with only meeting requests or attachments is there too.
            Condition all = Condition.Of(where, " AND ");
            return all.Depth <= MaxDepth
                ? "SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE " + all.Sql
                : throw new ArgumentException(TooMuchAsked, nameof(folderPaths));
        }

        /// <summary>The kinds a statement without a scope asks for (<see cref="IndexRowFilter.UnscopedKinds"/>).</summary>
        private static Condition BuildUnscopedKindPredicate()
        {
            return Condition.Either(IndexRowFilter.UnscopedKinds.Select(kind => new Condition("System.Kind='" + kind + "'")).ToList());
        }

        /// <summary>
        /// The condition that a row is in one of these folders, without those below them. With <c>=</c> only the single quote has to be
        /// doubled: <c>%</c>, <c>_</c>, <c>[</c>, <c>]</c>, <c>{</c>, <c>}</c>, <c>"</c> and a space are what they are.
        /// <para>
        /// The path has the names as they are, not as a URL writes them: a folder called <c>50% off</c> is <c>.../50% off</c> here and
        /// <c>.../50%25 off</c> in its URL. <c>MapiItemUrl.TryBuildFolderPathDisplay</c> decodes them.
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

            // Only at the start: the path ends with a folder's name, which may end with a space that the index keeps.
            string trimmed = folderPath.TrimStart();
            if (trimmed[0] != '/')
            {
                throw new ArgumentException(
                    "Folder path must be a System.ItemFolderPathDisplay value starting with '/' (e.g. '/account/Inbox').",
                    nameof(folderPath));
            }

            if (trimmed.Length > 512)
            {
                // The most a property of the index holds.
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
                    // The attachments' text too, which is not in a mail's own: without it a word of an attachment finds only the attachment's row.
                    return new[] { ContentsColumn, AttachmentContentsColumn };
                default:
                    throw new ArgumentException("Unknown SearchIn value.", nameof(searchIn));
            }
        }

        /// <summary>What a search is told that asks more than Windows takes: fewer words. The callers already let a list of folders give way.</summary>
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
        /// by <c>lang</c> in its HTML or else by the language of its text, and no single number finds it in all of them. So it is asked
        /// also without a number, which is the user's regional format, in English, and with 0. Together those found <c>1.234,56</c>,
        /// <c>2,75</c>, <c>v1.2.3</c>, <c>3.5</c> and <c>28.12.2026</c> in every one of 19 English, German and Dutch mails, on a PC with an
        /// English Windows and a Dutch regional format. Of a word with an apostrophe English finds <c>O'Brien</c> and <c>l'école</c> in
        /// English and Dutch mail, with the apostrophe the mail has, and 0 finds them in German, French and Italian mail, where both
        /// apostrophes are one.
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

            // What the others miss: v1.2.3 in a German mail, and O'Brien whole in a German, French or Italian one. There its pieces find it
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
        /// both: in English, <c>O'Brien</c> does not find the name as Word writes it, with a curly one, nor the other way round.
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
        /// Checks a scope and gives it as the inside of a text in a statement. A single quote is doubled, and nothing else is changed: a
        /// space has to stay a space (<c>%20</c> matches nothing).
        /// </summary>
        private static string ValidateScope(string scope)
        {
            if (scope.Trim().Length == 0)
            {
                throw new ArgumentException("Scope must not be empty.", nameof(scope));
            }

            // Only at the start, as in ValidateFolderPath: a folder's name may end with a space.
            string trimmed = scope.TrimStart();

            int schemeEnd = trimmed.IndexOf("://", StringComparison.Ordinal);
            if (schemeEnd <= 0 || !trimmed.Substring(0, schemeEnd).StartsWith("mapi", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException(
                    "Scope must be a mapi URL (mapi16://...). Path filtering outside SCOPE is a property scan.",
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

        /// <summary>Doubles the single quotes, which is all a text in a statement needs.</summary>
        private static string EscapeSqlLiteral(string value)
        {
            return value.IndexOf('\'') < 0 ? value : value.Replace("'", "''");
        }
    }
}
