// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// Where the words of a search are looked for. <see cref="SearchWords"/> says what a word asks.
    /// </summary>
    public enum SearchIn
    {
        /// <summary>
        /// Every property Outlook's own search box looks in (<see cref="WsSqlBuilder.SearchedColumns"/>): subject,
        /// text, sender, recipients, attachment names and text, categories, place, to-do title. The default.
        /// </summary>
        Everywhere = 0,

        /// <summary><c>System.Subject</c> alone, for a word that stands in many texts (quoted mails, footers).</summary>
        SubjectOnly = 1,

        /// <summary>
        /// The text of the mail and that of its attachments (<c>System.Search.Contents</c>,
        /// <c>System.Message.AttachmentContents</c>), for a word that stands in many subjects (prefixes of alerts, ticket numbers).
        /// </summary>
        BodyOnly = 2,
    }

    /// <summary>The values of the <c>search_in</c> argument of the tools, and how it is read.</summary>
    public static class SearchInValues
    {
        /// <summary><see cref="SearchIn.Everywhere"/>, the default.</summary>
        public const string EverywhereName = "everywhere";

        /// <summary><see cref="SearchIn.SubjectOnly"/>.</summary>
        public const string SubjectName = "subject";

        /// <summary><see cref="SearchIn.BodyOnly"/>.</summary>
        public const string BodyName = "body";

        /// <summary>What is meant when the argument is left out.</summary>
        public const SearchIn Default = SearchIn.Everywhere;

        /// <summary>The three values, in the order the tool names them.</summary>
        public static readonly IReadOnlyList<string> WireNames = new[]
        {
            EverywhereName, SubjectName, BodyName,
        };

        /// <summary>
        /// Reads a <c>search_in</c> argument, in any case; nothing or blanks is <see cref="Default"/>. An assistant also gives
        /// <c>subject_only</c>, <c>body_only</c> and <c>subject_and_body</c>, which are taken too, the last one as the default, which searches
        /// both. Anything else throws, with the values there are.
        /// </summary>
        public static SearchIn Parse(string? value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return Default;
            }

            switch (value!.Trim().ToLowerInvariant())
            {
                case EverywhereName:
                case "subject_and_body":
                    return SearchIn.Everywhere;
                case SubjectName:
                case "subject_only":
                    return SearchIn.SubjectOnly;
                case BodyName:
                case "body_only":
                    return SearchIn.BodyOnly;
                default:
                    throw new ArgumentException(
                        "search_in must be one of: " + string.Join(", ", WireNames)
                        + " (default " + EverywhereName + " = subject, body, sender, recipients, attachments and categories).",
                        nameof(value));
            }
        }

        /// <summary>The value for a scope: the other way round from <see cref="Parse"/>.</summary>
        public static string ToWireName(SearchIn scope)
        {
            switch (scope)
            {
                case SearchIn.Everywhere:
                    return EverywhereName;
                case SearchIn.SubjectOnly:
                    return SubjectName;
                case SearchIn.BodyOnly:
                    return BodyName;
                default:
                    throw new ArgumentException("Unknown SearchIn value.", nameof(scope));
            }
        }
    }

    /// <summary>
    /// Which rows of the index a query covers: those of the items themselves, those of their attachments, or both. No search leaves out an
    /// item for its class (<see cref="OutlookAI.Core.Mapi.MailItemAdmission"/>).
    /// </summary>
    public enum KindFilter
    {
        /// <summary>Items of every class, and attachments of every kind: what <c>search</c> asks for by default.</summary>
        MessagesAndAttachments = 0,

        /// <summary>
        /// Items of every class without the rows of attachments: what <c>search</c> asks for when <c>include_attachment_hits</c> is false, and
        /// <c>thread</c> always. A meeting request belongs to a conversation too, and the index has it as <c>calendar</c>.
        /// </summary>
        MessagesOnly = 1,

        /// <summary>
        /// Only rows of the kind <c>email</c>. No search of a user asks for it. It is for a row that is certainly a mail: to read a store's
        /// address from it (<see cref="IndexSearchService.TryDiscoverStoreScopeByAddress"/>), and for the newest mail of a mailbox Outlook is
        /// not connected for.
        /// </summary>
        MailKindOnly = 2,
    }

    /// <summary>In which order the hits come.</summary>
    public enum IndexOrder
    {
        /// <summary>The newest first, by System.Message.DateReceived: the default.</summary>
        DateReceivedDescending = 0,

        /// <summary>The biggest first, by System.Size.</summary>
        SizeDescending = 1,
    }

    /// <summary>One search of the index, which <see cref="WsSqlBuilder"/> writes as Windows Search SQL.</summary>
    public sealed class IndexQuery
    {
        /// <summary>
        /// The address of a store or a folder to search in, subfolders included, such as <c>mapi16://{SID}/account($hash)</c> or
        /// <c>.../account($hash)/0/Inbox</c>. Null searches everything in the index, files on the disk too, which
        /// <see cref="IndexRowFilter"/> leaves out.
        /// </summary>
        public string? Scope { get; set; }

        /// <summary>
        /// The folders to search without their subfolders: the values of <c>System.ItemFolderPathDisplay</c> a row may have. An attachment has its
        /// mail's. Null for the whole of <see cref="Scope"/>.
        /// <para>
        /// The index answers an equality on this column in 6 to 49 ms, and a <c>LIKE</c> on <c>System.ItemPathDisplay</c> in 9 to 10 s. The
        /// predicate <c>DIRECTORY=</c> does not do: it gives no rows of attachments, which were up to 41% of a folder's hits.
        /// </para>
        /// <para>
        /// A value comes from the folder's address (<see cref="OutlookAI.Core.Mapi.MapiItemUrl.TryBuildFolderPathDisplay"/>), never from a
        /// store's display name, which the index need not use.
        /// </para>
        /// </summary>
        public IReadOnlyList<string>? FolderPathsAnyOf { get; set; }

        /// <summary>
        /// Which entries may be hits, for a rule only the caller knows: a search shows no entry of mail that is gone, none of a
        /// mailbox it leaves out and none of a place no open mailbox is tied to. Asked of each row in code, like the kind: what it refuses is
        /// counted in <see cref="IndexSearchResult.RowsDropped"/>, and when too few rows are left the result says so
        /// (<see cref="IndexSearchResult.CandidatesExhausted"/>). So <see cref="Top"/> counts what was let through. Null lets everything through.
        /// </summary>
        internal Func<IndexHit, bool>? Admits { get; set; }

        /// <summary>The words searched for, all required; null for a search by filters alone.</summary>
        public SearchWords? Words { get; set; }

        /// <summary>
        /// The number of the language the words are asked in, which decides where Windows cuts them
        /// (<see cref="SearchLanguage"/>). <see cref="IndexSearchService"/> fills it in when it is null; a statement with
        /// words is never built without one.
        /// </summary>
        public int? WordLanguage { get; set; }

        /// <summary>Where <see cref="Words"/> are looked for. Default: every property Outlook's box looks in.</summary>
        public SearchIn SearchIn { get; set; } = SearchInValues.Default;

        /// <summary>Which rows the query covers. Default: every item and every attachment.</summary>
        public KindFilter Kinds { get; set; } = KindFilter.MessagesAndAttachments;

        /// <summary>
        /// The words of the sender's name or address, over the four sender properties (<see cref="WsSqlBuilder.SenderColumns"/>), as Outlook's own
        /// <c>from:</c> asks them. Names as well as addresses, because about half the senders in a mailbox have a name that is nowhere in
        /// their address.
        /// </summary>
        public SearchWords? Sender { get; set; }

        /// <summary>
        /// The words of a recipient's name or address, over To, Cc and Bcc (<see cref="WsSqlBuilder.RecipientColumns"/>).
        /// </summary>
        public SearchWords? Recipient { get; set; }

        /// <summary>The earliest System.Message.DateReceived, UTC; that moment itself is in.</summary>
        public DateTime? ReceivedOnOrAfterUtc { get; set; }

        /// <summary>The end of System.Message.DateReceived, UTC; that moment itself is out.</summary>
        public DateTime? ReceivedBeforeUtc { get; set; }

        /// <summary>Whether the mail is read (System.IsRead).</summary>
        public bool? IsRead { get; set; }

        /// <summary>Whether the mail has attachments (System.Message.HasAttachments).</summary>
        public bool? HasAttachments { get; set; }

        /// <summary>
        /// The System.Message.ConversationID, for <c>thread</c>. The index compares it with every row, so it goes with a
        /// <see cref="Scope"/> wherever the store is known.
        /// </summary>
        public string? ConversationIdEquals { get; set; }

        /// <summary>The order of the hits.</summary>
        public IndexOrder OrderBy { get; set; } = IndexOrder.DateReceivedDescending;

        /// <summary>The most hits wanted, up to <see cref="WsSqlBuilder.MaxTop"/>.</summary>
        public int Top { get; set; } = 25;
    }
}
