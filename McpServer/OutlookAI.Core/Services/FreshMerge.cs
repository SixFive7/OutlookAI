// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Puts the mail that Outlook has and the index has not yet beside what the index found: whether a mail read
    /// through Outlook matches the search, and which of them the index has already.
    /// </summary>
    public static class FreshMerge
    {
        /// <summary>
        /// Whether a mail read through Outlook holds the words searched for, by the same rule and in the same fields as
        /// the index (<see cref="SearchWords"/>, <see cref="WsSqlBuilder.SearchedColumns"/>), so that a hit stays one
        /// once the index has taken the mail in. The index alone reads the text inside attachments, and an answer says
        /// of how many mails that was not searched. Null when only the index can say: whether <c>école</c> finds
        /// <c>l'école</c> goes by the mail's language.
        /// </summary>
        public static bool? MatchesWords(ComMailBrief item, SearchWords? words, SearchIn searchIn)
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

        /// <summary>
        /// Whether a mail read through Outlook is from <paramref name="sender"/>, as the index is asked
        /// (<see cref="IndexQuery.Sender"/>). Null as in <see cref="MatchesWords"/>.
        /// </summary>
        public static bool? MatchesSender(ComMailBrief item, SearchWords? sender)
        {
            return sender == null ? true : sender.MatchedByPeople(Folded(SenderNames(item)), Folded(SenderAddresses(item)));
        }

        /// <summary>
        /// Whether a mail read through Outlook is to <paramref name="recipient"/>, as the index is asked
        /// (<see cref="IndexQuery.Recipient"/>). Null as in <see cref="MatchesWords"/>.
        /// </summary>
        public static bool? MatchesRecipient(ComMailBrief item, SearchWords? recipient)
        {
            return recipient == null ? true : recipient.MatchedByPeople(
                Folded(item.SearchFields?.RecipientNames ?? Array.Empty<string>()),
                Folded(item.SearchFields?.RecipientAddresses ?? Array.Empty<string>()));
        }

        /// <summary>
        /// Whether a mail read through Outlook matches or could match. A search may not pass over one that could without a word.
        /// </summary>
        public static bool MayMatch(ComMailBrief item, SearchWords? words, SearchIn searchIn, SearchWords? sender, SearchWords? recipient)
        {
            return (HasWords(item, words, searchIn) & HasPeople(item, sender, recipient)) != false;
        }

        /// <summary>
        /// <see cref="MatchesWords"/>, and null also where words that are not seen in the mail can stand in what Outlook did not
        /// give of it.
        /// </summary>
        internal static bool? HasWords(ComMailBrief item, SearchWords? words, SearchIn searchIn)
        {
            return InWhatWasRead(MatchesWords(item, words, searchIn), WordsMayBeUnread(item, searchIn));
        }

        /// <summary>The same of its sender and its recipients.</summary>
        internal static bool? HasPeople(ComMailBrief item, SearchWords? sender, SearchWords? recipient)
        {
            return InWhatWasRead(MatchesSender(item, sender), SenderMayBeUnread(item))
                & InWhatWasRead(MatchesRecipient(item, recipient), RecipientMayBeUnread(item));
        }

        private static bool? InWhatWasRead(bool? matches, bool mayBeUnread)
        {
            return matches == false && mayBeUnread ? null : matches;
        }

        private static bool WordsMayBeUnread(ComMailBrief item, SearchIn searchIn)
        {
            if (searchIn != SearchIn.SubjectOnly && item.BodyTruncated == true)
            {
                return true;
            }

            // Read without its fields, which no search does.
            if (item.SearchFields == null)
            {
                return false;
            }

            return searchIn switch
            {
                SearchIn.SubjectOnly => !item.SearchFields.OthersComplete && item.Subject == null,
                SearchIn.BodyOnly => !item.SearchFields.OthersComplete && item.Body == null,
                _ => !item.SearchFields.AttachmentsComplete || SenderMayBeUnread(item) || RecipientMayBeUnread(item),
            };
        }

        /// <summary>Somebody known by name alone counts: any word can stand in the address behind the name.</summary>
        private static bool SenderMayBeUnread(ComMailBrief item)
        {
            return item.SearchFields != null && !(item.SearchFields.OthersComplete && item.SearchFields.SenderAddressesKnown);
        }

        private static bool RecipientMayBeUnread(ComMailBrief item)
        {
            return item.SearchFields != null && !(item.SearchFields.RecipientsComplete && item.SearchFields.RecipientAddressesKnown);
        }

        private static IEnumerable<string?> SenderNames(ComMailBrief item)
        {
            return new[] { item.SenderName }.Concat(item.SearchFields?.SenderNames ?? Array.Empty<string>());
        }

        private static IEnumerable<string?> SenderAddresses(ComMailBrief item)
        {
            string? address = MailRecipients.IsSmtpAddress(item.SenderAddress) ? item.SenderAddress : null;
            return new[] { address }.Concat(item.SearchFields?.SenderAddresses ?? Array.Empty<string>());
        }

        private static IReadOnlyList<string> Folded(IEnumerable<string?> fields)
        {
            return fields.Where(field => !string.IsNullOrEmpty(field)).Select(SearchWords.Fold).ToList();
        }

        /// <summary>
        /// Whether a mail read through Outlook is the same as an index hit: the same store, folder, subject and time of
        /// arrival. The folder counts because a mail to oneself is in Sent Items and in the Inbox, and it is the whole path that
        /// counts, because two folders can have one name. Of a shared mailbox the index has the folder's own name alone.
        /// </summary>
        public static bool IsDuplicate(ComMailBrief item, IndexHit hit)
        {
            if (item == null)
            {
                throw new ArgumentNullException(nameof(item));
            }

            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            // By the stores' ids where both are known: one mail to two people whose mailboxes have one name is two
            // mails.
            bool sameStore = string.IsNullOrEmpty(item.StoreId) || string.IsNullOrEmpty(hit.StoreEntryId)
                ? string.Equals(item.StoreDisplayName, ResolveHitStore(hit), StringComparison.OrdinalIgnoreCase)
                : string.Equals(item.StoreId, hit.StoreEntryId, StringComparison.OrdinalIgnoreCase);
            if (!sameStore)
            {
                return false;
            }

            bool byPath = hit.StoreType != 1 && item.FolderPath != null;
            string? folder = byPath ? item.FolderPath : item.FolderName;
            string? hitFolder = byPath ? FolderScopeResolver.JoinNames(hit.FolderSegments) : hit.FolderSegments.LastOrDefault();
            if (folder != null && !string.IsNullOrEmpty(hitFolder) && !string.Equals(folder, hitFolder, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            return string.Equals(item.Subject ?? string.Empty, hit.Subject ?? string.Empty, StringComparison.Ordinal)
                && (hit.DateReceivedUtc == null ? item.ReceivedTime == null : SameMail.AtOneTime(item.ReceivedTime, hit.DateReceivedUtc));
        }

        /// <summary>
        /// The mails of <paramref name="sweptItems"/> that are not among the index's hits, and in
        /// <paramref name="duplicateCount"/> how many were left out.
        /// <para>
        /// A hit stands for one mail. When a program sends the same mail twice in a few seconds and the index has one
        /// of them, the other one is new; of two such mails the one with the hit's size belongs to it.
        /// </para>
        /// <para>
        /// <paramref name="alsoRead"/> is mail that was read beside them and is not known to match. The index can have
        /// found one of those, by the text of an attachment for example, and that hit then stands for no mail of
        /// <paramref name="sweptItems"/>. Where nothing tells the two apart, the hit is taken for that one: a mail
        /// shown twice is better than one not shown.
        /// </para>
        /// </summary>
        public static IReadOnlyList<ComMailBrief> SelectFreshOnly(
            IReadOnlyList<ComMailBrief> sweptItems,
            IReadOnlyList<IndexHit> indexHits,
            out int duplicateCount,
            IReadOnlyList<ComMailBrief>? alsoRead = null)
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
            List<ComMailBrief> others = (alsoRead ?? Array.Empty<ComMailBrief>()).Where(item => seenEntryIds.Add(item.EntryId)).ToList();

            // The rows of a mail's attachments are that mail's, and have sizes of their own. The order of equals stays.
            ILookup<string, IndexHit> hits = indexHits.ToLookup(hit => hit.Subject ?? string.Empty, StringComparer.Ordinal);
            var pairs = others.Concat(items)
                .SelectMany(item => hits[item.Subject ?? string.Empty]
                    .Where(hit => IsDuplicate(item, hit))
                    .Select(hit => (
                        Item: item,
                        Mail: hit.ParentItemUrl ?? hit.ItemUrl,
                        OfOneSize: hit.ParentItemUrl == null && item.SizeBytes != null && item.SizeBytes == hit.SizeBytes)))
                .OrderBy(pair => pair.OfOneSize ? 0 : 1);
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
        /// The display name of the store a hit is in. The index keeps another person's mailbox under the user's own, as
        /// store type 1 with the mailbox's name as the first folder.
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
