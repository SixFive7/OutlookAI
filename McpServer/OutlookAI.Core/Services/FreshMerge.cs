using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;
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
        /// Whether a mail read through Outlook holds the words searched for, by the same rule and in the same fields
        /// as the index (<see cref="SearchWords"/>, <see cref="WsSqlBuilder.SearchedColumns"/>) - so a hit does not appear and
        /// then vanish once the index has taken the mail in, nor the other way round. The one field Outlook does
        /// not give is the text inside attachments, and an answer that says so names how many mails that is about.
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

        /// <summary>
        /// Whether a mail read through Outlook is one the search is after, or could still be one: a word or a person it does not
        /// show may stand in what Outlook did not give of it. Such a mail is not "no match" but not checked, and a search may
        /// not pass over it without a word.
        /// </summary>
        public static bool MayMatch(ComMailBrief item, SearchWords? words, SearchIn searchIn, SearchWords? sender, SearchWords? recipient)
        {
            return (MatchesWords(item, words, searchIn) || WordsMayBeUnread(item, words!, searchIn))
                && (MatchesSender(item, sender) || SenderMayBeUnread(item, sender!))
                && (MatchesRecipient(item, recipient) || RecipientMayBeUnread(item, recipient!));
        }

        private static bool WordsMayBeUnread(ComMailBrief item, SearchWords words, SearchIn searchIn)
        {
            if (searchIn != SearchIn.SubjectOnly && item.BodyTruncated == true)
            {
                return true;
            }

            // Read without its fields, as no search reads one: there is nothing to say of them.
            if (item.SearchFields == null)
            {
                return false;
            }

            return searchIn switch
            {
                SearchIn.SubjectOnly => !item.SearchFields.OthersComplete && item.Subject == null,
                SearchIn.BodyOnly => !item.SearchFields.OthersComplete && item.Body == null,
                _ => !item.SearchFields.OthersComplete || !item.SearchFields.RecipientsComplete || !item.SearchFields.AttachmentsComplete
                    || (AskForAnAddress(words, orADomain: false) && (SenderAddressIsUnknown(item) || !item.SearchFields.RecipientAddressesKnown)),
            };
        }

        private static bool SenderMayBeUnread(ComMailBrief item, SearchWords sender)
        {
            return item.SearchFields != null
                && (!item.SearchFields.OthersComplete || (AskForAnAddress(sender, orADomain: true) && SenderAddressIsUnknown(item)));
        }

        private static bool RecipientMayBeUnread(ComMailBrief item, SearchWords recipient)
        {
            return item.SearchFields != null
                && (!item.SearchFields.RecipientsComplete || (AskForAnAddress(recipient, orADomain: true) && !item.SearchFields.RecipientAddressesKnown));
        }

        /// <summary>
        /// Whether one of the words has the shape of an address, or of its domain. A name that is known answers a search for a
        /// name, but not one for the address beside it.
        /// </summary>
        private static bool AskForAnAddress(SearchWords words, bool orADomain)
        {
            return words.Words.Any(word => word.InOnePlace.IndexOf('@') >= 0 || (orADomain && Domain.IsMatch(word.InOnePlace)));
        }

        private static readonly Regex Domain = new Regex(@"[^\W\d_]\.[^\W\d_]", RegexOptions.CultureInvariant);

        /// <summary>More names than addresses: somebody is known by name alone, as in Exchange when Outlook gives no SMTP address.</summary>
        private static bool SenderAddressIsUnknown(ComMailBrief item)
        {
            return Folded(SenderNames(item)).Distinct().Count() > Folded(SenderAddresses(item)).Distinct().Count();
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

            // By the stores' ids where both are known: one mail to two people whose mailboxes carry one name is two mails.
            bool sameStore = string.IsNullOrEmpty(item.StoreId) || string.IsNullOrEmpty(hit.StoreEntryId)
                ? string.Equals(item.StoreDisplayName, ResolveHitStore(hit), StringComparison.OrdinalIgnoreCase)
                : string.Equals(item.StoreId, hit.StoreEntryId, StringComparison.OrdinalIgnoreCase);
            if (!sameStore)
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
