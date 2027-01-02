// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Which entries of the index may be hits of a search: those of the mailboxes that were compared with Outlook, from the
    /// very place in the index that was counted. Left out are index stores no open mailbox owns, mailboxes the user left out,
    /// Outlook's own "Sync Issues", folders that are gone or empty in Outlook, the entries of mail that is gone, the Outbox, and Drafts
    /// where the new-mail check read it whole, but for the drafts the index was shown to hold as they are. The index can name a folder in
    /// its address in a way the count does not know; such an entry stays, because a mail must not be dropped without a word.
    /// </summary>
    internal sealed class SearchedPlaces
    {
        private readonly List<Place> _places;
        private readonly HashSet<string> _leftovers;
        private readonly bool _everywhere;
        private readonly ICollection<string> _unchanged;

        private SearchedPlaces(List<Place> places, HashSet<string> leftovers, bool everywhere, ICollection<string> unchanged)
        {
            _unchanged = unchanged;
            _places = places;
            _leftovers = leftovers;
            _everywhere = everywhere;
        }

        /// <summary>
        /// The places of the mailboxes in <paramref name="standing"/>, by the count they were judged by. A search
        /// <paramref name="everywhere"/> is about mail: from a folder that is not for mail it takes only the kinds
        /// of <see cref="IndexRowFilter.UnscopedKinds"/>, and no contact card or task. <paramref name="unchanged"/> are the entries, by
        /// address, of mails in a folder that was read whole which the index holds as they are now.
        /// </summary>
        internal static SearchedPlaces Of(SearchStanding standing, bool everywhere, ICollection<string>? unchanged = null)
        {
            IndexFolderCounts? counts = standing.Judgement.Counts;
            var leftovers = new HashSet<string>(standing.Mailboxes.SelectMany(m => m.LeftoverUrls), StringComparer.OrdinalIgnoreCase);
            var places = new List<Place>();
            foreach (MailboxStanding one in standing.Mailboxes.Where(m => m.Compared.Mailbox.IndexStore != null))
            {
                MailboxToJudge mailbox = one.Compared.Mailbox;
                places.Add(new Place(
                    mailbox,
                    new HashSet<string>(mailbox.Folders.Where(f => f.GivesHits).Select(mailbox.IndexPathOf), StringComparer.OrdinalIgnoreCase),
                    new HashSet<string>(mailbox.Folders.Where(f => !f.IsMailFolder).Select(mailbox.IndexPathOf), StringComparer.OrdinalIgnoreCase),
                    counts?.Of(mailbox.IndexStore!) ?? new Dictionary<string, long>()));
            }

            return new SearchedPlaces(places, leftovers, everywhere, unchanged ?? Array.Empty<string>());
        }

        /// <summary>Whether this entry may be a hit.</summary>
        internal bool Admits(IndexHit hit)
        {
            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            // An attachment's entry stands and falls with its mail's.
            if (hit.StorePrefix == null || _leftovers.Contains(hit.ParentItemUrl ?? hit.ItemUrl))
            {
                return false;
            }

            if (_unchanged.Contains(hit.ParentItemUrl ?? hit.ItemUrl))
            {
                return true;
            }

            // A mail that stands in no folder, at the very top of its mailbox, was not counted, so nothing is known against it, unless
            // one folder was asked for. Windows Search also keeps blank entries there, some 60 for a shared mailbox, and those are no mail.
            string path = FolderScopeResolver.JoinNames(hit.FolderSegments);
            return _places.Where(p => StandsIn(p.Mailbox, hit)).Any(p => path.Length == 0 || string.Equals(path, p.Mailbox.FiledAs, StringComparison.OrdinalIgnoreCase)
                ? p.Mailbox.AskedFor == null && !IsBlank(hit)
                : (p.Searched.Contains(path) && (!_everywhere || !p.NotForMail.Contains(path) || hit.Kinds.Any(IndexRowFilter.UnscopedKinds.Contains)))
                    || (!p.InIndex.ContainsKey(path) && (p.Mailbox.WholeMailbox || p.Mailbox.AskedFor != null)
                        && !p.Mailbox.LeavesOut(path) && !p.Mailbox.PathsOfTheOthers.Contains(path, StringComparer.OrdinalIgnoreCase)));
        }

        /// <summary>
        /// Whether this entry is of this mailbox, by its address: that tells an account's own folder <c>Sales</c> from a shared mailbox
        /// <c>Sales</c> that the account opened, which have one path.
        /// </summary>
        internal static bool StandsIn(MailboxToJudge mailbox, IndexHit hit)
        {
            return string.Equals(mailbox.IndexStore!.StorePrefix, hit.StorePrefix, StringComparison.OrdinalIgnoreCase)
                && (hit.StoreType == 1
                    ? mailbox.FiledAs != null && string.Equals(mailbox.FiledAs, hit.FolderSegments.FirstOrDefault(), StringComparison.OrdinalIgnoreCase)
                    : mailbox.FiledAs == null);
        }

        private static bool IsBlank(IndexHit hit) => !hit.IsAttachmentHit && hit.DateReceivedUtc == null
            && string.IsNullOrEmpty(hit.Subject) && string.IsNullOrEmpty(hit.FromName) && string.IsNullOrEmpty(hit.FromAddress);

        private sealed class Place
        {
            internal Place(MailboxToJudge mailbox, HashSet<string> searched, HashSet<string> notForMail, IReadOnlyDictionary<string, long> inIndex)
            {
                Mailbox = mailbox;
                Searched = searched;
                NotForMail = notForMail;
                InIndex = inIndex;
            }

            internal MailboxToJudge Mailbox { get; }

            /// <summary>The index paths of the folders whose entries can be hits.</summary>
            internal HashSet<string> Searched { get; }

            /// <summary>Those among them that are not for mail: contacts, a calendar.</summary>
            internal HashSet<string> NotForMail { get; }

            /// <summary>Every folder the index holds at this place.</summary>
            internal IReadOnlyDictionary<string, long> InIndex { get; }
        }
    }
}
