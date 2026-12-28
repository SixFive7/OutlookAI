using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // The mailboxes left out of searches (question 270) where no search runs: what list_accounts and outlook_health say of
    // them, and what the repair that leaves one out asks Outlook. What a search does with them is in MailService.SearchFrame.cs.
    public sealed partial class MailService
    {
        /// <summary>
        /// How many mails Outlook counts in a whole mailbox (PR_CONTENT_COUNT: no mail is opened), without "Sync Issues", which no
        /// search covers; null when it does not say so of every folder.
        /// </summary>
        internal long? CountMails(ComStoreDetail store)
        {
            try
            {
                ComFolderCounts counted = _gateway.Run(s => s.CountFolders(
                    store.StoreId, store.ProfilePosition, null, includeSubfolders: true, FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0));
                List<ComFolderCount> forMail = counted.Folders.Where(f => f.IsMailFolder && !f.IsSyncIssues).ToList();
                return counted.AllRead && forMail.All(f => f.Items.HasValue) ? forMail.Sum(f => f.Items) : null;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }

        /// <summary>The mark of a mailbox in the list; null when it is not left out. Both entries of one Outlook lists twice have it.</summary>
        private static LeftOutOfSearchesView? MarkIn(IReadOnlyList<LeftOutMailbox> leftOut, string storeEntryId)
        {
            LeftOutMailbox? mark = leftOut.Of(storeEntryId);
            return mark == null ? null : new LeftOutOfSearchesView { Since = mark.SinceUtc, Reason = mark.Reason };
        }

        /// <summary>
        /// Adds to outlook_health's check, which looked at the mailboxes searches cover, the ones they leave out: as an answer
        /// names them, and in its sentence. One that is no longer open in Outlook is not named, as in a search.
        /// </summary>
        private void NameLeftOut(SearchCheckView check, IReadOnlyList<LeftOutMailbox> leftOut)
        {
            IReadOnlyList<ComStoreDetail>? open = LastKnownStoreDetails();
            List<NotSearchedMailbox> named = leftOut
                .Select(m => (Mark: m, Store: StoreWithEntryId(open, m.StoreEntryId)))
                .Where(m => open == null || m.Store != null)
                .Select(m => new NotSearchedMailbox
                {
                    Store = m.Store?.DisplayName ?? m.Mark.Name,
                    StoreId = m.Store == null ? null : StoreIdOf(m.Store),
                    Reason = m.Mark.Reason,
                    Since = m.Mark.SinceUtc,
                })
                .ToList();
            if (named.Count > 0)
            {
                check.NotSearched = named;
                check.Message += " Searches leave out " + string.Join(", ", named.Select(m => SearchRefusalTexts.Quote(m.Store))) + ", as the user chose.";
            }
        }
    }
}
