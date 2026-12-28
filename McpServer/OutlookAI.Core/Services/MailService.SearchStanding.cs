using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // Whether each mailbox can answer a search now, and what helps where it cannot: what a search refuses by, and what a
    // repair looks at for itself before it does anything (question 260).
    public sealed partial class MailService
    {
        /// <summary>The mailboxes left out of searches after the user's yes, which a test replaces.</summary>
        internal ILeftOutMailboxes LeftOut { get; set; } = new NoneLeftOut();

        /// <summary>Compares the folders in <paramref name="scope"/> and says of each mailbox whether it can answer, and what helps when it cannot.</summary>
        internal SearchStanding LookAt(SearchCheckScope scope)
        {
            SearchJudgement judged = JudgeSearch(scope);
            return new SearchStanding(judged, judged.Mailboxes.Select(m => StandingOf(m, judged.Windows)).ToList());
        }

        private MailboxStanding StandingOf(MailboxVerdict compared, WindowsSearchCondition windows)
        {
            if (compared.Mailbox.Obstacles.Count > 0)
            {
                return new MailboxStanding(
                    compared, compared.Verdict, null, null, SearchRemedies.For(compared.Verdict, compared.Mailbox.Obstacles[0], windows));
            }

            SearchVerdict worst = SearchVerdict.Complete;
            FolderVerdict? folder = null;
            MissingMailsView? missing = null;
            foreach (FolderVerdict one in compared.Folders)
            {
                SearchVerdict verdict = one.Verdict;
                MissingMailsView? found = null;
                if (verdict == SearchVerdict.MoreInIndex)
                {
                    foreach (MissingMailsView look in one.FolderEntryIds.Take(1).Select(id => FindMissingMails(OutlookIds.FolderIdFromEntryId(id) ?? id)))
                    {
                        found = look;
                        verdict = SearchCompleteness.Judge(look.InOutlook, look.InOutlook - look.Missing.Count, windows, one.Stood);
                    }
                }

                if (verdict > worst)
                {
                    worst = verdict;
                    folder = one;
                    missing = found;
                }
            }

            return new MailboxStanding(compared, worst, folder, missing, SearchRemedies.For(worst, null, windows));
        }

        private sealed class NoneLeftOut : ILeftOutMailboxes
        {
            public IReadOnlyList<LeftOutMailbox> Read() => Array.Empty<LeftOutMailbox>();

            public void LeaveOut(LeftOutMailbox mailbox) => throw new NotSupportedException();

            public bool TakeBack(string storeEntryId) => false;
        }
    }
}
