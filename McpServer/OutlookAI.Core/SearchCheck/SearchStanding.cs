using System.Collections.Generic;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>Whether one mailbox can answer a search now, and what helps where it cannot.</summary>
    internal sealed class MailboxStanding
    {
        internal MailboxStanding(MailboxVerdict compared, SearchVerdict verdict, FolderVerdict? folder, MissingMailsView? missing, SearchRemedy? remedy)
        {
            Compared = compared;
            Verdict = verdict;
            Folder = folder;
            Missing = missing;
            Remedy = remedy;
        }

        /// <summary>The mailbox and its numbers.</summary>
        internal MailboxVerdict Compared { get; }

        /// <summary>
        /// The verdict after a look at the folders the index holds more of than Outlook: <see cref="SearchVerdict.MoreInIndex"/>
        /// never stands here, because that look tells whether a mail is missing behind the entries too many.
        /// </summary>
        internal SearchVerdict Verdict { get; }

        /// <summary>The first folder that has this verdict; null when the mailbox has an obstacle or is complete.</summary>
        internal FolderVerdict? Folder { get; }

        /// <summary>The mails missing in that folder, where they were looked up.</summary>
        internal MissingMailsView? Missing { get; }

        /// <summary>What helps; null when this mailbox can answer.</summary>
        internal SearchRemedy? Remedy { get; }

        /// <summary>Whether it can answer.</summary>
        internal bool CanAnswer => Remedy == null;
    }

    /// <summary>The standing of every mailbox in scope, from one comparison.</summary>
    internal sealed class SearchStanding
    {
        internal SearchStanding(SearchJudgement judgement, IReadOnlyList<MailboxStanding> mailboxes)
        {
            Judgement = judgement;
            Mailboxes = mailboxes;
        }

        /// <summary>The comparison; with a <see cref="SearchJudgement.Failure"/> there are no mailboxes and nothing is known.</summary>
        internal SearchJudgement Judgement { get; }

        /// <summary>One per mailbox.</summary>
        internal IReadOnlyList<MailboxStanding> Mailboxes { get; }
    }
}
