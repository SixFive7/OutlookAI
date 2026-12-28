using System;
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

        /// <summary>The entries its folders hold of mail that is gone, by their address in the index: no hit of a search.</summary>
        internal IReadOnlyCollection<string> LeftoverUrls { get; set; } = Array.Empty<string>();

        /// <summary>
        /// The folders, by Outlook's id, of which the index holds every mail by itself, without what the new-mail check read. That
        /// goes by numbers, so it says nothing of one mail that has just come in: another can have gone meanwhile.
        /// </summary>
        internal IReadOnlyCollection<string> HeldWhole { get; set; } = Array.Empty<string>();

        /// <summary>How many of its mails a search would miss, over all its folders and without the entries of mail that is gone.</summary>
        internal long MailsMissing { get; set; }

        /// <summary>How many mails a search would miss in <see cref="MailboxVerdict.SetAside"/>. They are not among <see cref="MailsMissing"/>.</summary>
        internal long MissingSetAside { get; set; }

        /// <summary>How many of those stand in <see cref="Folder"/>.</summary>
        internal long FolderMissing { get; set; }

        /// <summary>How long its two numbers have stood apart, without the entries of mail that is gone, while Windows Search was idle.</summary>
        internal TimeSpan FolderStood { get; set; }

        /// <summary>The folders whose numbers do not come out, by Outlook's id.</summary>
        internal IReadOnlyCollection<string> FoldersNotComplete { get; set; } = Array.Empty<string>();

        /// <summary>
        /// When <see cref="Folder"/> is being looked at mail by mail beside the search: in how many seconds that is done, as far
        /// as is known. Null otherwise.
        /// </summary>
        internal int? LookedAtInSeconds { get; set; }

        /// <summary>
        /// When Windows Search was asked to read the mails missing in <see cref="Folder"/> again: in how many seconds the time it has for
        /// that is over. Null otherwise.
        /// </summary>
        internal int? ReadAgainInSeconds { get; set; }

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
