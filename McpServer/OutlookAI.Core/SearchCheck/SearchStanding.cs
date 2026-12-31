// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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
            Obstacle = compared.Mailbox.Obstacles.Count == 0 ? (MailboxObstacle?)null : compared.Mailbox.Obstacles[0];
        }

        /// <summary>The mailbox and its numbers.</summary>
        internal MailboxVerdict Compared { get; }

        /// <summary>
        /// The verdict after a look at the folders the index holds more of than Outlook: <see cref="SearchVerdict.MoreInIndex"/>
        /// never stands here, because that look tells whether a mail is missing behind the entries too many.
        /// </summary>
        internal SearchVerdict Verdict { get; }

        /// <summary>What stands against the mailbox as a whole; null when its folders say how it stands.</summary>
        internal MailboxObstacle? Obstacle { get; set; }

        /// <summary>The first folder that has this verdict; null when the mailbox has an obstacle or is complete.</summary>
        internal FolderVerdict? Folder { get; }

        /// <summary>The mails missing in that folder, where they were looked up.</summary>
        internal MissingMailsView? Missing { get; }

        /// <summary>What helps; null when this mailbox can answer.</summary>
        internal SearchRemedy? Remedy { get; }

        /// <summary>The entries its folders hold of mail that is gone, by their address in the index: no hit of a search.</summary>
        internal IReadOnlyCollection<string> LeftoverUrls { get; set; } = Array.Empty<string>();

        /// <summary>How many of its mails a search would miss, over all its folders and without the entries of mail that is gone.</summary>
        internal long MailsMissing { get; set; }

        /// <summary>How many mails a search would miss in <see cref="MailboxVerdict.SetAside"/>. They are not among <see cref="MailsMissing"/>.</summary>
        internal long MissingSetAside { get; set; }

        /// <summary>How many of those stand in <see cref="Folder"/>.</summary>
        internal long FolderMissing { get; set; }

        /// <summary>The folders whose numbers do not come out, by Outlook's id.</summary>
        internal IReadOnlyCollection<string> FoldersNotComplete { get; set; } = Array.Empty<string>();

        /// <summary>
        /// When <see cref="Folder"/> is being looked at mail by mail beside the search: that look. Null otherwise.
        /// </summary>
        internal LookUnderWay? LookedAt { get; set; }

        /// <summary>
        /// When Windows Search was asked to read the mails missing in <see cref="Folder"/> again: in how many seconds the time it has for
        /// that is over. Null otherwise.
        /// </summary>
        internal int? ReadAgainInSeconds { get; set; }

        /// <summary>
        /// When Windows Search was asked for the mails missing in <see cref="Folder"/>, has not brought them, and has other work that can be before
        /// them: how long until they count as ones it cannot read (<see cref="MailsReadAgain.TimeBesideOtherWork"/>). Null otherwise.
        /// </summary>
        internal TimeSpan? UnreadableIn { get; set; }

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
