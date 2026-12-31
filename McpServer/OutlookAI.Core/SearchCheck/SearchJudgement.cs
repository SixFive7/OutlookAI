// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

using OutlookAI.Core.IndexSearch;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// What one comparison of Outlook with the index found: <see cref="SearchCompleteness"/>'s verdicts and what Windows
    /// Search was doing. outlook_health describes it, a search answers or refuses by it, and a repair looks for itself with it.
    /// </summary>
    internal sealed class SearchJudgement
    {
        internal SearchJudgement(
            IReadOnlyList<MailboxVerdict> mailboxes,
            WindowsSearchReading reading,
            WindowsSearchCondition windows,
            TimeSpan standstill,
            long elapsedMs,
            string? failedStep = null,
            Exception? failure = null,
            IndexFolderCounts? counts = null)
        {
            Counts = counts;
            Mailboxes = mailboxes;
            Reading = reading;
            Windows = windows;
            Standstill = standstill;
            ElapsedMs = elapsedMs;
            FailedStep = failedStep;
            Failure = failure;
        }

        /// <summary>One verdict per mailbox in scope; empty when the comparison failed or Outlook has none open.</summary>
        internal IReadOnlyList<MailboxVerdict> Mailboxes { get; }

        /// <summary>The names of the public folders that are open beside the mailboxes and that a look over everything does not cover.</summary>
        internal IReadOnlyList<string> PublicFolders { get; set; } = Array.Empty<string>();

        /// <summary>
        /// The index's count per folder it was judged by: a search that counted before its query as well answers only when
        /// both counts say the same. Null when the comparison failed.
        /// </summary>
        internal IndexFolderCounts? Counts { get; }

        /// <summary>What Windows Search said of itself.</summary>
        internal WindowsSearchReading Reading { get; }

        /// <summary>What that comes to.</summary>
        internal WindowsSearchCondition Windows { get; }

        /// <summary>For how long it has made no progress.</summary>
        internal TimeSpan Standstill { get; }

        /// <summary>Since when, for a look at Windows Search alone that found it stuck: that tells one standstill from the next.</summary>
        internal DateTime? StandsStillSinceUtc { get; set; }

        /// <summary>What it took.</summary>
        internal long ElapsedMs { get; }

        /// <summary>The step that did not come, in words that fit "... did not come"; null when all did.</summary>
        internal string? FailedStep { get; }

        /// <summary>Why it did not.</summary>
        internal Exception? Failure { get; }
    }
}
