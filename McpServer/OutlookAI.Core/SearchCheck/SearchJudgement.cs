using System;
using System.Collections.Generic;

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
            Exception? failure = null)
        {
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

        /// <summary>What Windows Search said of itself.</summary>
        internal WindowsSearchReading Reading { get; }

        /// <summary>What that comes to.</summary>
        internal WindowsSearchCondition Windows { get; }

        /// <summary>For how long it has made no progress.</summary>
        internal TimeSpan Standstill { get; }

        /// <summary>What it took.</summary>
        internal long ElapsedMs { get; }

        /// <summary>The step that did not come, in words that fit "... did not come"; null when all did.</summary>
        internal string? FailedStep { get; }

        /// <summary>Why it did not.</summary>
        internal Exception? Failure { get; }
    }
}
