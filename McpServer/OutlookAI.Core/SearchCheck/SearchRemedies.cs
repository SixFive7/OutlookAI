using System;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>Whether a mailbox that cannot be searched may be left out of searches (question 270).</summary>
    public enum LeavingOut
    {
        /// <summary>It only needs time or a connection, or it is not this one mailbox's fault.</summary>
        Never = 0,

        /// <summary>A repair exists: only when the user refused it, or it could not be done.</summary>
        WhenTheRepairIsRefused = 1,

        /// <summary>Nothing here repairs it, so it is offered at once.</summary>
        AtOnce = 2,
    }

    /// <summary>What can be done about a mailbox that cannot answer.</summary>
    public sealed class SearchRemedy
    {
        internal SearchRemedy(string reason, string? fix, LeavingOut leavingOut)
        {
            Reason = reason;
            Fix = fix;
            LeavingOut = leavingOut;
        }

        /// <summary>The word a refusal carries for it.</summary>
        public string Reason { get; }

        /// <summary>The repair (<see cref="SearchFixNames"/>); null when there is none.</summary>
        public string? Fix { get; }

        /// <summary>Whether the mailbox may be left out.</summary>
        public LeavingOut LeavingOut { get; }
    }

    /// <summary>
    /// The ONE table of what is wrong and what helps: what a refusal offers and what <c>fix_search</c> allows both come from
    /// here. A mailbox that only needs time is never offered to be left out. Pure.
    /// </summary>
    public static class SearchRemedies
    {
        private const string UnreadableMails = "unreadableMails";

        /// <summary>
        /// The remedy for one mailbox's verdict; null when it can answer. <paramref name="obstacle"/> is the first of its
        /// obstacles, or null when its mails were compared. <see cref="SearchVerdict.MoreInIndex"/> answers here: whether a mail
        /// is missing behind the entries too many is looked up before this is asked. <paramref name="mailToSend"/> says that the
        /// unreadable mails stand in the Outbox or in Drafts, or that Outlook would not say whether they do: none of those is moved.
        /// </summary>
        public static SearchRemedy? For(SearchVerdict verdict, MailboxObstacle? obstacle, WindowsSearchCondition windows, bool mailToSend = false)
        {
            switch (verdict)
            {
                case SearchVerdict.Complete:
                case SearchVerdict.MoreInIndex:
                    return null;
                case SearchVerdict.Behind:
                    return new SearchRemedy("behind", null, LeavingOut.Never);
                case SearchVerdict.UnreadableMails when mailToSend:
                    return new SearchRemedy(UnreadableMails, null, LeavingOut.AtOnce);
                case SearchVerdict.UnreadableMails:
                    return new SearchRemedy(UnreadableMails, SearchFixNames.MoveUnreadableMail, LeavingOut.WhenTheRepairIsRefused);
                case SearchVerdict.Stopped:
                    return windows switch
                    {
                        WindowsSearchCondition.NoAnswer => new SearchRemedy("windowsSearchDoesNotAnswer", SearchFixNames.RestartWindowsSearch, LeavingOut.Never),
                        WindowsSearchCondition.Stuck => new SearchRemedy("windowsSearchStuck", SearchFixNames.RestartWindowsSearch, LeavingOut.Never),
                        _ => new SearchRemedy("windowsSearchPaused", null, LeavingOut.Never),
                    };
                default:
                    return ForObstacle(obstacle, windows);
            }
        }

        private static SearchRemedy ForObstacle(MailboxObstacle? obstacle, WindowsSearchCondition windows)
        {
            switch (obstacle)
            {
                case MailboxObstacle.NotOpened:
                    return new SearchRemedy("notOpened", null, LeavingOut.AtOnce);
                case MailboxObstacle.NotKeptOnThisPc:
                    return new SearchRemedy("notKeptOnThisPc", null, LeavingOut.AtOnce);
                case MailboxObstacle.KeptOnlyPartly:
                    return new SearchRemedy("keptOnlyPartly", SearchFixNames.KeepAllMail, LeavingOut.WhenTheRepairIsRefused);
                case MailboxObstacle.OutlookNotRestarted:
                    return new SearchRemedy("outlookNotRestarted", null, LeavingOut.Never);
                case MailboxObstacle.HeadersOnly:
                    return new SearchRemedy("headersOnly", null, LeavingOut.AtOnce);
                case MailboxObstacle.LeftOutOfWindowsSearch:
                    return new SearchRemedy("leftOutOfWindowsSearch", null, LeavingOut.AtOnce);
                case MailboxObstacle.SharesItsIndexStore:
                    return new SearchRemedy("sharesItsIndexStore", null, LeavingOut.AtOnce);
                case MailboxObstacle.SharedNotInTheIndex:
                    // An Online Archive never comes into the index, and Outlook does not say which of the two it is.
                    return new SearchRemedy("sharedNotInTheIndex", null, LeavingOut.AtOnce);
                case MailboxObstacle.NotInTheIndex:
                    return NotTakenIn("notInTheIndex", windows);
                case MailboxObstacle.IndexedAtAnotherPlace:
                    return NotTakenIn("indexedAtAnotherPlace", windows);
                case MailboxObstacle.NotConnected:
                    return new SearchRemedy("notConnected", null, LeavingOut.Never);
                case MailboxObstacle.FoldersNotAllRead:
                    return new SearchRemedy("foldersNotAllRead", null, LeavingOut.Never);
                case MailboxObstacle.OfflinePeriodUnknown:
                case MailboxObstacle.ConnectionUnknown:
                case MailboxObstacle.WindowsSearchScopeUnknown:
                case null:
                    return new SearchRemedy("notChecked", null, LeavingOut.Never);
                default:
                    throw new ArgumentOutOfRangeException(nameof(obstacle));
            }
        }

        /// <summary>
        /// A mailbox the index holds nothing of. A Windows Search that works comes to it, and one that stands still is what has to
        /// be cured, so it may be left out only where Windows Search has nothing more to do.
        /// </summary>
        private static SearchRemedy NotTakenIn(string reason, WindowsSearchCondition windows)
        {
            return windows == WindowsSearchCondition.Done || windows == WindowsSearchCondition.Working
                ? new SearchRemedy(reason, null, windows == WindowsSearchCondition.Done ? LeavingOut.AtOnce : LeavingOut.Never)
                : For(SearchVerdict.Stopped, null, windows)!;
        }
    }
}
