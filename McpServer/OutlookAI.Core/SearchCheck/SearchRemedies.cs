// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>Whether a mailbox that cannot be searched may be left out of searches.</summary>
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

        public LeavingOut LeavingOut { get; }
    }

    /// <summary>
    /// What is wrong and what helps: what a refusal offers and what <c>fix_search</c> allows both come from here. A mailbox that only
    /// needs time is never offered to be left out.
    /// </summary>
    public static class SearchRemedies
    {
        /// <summary>The reason word where Windows Search has not taken mail in yet.</summary>
        internal const string Behind = "behind";

        /// <summary>The reason word where it cannot read mails.</summary>
        internal const string UnreadableMails = "unreadableMails";

        /// <summary>The reason word where Outlook downloads the headers of mail alone.</summary>
        internal const string HeadersOnly = "headersOnly";

        /// <summary>
        /// The remedy for one mailbox's verdict; null when it can answer. <paramref name="obstacle"/> is the first of its
        /// obstacles, or null when its mails were compared. <see cref="SearchVerdict.MoreInIndex"/> answers here: whether a mail
        /// is missing behind the entries too many is looked up before this is asked. <paramref name="mailToSend"/> says that the
        /// unreadable mails stand in the Outbox or in Drafts, or that Outlook would not say whether they do: none of those is moved.
        /// <paramref name="setElsewhere"/> says that how much of the mailbox Outlook keeps is not its account's to set: it is a
        /// shared one, or a policy decides. Nothing here can change that.
        /// </summary>
        public static SearchRemedy? For(
            SearchVerdict verdict, MailboxObstacle? obstacle, WindowsSearchCondition windows, bool mailToSend = false, bool setElsewhere = false)
        {
            switch (verdict)
            {
                case SearchVerdict.Complete:
                case SearchVerdict.MoreInIndex:
                    return null;
                case SearchVerdict.Behind:
                    return new SearchRemedy(Behind, null, LeavingOut.Never);
                case SearchVerdict.UnreadableMails when mailToSend:
                    return new SearchRemedy(UnreadableMails, null, LeavingOut.AtOnce);
                case SearchVerdict.UnreadableMails:
                    return new SearchRemedy(UnreadableMails, SearchFixNames.MoveUnreadableMail, LeavingOut.WhenTheRepairIsRefused);
                case SearchVerdict.NoAnswer:
                case SearchVerdict.Stopped:
                    return ForWindowsSearch(windows, null);
                default:
                    return ForObstacle(obstacle, windows, setElsewhere);
            }
        }

        /// <summary>
        /// The remedy for a Windows Search that does not take mail in, whatever the mailbox; null while it works or is done. A
        /// restart is for a service that does not run or that is stuck. One that is late with its answer can be busy, and one that
        /// is paused was paused by somebody or something: neither is restarted. Nor is one that is disabled, which would not
        /// start again. <paramref name="service"/> is the look the condition came from; null for a service that runs.
        /// </summary>
        public static SearchRemedy? ForWindowsSearch(WindowsSearchCondition windows, WindowsSearchReading? service)
        {
            string? restart = service?.Disabled == true ? null : SearchFixNames.RestartWindowsSearch;
            if (service?.Running == false)
            {
                return new SearchRemedy(restart == null ? "windowsSearchDisabled" : "windowsSearchDoesNotRun", restart, LeavingOut.Never);
            }

            switch (windows)
            {
                case WindowsSearchCondition.NoAnswer:
                    return new SearchRemedy("windowsSearchDoesNotAnswer", null, LeavingOut.Never);
                case WindowsSearchCondition.Stuck:
                    return new SearchRemedy("windowsSearchStuck", restart, LeavingOut.Never);
                case WindowsSearchCondition.Stopped:
                    return new SearchRemedy("windowsSearchPaused", null, LeavingOut.Never);
                default:
                    return null;
            }
        }

        private static SearchRemedy ForObstacle(MailboxObstacle? obstacle, WindowsSearchCondition windows, bool setElsewhere)
        {
            switch (obstacle)
            {
                case MailboxObstacle.NotOpened:
                    return new SearchRemedy("notOpened", null, LeavingOut.AtOnce);
                case MailboxObstacle.NotKeptOnThisPc:
                    return new SearchRemedy("notKeptOnThisPc", null, LeavingOut.AtOnce);
                case MailboxObstacle.KeptOnlyPartly when setElsewhere:
                    return new SearchRemedy("keptOnlyPartly", null, LeavingOut.AtOnce);
                case MailboxObstacle.KeptOnlyPartly:
                    return new SearchRemedy("keptOnlyPartly", SearchFixNames.KeepAllMail, LeavingOut.WhenTheRepairIsRefused);
                case MailboxObstacle.OutlookNotRestarted:
                    return new SearchRemedy("outlookNotRestarted", null, LeavingOut.Never);
                case MailboxObstacle.SyncedWithItsServer:
                    return new SearchRemedy("syncedWithItsServer", null, LeavingOut.Never);
                case MailboxObstacle.NoMailHereYet:
                    return new SearchRemedy("noMailHereYet", null, LeavingOut.AtOnce);
                case MailboxObstacle.NotAllHereYet:
                    return new SearchRemedy("notAllHereYet", null, LeavingOut.Never);
                case MailboxObstacle.HeadersOnly:
                    return new SearchRemedy(HeadersOnly, null, LeavingOut.AtOnce);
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
                case MailboxObstacle.FoldersStayUnread:
                    return new SearchRemedy("foldersNotAllRead", null, LeavingOut.AtOnce);
                case MailboxObstacle.PublicFolders:
                    // Nothing to leave out: a search over everything does not cover them.
                    return new SearchRemedy("publicFolders", null, LeavingOut.Never);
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
            return ForWindowsSearch(windows, null)
                ?? new SearchRemedy(reason, null, windows == WindowsSearchCondition.Done ? LeavingOut.AtOnce : LeavingOut.Never);
        }
    }
}
