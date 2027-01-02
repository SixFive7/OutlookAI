// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.Com
{
    /// <summary>A failure because Outlook could not be reached that knows what helps, for every text that passes it on.</summary>
    public interface IOutlookAway
    {
        /// <summary>The one next step of the user, as sentences; null when it passes by itself.</summary>
        string? NextStep { get; }
    }

    /// <summary>What the user does when Outlook is not there, once for every failure and text that says it.</summary>
    public static class OutlookNextSteps
    {
        /// <summary>Outlook is closed, and OutlookAI could not start it or may not.</summary>
        public const string StartIt = "Start Outlook, then ask again.";

        /// <summary>
        /// Outlook and a program that uses it have to run at the same level (support.microsoft.com/kb/2265515). When one of them
        /// runs as administrator, Windows says of Outlook what it says of one that did not start.
        /// </summary>
        public const string NotAsAdministrator =
            "OutlookAI cannot reach Outlook when only one of the two, Outlook or the AI app, was started as administrator: the user closes "
            + "that one and starts it the normal way.";

        /// <summary>
        /// Windows did not connect OutlookAI to Outlook, whether that runs or was to be started. It also says so while an
        /// Outlook that starts waits for an answer to a window of its own.
        /// </summary>
        public const string LetItConnect = LookAtIt + " If Outlook is closed: " + StartIt;

        /// <summary>It can go well the next time, without anything done to Outlook.</summary>
        public const string AskAgain = "Ask again. If the answer is the same: " + LetItConnect;

        /// <summary>Outlook runs and gave no answer.</summary>
        public const string LookAtIt =
            "The user looks at Outlook: a window there that waits for an answer holds everything up until it gets one. " + NotAsAdministrator;

        /// <summary>Outlook has hung, and the message says how it can be ended and what that risks.</summary>
        public const string DecideAboutIt = "Whether Outlook is ended is for the user to decide, by what this message says of it.";
    }
}
