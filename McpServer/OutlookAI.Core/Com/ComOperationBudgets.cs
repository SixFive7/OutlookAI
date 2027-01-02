// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The time limits that the service layer and the COM host's supervisor both go by. They stand in Core because
    /// <c>OutlookAI.ComHost</c> references it and not the other way round.
    /// <para>
    /// They bound the work and are large, because a slow answer is a result and one that is given up is a hole in it: a
    /// mailbox can hold 50 GB. The answer to the app comes within <see cref="AnswerWithinMs"/>, as the result or as a value
    /// to ask for it by.
    /// </para>
    /// <para>
    /// A limit inside another has to be smaller by <see cref="ResultReturnHeadroomMs"/>. An equal one never ends in
    /// "results are partial": the outer one ends the child while the inner one still hands its result back.
    /// </para>
    /// </summary>
    public static class ComOperationBudgets
    {
        /// <summary>
        /// The deadline of one ordinary COM call, after which the host is ended. It is there to find a hang and not to
        /// limit work: about 4.5 times the slowest healthy operation measured, 66.5 s for an Inbox with its subfolders in a
        /// profile of five mailboxes. Higher would cost too, because an Outlook that hangs is known only after this long.
        /// </summary>
        public const int OperationDeadlineMs = 300_000;

        /// <summary>
        /// The deadline for connecting to Outlook, which may have to start it. Attaching and a first answer took 1.0 s on a
        /// healthy PC and a first search 6.2 s; the rest is for a large mailbox on a slow disk, which nobody has timed.
        /// </summary>
        public const int ConnectDeadlineMs = 180_000;

        /// <summary>
        /// The deadline of a health probe. Short, because outlook_health is asked when Outlook does not respond, and its
        /// running out is the answer.
        /// </summary>
        public const int HealthProbeDeadlineMs = 5_000;

        /// <summary>
        /// How long the COM host's start may take at either end of the pipe: the parent waits this long for the child to
        /// connect and report ready, and the child for the parent's pipe. It is the start of a .NET process, whatever the
        /// size of the mailbox.
        /// </summary>
        public const int HandshakeBudgetMs = 30_000;

        /// <summary>
        /// What is kept back of a deadline for handing the result over: writing the answer, which is at most
        /// <c>MailService.SearchTopCap</c> mails or <c>OutlookComSession.SweepBodyBytesBudget</c>, and the step that a loop
        /// is in when its budget ends, since it looks only between steps. Neither grows with the time the work had.
        /// </summary>
        public const int ResultReturnHeadroomMs = 15_000;

        /// <summary>
        /// The least that has to be left of a budget to send a call. A deadline of a few milliseconds would end a healthy
        /// host before it can answer; below this the caller is told that its budget is spent.
        /// </summary>
        public const int MinimumDispatchDeadlineMs = 1_000;

        /// <summary>
        /// The budget of the check of recent mail. A ceiling and no measured need: completeness comes before speed. It is
        /// longer than <see cref="OperationDeadlineMs"/>, so the check has a class of its own, and the other tools still
        /// find a hang after 300 s.
        /// </summary>
        public const int FreshnessSweepBudgetMs = 600_000;

        /// <summary>
        /// How long the check of recent mail may work inside the child before it stops at a mailbox or folder and hands
        /// back what it covered.
        /// </summary>
        public const int FreshnessSweepWorkBudgetMs = FreshnessSweepBudgetMs - ResultReturnHeadroomMs;

        /// <summary>
        /// The deadline of the class <c>ComHostOperationClass.FreshnessSweep</c>: the check of recent mail and
        /// <c>thread</c>'s walk. Each ends at its own budget, <see cref="FreshnessSweepBudgetMs"/>; this one says from
        /// where on a budget that ran out means that Outlook hangs (<c>ComHostPolicy.TimeoutIndicatesUnresponsiveness</c>).
        /// <para>
        /// It is <c>MailService.SearchBudgetMs</c>, 660 s, and <see cref="ResultReturnHeadroomMs"/>; T1
        /// <c>FreshnessSweepClassTests</c> holds the two together.
        /// </para>
        /// </summary>
        public const int FreshnessSweepDeadlineMs = 675_000;

        /// <summary>
        /// The shortest time an app waits for one tool call: DeepSeek Harness's default, by RegisterAI 1.0.1's
        /// documentation, where progress messages do not extend it either. Codex waits 300 s, and Claude Code 30
        /// minutes without an answer.
        /// </summary>
        public const int StrictestClientLimitMs = 60_000;

        /// <summary>
        /// How long a tool call may take to answer, whatever its work still needs: <c>RunningCalls</c> in the mail
        /// server. One number for every app, since a table of apps would go stale.
        /// </summary>
        public const int AnswerWithinMs = StrictestClientLimitMs - ResultReturnHeadroomMs;

        /// <summary>A time limit as a person reads it, for example "300 s".</summary>
        public static string InSeconds(long milliseconds)
        {
            return (milliseconds / 1000.0).ToString("0.###", CultureInfo.InvariantCulture) + " s";
        }
    }
}
