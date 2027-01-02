// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Linq;

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The one wait for a mail a live test sends itself to come back. A mail that crosses a mail server is the slowest thing
/// the live tests wait on, so there is one deadline, here, for all of them.
/// </summary>
internal static class LiveInboxArrival
{
    /// <summary>
    /// How long a mail may take to come back from a local sink. Generous, because too short a time blames the code under
    /// test for the mail server.
    /// </summary>
    internal const int DeadlineSeconds = 180;

    /// <summary>
    /// How long it may take where the mail really leaves the machine, one that declares no local sink. After
    /// <see cref="DeadlineSeconds"/> of it Outlook is asked once more to deliver, and the wait says where the mail is by
    /// then. On the Exchange VM most mails took about 13 s and one had not come back after 180 s. Ten minutes is a
    /// choice, not a measurement: it costs nothing while mail arrives as it should.
    /// </summary>
    internal const int RealServerDeadlineSeconds = 600;

    /// <summary>How long a mail may take to come back on this machine.</summary>
    internal static int DeadlineSecondsHere => LiveMailSink.NudgeWhileWaiting ? DeadlineSeconds : RealServerDeadlineSeconds;

    /// <summary>Gap between sweeps while waiting. Each sweep reads real folders in Outlook.</summary>
    internal const int PollIntervalMs = 3000;

    /// <summary>
    /// How far before the send the sweep's window starts, for a clock difference between this machine and the mail
    /// server.
    /// </summary>
    internal const int WindowLeadMinutes = 2;

    /// <summary>Items read per folder per sweep.</summary>
    private const int PerFolderCap = 100;

    /// <summary>
    /// How often, while waiting, Outlook is asked again to deliver. Every five polls: often enough that a missed delivery
    /// costs seconds and not Outlook's own thirty-minute schedule, seldom enough that the wait is mostly reading.
    /// </summary>
    internal const int NudgeEveryPolls = 5;

    /// <summary>
    /// Asks Outlook to deliver on the first poll and on every <see cref="NudgeEveryPolls"/>th after it. For the waits
    /// that cannot use <see cref="WaitFor"/> because they look for the mail through the product: the searches over the
    /// wire and the fresh-mode test. No wait may depend on the one <c>SendAndReceive</c> at the send: its POP3 fetch can
    /// close before the sink has the mail, and nothing asks again. Does nothing on a machine that declares no sink.
    /// </summary>
    /// <param name="pollsSoFar">Polls made before this one, starting at zero.</param>
    internal static void NudgeIfDue(int pollsSoFar)
    {
        if (pollsSoFar % NudgeEveryPolls == 0)
        {
            LiveMailSink.NudgeDelivery();
        }
    }

    /// <summary>
    /// Waits for <paramref name="subject"/> to arrive in <paramref name="hubStore"/>'s Inbox, or in the folder
    /// <paramref name="folderKind"/> names as the sweep does, such as "sent". It sweeps through
    /// <paramref name="session"/> and only reads.
    /// </summary>
    /// <param name="otherThan">The entry id of a mail with the same subject that is there already. Setting back the time
    /// it came in does not take it out of the sweep, which goes by the time a mail was sent as well.</param>
    /// <exception cref="TimeoutException">The mail did not arrive inside the deadline.</exception>
    internal static ComMailBrief WaitFor(
        OutlookComSession session, string hubStore, string subject, DateTime sentUtc, string folderKind = "inbox",
        string? otherThan = null)
    {
        bool realServer = !LiveMailSink.NudgeWhileWaiting;
        int deadline = DeadlineSecondsHere;
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(deadline);
        bool askedAgain = false;
        string hubStoreId = LiveIds.StoreIdOf(session, hubStore);
        int polls = 0;
        while (wait.HasTimeLeft)
        {
            NudgeIfDue(polls);

            polls++;
            ComSweepResult sweep = session.SweepFoldersNewerThan(
                sentUtc.AddMinutes(-WindowLeadMinutes),
                perFolderCap: PerFolderCap,
                includeBodies: false,
                onlyStore: new(hubStoreId));
            ComMailBrief? hit = sweep.Items.FirstOrDefault(
                i => i.FolderKind == folderKind && string.Equals(i.Subject, subject, StringComparison.Ordinal)
                    && !string.Equals(i.EntryId, otherThan, StringComparison.OrdinalIgnoreCase));
            if (hit != null)
            {
                Console.WriteLine($"[arrival] a mail this run sent itself was found in the hub's {folderKind} folder after a wait of {wait.Elapsed.TotalSeconds:F1} s");
                return hit;
            }

            if (realServer && !askedAgain && wait.Elapsed.TotalSeconds >= DeadlineSeconds)
            {
                askedAgain = true;
                Console.WriteLine($"[arrival] a mail this run sent itself is not in the hub Inbox after {DeadlineSeconds} s; Outlook is asked to deliver again. Where the store holds it: {WhereItIs(hubStore, subject)}");
                LiveOutlookTestMailer.RequestDelivery();
            }

            Thread.Sleep(PollIntervalMs);
        }

        throw new TimeoutException(
            $"Seed mail did not arrive in the hub's {folderKind} folder within {deadline} s. Where the store holds it now: {WhereItIs(hubStore, subject)}");
    }

    /// <summary>
    /// Every folder of the store that holds a mail with this subject, by number for a default folder (4 the Outbox, 5
    /// Sent Items, 6 the Inbox, 23 Junk Email), for the message of a wait that ran out. The clean-up after it leaves
    /// nothing to tell a mail Outlook never sent from one the mail server kept. It only reads, and a look that fails says
    /// so and does not hide the timeout.
    /// </summary>
    private static string WhereItIs(string hubStore, string subject)
    {
        try
        {
            (IReadOnlyList<string> lines, _, _) = LiveOutlookTestMailer.CensusTaggedArtifactsInWholeStore(hubStore, subject);
            return string.Join(" | ", lines);
        }
        catch (Exception ex)
        {
            return "not read (" + ex.GetType().Name + ": " + ex.Message + ")";
        }
    }
}
