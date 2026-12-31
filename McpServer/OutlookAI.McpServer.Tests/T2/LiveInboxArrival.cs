// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Linq;

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The D20 round-trip wait, once.
/// <para>
/// This was five verbatim copies - LiveDraftTests, LiveDraftOptionsTests,
/// LiveHtmlDraftTests, LiveSignatureTests, LiveUpdateDiscardTests - each with its own
/// <c>AddSeconds(180)</c> and <c>Thread.Sleep(3000)</c>. Real mail crossing a real mail
/// server is the slowest thing the live tier waits on, so if the deadline ever needs
/// raising it needs raising everywhere; five copies means four of them stay wrong and the
/// suite goes flaky in whichever file was forgotten.
/// </para>
/// <para>
/// A SIXTH copy was missed by that consolidation and proved the point: LiveMoveArchiveTests
/// waited its own <c>120</c> seconds through a store walk, and a real round trip that took
/// longer than two minutes failed a 17-minute live run. It now calls this helper - the copy
/// is gone rather than synchronised, which is the only version of this fix that stays fixed.
/// </para>
/// </summary>
internal static class LiveInboxArrival
{
    /// <summary>
    /// How long a seeded mail may take to come back through the mail server. Generous
    /// because the failure mode of being too tight is a flaky suite that blames the code
    /// under test for the mail server's latency.
    /// </summary>
    internal const int DeadlineSeconds = 180;

    /// <summary>
    /// How long it may take where the mail really leaves the machine, one that declares no local sink. After
    /// <see cref="DeadlineSeconds"/> of it Outlook is asked once more to deliver, and the wait says where the mail is by
    /// then. On 2026-12-28 one seed of a run on the Exchange VM was not back after 180 s, while the two whose times that
    /// run printed took 12.7 s and 14.2 s; the same test passed alone an hour later. Ten minutes is a choice, not a
    /// measurement: it costs nothing while mail arrives as it should.
    /// </summary>
    internal const int RealServerDeadlineSeconds = 600;

    /// <summary>Gap between sweeps while waiting. Each sweep is a real COM folder read.</summary>
    internal const int PollIntervalMs = 3000;

    /// <summary>
    /// How far BEFORE the send instant the sweep window starts, absorbing clock skew
    /// between this machine and the store's DateReceived.
    /// </summary>
    internal const int WindowLeadMinutes = 2;

    /// <summary>Items read per folder per sweep.</summary>
    private const int PerFolderCap = 100;

    /// <summary>
    /// How often, while waiting, Outlook is asked again to deliver. Five polls apart: often
    /// enough that a missed window costs seconds rather than Outlook's own thirty-minute
    /// schedule, rare enough that the wait is still mostly a read.
    /// </summary>
    internal const int NudgeEveryPolls = 5;

    /// <summary>
    /// The delivery nudge every wait for mail to come back makes, on ONE cadence: on the first
    /// poll and every <see cref="NudgeEveryPolls"/> after it. For the waits that cannot use
    /// <see cref="WaitFor"/> itself - the stdio searches and the fresh-mode probe, which look for
    /// the arrival through the product rather than through a COM sweep - so that no wait for a
    /// round trip through a local sink depends on the one <c>SendAndReceive</c> fired at send
    /// time winning its race (measured 2026-10-03 on the first guest live run: the POP3 fetch it
    /// triggered closed before the submission was stored, three times). A no-op on a machine
    /// that declares no sink.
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
    /// Waits for <paramref name="subject"/> to land in <paramref name="hubStore"/>'s Inbox - or in the folder
    /// <paramref name="folderKind"/> names as the sweep does, such as "sent" - sweeping through
    /// <paramref name="session"/>. READ-ONLY: it sweeps, it never mutates.
    /// </summary>
    /// <param name="otherThan">
    /// The entry id of a mail with the same subject that is there already. Setting back the time it came in does not take it out of the sweep, which
    /// goes by the time a mail was sent as well.
    /// </param>
    /// <exception cref="TimeoutException">The mail did not arrive inside the deadline.</exception>
    internal static ComMailBrief WaitFor(
        OutlookComSession session, string hubStore, string subject, DateTime sentUtc, string folderKind = "inbox",
        string? otherThan = null)
    {
        bool realServer = !LiveMailSink.NudgeWhileWaiting;
        int deadline = realServer ? RealServerDeadlineSeconds : DeadlineSeconds;
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(deadline);
        bool askedAgain = false;
        string hubStoreId = LiveIds.StoreIdOf(session, hubStore);
        int polls = 0;
        while (wait.HasTimeLeft)
        {
            // On a machine whose transport is a local sink, one SendAndReceive after Send()
            // can complete its fetch before the submission reaches the sink - and then
            // nothing asks again inside this deadline. A no-op on a profile with real
            // transport, which needs no prompting.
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
            $"Seed mail did not arrive in the hub's {folderKind} folder within {deadline} s (D20 round trip). Where the store holds it now: {WhereItIs(hubStore, subject)}");
    }

    /// <summary>
    /// Every folder of the store that holds a mail with this subject, by number for a default folder - 4 the Outbox, 5
    /// Sent Items, 6 the Inbox, 23 Junk Email - for the message of a wait that ran out. A seed of 2026-12-28 stayed away
    /// on the Exchange VM, and with the clean-up after it nothing was left to tell a mail Outlook never sent from one the
    /// mail server kept. READ-ONLY, and it never hides the timeout it explains: a look that fails says so.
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
