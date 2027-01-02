// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // Whether all mail of an Exchange mailbox that Outlook keeps on this PC is here yet, by the server's own numbers.
    // What the numbers mean is in OutlookAI.Core.SearchCheck.ServerCounts; which mailboxes are asked about, and what
    // follows, is here.
    public sealed partial class MailService
    {
        private readonly ServerCounts _serverCounts = new ServerCounts();

        /// <summary>One mailbox of the check with what is known of it.</summary>
        private sealed class ServerCandidate
        {
            internal ServerCandidate(ComStoreDetail store, MailboxToJudge mailbox, MailboxFacts facts)
            {
                Store = store;
                Mailbox = mailbox;
                Facts = facts;
            }

            internal ComStoreDetail Store { get; }

            internal MailboxToJudge Mailbox { get; }

            internal MailboxFacts Facts { get; }

            /// <summary>Its folders in scope, with "Sync Issues", so that none of those looks like one the server alone has.</summary>
            internal IReadOnlyList<OutlookFolderCount> Folders => Mailbox.Folders.Concat(Mailbox.SyncIssues).ToList();
        }

        /// <summary>
        /// Asks the servers of these mailboxes, in one question, how many mails they hold, and sets what follows: all mail is here, or so
        /// many mails are on the server alone (<see cref="MailboxFacts.OnServerOnly"/>). Of a mailbox that was whole a while ago nothing is
        /// asked. Of one whose server does not answer everything stays as it was known, and the answer says so
        /// (<see cref="MailboxToJudge.ServerDidNotSay"/>). It says that too beside mail that is known to be missing, when the number of another
        /// folder did not come. Nor is there a question about a mailbox that cannot be judged for a reason the server has no say in: Outlook
        /// keeps a part of it only, or has no connection.
        /// </summary>
        private void AskServers(IReadOnlyList<ServerCandidate> mailboxes, Func<int?> timeLeftMs)
        {
            DateTime now = SearchCheckClock();
            List<ServerCandidate> asked = new List<ServerCandidate>();
            foreach (ServerCandidate one in mailboxes.Where(m => MailboxReadiness.ServerDecides(m.Facts) && (m.Mailbox.WholeMailbox || m.Mailbox.Folders.Count > 0)))
            {
                one.Mailbox.ServerDidNotSay = true;

                // Of a mailbox whose offline period is not known, mail can leave this PC again.
                if (one.Facts.KeepsAllMail == true && _serverCounts.WasWhole(one.Store.StoreId, one.Folders, one.Mailbox.WholeMailbox, now))
                {
                    Settle(one, Array.Empty<ServerShortFolder>(), everyNumber: true);
                }
                else if (!_serverCounts.IsLeftAlone(one.Store.StoreId, now))
                {
                    asked.Add(one);
                }
            }

            int? left = timeLeftMs();
            int limit = Math.Min(MapiQuestions.TimeLimitMs, left ?? int.MaxValue);
            if (asked.Count == 0 || limit <= 0)
            {
                return;
            }

            IReadOnlyList<ComServerFolders> answers;
            try
            {
                answers = AskToCount(
                    s => s.CountFoldersOnServer(asked.Select(a => new ComMailboxToCount(a.Store.StoreId, a.Store.RootFolderEntryId)).ToList(), limit),
                    left.HasValue ? limit : null);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                answers = asked.Select(_ => ComServerFolders.NotRead(ex.Message)).ToList();
            }

            for (int i = 0; i < asked.Count; i++)
            {
                if (answers[i].NotReadBecause != null)
                {
                    Debug.WriteLine("MailService.AskServers: " + answers[i].NotReadBecause);
                }

                IReadOnlyList<ServerShortFolder>? found =
                    _serverCounts.Take(
                        asked[i].Store.StoreId, asked[i].Folders, asked[i].Mailbox.WholeMailbox, asked[i].Facts.KeepsAllMail == true, answers[i], now,
                        out bool everyNumber);
                if (found?.Count > 0 || everyNumber)
                {
                    Settle(asked[i], found!, everyNumber);
                }
            }
        }

        private void Settle(ServerCandidate one, IReadOnlyList<ServerShortFolder> found, bool everyNumber)
        {
            one.Facts.OnServerOnly = found.Sum(f => f.Missing);
            one.Mailbox.OnServerOnly = found;
            if (everyNumber)
            {
                one.Mailbox.ServerDidNotSay = false;
                one.Mailbox.StillComing = null;
                one.Mailbox.NotEstablished = null;
            }

            one.Mailbox.Obstacles = ObstaclesOf(one.Mailbox, one.Facts);
        }
    }
}
