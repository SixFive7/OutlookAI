using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // Whether each mailbox can answer a search now, and what helps where it cannot: what a search refuses by, and what a
    // repair looks at for itself before it does anything (question 260).
    public sealed partial class MailService
    {
        private readonly FolderLooks _looks = new FolderLooks();

        /// <summary>The mailboxes left out of searches after the user's yes, which a test replaces.</summary>
        internal ILeftOutMailboxes LeftOut { get; set; } = new LeftOutMailboxesRegistry();

        /// <summary>Compares the folders in <paramref name="scope"/> and says of each mailbox whether it can answer, and what helps when it cannot.</summary>
        internal SearchStanding LookAt(SearchCheckScope scope)
        {
            return Settle(JudgeSearch(scope), scope.NewMail);
        }

        /// <summary>
        /// Settles what the numbers leave open: behind the entries the index holds too many of a mail can be missing, and
        /// before a mail is called unreadable it is looked for by name. Never throws for what it could not read.
        /// </summary>
        private SearchStanding Settle(SearchJudgement judged, NewMailRead? newMail)
        {
            List<MailboxStanding> standings = new List<MailboxStanding>();
            foreach (MailboxVerdict mailbox in judged.Mailboxes)
            {
                try
                {
                    standings.Add(StandingOf(mailbox, judged.Windows, newMail));
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    return new SearchStanding(
                        NotJudged("the list of mails of a folder in '" + mailbox.Mailbox.Name + "'", ex, judged.ElapsedMs), Array.Empty<MailboxStanding>());
                }
            }

            return new SearchStanding(judged, standings);
        }

        private MailboxStanding StandingOf(MailboxVerdict compared, WindowsSearchCondition windows, NewMailRead? newMail)
        {
            if (compared.Mailbox.Obstacles.Count > 0)
            {
                return new MailboxStanding(
                    compared, compared.Verdict, null, null,
                    SearchRemedies.For(compared.Verdict, compared.Mailbox.Obstacles[0], windows, noAccountOfItsOwn: compared.Mailbox.NoAccountOfItsOwn));
            }

            SettledFolder? worst = null;
            long missing = 0;
            List<string> leftovers = new List<string>();
            List<string> heldWhole = new List<string>();
            List<string> notComplete = new List<string>();
            foreach (FolderVerdict folder in compared.Folders)
            {
                SettledFolder one = SettleFolder(compared.Mailbox, folder, windows, newMail);
                missing += one.Missing;
                leftovers.AddRange(one.LeftoverUrls);
                if (one.HeldWhole)
                {
                    heldWhole.AddRange(folder.FolderEntryIds);
                }

                if (one.Verdict != SearchVerdict.Complete)
                {
                    notComplete.AddRange(folder.FolderEntryIds);
                }

                if (one.Verdict > (worst?.Verdict ?? SearchVerdict.Complete))
                {
                    worst = one;
                }
            }

            SearchVerdict verdict = worst?.Verdict ?? SearchVerdict.Complete;
            bool mailToSend = verdict == SearchVerdict.UnreadableMails && MayHoldMailToSend(worst!.Folder);
            return new MailboxStanding(compared, verdict, worst?.Folder, worst?.Found, SearchRemedies.For(verdict, null, windows, mailToSend))
            {
                LeftoverUrls = leftovers,
                HeldWhole = heldWhole,
                MailsMissing = missing,
                FolderMissing = worst?.Missing ?? 0,
                FolderStood = worst?.Stood ?? TimeSpan.Zero,
                FoldersNotComplete = notComplete,
            };
        }

        /// <summary>
        /// Whether these mails stand in the Outbox or in Drafts, as far as Outlook tells: no repair moves one of those, and none
        /// is offered.
        /// </summary>
        private bool MayHoldMailToSend(FolderVerdict folder)
        {
            return folder.FolderEntryIds.Any(id => _gateway.Run(s => s.TryDescribeFolder(id, out _))?.HoldsMailToSend != false);
        }

        /// <summary>
        /// One folder. The entries of mail that is gone, once found, are subtracted from the index's number from then on. The
        /// folder is read mail by mail only where that does not explain the numbers: where the index still holds more, and
        /// before anything there is called unreadable. Not while Windows Search stands still or does not say what it does: no
        /// numbers prove anything then, and no list of mails either.
        /// </summary>
        private SettledFolder SettleFolder(MailboxToJudge mailbox, FolderVerdict folder, WindowsSearchCondition windows, NewMailRead? newMail)
        {
            if (folder.Verdict == SearchVerdict.CannotJudge || folder.InOutlook == null)
            {
                return new SettledFolder(folder, SearchVerdict.CannotJudge);
            }

            // Of a folder the check of new mail read whole both numbers are Outlook's own, and another one means that a mail came
            // or went between the two. Equal ones say nothing about what the index holds of it.
            if (folder.ReadWhole)
            {
                return new SettledFolder(
                    folder, folder.InOutlook.Value != folder.InIndex && folder.Verdict <= SearchVerdict.UnreadableMails ? SearchVerdict.Behind : folder.Verdict)
                {
                    Missing = Math.Max(0, folder.InOutlook.Value - folder.InIndex),
                };
            }

            // No mail can be missing from a folder that is empty or gone in Outlook; nothing the index holds there is a hit.
            if (folder.InOutlook.Value == 0 || mailbox.IndexStore == null)
            {
                return new SettledFolder(folder, folder.Verdict);
            }

            DateTime now = SearchCheckClock();
            string key = LookKeyOf(mailbox, folder);
            FolderLook? look = _looks.Find(key, now);
            long found = FoundWithout(look, mailbox, folder);
            bool takesIn = windows == WindowsSearchCondition.Working || windows == WindowsSearchCondition.Done;
            if (takesIn && found < folder.InOutlook.Value && look != null && look.Leftovers.Count > 0)
            {
                // Windows Search may have dropped entries that were known as left over: then too many are subtracted.
                var held = new HashSet<string>(
                    ReadIndexFolder(mailbox.IndexStore, folder.IndexPath).Select(e => e.ItemUrl).OfType<string>(), StringComparer.OrdinalIgnoreCase);
                look = look.KeepOnly(held);
                _looks.Remember(key, look, now);
                found = FoundWithout(look, mailbox, folder);
            }

            // The two numbers as they were counted can be equal while a mail is missing beside an entry of one that is gone, and
            // their clock does not run then: so the numbers without those entries have one of their own.
            TimeSpan StoodApart() => look == null || look.Leftovers.Count == 0
                ? folder.Stood
                : _differences.StoodFor(
                    "settled\0" + key, folder.InOutlook.Value, folder.Held - look.Leftovers.Count, windows == WindowsSearchCondition.Done, now);
            TimeSpan stood = StoodApart();
            SearchVerdict verdict = SearchCompleteness.Judge(folder.InOutlook, found, windows, stood);
            if (verdict != SearchVerdict.MoreInIndex && verdict != SearchVerdict.UnreadableMails)
            {
                return new SettledFolder(folder, verdict)
                {
                    Stood = stood,
                    Missing = Math.Max(0, folder.InOutlook.Value - found),
                    HeldWhole = folder.Held - (look?.Leftovers.Count ?? 0) == folder.InOutlook.Value,
                    LeftoverUrls = UrlsOf(look),
                };
            }

            if (look == null || look.InOutlook != folder.InOutlook.Value || look.InIndex != folder.Held)
            {
                look = new FolderLook(
                    FindMissingMails(mailbox, mailbox.StoreEntryId!, folder.Path, folder.IndexPath, folder.FolderEntryIds), folder.InOutlook.Value, folder.Held);
                _looks.Remember(key, look, now);
                stood = StoodApart();
            }

            // A mail the check of new mail read itself is found whatever the index holds.
            List<MissingMailView> missing = look.Found.Missing.Where(m => newMail == null || !newMail.HasRead(m.EntryId)).ToList();
            return new SettledFolder(
                folder,
                missing.Count == 0
                    ? SearchVerdict.Complete
                    : SearchCompleteness.Judge(folder.InOutlook, folder.InOutlook.Value - missing.Count, windows, stood))
            {
                Stood = stood,
                Found = missing.Count == look.Found.Missing.Count ? look.Found : look.Found.With(missing),
                Missing = missing.Count,
                HeldWhole = look.Found.Missing.Count == 0,
                LeftoverUrls = UrlsOf(look),
            };
        }

        /// <summary>What a search finds in this folder, without the entries known to be left over.</summary>
        private static long FoundWithout(FolderLook? look, MailboxToJudge mailbox, FolderVerdict folder)
        {
            if (look == null)
            {
                return folder.InIndex;
            }

            // The index holding every mail by itself needs no help from the check of new mail.
            long held = folder.Held - look.Leftovers.Count;
            return !folder.WithNewMail || held == folder.InOutlook ? held : folder.InIndex - look.LeftoversBefore(mailbox.NewMailFromUtc);
        }

        /// <summary>
        /// A folder by its place in the index and the Outlook folders behind it: of two folders the index files as one, a
        /// search of the one has the mail of the other left over.
        /// </summary>
        private static string LookKeyOf(MailboxToJudge mailbox, FolderVerdict folder)
        {
            return mailbox.IndexStore!.StorePrefix + "\0" + folder.IndexPath + "\0"
                + string.Join("\0", folder.FolderEntryIds.OrderBy(id => id, StringComparer.OrdinalIgnoreCase));
        }

        private static IReadOnlyList<string> UrlsOf(FolderLook? look)
        {
            return look == null ? Array.Empty<string>() : look.Leftovers.Select(l => l.ItemUrl).OfType<string>().ToList();
        }

        /// <summary>One folder's outcome.</summary>
        private sealed class SettledFolder
        {
            internal SettledFolder(FolderVerdict folder, SearchVerdict verdict)
            {
                Folder = folder;
                Verdict = verdict;
            }

            internal FolderVerdict Folder { get; }

            internal SearchVerdict Verdict { get; }

            /// <summary>The mails missing, where they were looked up.</summary>
            internal MissingMailsView? Found { get; set; }

            internal long Missing { get; set; }

            /// <summary>How long its numbers have stood apart (<see cref="MailboxStanding.FolderStood"/>).</summary>
            internal TimeSpan Stood { get; set; }

            /// <summary>Whether the index holds every mail by itself (<see cref="MailboxStanding.HeldWhole"/>).</summary>
            internal bool HeldWhole { get; set; }

            internal IReadOnlyList<string> LeftoverUrls { get; set; } = Array.Empty<string>();
        }
    }
}
