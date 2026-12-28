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
        private readonly FolderLooker _looker = new FolderLooker();

        /// <summary>
        /// The most mails one search looks at one by one while somebody waits for it: some 8 seconds (0.75 ms a mail, measured
        /// 2026-12-28). A folder over it is looked at beside the search, which refuses until that is done.
        /// </summary>
        internal long MostMailsLookedAt { get; set; } = 10_000;

        /// <summary>
        /// What the last looks at folders said, for all mail servers of this user. With it, folders that were never looked at are
        /// looked at after an answer. Null in anything but the mail server itself: then neither is done.
        /// </summary>
        internal ILookedAtFolders? LookedAt { get; set; }

        /// <summary>For the mail server itself: keeps what looks at folders find for the user's other mail servers, and looks once at every folder searched.</summary>
        public void LookAtEachFolderOnce()
        {
            LookedAt = new LookedAtFoldersRegistry();
        }

        /// <summary>The looks beside the searches, which a test does itself.</summary>
        internal FolderLooker Looker => _looker;

        /// <summary>The mailboxes left out of searches after the user's yes, which a test replaces.</summary>
        internal ILeftOutMailboxes LeftOut { get; set; } = new LeftOutMailboxesRegistry();

        /// <summary>Compares the folders in <paramref name="scope"/> and says of each mailbox whether it can answer, and what helps when it cannot.</summary>
        internal SearchStanding LookAt(SearchCheckScope scope)
        {
            return Settle(JudgeSearch(scope), scope);
        }

        /// <summary>What settling one comparison goes by.</summary>
        private sealed class Settling
        {
            internal Settling(SearchCheckScope scope, long mostMails, IReadOnlyDictionary<string, bool>? lookedAt)
            {
                NewMail = scope.NewMail;
                Looks = scope.Looks;
                MailsLeft = scope.Looks == MailByMail.Whole ? long.MaxValue : mostMails;
                LookedAt = lookedAt;
            }

            internal NewMailRead? NewMail { get; }

            internal MailByMail Looks { get; }

            /// <summary>How many mails may still be looked at one by one here and now.</summary>
            internal long MailsLeft { get; set; }

            /// <summary>See <see cref="ILookedAtFolders.Read"/>; null when nothing is kept.</summary>
            internal IReadOnlyDictionary<string, bool>? LookedAt { get; }
        }

        /// <summary>
        /// Settles what the numbers leave open: behind the entries the index holds too many of a mail can be missing, and
        /// before a mail is called unreadable it is looked for by name. Never throws for what it could not read.
        /// </summary>
        private SearchStanding Settle(SearchJudgement judged, SearchCheckScope scope)
        {
            Settling by = new Settling(scope, MostMailsLookedAt, LookedAt?.Read());
            List<MailboxStanding> standings = new List<MailboxStanding>();
            foreach (MailboxVerdict mailbox in judged.Mailboxes)
            {
                try
                {
                    standings.Add(StandingOf(mailbox, judged, by));
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    return new SearchStanding(
                        NotJudged("the list of mails of a folder in '" + mailbox.Mailbox.Name + "'", ex, judged.ElapsedMs), Array.Empty<MailboxStanding>());
                }
            }

            return new SearchStanding(judged, standings);
        }

        private MailboxStanding StandingOf(MailboxVerdict compared, SearchJudgement judged, Settling by)
        {
            WindowsSearchCondition windows = judged.Windows;
            if (compared.Mailbox.Obstacles.Count > 0)
            {
                return new MailboxStanding(
                    compared, compared.Verdict, null, null,
                    SearchRemedies.For(
                        compared.Verdict, compared.Mailbox.Obstacles[0], windows, setElsewhere: compared.Mailbox.NoAccountOfItsOwn || compared.Mailbox.PeriodByPolicy));
            }

            SettledFolder? worst = null;
            long missing = 0;
            List<string> leftovers = new List<string>();
            List<string> heldWhole = new List<string>();
            List<string> notComplete = new List<string>();
            List<FolderVerdict> neverLookedAt = new List<FolderVerdict>();
            foreach (FolderVerdict folder in compared.Folders)
            {
                SettledFolder one = SettleFolder(compared.Mailbox, folder, judged, by);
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

                if (one.NeverLookedAt)
                {
                    neverLookedAt.Add(folder);
                }

                // Of folders in the same state the one that takes longest: before it is done no other search answers either.
                SearchVerdict before = worst?.Verdict ?? SearchVerdict.Complete;
                if (one.Verdict > before || (one.Verdict == before && (one.LookedAtInSeconds ?? 0) > (worst?.LookedAtInSeconds ?? 0)))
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
                LookedAtInSeconds = worst?.LookedAtInSeconds,
                NeverLookedAt = neverLookedAt,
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
        /// folder is read mail by mail only where that does not explain the numbers: where the index still holds more, before
        /// anything there is called unreadable, and where a mail server that is gone found that equal numbers hide a missing mail.
        /// Not while Windows Search stands still or does not say what it does: no numbers prove anything then, and no list of
        /// mails either.
        /// </summary>
        private SettledFolder SettleFolder(MailboxToJudge mailbox, FolderVerdict folder, SearchJudgement judged, Settling by)
        {
            WindowsSearchCondition windows = judged.Windows;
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
            TimeSpan Stood() => look == null || look.Leftovers.Count == 0
                ? folder.Stood
                : StoodApart("settled\0" + key, folder.InOutlook.Value, folder.Held - look.Leftovers.Count, judged.Reading, windows, now);
            TimeSpan stood = Stood();
            SearchVerdict verdict = SearchCompleteness.Judge(folder.InOutlook, found, windows, stood);
            bool? clean = by.LookedAt != null && by.LookedAt.TryGetValue(LookedAtFoldersRegistry.NameOf(key), out bool kept) ? kept : (bool?)null;
            bool hides = verdict == SearchVerdict.Complete && look == null && clean == false;
            if (verdict != SearchVerdict.MoreInIndex && verdict != SearchVerdict.UnreadableMails && !hides)
            {
                return new SettledFolder(folder, verdict)
                {
                    Stood = stood,
                    Missing = Math.Max(0, folder.InOutlook.Value - found),
                    HeldWhole = folder.Held - (look?.Leftovers.Count ?? 0) == folder.InOutlook.Value,
                    LeftoverUrls = UrlsOf(look),
                    NeverLookedAt = by.LookedAt != null && verdict == SearchVerdict.Complete && look == null && clean == null,
                };
            }

            // A mail the check of new mail read itself is found whatever the index holds.
            List<MissingMailView> MissingIn(FolderLook taken) =>
                taken.Found.Missing.Where(m => by.NewMail == null || !by.NewMail.HasRead(m.EntryId)).ToList();
            if (look == null || look.InOutlook != folder.InOutlook.Value || look.InIndex != folder.Held)
            {
                if (by.Looks == MailByMail.Not)
                {
                    return new SettledFolder(folder, SearchVerdict.Behind) { Stood = stood };
                }

                long mails = Math.Max(folder.InOutlook.Value, folder.Held);
                if (mails <= by.MailsLeft)
                {
                    by.MailsLeft -= mails;
                    look = TakeLook(key, mailbox, folder, folder.InOutlook.Value, folder.Held, null);
                    stood = Stood();
                }
                else if (look == null || folder.InOutlook.Value - found != MissingIn(look).Count)
                {
                    // What Windows Search has not heard of yet is over in seconds, and a look at a large folder is not. Any other
                    // look at it is good for as long as it explains the numbers: mail comes into such a folder all the time.
                    bool young = verdict == SearchVerdict.MoreInIndex && windows == WindowsSearchCondition.Done && stood < DifferenceWatch.AnnouncementTime;
                    return new SettledFolder(folder, SearchVerdict.Behind)
                    {
                        Stood = stood,
                        Missing = Math.Max(0, folder.InOutlook.Value - found),
                        LookedAtInSeconds = young ? (int?)null : _looker.Ask(key, mails, rest => TakeLook(key, mailbox, folder, null, null, rest)),
                    };
                }
            }

            List<MissingMailView> missing = MissingIn(look);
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

        /// <summary>
        /// Looks at a folder mail by mail and remembers what that found, for these numbers or else for those the look itself found.
        /// </summary>
        private FolderLook TakeLook(
            string key, MailboxToJudge mailbox, FolderVerdict folder, long? inOutlook, long? inIndex, Action<TimeSpan>? rest)
        {
            MissingMailsView found = FindMissingMails(mailbox, mailbox.StoreEntryId!, folder.Path, folder.IndexPath, folder.FolderEntryIds, rest);
            FolderLook look = new FolderLook(found, inOutlook ?? found.InOutlook, inIndex ?? found.InIndex);
            _looks.Remember(key, look, SearchCheckClock());

            // Where only one of the two is there, the numbers show it to everybody.
            bool nothing = found.Missing.Count == 0 && found.Leftovers == 0;
            LookedAt?.Remember(LookedAtFoldersRegistry.NameOf(key), nothing || (found.Missing.Count > 0 && found.Leftovers > 0) ? nothing : (bool?)null);
            return look;
        }

        /// <summary>
        /// After an answer: looks once at each folder whose numbers were equal and that was never looked at, because equal numbers
        /// can hide a mail that is missing beside an entry of one that is gone.
        /// </summary>
        private void LookAtTheOthers(SearchStanding standing)
        {
            foreach (MailboxStanding mailbox in standing.Mailboxes)
            {
                foreach (FolderVerdict folder in mailbox.NeverLookedAt)
                {
                    MailboxToJudge theirs = mailbox.Compared.Mailbox;
                    string key = LookKeyOf(theirs, folder);
                    _looker.Offer(key, folder.InOutlook!.Value, rest => TakeLook(key, theirs, folder, null, null, rest));
                }
            }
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

            /// <summary>See <see cref="MailboxStanding.LookedAtInSeconds"/>.</summary>
            internal int? LookedAtInSeconds { get; set; }

            /// <summary>See <see cref="MailboxStanding.NeverLookedAt"/>.</summary>
            internal bool NeverLookedAt { get; set; }

            /// <summary>Whether the index holds every mail by itself (<see cref="MailboxStanding.HeldWhole"/>).</summary>
            internal bool HeldWhole { get; set; }

            internal IReadOnlyList<string> LeftoverUrls { get; set; } = Array.Empty<string>();
        }
    }
}
