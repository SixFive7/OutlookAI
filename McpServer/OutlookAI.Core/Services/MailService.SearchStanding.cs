// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // Whether each mailbox can answer a search now, and what helps where it cannot. A search refuses by it, and a
    // repair looks at it for itself before it does anything.
    public sealed partial class MailService
    {
        private readonly FolderLooks _looks = new FolderLooks();
        private readonly FolderLooker _looker = new FolderLooker();
        private readonly MailsReadAgain _readAgain = new MailsReadAgain();

        /// <summary>
        /// The folders, by Outlook's id, of which a search was refused for new mail that the index lacks
        /// (<see cref="RefuseWhatIsInDoubt"/>), and since when.
        /// </summary>
        private readonly ConcurrentDictionary<string, DateTime> _lackedNewMail = new ConcurrentDictionary<string, DateTime>(OutlookIds.OneFolder);

        /// <summary>
        /// The most mails one search looks at one by one while somebody waits for it, all its folders together: some 1 to 4 seconds, at 0.1 to
        /// 0.4 ms a mail. A folder that does not fit in what is left of it is looked at beside the search, which waits for that.
        /// </summary>
        internal long MostMailsLookedAt { get; set; } = 10_000;

        /// <summary>The looks beside the searches, which a test does itself.</summary>
        internal FolderLooker Looker => _looker;

        /// <summary>For the tools: until this is disposed somebody waits for an answer, and a look beside the searches leaves Outlook to it.</summary>
        public IDisposable SomebodyWaits() => _looker.StandAside();

        /// <summary>The mailboxes left out of searches after the user's yes, which a test replaces.</summary>
        internal ILeftOutMailboxes LeftOut { get; set; } = new LeftOutMailboxesRegistry();

        /// <summary>Compares the folders in <paramref name="scope"/> and says of each mailbox whether it can answer, and what helps when it cannot.
        /// The lists of mailboxes are read anew for it.</summary>
        internal SearchStanding LookAt(SearchCheckScope scope)
        {
            ForgetMailboxLists();
            return Settle(JudgeSearch(scope), scope);
        }

        /// <summary>
        /// Settles what the numbers leave open: behind the entries the index holds too many of a mail can be missing, and
        /// before a mail is called unreadable it is looked for by name. Never throws for what it could not read.
        /// </summary>
        private SearchStanding Settle(SearchJudgement judged, SearchCheckScope scope)
        {
            if (judged.Windows == WindowsSearchCondition.Working && judged.Reading.Waiting > MailsReadAgain.MostOtherWork)
            {
                _readAgain.Forget();
            }

            List<MailboxStanding> standings = new List<MailboxStanding>();
            foreach (MailboxVerdict mailbox in judged.Mailboxes)
            {
                try
                {
                    standings.Add(StandingOf(mailbox, judged, scope));
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    return new SearchStanding(
                        NotJudged("the list of mails of a folder in '" + mailbox.Mailbox.Name + "'", ex, judged.ElapsedMs), Array.Empty<MailboxStanding>());
                }
            }

            return new SearchStanding(judged, standings);
        }

        private MailboxStanding StandingOf(MailboxVerdict compared, SearchJudgement judged, SearchCheckScope scope)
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
            List<string> notComplete = new List<string>();
            long missingSetAside = 0;
            foreach (FolderVerdict folder in compared.Searched)
            {
                SettledFolder one = SettleFolder(compared.Mailbox, folder, judged, scope);
                leftovers.AddRange(one.LeftoverUrls);
                if (one.Verdict < SearchVerdict.NoAnswer && compared.SetAside.Contains(folder))
                {
                    // Said in the answer, and no reason to refuse. What stands in the way of every number does so here too.
                    missingSetAside += one.Missing;
                    continue;
                }

                missing += one.Missing;
                if (one.Verdict != SearchVerdict.Complete)
                {
                    notComplete.AddRange(folder.FolderEntryIds);
                }

                // Of folders in the same state the one that takes longest: before it is done no other search answers either.
                SearchVerdict before = worst?.Verdict ?? SearchVerdict.Complete;
                if (one.Verdict > before || (one.Verdict == before && one.InSeconds > (worst?.InSeconds ?? 0)))
                {
                    worst = one;
                }
            }

            SearchVerdict verdict = worst?.Verdict ?? SearchVerdict.Complete;
            if (verdict == SearchVerdict.UnreadableMails
                && (compared.Mailbox.HeldInAll == 0 || (missing > SearchRefusalTexts.MailsNamed && missing > compared.Mailbox.HeldInAll)))
            {
                // The index lost the mailbox: it was left out of Windows Search and taken in again, or the index was
                // built again, and its mail is not back yet. Nothing is wrong with its mails, and moving most of a
                // mailbox aside is no repair.
                return new MailboxStanding(
                    compared, SearchVerdict.CannotJudge, null, null,
                    SearchRemedies.For(SearchVerdict.CannotJudge, MailboxObstacle.NotInTheIndex, windows))
                {
                    Obstacle = MailboxObstacle.NotInTheIndex,
                    MailsMissing = missing,
                };
            }

            bool mailToSend = verdict == SearchVerdict.UnreadableMails && MayHoldMailToSend(worst!.Folder, worst.Found!.Missing);
            return new MailboxStanding(compared, verdict, worst?.Folder, worst?.Found, SearchRemedies.For(verdict, null, windows, mailToSend))
            {
                LeftoverUrls = leftovers,
                MailsMissing = missing,
                MissingSetAside = missingSetAside,
                FolderMissing = worst?.Missing ?? 0,
                FoldersNotComplete = notComplete,
                LookedAt = worst?.LookedAt,
                ReadAgainInSeconds = worst?.ReadAgainInSeconds,
                UnreadableIn = worst?.UnreadableIn,
            };
        }

        /// <summary>
        /// Whether these mails stand in the Outbox or in Drafts, as far as Outlook tells: no repair moves one of those,
        /// and none is offered. Of the folders the index files as one only theirs are asked about, because in somebody
        /// else's mailbox that takes Outlook 0.8 to 2.6 s each.
        /// </summary>
        private bool MayHoldMailToSend(FolderVerdict folder, IReadOnlyList<MissingMailView> mails)
        {
            List<string> theirs = folder.FolderEntryIds.Where(id => mails.Any(m => string.Equals(m.FolderId, FolderIdOf(id), StringComparison.OrdinalIgnoreCase))).ToList();
            return (theirs.Count > 0 ? theirs : folder.FolderEntryIds).Any(id => _gateway.Run(s => s.TryDescribeFolder(id, out _))?.HoldsMailToSend != false);
        }

        /// <summary>A folder's id as a refusal gives it, the same one whichever way its entry id was read.</summary>
        private static string FolderIdOf(string entryId) => OutlookIds.FolderIdFromEntryId(entryId) ?? entryId;

        /// <summary>
        /// Settles one folder. What the index holds of mail that is gone is subtracted from its number, once it was
        /// found. The folder is read mail by mail only where that does not explain the numbers: where the index still
        /// holds more than Outlook, and before anything there is called unreadable. Equal numbers are taken as they
        /// are, although a mail that is missing beside an entry of one that is gone leaves them equal.
        /// <para>
        /// What an earlier look found missing can be back or gone with the numbers the same. So nobody is refused by
        /// that alone: a small folder is looked at anew first, and a large one beside the refusal.
        /// </para>
        /// <para>
        /// A mail is called unreadable by how long that very mail has been missing, which is not how long the numbers
        /// have stood, and only after Windows Search was asked to read it again and had the time for it
        /// (<see cref="MailsReadAgain"/>), or cannot be asked because the mail's address is not known. While Windows
        /// Search has other work, a few mails that do not come in the time an announced one takes are looked up and
        /// asked for as well, and have more time. While it stands still or does not say what it does, neither numbers
        /// nor a list of mails prove anything.
        /// </para>
        /// </summary>
        private SettledFolder SettleFolder(MailboxToJudge mailbox, FolderVerdict folder, SearchJudgement judged, SearchCheckScope scope)
        {
            WindowsSearchCondition windows = judged.Windows;
            if (folder.Verdict == SearchVerdict.CannotJudge || folder.InOutlook == null)
            {
                return new SettledFolder(folder, SearchVerdict.CannotJudge);
            }

            DateTime now = SearchCheckClock();
            if (folder.ReadWhole)
            {
                // Both numbers are Outlook's own, so when they differ a mail came or went between the two. When the
                // difference stays, Outlook counts otherwise than its list, which was read to its end. Equal ones say
                // nothing of what the index holds.
                TimeSpan sinceThen = _differences.StoodFor(
                    "read whole\0" + string.Join("\0", folder.FolderEntryIds), folder.InOutlook.Value, folder.InIndex, windowsIdle: true, now);
                bool between = folder.InOutlook.Value != folder.InIndex && sinceThen < DifferenceWatch.AnnouncementTime;
                return new SettledFolder(
                    folder, folder.Verdict >= SearchVerdict.NoAnswer ? folder.Verdict : between ? SearchVerdict.Behind : SearchVerdict.Complete)
                {
                    Missing = between ? Math.Max(0, folder.InOutlook.Value - folder.InIndex) : 0,
                };
            }

            // No mail can be missing from a folder that is empty or gone in Outlook; nothing the index holds there is a hit.
            if (folder.InOutlook.Value == 0 || mailbox.IndexStore == null)
            {
                return new SettledFolder(folder, folder.Verdict);
            }

            string key = LookKeyOf(mailbox, folder);
            FolderLook? look = _looks.Find(key, now);
            HashSet<string> leftOut = new HashSet<string>(
                folder.FolderEntryIds.Where(id => folder.MailboxOf(id).LeavesOutFolder(id)).Select(FolderIdOf),
                StringComparer.OrdinalIgnoreCase);
            long found = FoundWithout(look, mailbox, folder);
            bool takesIn = windows == WindowsSearchCondition.Working || windows == WindowsSearchCondition.Done;
            long mails = Math.Max(folder.InOutlook.Value, folder.Held);
            bool small = scope.Looks == MailByMail.Whole || scope.MailsLookedAt + mails <= MostMailsLookedAt;
            if (takesIn && small && found < folder.InOutlook.Value && look != null && look.Leftovers.Count > 0)
            {
                // Windows Search may have dropped entries that were known as left over: then too many are subtracted. In a large folder it is
                // a mail that was just moved there as a rule, and a look beside the search settles it when it is not.
                scope.MailsLookedAt += mails;
                Arrivals theirs = MissingMails.Around(look.Leftovers.Select(l => l.ReceivedUtc).ToList(), Array.Empty<DateTime?>());
                look = look.KeepOnly(new HashSet<string>(
                    ReadIndexFolder(mailbox.IndexStore, folder.IndexPath, SecondsToReadAFolder(folder.Held), theirs).Select(e => e.ItemUrl).OfType<string>(),
                    StringComparer.OrdinalIgnoreCase));
                _looks.Remember(key, look, now);
                found = FoundWithout(look, mailbox, folder);
            }

            // How long the index has held this many too many or too few, whatever the two numbers do and whether Windows Search works or
            // not. Asked of every folder, so that it ends where the numbers come out.
            TimeSpan off = _differences.StoodFor("off\0" + key, 0, found - folder.InOutlook.Value, windowsIdle: true, now);

            // How long both have been what they are, whatever Windows Search does: then the mails that are missing are the same ones.
            TimeSpan sameFor = _differences.StoodFor("same\0" + key, folder.InOutlook.Value, found, windowsIdle: true, now);

            // A mail the check of new mail read itself is found whatever the index holds, and one a search of the mailbox leaves out is
            // not missed, though the index files its folder as one with a folder of the user's.
            IEnumerable<MissingMailView> NotRead(FolderLook taken) =>
                taken.Found.Missing.Where(m => scope.NewMail == null || !scope.NewMail.HasRead(m.EntryId));
            List<MissingMailView> MissingIn(FolderLook taken) => NotRead(taken).Where(m => !leftOut.Contains(m.FolderId!)).ToList();

            // Mail comes into a large folder all the time, so a look at it is good for as long as it explains the numbers.
            bool explained = look != null && (small
                ? look.IsOf(folder.InOutlook.Value, folder.Held)
                : folder.InOutlook.Value - found == NotRead(look).Count());

            // The numbers as they were counted can be equal while a mail is missing beside an entry of one that is
            // gone, and their clock does not run then. So the numbers without those entries have a clock of their own.
            TimeSpan numbers = look == null || look.Leftovers.Count == 0
                ? folder.Stood
                : StoodApart("settled\0" + key, folder.InOutlook.Value, folder.Held - look.Leftovers.Count, judged.Reading, windows, now);

            // Mails that were found missing before need no new clock, however long ago that was: whether they still are is looked up below.
            bool idle = windows == WindowsSearchCondition.Done;
            TimeSpan stood = explained && idle
                ? Longer(numbers, look!.MissingFor(MissingIn(look), judged.Reading.ProcessId, now))
                : numbers;
            SearchVerdict verdict = SearchCompleteness.Judge(folder.InOutlook, found, windows, stood);

            bool overdue = verdict == SearchVerdict.Behind && windows == WindowsSearchCondition.Working && ComesToThem(judged, folder.InOutlook.Value - found)
                && (explained || off >= DifferenceWatch.AnnouncementTime);

            // Where a search has seen new mail missing, a repair goes by that: its own numbers have only begun to stand, and can be equal when an entry
            // of a mail that is gone stands beside it.
            DateTime? lackedSince = folder.FolderEntryIds.Select(id => _lackedNewMail.TryGetValue(id, out DateTime since) ? since : (DateTime?)null).Max();
            bool looksAnyway = verdict <= SearchVerdict.Behind && takesIn && scope.Looks == MailByMail.Whole && lackedSince != null;
            TimeSpan apart = looksAnyway ? now - lackedSince!.Value : idle ? numbers : sameFor;

            // Whether only what a search leaves out is missing, no number tells, and time does not either.
            looksAnyway |= verdict == SearchVerdict.Behind && takesIn && leftOut.Count > 0 && (small || explained);
            if (verdict != SearchVerdict.MoreInIndex && verdict != SearchVerdict.UnreadableMails && !overdue && !looksAnyway)
            {
                bool heldWhole = folder.Held - (look?.Leftovers.Count ?? 0) == folder.InOutlook.Value;
                if (heldWhole && look != null && look.Found.Missing.Count > 0)
                {
                    _looks.Remember(key, look.NothingMissingAnyMore(), now);
                }

                // Too few in a large folder with entries known to be left over: Windows Search may have dropped some, also while it works.
                bool dropped = verdict == SearchVerdict.Behind && !small && !explained && look != null && look.Leftovers.Count > 0;
                return new SettledFolder(folder, verdict)
                {
                    LookedAt = dropped && off >= DifferenceWatch.AnnouncementTime && OutlookStillSaysSo() ? LookBeside() : null,
                    Missing = Math.Max(0, folder.InOutlook.Value - found),
                    LeftoverUrls = UrlsOf(look),
                };
            }

            // A mail that is read again changes the numbers as soon as it is back, so none is looked for before its time is over.
            bool readNow = explained && _readAgain.SecondsLeft(MissingIn(look!), judged.Reading.ProcessId, now) != null;
            bool kept = explained && !readNow && !scope.LookedAt.Contains(key)
                && (scope.Looks == MailByMail.Whole || (scope.Looks == MailByMail.ForASearch && MissingIn(look!).Count > 0));
            if (small && (!explained || kept))
            {
                scope.MailsLookedAt += mails;
                look = TakeLook(null);
                scope.LookedAt.Add(key);
            }
            else if (!explained)
            {
                // After a mail was deleted or moved the index follows in 8 to 17 seconds, which is sooner than a look at all of them. So
                // none begins before the difference has stood for longer than that, and not for a number that has changed meanwhile.
                bool due = (verdict == SearchVerdict.UnreadableMails ? stood : off) >= DifferenceWatch.AnnouncementTime && OutlookStillSaysSo();
                return new SettledFolder(folder, SearchVerdict.Behind)
                {
                    Missing = Math.Max(0, folder.InOutlook.Value - found),
                    LookedAt = due ? LookBeside() : null,
                };
            }
            else if (kept && now - look!.TakenUtc >= DifferenceWatch.AnnouncementTime)
            {
                LookBeside();
            }

            bool OutlookStillSaysSo() => folder.FolderEntryIds.Sum(id => CountItems(folder.MailboxOf(id), id)) == folder.InOutlook;
            LookUnderWay LookBeside() => _looker.Ask(key, mails, beforeStep => TakeLook(beforeStep));
            FolderLook TakeLook(Action? beforeStep) => LookMailByMail(key, mailbox, folder, judged.Reading.ProcessId, apart, beforeStep);
            List<MissingMailView> missing = MissingIn(look!);
            verdict = missing.Count == 0 ? SearchVerdict.Complete : SearchVerdict.Behind;
            int? readAgain = null;
            LookUnderWay? lookedAt = null;
            TimeSpan? unreadableIn = null;
            if (missing.Count > 0 && ComesToThem(judged, missing.Count))
            {
                bool asked = AskToReadAgain(
                    look!.Found.Missing.Where(m => look.MissingFor(new[] { m }, judged.Reading.ProcessId, now) >= DifferenceWatch.AnnouncementTime),
                    m => look.MissingSince[m.EntryId], judged, now);
                stood = look.MissingFor(missing, judged.Reading.ProcessId, now);
                if (asked && stood >= DifferenceWatch.AnnouncementTime)
                {
                    verdict = AfterReadingAgain(missing, stood, look.TakenUtc, judged, now, out readAgain, out unreadableIn);
                    lookedAt = verdict == SearchVerdict.Behind && readAgain == null && unreadableIn == null && kept ? LookBeside() : null;
                }
            }

            return new SettledFolder(folder, verdict)
            {
                ReadAgainInSeconds = readAgain,
                UnreadableIn = unreadableIn,
                LookedAt = lookedAt,
                Found = missing.Count == look!.Found.Missing.Count ? look.Found : look.Found.With(missing),
                Missing = missing.Count,
                LeftoverUrls = UrlsOf(look),
            };
        }

        /// <summary>
        /// Looks at a folder mail by mail and remembers what that found. <paramref name="stood"/> is how long its numbers have stood apart.
        /// </summary>
        private FolderLook LookMailByMail(
            string key, MailboxToJudge mailbox, FolderVerdict folder, int? indexer, TimeSpan stood, Action? beforeStep)
        {
            DateTime taken = SearchCheckClock();
            MissingMailsView found = FindMissingMails(
                mailbox, folder.Path, folder.IndexPath, folder.Held, folder.FolderEntryIds, id => folder.MailboxOf(id).StoreEntryId!, beforeStep);
            FolderLook look = new FolderLook(found, taken, indexer, _looks.Find(key, taken), stood);
            _looks.Remember(key, look, SearchCheckClock());
            return look;
        }

        /// <summary>
        /// Whether Windows Search, done or at work, comes to mails that Outlook announced to it. When it goes through everything, or has very much waiting,
        /// or when more than a few are missing, the index is being built, and nothing is wrong with a mail that is not in it.
        /// </summary>
        private static bool ComesToThem(SearchJudgement judged, long missing)
        {
            return judged.Windows == WindowsSearchCondition.Done
                || (judged.Windows == WindowsSearchCondition.Working && judged.Reading.TakesInWhatIsAnnounced
                    && judged.Reading.Waiting <= MailsReadAgain.MostOtherWork && missing <= SearchPatience.FewMails);
        }

        /// <summary>
        /// Asks Windows Search to read these mails again; see <see cref="MailsReadAgain.Ask"/>. False when it could not be asked now: then they are
        /// behind, and the next look asks.
        /// </summary>
        private bool AskToReadAgain(IEnumerable<MissingMailView> mails, Func<MissingMailView, DateTime> missingSinceUtc, SearchJudgement judged, DateTime now)
        {
            return _readAgain.Ask(
                mails, missingSinceUtc, judged.Reading.ProcessId, judged.Windows == WindowsSearchCondition.Done, now,
                new WindowsSearchCalls(WindowsSearch, LateQuestions, SearchIndexTimeoutSeconds).ReadAgain);
        }

        /// <summary>
        /// What is to be said of mails that Windows Search was asked to read again (<see cref="AskToReadAgain"/>) and that a look at
        /// <paramref name="lookedUtc"/> found missing, the last of them for <paramref name="missingFor"/>: unreadable once they had their time, and
        /// behind until then, with what is left of it. Only a look from after that time says what it did not bring in: behind with neither
        /// time asks for another look.
        /// </summary>
        private SearchVerdict AfterReadingAgain(
            IReadOnlyList<MissingMailView> missing, TimeSpan missingFor, DateTime lookedUtc, SearchJudgement judged, DateTime now, out int? readAgain,
            out TimeSpan? unreadableIn)
        {
            // One that was not asked for, because its address is not known, has no time to be back in. Beside other work it can still be waiting itself.
            bool idle = judged.Windows == WindowsSearchCondition.Done;
            DateTime? since = _readAgain.AskedUtc(missing, judged.Reading.ProcessId);
            since = idle || since > now - missingFor ? since : now - missingFor;
            TimeSpan itsTime = idle ? MailsReadAgain.Time : MailsReadAgain.TimeBesideOtherWork;
            readAgain = null;
            unreadableIn = null;
            if (since == null || lookedUtc - since.Value >= itsTime || _readAgain.IsInVain(missing, judged.Reading.ProcessId))
            {
                _readAgain.WasInVain(missing);
                return SearchVerdict.UnreadableMails;
            }

            readAgain = _readAgain.SecondsLeft(missing, judged.Reading.ProcessId, now);
            TimeSpan left = since.Value + itsTime - now;
            unreadableIn = readAgain == null && left > TimeSpan.Zero ? left : (TimeSpan?)null;
            return SearchVerdict.Behind;
        }

        private static TimeSpan Longer(TimeSpan one, TimeSpan other) => one > other ? one : other;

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

            /// <summary>See <see cref="MailboxStanding.LookedAt"/>.</summary>
            internal LookUnderWay? LookedAt { get; set; }

            /// <summary>See <see cref="MailboxStanding.ReadAgainInSeconds"/>.</summary>
            internal int? ReadAgainInSeconds { get; set; }

            /// <summary>See <see cref="MailboxStanding.UnreadableIn"/>.</summary>
            internal TimeSpan? UnreadableIn { get; set; }

            /// <summary>How long what it waits for takes, where that is known.</summary>
            internal double InSeconds => LookedAt?.Seconds ?? ReadAgainInSeconds ?? UnreadableIn?.TotalSeconds ?? 0;

            internal IReadOnlyList<string> LeftoverUrls { get; set; } = Array.Empty<string>();
        }
    }
}
