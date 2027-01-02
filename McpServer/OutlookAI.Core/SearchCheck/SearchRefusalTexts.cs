// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Everything a refused search says. A text says that no answer is given because mail could be missing, what is
    /// wrong, what can be done and what still works, in words an agent can pass on to the user as they stand; the
    /// refusal beside it carries the same as fields.
    /// </summary>
    internal static class SearchRefusalTexts
    {
        /// <summary>The refusal's reason where <see cref="SearchRemedies"/> has none, because it is not about the state of a mailbox.</summary>
        internal const string IndexChangingReason = "indexChanging";

        /// <summary>See <see cref="IndexChangingReason"/>: new mail of which only the index can say whether it matches.</summary>
        internal const string NewMailNotReadReason = "newMailNotRead";

        /// <summary>See <see cref="IndexChangingReason"/>: a large folder is being looked at mail by mail.</summary>
        internal const string BeingLookedAtReason = "beingLookedAt";

        /// <summary>See <see cref="IndexChangingReason"/>: Outlook did not answer.</summary>
        internal const string OutlookDoesNotAnswerReason = "outlookDoesNotAnswer";

        /// <summary>See <see cref="IndexChangingReason"/>: the user left the mailbox out.</summary>
        internal const string LeftOutReason = "leftOut";

        /// <summary>See <see cref="IndexChangingReason"/>: the index has the folder's mails, and nothing at the folder's address.</summary>
        internal const string AddressReason = "folderNotFound";

        /// <summary>See <see cref="IndexChangingReason"/>: more entries than one search goes through.</summary>
        internal const string TooManyToSiftReason = "tooManyToSift";

        /// <summary>
        /// Most unreadable mails a refusal names; it says how many there are. With more than these, words the user gave up front
        /// cannot have been about each of them, and the index itself can be at fault: such a move is held back once, with the number,
        /// whatever the user said before.
        /// </summary>
        internal const int MailsNamed = 10;

        /// <summary>The longest subject a sentence holds.</summary>
        internal const int SubjectChars = 80;

        /// <summary>Most waiting mails an answer tells by when they were made; it says how many there are.</summary>
        private const int WaitingMailsNamed = 3;

        /// <summary>Most folders or mailboxes a sentence names; it says how many more there are.</summary>
        private const int MostNamed = 3;

        /// <summary>What a refusal says where nothing but time helps: the search has waited already for what comes in a time that is known.</summary>
        internal const string Later = "Search again later.";

        /// <summary>How every refusal begins.</summary>
        internal const string Opening = "No answer, because mail could be missing from it: ";

        private const string OtherPlacesWork =
            "What still works: a search in another mailbox (store_id) or folder (folder_id), show_search_results, which searches with Outlook itself, "
            + "read and list_folders.";

        private const string WithoutTheIndexWorks = "What still works: read, list_folders and show_search_results, which searches with Outlook itself.";

        /// <summary>
        /// The refusal of a search over these mailboxes, of which at least one cannot answer or could not be looked at. It is
        /// about the worst of those the user can do something about, and names the others.
        /// </summary>
        internal static SearchRefusedException Of(SearchStanding standing)
        {
            SearchJudgement judged = standing.Judgement;
            if (!judged.Reading.Running)
            {
                return OfWindowsSearch(new SearchRefusal(), judged, null);
            }

            if (judged.Failure != null)
            {
                return OfFailure(judged);
            }

            List<MailboxStanding> cannot = standing.Mailboxes.Where(m => !m.CanAnswer).ToList();
            MailboxStanding? worst = cannot
                .OrderByDescending(m => m.Remedy!.Fix != null || m.Remedy.LeavingOut != LeavingOut.Never)
                .ThenByDescending(m => m.Verdict)
                .FirstOrDefault();
            return worst == null
                ? Refuse(new SearchRefusal { Reason = "notChecked" }, "Outlook has no mailbox open.", null, WithoutTheIndexWorks)
                : OfMailbox(worst, judged, cannot);
        }

        /// <summary>What a search waits for before it refuses over these mailboxes; nothing when one of them needs more than a time that is known.</summary>
        private static IReadOnlyList<SearchWait> WaitsOf(IReadOnlyList<MailboxStanding> cannot, WindowsSearchCondition windows)
        {
            List<SearchWait> waits = cannot
                .Where(m => m.Verdict == SearchVerdict.Behind && m.UnreadableIn == null)
                .Select(m => m.LookedAt != null ? SearchWait.ForLook(m.LookedAt)
                    : m.ReadAgainInSeconds != null ? SearchWait.ForReadingAgain(m.ReadAgainInSeconds.Value)
                    : HasJustChanged(m, windows) ? SearchWait.ForAChange
                    : SearchWait.ForTakingIn(m.MailsMissing))
                .ToList();
            return waits.Count == cannot.Count ? waits : new List<SearchWait>();
        }

        /// <summary>Whether what is missing there is a change Windows Search has not heard of yet, and no work it is at.</summary>
        private static bool HasJustChanged(MailboxStanding behind, WindowsSearchCondition windows)
        {
            return windows == WindowsSearchCondition.Done || behind.FolderMissing == 0;
        }

        /// <summary>The index gave other numbers after the search than before it, each time it was tried.</summary>
        internal static SearchRefusedException IndexChanging()
        {
            return Refuse(
                Changing(),
                "the index changed while it was searched, because Windows Search is taking mail in or out at this moment.",
                null,
                OtherPlacesWork);
        }

        private static SearchRefusal Changing()
        {
            return new SearchRefusal { Reason = IndexChangingReason, TimeHelps = true, Waits = new[] { SearchWait.ForAChange } };
        }

        /// <summary>
        /// Mail the index does not hold yet was read from Outlook, and that does not say whether it matches: it was not read whole and
        /// does not match so far, or it goes by the mail's language where its words begin.
        /// </summary>
        internal static SearchRefusedException NewMailNotRead(string store, string? storeId, string? folder, string? folderId, int mails)
        {
            return Refuse(
                new SearchRefusal
                {
                    Reason = NewMailNotReadReason, Store = store, StoreId = storeId, Folder = folder, FolderId = folderId,
                    TimeHelps = true, Waits = new[] { SearchWait.ForAChange },
                },
                Count(mails, "mail") + " in " + (folder == null ? Quote(store) : Quote(folder) + " of " + Quote(store)) + (mails == 1 ? " is" : " are")
                    + " not in the index yet, and only the index can say whether " + (mails == 1 ? "it matches." : "they match."),
                null,
                OtherPlacesWork);
        }

        /// <summary>
        /// Outlook gave its numbers and not the mail that came in or was changed just now.
        /// </summary>
        internal static SearchRefusedException NewMailCheckFailed(Exception failure)
        {
            string? byHand = NextStepWithOutlook(failure);
            return Refuse(
                new SearchRefusal
                {
                    Reason = NewMailNotReadReason, TimeHelps = byHand == null, ByHand = byHand,
                },
                "Outlook did not give the mail that came in or was changed just now. " + WhyNot(failure),
                byHand,
                OtherPlacesWork);
        }

        /// <summary>The search is only about mailboxes the user left out, and they still cannot be searched.</summary>
        internal static SearchRefusedException LeftOut(IReadOnlyList<LeftOutMailbox> mailboxes, string? storeId)
        {
            LeftOutMailbox first = mailboxes[0];
            string since = first.SinceUtc.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            return Refuse(
                new SearchRefusal
                {
                    Reason = LeftOutReason,
                    Store = first.Name,
                    StoreId = storeId,
                    AlsoNotComplete = OtherNames(mailboxes.Select(m => m.Name), first.Name),
                },
                (mailboxes.Count == 1
                        ? Quote(first.Name) + " was left out of searches on " + since
                        : "every mailbox of this search was left out of searches, " + Quote(first.Name) + " on " + since)
                    + " after the user's yes: " + LeftOutTexts.Why(first.Reason) + ". Not all its mail can be searched yet.",
                LeftOutTexts.BackByItself + ". The user can take it back sooner in OutlookAI Settings, or with "
                    + SearchFixNames.Tool + " (fix=" + SearchFixNames.LeaveMailboxOut + ", undo=true); a search then says what is wrong now.",
                OtherPlacesWork);
        }

        /// <summary>The index gave as many entries as one search goes through, and most of them were no hits; or it broke off.</summary>
        internal static SearchRefusedException NotAllSifted(bool tooMany)
        {
            return tooMany
                ? Refuse(
                    new SearchRefusal { Reason = TooManyToSiftReason },
                    "the index gave more entries than one search goes through, and too many of them are not hits.",
                    "Ask for less: name a folder (folder_id) or a mailbox (store_id), a period (after, before), or more words.",
                    null)
                : Refuse(
                    Changing(),
                    "the index answered only part of the search.",
                    null,
                    OtherPlacesWork);
        }

        /// <summary>
        /// The index has the mails of a folder and nothing at the address of that folder, and there are more folders below it than
        /// one search can name by their paths beside its words.
        /// </summary>
        internal static SearchRefusedException AddressLeadsNowhere(string store, string? storeId, string folder)
        {
            return Refuse(
                new SearchRefusal { Reason = AddressReason, Store = store, StoreId = storeId, Folder = folder },
                "Windows Search files the folder " + Quote(folder) + " of " + Quote(store) + " in a way that this search does not find it.",
                "Search one of the folders below it, or the whole mailbox by its store_id.",
                null);
        }

        /// <summary>What was counted and what would be searched are two places in the index, or nothing says which one is the mailbox's.</summary>
        internal static SearchRefusedException CopiesNotToldApart(string store, string? storeId)
        {
            SearchRemedy remedy = SearchRemedies.For(SearchVerdict.CannotJudge, MailboxObstacle.SharesItsIndexStore, WindowsSearchCondition.Done)!;
            SearchRefusal refusal = new SearchRefusal { Reason = remedy.Reason, Store = store, StoreId = storeId };
            string? leaving = OfferLeavingOut(refusal, remedy);
            return Refuse(
                refusal, MailboxReadiness.Describe(MailboxObstacle.SharesItsIndexStore, store), Join(ForObstacle(MailboxObstacle.SharesItsIndexStore, false), leaving), OtherPlacesWork);
        }

        /// <summary>The sentence for a mailbox that was left out and is found to be complete.</summary>
        internal static string BackInSearches(string mailbox)
        {
            return Quote(mailbox) + " can be searched again and is included from now on.";
        }

        /// <summary>
        /// What an answer says of mails with attachments that were read from Outlook and that the index does not hold as they are, and of
        /// <paramref name="passedOver"/> of them, which Windows Search was asked to read again. <paramref name="soon"/>: nothing keeps it from taking
        /// them in as soon as it takes any mail.
        /// </summary>
        internal static string AttachmentTextNotSearched(int mails, int passedOver = 0, bool soon = true)
        {
            string next = passedOver == 0
                ? (soon
                    ? "has " + Them(mails) + " in about " + Count((long)DifferenceWatch.LongestAnnouncementSeen.TotalSeconds, "second")
                    : "has not taken " + Them(mails) + " in yet, and does not say when it will")
                : "passed over " + (passedOver == mails ? Them(mails) : passedOver.ToString(CultureInfo.InvariantCulture) + " of them") + " and was asked to read "
                    + Them(passedOver) + " again";
            return "The text inside the attachments of " + Count(mails, "mail") + " that came in or changed just now was not searched. Windows Search " + next + ".";
        }

        /// <summary>What an answer says of mails the index holds an older state of, in a folder that was to be read whole.</summary>
        internal static string SearchedAsTheyWere(int mails, string folder, string mailbox)
        {
            return Count(mails, "mail") + " in " + Quote(folder) + " of " + Quote(mailbox) + (mails == 1 ? " was" : " were")
                + " searched as Windows Search last read " + (mails == 1 ? "it, and has" : "them, and have") + " changed since: a word that was written in "
                + Them(mails) + " after that is not found.";
        }

        /// <summary>What an answer says of mailboxes whose Drafts Outlook did not give, when it gave the rest.</summary>
        internal static string DraftsNotRead(IReadOnlyList<string> mailboxes)
        {
            return "Outlook did not give the drafts in " + NamesOf(mailboxes, "and")
                + " for this search. They were searched as Windows Search last read them, so a change that was made in one after that is not found.";
        }

        /// <summary>
        /// What an answer says of mail that waits in the Outbox, which never makes one refuse: how many mails were searched as far as
        /// the folder's table shows them, how many were not read at all - null where nobody knows how many - and what to leave alone
        /// where a hit is <paramref name="amongHits"/>. Empty when there is nothing to say.
        /// </summary>
        internal static IReadOnlyList<string> OfWaitingMail(int readInPart, long? notRead, bool amongHits)
        {
            List<string> said = new List<string>();
            if (readInPart > 0)
            {
                said.Add("Of the mail waiting in the Outbox to be sent, " + Count(readInPart, "mail") + (readInPart == 1 ? " was" : " were")
                    + " searched by subject, names and at most the beginning of the text.");
            }

            if (notRead == null)
            {
                said.Add("Mail waiting in the Outbox to be sent may be missing from this answer: Outlook did not give all of that folder, nor how many mails it holds.");
            }
            else if (notRead > 0)
            {
                said.Add("Of the mail waiting in the Outbox to be sent, " + Count(notRead.Value, "mail") + (notRead == 1 ? " was" : " were") + " not searched.");
            }

            if (amongHits)
            {
                said.Add(WaitingInTheOutbox);
            }

            return said;
        }

        /// <summary>
        /// The same for a conversation, to which a waiting mail belongs by its ID and by nothing else: how many there are of which
        /// Outlook's list gives no ID. They are told by when they were made, <paramref name="madeUtc"/>, and by nothing of what
        /// they say, as nobody asked for them; <paramref name="notRead"/> more are known by their number alone, or not even by that.
        /// </summary>
        internal static IReadOnlyList<string> OfWaitingMailInAConversation(IReadOnlyList<DateTime?> madeUtc, long? notRead, bool amongMembers)
        {
            List<string> said = new List<string>();
            long inDoubt = madeUtc.Count + (notRead ?? 0);
            if (inDoubt > 0)
            {
                List<string> named = madeUtc
                    .OfType<DateTime>()
                    .OrderByDescending(made => made)
                    .Take(WaitingMailsNamed)
                    .Select(Minute)
                    .ToList();
                string more = inDoubt == named.Count ? string.Empty : " and " + Number(inDoubt - named.Count) + " more";
                said.Add("Whether " + Count(inDoubt, "mail") + " waiting in the Outbox to be sent" + (inDoubt == 1 ? " belongs" : " belong")
                    + " to this conversation is not known" + (named.Count == 0 ? string.Empty : ": made " + string.Join(", ", named) + more)
                    + ". The user can see " + Them(inDoubt) + " in the Outbox.");
            }

            said.AddRange(OfWaitingMail(0, notRead == null ? (long?)null : 0, amongMembers));
            return said;
        }

        /// <summary>What an answer says of hits that wait to be sent.</summary>
        internal const string WaitingInTheOutbox =
            "A hit in the Outbox has not been sent yet. Do not read, open or move it: a program that touches it can stop it from being sent.";

        /// <summary>
        /// What a search of whole mailboxes says of what stands in "Sync Issues", one sentence for all of <paramref name="mailboxes"/>.
        /// <paramref name="folder"/> is the folder's name in the first of them.
        /// </summary>
        internal static string SyncIssuesNotSearched(string folder, IReadOnlyList<string> mailboxes, long items)
        {
            return "Not searched: " + Count(items, "item") + " in " + Quote(folder) + " of " + NamesOf(mailboxes, "and")
                + ", where Outlook keeps its own logs and copies of conflicts; a search with that folder's folder_id covers " + (items == 1 ? "it." : "them.");
        }

        /// <summary>What a search of one folder says of the folders <see cref="MailboxToJudge.FiledWithThem"/>.</summary>
        internal static string NotToldApart(string mailbox, IReadOnlyList<string> folders)
        {
            return "Windows Search does not tell folders of one name in " + Quote(mailbox) + " apart, so a hit can also stand in " + NamesOf(folders, "or")
                + ", which was not asked for. read says in which folder a mail stands.";
        }

        /// <summary>What a search for words says of new mails whose text is on the mail server alone, which Windows Search does not read either; null without one.</summary>
        internal static string? OnlyTheHeaderIsHere(int mails)
        {
            return mails == 0
                ? null
                : "Of " + Count(mails, "mail") + " that came in just now only the header is on this PC, and the text on the mail server. A word in that text is not found.";
        }

        /// <summary>What a search of a calendar, of contacts or of tasks says: nothing of such a folder is compared.</summary>
        internal const string FolderNotForMail = "This folder is not for mail. Windows Search was asked what it has of it, and whether that is everything in "
            + "the folder was not checked: an item that was made or changed just now can be missing.";

        /// <summary>
        /// What is said of public folders beside what was <paramref name="done"/> over everything, "searched" or "counted"; null when there are none.
        /// </summary>
        internal static string? PublicFoldersNotCovered(IReadOnlyList<string> names, string done)
        {
            return names.Count == 0
                ? null
                : "Not " + done + ": the public folders " + NamesOf(names, "and") + ", which Outlook reads from their server. " + SearchPublicFolders;
        }

        private const string SearchPublicFolders = "Outlook itself searches one of them when the user opens it there and uses the search box.";

        /// <summary>Goes with asking for a restart of Outlook: the one a mail server started has no window, and opening it is no restart.</summary>
        internal const string CanRunUnseen = "If Outlook shows no window it can still be running, with an icon near the clock: open it, close it, and open it again.";

        /// <summary>What an answer says of a mailbox Outlook was set to keep whole not long ago, or keeps in a file that is new.</summary>
        internal static string OlderMailStillComing(string mailbox)
        {
            return "Outlook may still be fetching older mail of " + Quote(mailbox) + ", which this search cannot find yet.";
        }

        /// <summary>
        /// What an answer says of the mailboxes whose server did not say how much it holds; null when there is none. <paramref name="cannotAsk"/>:
        /// it was not asked (<see cref="ServerCounts.CannotAsk"/>).
        /// </summary>
        internal static string? ServerDidNotSay(IReadOnlyList<string> mailboxes, bool cannotAsk)
        {
            return mailboxes.Count == 0
                ? null
                : "Not checked: whether all mail of " + NamesOf(mailboxes, "and") + " is on this PC, because "
                    + (cannotAsk ? "Outlook here is a 32-bit program, and OutlookAI cannot ask the server through one." : "the server did not say how much it holds.");
        }

        /// <summary>
        /// The search of mailboxes with a gap, held back once (<see cref="MailboxReadiness.IsGap"/>): every gap of it in one refusal, so that one
        /// repeat with one <paramref name="code"/> is enough. <paramref name="notOnThisPc"/> is what the answer will say first.
        /// </summary>
        internal static SearchRefusedException HeldBack(IReadOnlyList<MailboxToJudge> withGaps, string notOnThisPc, string code)
        {
            MailboxToJudge first = withGaps[0];
            string help = Join(withGaps.SelectMany(m => m.Gaps.Select(g =>
                g == MailboxObstacle.NotAllHereYet && m.FolderNotInOutlook is string folder ? BringsItIn(folder) : ForObstacle(g, false))).Distinct().ToArray());
            return new SearchRefusedException(
                new SearchRefusal
                {
                    Reason = SearchRemedies.For(SearchVerdict.CannotJudge, first.Gaps[0], WindowsSearchCondition.Done)!.Reason,
                    What = notOnThisPc,
                    ByHand = help,
                    Store = first.Name,
                    StoreId = first.StoreId,
                },
                Services.HeldBackException.Say(Join(notOnThisPc, help), code, "The answer will be without that mail."));
        }

        /// <summary>
        /// For mail in a folder its server alone has. Measured with a folder inside another of somebody else's mailbox,
        /// in an Outlook that ran for hours: a Send/Receive, the folder it stands in shown, the folder itself opened
        /// and shown by its id and a new start of Outlook each left it out of Outlook's list.
        /// </summary>
        private static string BringsItIn(string folder)
        {
            return "Outlook does not have the folder " + Quote(folder) + " itself: it is not in Outlook's folder list, so nobody can open it there and goto_folder cannot show it. "
                + "When it was deleted here in the last few minutes, nothing is missing: the server has it until Outlook has told it. "
                + "Otherwise Outlook should bring it in by itself while it is open and connected, which can take hours, but it does not always. The user finds that mail in Outlook on the web.";
        }

        /// <summary>
        /// What an answer says first: one sentence for each kind of gap, with all <paramref name="mailboxes"/> that have it; null when none has one. A mailbox
        /// Outlook is not connected for stands with when the <paramref name="newest"/> mail came in that was <paramref name="done"/> there, where that is known.
        /// </summary>
        internal static string? NotOnThisPc(IEnumerable<MailboxToJudge> mailboxes, string done, Func<MailboxToJudge, DateTime?>? newest = null)
        {
            string? Of(MailboxObstacle gap, string before, Func<MailboxToJudge, string> named, string after)
            {
                List<MailboxToJudge> all = mailboxes.Where(m => m.Gaps.Contains(gap)).ToList();
                return all.Count == 0 ? null : before + Listed(all, named, "and") + after + done + ".";
            }

            List<MailboxToJudge> onServer = mailboxes.Where(m => m.Gaps.Contains(MailboxObstacle.NotAllHereYet)).ToList();
            string said = Join(
                onServer.Count == 0 ? null : "Mail that is on the server and not on this PC is not " + done + ": " + Listed(onServer, m => m.MailOnServerOnly, "and") + ".",
                Of(
                    MailboxObstacle.NotConnected, "Outlook is not connected for ",
                    m => Quote(m.Name) + (newest?.Invoke(m) is DateTime moment ? " (newest mail " + done + ": " + Minute(moment) + ")" : string.Empty),
                    ", so mail that came in later is not here and is not "),
                Of(
                    MailboxObstacle.SyncedWithItsServer, "Outlook does not say how much of ", m => Quote(m.Name),
                    " is on this PC, so what is only on the server is not "));
            return said.Length == 0 ? null : said;
        }

        /// <summary>How many mails the index lacks of a mailbox's <see cref="NotSearchableFolder"/>, which makes no search refuse.</summary>
        internal static string StandingApart(string mailbox, long mails)
        {
            return "Not searched: " + Count(mails, "mail") + " in the folder " + Quote(NotSearchableFolder.Name) + " of " + Quote(mailbox)
                + ", which Windows Search has not read.";
        }

        /// <summary>
        /// What the user does about an Outlook that did not answer; null where that passes by itself, as with one that is busy with
        /// an earlier call or is starting, and where nothing is known that helps.
        /// </summary>
        private static string? NextStepWithOutlook(Exception failure)
        {
            return failure switch
            {
                IOutlookAway away => away.NextStep,
                OutlookBusyException => null,
                TimeoutException => OutlookNextSteps.LookAtIt,
                _ => null,
            };
        }

        /// <summary>Whether it was Outlook itself that did not answer, whatever it was asked.</summary>
        internal static bool IsOutlookAway(Exception failure) => failure is IOutlookAway || failure is OutlookBusyException || failure is TimeoutException;

        /// <summary>Whether it is over by itself: an Outlook that is starting or busy, or that setup keeps closed.</summary>
        private static bool PassesByItself(Exception failure) => failure is OutlookBusyException || failure is IOutlookAway { NextStep: null };

        /// <summary>
        /// Why Outlook gave nothing. The call itself waits for one that is starting or busy, so what is said here has gone on for longer than that. What is
        /// said of a setup that runs names its own end.
        /// </summary>
        private static string WhyNot(Exception failure)
        {
            return Join(Why(failure), PassesByItself(failure) && !(failure is OutlookUnavailableException) ? "That has to be over first." : null);
        }

        private static string Why(Exception failure) => Sentence(failure.Message.Length == 0 ? failure.GetType().Name : IndexFailures.ReasonOf(failure));

        private static SearchRefusedException OfFailure(SearchJudgement judged)
        {
            Exception failure = judged.Failure!;
            if (judged.FailedStep!.IndexOf("Outlook", StringComparison.Ordinal) >= 0 || IsOutlookAway(failure))
            {
                string? byHand = NextStepWithOutlook(failure);
                return Refuse(
                    new SearchRefusal
                    {
                        Reason = OutlookDoesNotAnswerReason,

                        // An Outlook that does not run and does not start is not helped by time.
                        TimeHelps = byHand == null,
                        ByHand = byHand,
                    },
                    "Outlook could not be asked, so nothing shows that the index holds every mail. " + WhyNot(failure),
                    byHand ?? (PassesByItself(failure) ? null : "outlook_health says more about Outlook."),
                    null);
            }

            return SearchRemedies.ForWindowsSearch(judged.Windows, judged.Reading) != null
                ? OfWindowsSearch(new SearchRefusal(), judged, null)
                : Refuse(
                    new SearchRefusal { Reason = "notChecked", TimeHelps = true },
                    judged.FailedStep + " did not come. " + Why(failure),
                    "outlook_health says more.",
                    WithoutTheIndexWorks);
        }

        /// <summary>
        /// A Windows Search that takes no mail in, or does not say whether it does. That is about this PC and not about a mailbox:
        /// no number proves anything then. <paramref name="about"/> is what is known of the mailbox in <paramref name="refusal"/>
        /// all the same; null when nothing was compared.
        /// </summary>
        private static SearchRefusedException OfWindowsSearch(SearchRefusal refusal, SearchJudgement judged, string? about)
        {
            SearchRemedy remedy = SearchRemedies.ForWindowsSearch(judged.Windows, judged.Reading)!;
            bool noAnswer = judged.Windows == WindowsSearchCondition.NoAnswer;
            bool shuttingDown = judged.Windows == WindowsSearchCondition.Stopped && judged.Reading.Running && judged.Reading.PausedBecause == null;
            refusal.Reason = remedy.Reason;
            refusal.Repair = remedy.Fix == null ? null : new SearchFixOffer(remedy.Fix);
            refusal.TimeHelps = noAnswer || shuttingDown;
            return Refuse(
                refusal,
                Join(ServiceState(judged) + ", so nothing shows that the index holds every mail.", about),
                noAnswer ? "A busy PC is late too. If it stays like this, a restart of the PC starts Windows Search anew."
                    : shuttingDown ? "If it does not run by then, the next refusal says so, with the repair."
                    : judged.Reading.Disabled ? NobodyStartsIt
                    : remedy.Fix == null ? "It does not go on by itself: what stops it is for the user to take away."
                    : RestartHelp,
                WithoutTheIndexWorks);
        }

        private static SearchRefusedException OfMailbox(MailboxStanding worst, SearchJudgement judged, IReadOnlyList<MailboxStanding> cannot)
        {
            MailboxToJudge mailbox = worst.Compared.Mailbox;
            SearchRemedy remedy = worst.Remedy!;
            FolderVerdict? folder = worst.Folder;
            SearchRefusal refusal = new SearchRefusal
            {
                Reason = remedy.Reason,
                Store = mailbox.Name,
                StoreId = mailbox.StoreId,
                AlsoNotComplete = OtherNames(
                    cannot.Where(m => m.Verdict == SearchVerdict.CannotJudge || m.MailsMissing > 0).Select(m => m.Compared.Mailbox.Name), mailbox.Name),
                TimeHelps = worst.Verdict == SearchVerdict.Behind,
                Waits = WaitsOf(cannot, judged.Windows),
            };
            string what;
            string? help = null;
            string works = OtherPlacesWork;
            switch (worst.Verdict)
            {
                case SearchVerdict.Behind when worst.LookedAt != null:
                    AboutFolder(refusal, worst);
                    refusal.Reason = BeingLookedAtReason;
                    refusal.InIndex = folder!.Held;
                    what = "OutlookAI is comparing " + AllFolders(refusal, "and") + " of " + Quote(mailbox.Name) + " with the index mail by mail now, because the two numbers do "
                        + "not tell whether a mail is missing there. That takes a while for " + Count(Math.Max(folder.InOutlook ?? 0, folder.Held), "mail") + "."
                        + FiledAsOne(refusal);
                    break;
                case SearchVerdict.Behind when worst.ReadAgainInSeconds != null:
                    AboutFolder(refusal, worst);
                    what = "Windows Search passed over " + Count(worst.FolderMissing, "mail") + " in " + AllFolders(refusal, "and") + " of " + Quote(mailbox.Name)
                        + (judged.Windows == WindowsSearchCondition.Done ? " although it says it is done" : ", or is late with " + Them(worst.FolderMissing))
                        + ", and OutlookAI has asked it to read " + Them(worst.FolderMissing) + " again." + FiledAsOne(refusal);
                    break;
                case SearchVerdict.Behind when worst.UnreadableIn != null:
                    AboutFolder(refusal, worst);
                    what = Count(worst.FolderMissing, "mail") + " in " + AllFolders(refusal, "and") + " of " + Quote(mailbox.Name) + " " + (worst.FolderMissing == 1 ? "is" : "are")
                        + " not in the index, although OutlookAI has asked Windows Search to read " + Them(worst.FolderMissing) + " again. It has other work, and "
                        + Waiting(judged.Reading) + ", so it may still come to " + Them(worst.FolderMissing) + "." + FiledAsOne(refusal);
                    help = "What is still missing in " + Count((long)Math.Ceiling(worst.UnreadableIn.Value.TotalMinutes), "minute") + " counts as mail that Windows Search cannot read. "
                        + "The next search then names it and offers the repair.";
                    break;
                case SearchVerdict.Behind when HasJustChanged(worst, judged.Windows):
                    AboutFolder(refusal, worst);
                    what = "mail in " + AllFolders(refusal, "or") + " of " + Quote(mailbox.Name) + " has just changed, and Windows Search has not taken that in yet."
                        + FiledAsOne(refusal);
                    break;
                case SearchVerdict.Behind:
                    AboutMailbox(refusal, worst);
                    what = "Windows Search is still taking in " + Quote(mailbox.Name) + ". " + MissingOf(worst) + " not in the index yet, and "
                        + Waiting(judged.Reading) + (judged.Reading.PausedBecause == null
                            ? "."
                            : ". It is paused because " + judged.Reading.PausedBecause + ", and goes on by itself.");
                    help = StandingStill(judged);
                    break;
                case SearchVerdict.UnreadableMails:
                    AboutFolder(refusal, worst);
                    IReadOnlyList<MissingMailView> mails = worst.Missing?.Missing ?? Array.Empty<MissingMailView>();
                    refusal.Mails = mails.Take(MailsNamed).ToList();
                    refusal.MailsInAll = mails.Count;
                    refusal.Repair = remedy.Fix == null ? null : new SearchFixOffer(remedy.Fix, folderId: refusal.FolderId);
                    IReadOnlyList<string> holding = Holding(refusal, mails);
                    what = "Windows Search cannot read " + Count(mails.Count, "mail") + " in " + NamesOf(holding, "and") + " of " + Quote(mailbox.Name)
                        + ", so no search finds " + Them(mails.Count) + ", Outlook's own included: " + Named(mails) + "." + FiledAsOne(refusal);
                    help = remedy.Fix == null
                        ? "No repair moves " + Them(mails.Count) + ", because the folder is Drafts or the Outbox, or Outlook does not say whether it is: "
                            + "a mail moved out of the Outbox is never sent. In Outlook the user can send or delete " + (mails.Count == 1 ? "it." : "them.")
                        : (mails.Count == 1 ? "It" : "They") + " can be moved to the folder " + Quote(NotSearchableFolder.Name)
                        + " at the top of the same mailbox. What Windows Search does not read there makes no search refuse, and an answer says how many mails that are. "
                        + "Nothing is deleted, and a move back is always possible. " + MoveByHand(mails.Count) + " "
                        + (holding.Count > 1 ? "The repair does one folder at a time: this one is for " + Quote(refusal.Folder!) + ". " : string.Empty)
                        + (WarningOf(mails.Count) is string warning ? warning + " " : string.Empty) + AskFirst("repair");
                    break;
                case SearchVerdict.NoAnswer:
                case SearchVerdict.Stopped:
                    AboutMailbox(refusal, worst);
                    return OfWindowsSearch(
                        refusal, judged,
                        worst.MailsMissing > 0
                            ? MissingOf(worst) + " missing from the index."
                            : "The index holds as many mails of " + Quote(mailbox.Name) + " as Outlook does, or more. That proves nothing now: an entry of a mail that went "
                                + "can stand in for a mail that came.");
                default:
                    MailboxObstacle? obstacle = worst.Obstacle;
                    bool working = judged.Windows == WindowsSearchCondition.Working;
                    bool notTakenIn = obstacle is MailboxObstacle.NotInTheIndex or MailboxObstacle.IndexedAtAnotherPlace;
                    if (notTakenIn && !working && judged.Windows != WindowsSearchCondition.Done)
                    {
                        return OfWindowsSearch(refusal, judged, MailboxReadiness.Describe(obstacle!.Value, mailbox.Name));
                    }

                    // Outlook gave its number, and the index has more folders than one count goes through.
                    bool tooManyFolders = obstacle == null && folder?.InOutlook != null;
                    refusal.TimeHelps = !tooManyFolders && TimeHelpsWith(obstacle, working, mailbox.FiledAs != null);
                    refusal.Repair = remedy.Fix == null ? null : new SearchFixOffer(remedy.Fix, mailbox.StoreId);
                    what = obstacle == null
                        ? (tooManyFolders
                            ? "the index has more folders than one search can count, so nothing shows that it holds every mail of " + Quote(mailbox.Name) + "."
                            : "Outlook did not give its number of mails for every folder of " + Quote(mailbox.Name) + ".")
                        : worst.MailsMissing > 0
                            ? "Most mail of " + Quote(mailbox.Name) + " is missing from the index. It lacks " + Count(worst.MailsMissing, "mail") + ", and holds "
                                + (mailbox.HeldInAll == 0 ? "none." : Number(mailbox.HeldInAll) + ".")
                            : MailboxReadiness.Describe(obstacle.Value, mailbox.Name, mailbox.BecauseOf(obstacle.Value));
                    help = Join(
                        notTakenIn
                            ? (working ? "Windows Search is working and has not come to it: " + Waiting(judged.Reading) + "." : "Windows Search has nothing more to do, so that does not change by itself.")
                            : null,
                        obstacle == null ? "outlook_health says more." : refusal.ByHand = ForObstacle(obstacle.Value, working, mailbox.NoAccountOfItsOwn, mailbox.PeriodByPolicy),
                        remedy.Fix == null ? null : AskFirst("repair"));
                    break;
            }

            return Refuse(refusal, what, Join(help, OfferLeavingOut(refusal, remedy)), works);
        }

        /// <summary>What the user has to know before so many mails are moved; null when each was named (<see cref="MailsNamed"/>).</summary>
        internal static string? WarningOf(int unreadable)
        {
            return unreadable <= MailsNamed
                ? null
                : "So many at once can also mean that the index has lost a part of this folder. Moving them is then the wrong repair, because the user may want to find them: "
                    + "a rebuild of the index can help instead: " + RebuildSteps;
        }

        /// <summary>How the user does by hand what <c>move_unreadable_mail</c> does.</summary>
        internal static string MoveByHand(int mails)
        {
            return "The user can also do it in Outlook: drag " + Them(mails) + " to " + Quote(NotSearchableFolder.Name) + ", and make that folder first when it is not there.";
        }

        /// <summary>
        /// Outlook tells Windows Search of a mail once. What the index lost after that, as with a mailbox that was left
        /// out and taken in again, came back neither by itself nor when Outlook was started anew. An index that is
        /// built again gets everything, but not all of it while the same Outlook runs on: of four mailboxes two had
        /// nothing after 35 minutes, the largest among them, while Windows Search said that it was done, and it began
        /// on them when Outlook was started anew. It then took in 9.6 mails a second, which is some three hours for
        /// 100,000.
        /// </summary>
        internal const string RebuildSteps =
            "Indexing Options, Advanced, Rebuild, and then a restart of Outlook, without which a mailbox can stay empty. That can take hours, and searches refuse in the meantime.";

        /// <summary>
        /// For a mailbox the index does not hold while Windows Search is done: the restart first, because after a rebuild it is all that is missing. A large
        /// mailbox can be before it after that, for hours, and Windows Search is not done then.
        /// </summary>
        internal const string RestartFirst =
            "The user can restart Outlook: after a rebuild of the index a mailbox can stay empty until then. " + CanRunUnseen
            + " If mail is still missing some minutes later and Windows Search has nothing more to do, a rebuild of the index brings it in: " + RebuildSteps;

        /// <summary>
        /// What a person can do about an obstacle, by hand where nothing here does it. <paramref name="noAccountOfItsOwn"/>: the
        /// mailbox is a shared one, whose setting is that of the account which opened it. <paramref name="byPolicy"/>: a policy sets
        /// how much of every mailbox Outlook keeps.
        /// </summary>
        internal static string? ForObstacle(MailboxObstacle obstacle, bool working, bool noAccountOfItsOwn = false, bool byPolicy = false)
        {
            switch (obstacle)
            {
                case MailboxObstacle.NotOpened:
                    return "Outlook itself says why when the mailbox is opened there; outlook_health says more.";
                case MailboxObstacle.NotKeptOnThisPc:
                    return "Cached Exchange Mode is off for the account. With \"Use Cached Exchange Mode\" on, in Outlook's File > Account Settings, Outlook keeps "
                        + "the mailbox on this PC after a restart, and Windows Search then takes it in, which can take hours.";
                case MailboxObstacle.KeptOnlyPartly when noAccountOfItsOwn:
                    return "It is a shared mailbox, which has no setting of its own: how much of it Outlook keeps goes by the account that opened it. In OutlookAI Settings "
                        + "the user can set " + Quote(CachedModeSettings.Setting(CachedModeSettings.DisableSyncSliderForSharedMailbox).Caption)
                        + " to On, and then restart Outlook, which should download the rest. That can take hours.";
                case MailboxObstacle.SyncedWithItsServer:
                    return "Of an IMAP or Outlook.com mailbox Outlook keeps as much here as the account's setting \"Mail to keep offline\" says, and OutlookAI cannot "
                        + "read that setting.";
                case MailboxObstacle.NoMailHereYet:
                    return "The mail of an account that was just added comes in over minutes to hours. A search answers from the first of it on, and says that older mail can still "
                        + "be missing.";
                case MailboxObstacle.NotAllHereYet:
                    return "Mail that was deleted or moved here in the last few minutes counts too, until Outlook has told the server. "
                        + "The rest Outlook should fetch by itself while it is open and connected, which can take hours, but it does not always start on it. When the number does not go down, the user can select that "
                        + "folder in Outlook, or let goto_folder show it: Outlook then fetches the mail of that folder.";
                case MailboxObstacle.KeptOnlyPartly when byPolicy:
                    return "A policy on this PC sets how much mail Outlook keeps, for every account, so the account's own setting does nothing. An organization sets such a "
                        + "policy, and an earlier version of OutlookAI did. Whoever manages this PC can change it.";
                case MailboxObstacle.KeptOnlyPartly:
                    return "After the change and a restart Outlook should download the rest, which can take hours. By hand: " + CachedModeSettings.KeepAllMailSteps;
                case MailboxObstacle.OutlookNotRestarted:
                    return "The user has to restart Outlook. " + CanRunUnseen + " It should then download the rest, which can take hours, and it does not say when it is done.";
                case MailboxObstacle.HeadersOnly:
                    return "In Outlook, Send/Receive > Download Preferences > Download Full Items changes that.";
                case MailboxObstacle.LeftOutOfWindowsSearch:
                    return "Indexing Options, in the Windows Control Panel, shows what Windows Search takes in: Microsoft Outlook has to be ticked there. When the "
                        + "mail does not come in after that, a rebuild of the index brings it: " + RebuildSteps;
                case MailboxObstacle.SharesItsIndexStore when noAccountOfItsOwn:
                    return "Two shared mailboxes of one name do that, and so does one that two accounts in Outlook have open. "
                        + (working ? "Two of one name can be told apart by their numbers of mails, once Windows Search is done with them. If it stays like this, it" : "It")
                        + " should end when one of the two is removed from Outlook, or gets another name from its organization.";
                case MailboxObstacle.SharesItsIndexStore:
                    return "Two data files of one name do that, and so does the old copy that stays in the index when Outlook makes a data file anew. Another name "
                        + "in Outlook for one of the two helps in the first case. In the second a rebuild of the index does: " + RebuildSteps;
                case MailboxObstacle.SharedNotInTheIndex:
                    return "For a shared mailbox, \"Download shared folders\" in the account's settings in Outlook keeps it on this PC. An Online Archive always stays on the server.";
                case MailboxObstacle.NotInTheIndex:
                case MailboxObstacle.IndexedAtAnotherPlace:
                    return working ? "The first hours after an account or a data file was added, or after the index was built anew, are like that." : RestartFirst;
                case MailboxObstacle.PublicFolders:
                    return SearchPublicFolders;
                case MailboxObstacle.FoldersStayUnread:
                    return "Search once more first: a busy Outlook can refuse a folder for a moment. If it stays like this, outlook_health says more.";
                case MailboxObstacle.NotConnected:
                    return "That does not change by waiting: the PC needs a connection, and \"Work Offline\" in Outlook's Send/Receive tab has to be off.";
                default:
                    return "If it stays like this, outlook_health says more.";
            }
        }

        private static bool TimeHelpsWith(MailboxObstacle? obstacle, bool working, bool isShared)
        {
            switch (obstacle)
            {
                case null:
                case MailboxObstacle.FoldersNotAllRead:
                case MailboxObstacle.OfflinePeriodUnknown:
                case MailboxObstacle.ConnectionUnknown:
                case MailboxObstacle.WindowsSearchScopeUnknown:
                    return true;
                case MailboxObstacle.NotInTheIndex:
                case MailboxObstacle.IndexedAtAnotherPlace:
                    return working;
                case MailboxObstacle.SharesItsIndexStore:
                    return working && isShared;
                default:
                    return false;
            }
        }

        private static readonly string RestartHelp =
            "Restarting the Windows Search service cured that before. It harms no mail, and Windows may ask for administrator rights. " + AskFirst("repair");

        /// <summary>How a person starts the service, where nothing here does.</summary>
        internal const string StartItByHand =
            "The person at this PC can do it: in Services (services.msc), open Windows Search, set the startup type to Automatic (Delayed Start) and start it. "
            + "On a PC an organization manages, somebody there may have switched it off on purpose.";

        /// <summary>What goes with a service that is disabled.</summary>
        internal const string NobodyStartsIt = "Somebody chose that, so no repair changes it. " + StartItByHand;

        private static string AskFirst(string field)
        {
            return "Ask the user first, then call " + SearchFixNames.Tool + " with the arguments in '" + field + "'.";
        }

        /// <summary>Adds the offer to leave the mailbox out, where there is one, and gives its sentence.</summary>
        private static string? OfferLeavingOut(SearchRefusal refusal, SearchRemedy remedy)
        {
            if (remedy.LeavingOut == LeavingOut.Never || refusal.StoreId == null)
            {
                return null;
            }

            bool afterARefusal = remedy.LeavingOut == LeavingOut.WhenTheRepairIsRefused;
            refusal.LeaveOut = new SearchFixOffer(SearchFixNames.LeaveMailboxOut, refusal.StoreId, otherFixRefused: afterARefusal);
            return (afterARefusal ? "Only if the user says no to that, or it cannot be done, the mailbox can be left out of searches instead: " : "The mailbox can be left out of searches: ")
                + "every answer then names it as not searched, and it takes part again by itself once all its mail can be searched. " + AskFirst("leaveOut");
        }

        private static void AboutFolder(SearchRefusal refusal, MailboxStanding standing)
        {
            FolderVerdict folder = standing.Folder!;
            List<RefusedFolder> folders = folder.FolderEntryIds
                .Select(id => new RefusedFolder
                {
                    Folder = standing.Compared.Mailbox.PathOf(id, folder.Path),
                    FolderId = OutlookIds.FolderIdFromEntryId(id) ?? id,
                })
                .ToList();
            string? holding = standing.Missing?.Missing.FirstOrDefault()?.FolderId;
            RefusedFolder? about = folders.FirstOrDefault(f => f.FolderId == holding) ?? folders.FirstOrDefault();
            refusal.Folder = about?.Folder ?? folder.Path;
            refusal.FolderId = about?.FolderId;
            refusal.Folders = folders.Count > 1 ? folders : null;
            refusal.InOutlook = folder.InOutlook;

            // Where no mail is missing it is the index's own number that does not come out. Two equal ones would say that nothing is wrong.
            refusal.InIndex = standing.FolderMissing > 0 ? folder.InOutlook - standing.FolderMissing : folder.ReadWhole ? folder.InIndex : folder.Held;
        }

        /// <summary>Of the folders the refusal is about those these mails stand in, by path; the one it names when that is not known.</summary>
        private static IReadOnlyList<string> Holding(SearchRefusal refusal, IReadOnlyList<MissingMailView> mails)
        {
            var ids = new HashSet<string?>(mails.Select(m => m.FolderId), StringComparer.Ordinal);
            List<string> holding = (refusal.Folders ?? Array.Empty<RefusedFolder>()).Where(f => ids.Contains(f.FolderId)).Select(f => f.Folder).ToList();
            return holding.Count > 0 ? holding : new[] { refusal.Folder! };
        }

        /// <summary>Every folder behind the numbers, for what is known of them together and of none by itself.</summary>
        private static string AllFolders(SearchRefusal refusal, string word)
        {
            return NamesOf(refusal.Folders?.Select(f => f.Folder).ToList() ?? new List<string> { refusal.Folder! }, word);
        }

        /// <summary>Why more than one folder is named, as a sentence with a space before it; nothing for a folder by itself.</summary>
        private static string FiledAsOne(SearchRefusal refusal)
        {
            return refusal.Folders == null
                ? string.Empty
                : " The index files " + AllFolders(refusal, "and") + " as one folder, because they have the same name.";
        }

        private static string NamesOf(IReadOnlyList<string> names, string word) => Listed(names, Quote, word);

        private static string Listed<T>(IReadOnlyList<T> all, Func<T, string> name, string word)
        {
            List<string> named = all.Take(MostNamed).Select(name).ToList();
            if (all.Count > MostNamed)
            {
                named.Add(Number(all.Count - MostNamed) + " more");
            }

            return named.Count == 1 ? named[0] : string.Join(", ", named.Take(named.Count - 1)) + " " + word + " " + named[named.Count - 1];
        }

        private static void AboutMailbox(SearchRefusal refusal, MailboxStanding standing)
        {
            refusal.InOutlook = standing.Compared.InOutlook;
            refusal.InIndex = standing.Compared.InOutlook - standing.MailsMissing;
        }

        /// <summary>"12 of the 90,000 mails to search in 'x' are".</summary>
        private static string MissingOf(MailboxStanding standing)
        {
            return Number(standing.MailsMissing) + " of the " + Count(standing.Compared.InOutlook, "mail") + " to search in " + Quote(standing.Compared.Mailbox.Name)
                + (standing.MailsMissing == 1 ? " is" : " are");
        }

        internal static string Waiting(WindowsSearchReading reading)
        {
            return Count(reading.Waiting, "item") + (reading.Waiting == 1 ? " waits" : " wait");
        }

        /// <summary>What is the matter with Windows Search, without a full stop.</summary>
        internal static string ServiceState(SearchJudgement judged)
        {
            if (!judged.Reading.Running)
            {
                return "The Windows Search service " + (judged.Reading.Disabled ? "is disabled on this PC, and does not run" : "does not run");
            }

            switch (judged.Windows)
            {
                case WindowsSearchCondition.NoAnswer:
                    return "Windows Search does not answer (" + (judged.Reading.Error ?? "no reason given").TrimEnd('.', ' ') + ")";
                case WindowsSearchCondition.Stuck:
                    return "Windows Search stopped moving " + Minutes(judged.Standstill) + " ago while " + Waiting(judged.Reading)
                        + (judged.Reading.Disabled ? ", and its service is disabled on this PC" : string.Empty);
                default:
                    return judged.Reading.PausedBecause == null ? "Windows Search is shutting down" : "Windows Search is paused because " + judged.Reading.PausedBecause;
            }
        }

        /// <summary>How long nothing has moved, and from when on the next refusal calls that stuck.</summary>
        private static string? StandingStill(SearchJudgement judged)
        {
            string? soFar = judged.Standstill < TimeSpan.FromMinutes(1) ? null : "Nothing has moved for " + Minutes(judged.Standstill) + ".";
            return judged.Reading.PausedBecause != null
                ? soFar
                : Join(soFar, "If nothing moves for " + Minutes(WindowsSearchWatch.StuckAfter) + ", the next refusal says that it is stuck.");
        }

        /// <summary>The mails by subject and day, the first <see cref="MailsNamed"/> of them.</summary>
        internal static string Named(IReadOnlyList<MissingMailView> mails)
        {
            string named = string.Join("; ", mails.Take(MailsNamed).Select(m =>
                (string.IsNullOrWhiteSpace(m.Subject) ? "a mail without a subject" : QuoteSubject(m.Subject!))
                + (m.ReceivedUtc == null ? string.Empty : " of " + m.ReceivedUtc.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))));
            return mails.Count <= MailsNamed ? named : named + "; and " + Number(mails.Count - MailsNamed) + " more";
        }

        /// <summary>
        /// A subject between quotes in a sentence. Whoever sent the mail chose it, so it can neither end its quote nor start a line,
        /// and what is longer than <see cref="SubjectChars"/> is cut. The answer's <c>mails</c> has it whole.
        /// </summary>
        internal static string QuoteSubject(string subject)
        {
            char[] chars = subject.Select((c, at) => char.IsControl(c) || c == '\u2028' || c == '\u2029' || (c == '\'' && !InsideAWord(subject, at)) ? ' ' : c).ToArray();
            string line = string.Join(" ", new string(chars).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries));
            return Quote(line.Length <= SubjectChars ? line : TextCut.Start(line, SubjectChars - 3) + "...");
        }

        private static bool InsideAWord(string text, int at)
        {
            return at > 0 && at < text.Length - 1 && char.IsLetterOrDigit(text[at - 1]) && char.IsLetterOrDigit(text[at + 1]);
        }

        private static IReadOnlyList<string>? OtherNames(IEnumerable<string> names, string first)
        {
            List<string> others = names
                .Where(n => !string.Equals(n, first, StringComparison.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            return others.Count == 0 ? null : others;
        }

        private static SearchRefusedException Refuse(SearchRefusal refusal, string what, string? help, string? works)
        {
            refusal.What = what;
            string? also = refusal.AlsoNotComplete == null ? null : "Not complete either: " + string.Join(", ", refusal.AlsoNotComplete.Select(Quote)) + ".";
            return new SearchRefusedException(refusal, Opening + Join(what, WhenToSearchAgain(refusal), help, also, works));
        }

        /// <summary>The sentence for <see cref="SearchRefusal.TimeHelps"/>, with no time, because none is known; null where searching again does not help by itself.</summary>
        internal static string? WhenToSearchAgain(SearchRefusal refusal)
        {
            return refusal.TimeHelps ? Later : null;
        }

        internal static string Join(params string?[] sentences)
        {
            return string.Join(" ", sentences.Where(s => !string.IsNullOrEmpty(s)));
        }

        internal static string Sentence(string text)
        {
            string trimmed = text.Trim();
            return trimmed.EndsWith(".", StringComparison.Ordinal) ? trimmed : trimmed + ".";
        }

        internal static string Quote(string name)
        {
            return "'" + name + "'";
        }

        private static string Number(long number)
        {
            return number.ToString("N0", CultureInfo.InvariantCulture);
        }

        private static string Them(long mails) => mails == 1 ? "it" : "them";

        internal static string Count(long number, string unit)
        {
            return Number(number) + " " + unit + (number == 1 ? string.Empty : "s");
        }

        /// <summary>A moment as a sentence names it, to the minute.</summary>
        private static string Minute(DateTime momentUtc)
        {
            return momentUtc.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture) + " UTC";
        }

        private static string Minutes(TimeSpan time)
        {
            return Count((long)Math.Max(1, Math.Round(time.TotalMinutes)), "minute");
        }
    }
}
