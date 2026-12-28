using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Everything a refused search says (question 260). A text says that no answer is given because mail could be missing,
    /// what is wrong, what can be done and what still works, in words an agent can pass on to the user as they stand; the
    /// refusal beside it carries the same as fields. Pure.
    /// </summary>
    internal static class SearchRefusalTexts
    {
        /// <summary>The refusal's reason where <see cref="SearchRemedies"/> has none, because it is not about the state of a mailbox.</summary>
        internal const string IndexChangingReason = "indexChanging";

        /// <summary>See <see cref="IndexChangingReason"/>: new mail whose text was not read whole.</summary>
        internal const string NewMailNotReadReason = "newMailNotRead";

        /// <summary>See <see cref="IndexChangingReason"/>: Outlook did not answer.</summary>
        internal const string OutlookDoesNotAnswerReason = "outlookDoesNotAnswer";

        /// <summary>See <see cref="IndexChangingReason"/>: the user left the mailbox out.</summary>
        internal const string LeftOutReason = "leftOut";

        /// <summary>See <see cref="IndexChangingReason"/>: a search in <see cref="NotSearchableFolder"/>.</summary>
        internal const string NotSearchableFolderReason = "notSearchableFolder";

        /// <summary>See <see cref="IndexChangingReason"/>: more entries than one search goes through.</summary>
        internal const string TooManyToSiftReason = "tooManyToSift";

        /// <summary>Most unreadable mails a refusal names; it says how many there are.</summary>
        internal const int MailsNamed = 10;

        /// <summary>Windows Search has a change in Outlook within some 20 seconds (Docs/magic-numbers.md).</summary>
        internal const int SoonSeconds = 20;

        /// <summary>For what takes Windows Search minutes to hours.</summary>
        internal const int LaterSeconds = 300;

        /// <summary>For an index that changed between two looks, a fraction of a second apart.</summary>
        internal const int ChangingSeconds = 10;

        /// <summary>Up to so many missing mails count as just come in, more as an index that is being built.</summary>
        private const int FewMails = 50;

        private const string Opening = "No answer, because mail could be missing from it: ";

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

        /// <summary>The index gave other numbers after the search than before it, each time it was tried.</summary>
        internal static SearchRefusedException IndexChanging()
        {
            return Refuse(
                new SearchRefusal { Reason = IndexChangingReason, AskAgainInSeconds = ChangingSeconds },
                "the index changed while it was searched, because Windows Search is taking mail in or out at this moment.",
                null,
                OtherPlacesWork);
        }

        /// <summary>
        /// Mail the index does not hold yet was read from Outlook, but not whole, and it does not match as far as it was read.
        /// </summary>
        internal static SearchRefusedException NewMailNotRead(string store, string? storeId, string? folder, string? folderId, int mails)
        {
            return Refuse(
                new SearchRefusal
                {
                    Reason = NewMailNotReadReason, Store = store, StoreId = storeId, Folder = folder, FolderId = folderId, AskAgainInSeconds = SoonSeconds,
                },
                Count(mails, "mail") + " in " + (folder == null ? Quote(store) : Quote(folder) + " of " + Quote(store)) + (mails == 1 ? " is" : " are")
                    + " not in the index yet, and could not be read whole without it.",
                null,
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
                    + " after the user's yes: " + InWords(first.Reason) + ". It still cannot be searched.",
                "It takes part again by itself as soon as it can be searched. The user can take it back sooner in OutlookAI Settings, or with "
                    + SearchFixNames.Tool + " (fix=" + SearchFixNames.LeaveMailboxOut + ", undo=true); a search then says what is wrong now.",
                OtherPlacesWork);
        }

        /// <summary>A search in the folder that takes the mails Windows Search cannot read.</summary>
        internal static SearchRefusedException NotSearchable(string store, string? storeId, string folder, string? folderId)
        {
            return Refuse(
                new SearchRefusal { Reason = NotSearchableFolderReason, Store = store, StoreId = storeId, Folder = folder, FolderId = folderId },
                Quote(folder) + " of " + Quote(store) + " holds the mails Windows Search cannot read, so no search finds anything in it.",
                "goto_folder shows the folder in Outlook, and move_mail moves a mail back.",
                OtherPlacesWork);
        }

        /// <summary>The index gave as many entries as one search goes through, and most of them were no hits; or it broke off.</summary>
        internal static SearchRefusedException NotAllSifted(bool tooMany)
        {
            return tooMany
                ? Refuse(
                    new SearchRefusal { Reason = TooManyToSiftReason },
                    "the index gave more entries that match the words than one search goes through, and too many of them are not hits.",
                    "Ask for less: name a folder (folder_id) or a mailbox (store_id), a period (after, before), or more words.",
                    null)
                : Refuse(
                    new SearchRefusal { Reason = IndexChangingReason, AskAgainInSeconds = ChangingSeconds },
                    "the index answered only part of the search.",
                    null,
                    OtherPlacesWork);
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

        /// <summary>What an answer says when new mail with attachments was read from Outlook and not from the index.</summary>
        internal static string AttachmentTextNotSearched(int mails)
        {
            return "The text inside the attachments of " + Count(mails, "mail") + " that came in just now was not searched. Windows Search has "
                + (mails == 1 ? "it" : "them") + " in about " + Seconds(SoonSeconds) + ".";
        }

        /// <summary>What an answer says of hits that wait to be sent.</summary>
        internal const string WaitingInTheOutbox =
            "A hit in the Outbox has not been sent yet. Do not read, open or move it: a program that touches it can stop it from being sent.";

        /// <summary>How many mails searches leave out in a mailbox's <see cref="NotSearchableFolder"/>.</summary>
        internal static string StandingApart(string mailbox, long mails)
        {
            return Count(mails, "mail") + (mails == 1 ? " stands" : " stand") + " in the folder " + Quote(NotSearchableFolder.Name) + " of " + Quote(mailbox)
                + ", which searches leave out: Windows Search cannot read " + (mails == 1 ? "it." : "them.");
        }

        /// <summary>A <see cref="SearchRemedies"/> reason as a clause; another word stays as it is.</summary>
        internal static string InWords(string reason)
        {
            switch (reason)
            {
                case "notOpened":
                    return "Outlook did not open it";
                case "notKeptOnThisPc":
                    return "it is not kept on this PC";
                case "keptOnlyPartly":
                    return "only a part of it is kept on this PC";
                case "headersOnly":
                    return "Outlook downloads only its headers";
                case "leftOutOfWindowsSearch":
                    return "Windows Search is set to leave it out";
                case "sharesItsIndexStore":
                    return "the index cannot tell its mail from another mailbox's";
                case "sharedNotInTheIndex":
                case "notInTheIndex":
                    return "the index holds nothing of it";
                case "indexedAtAnotherPlace":
                    return "the index holds it at another place";
                case "unreadableMails":
                    return "Windows Search cannot read some of its mails";
                default:
                    return reason;
            }
        }

        private static SearchRefusedException OfFailure(SearchJudgement judged)
        {
            Exception failure = judged.Failure!;
            string why = Sentence(failure.Message.Length == 0 ? failure.GetType().Name : failure.Message);
            if (judged.FailedStep!.IndexOf("Outlook", StringComparison.Ordinal) >= 0 || failure is OutlookUnavailableException || failure is TimeoutException)
            {
                return Refuse(
                    new SearchRefusal
                    {
                        Reason = OutlookDoesNotAnswerReason,

                        // An Outlook that does not run and does not start is not helped by asking again.
                        AskAgainInSeconds = (failure as IRetryAfter)?.RetryAfterSeconds ?? (failure is OutlookUnavailableException ? (int?)null : SoonSeconds),
                    },
                    "Outlook could not be asked, so nothing shows that the index holds every mail. " + why,
                    "outlook_health says more about Outlook.",
                    null);
            }

            if (judged.Windows == WindowsSearchCondition.NoAnswer || judged.Windows == WindowsSearchCondition.Stuck)
            {
                SearchRemedy remedy = SearchRemedies.For(SearchVerdict.Stopped, null, judged.Windows)!;
                return Refuse(
                    new SearchRefusal { Reason = remedy.Reason, Repair = new SearchFixOffer(remedy.Fix!) },
                    ServiceState(judged) + ".",
                    RestartHelp,
                    WithoutTheIndexWorks);
            }

            return Refuse(
                new SearchRefusal { Reason = "notChecked", AskAgainInSeconds = SoonSeconds },
                judged.FailedStep + " did not come. " + why,
                "outlook_health says more.",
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
                AlsoNotComplete = OtherNames(cannot.Select(m => m.Compared.Mailbox.Name), mailbox.Name),
            };
            string what;
            string? help = null;
            string works = OtherPlacesWork;
            switch (worst.Verdict)
            {
                case SearchVerdict.Behind when judged.Windows == WindowsSearchCondition.Done:
                    AboutFolder(refusal, worst);
                    refusal.AskAgainInSeconds = Math.Max(5, Math.Min(SoonSeconds, (int)Math.Ceiling((DifferenceWatch.AnnouncementTime - folder!.Stood).TotalSeconds)));
                    what = "mail in " + Quote(folder.Path) + " of " + Quote(mailbox.Name) + " has just changed, and Windows Search has not taken that in yet.";
                    break;
                case SearchVerdict.Behind:
                    AboutMailbox(refusal, worst);
                    refusal.AskAgainInSeconds = worst.MailsMissing <= FewMails ? SoonSeconds : LaterSeconds;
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
                    what = "Windows Search cannot read " + Count(mails.Count, "mail") + " in " + Quote(folder!.Path) + " of " + Quote(mailbox.Name)
                        + ", so no search finds " + (mails.Count == 1 ? "it" : "them") + ", Outlook's own included: " + Named(mails) + ".";
                    help = remedy.Fix == null
                        ? "No repair moves " + (mails.Count == 1 ? "it" : "them") + ", because the folder is Drafts or the Outbox, or Outlook does not say which folders those are: "
                            + "a mail moved out of the Outbox is never sent. In Outlook the user can send or delete " + (mails.Count == 1 ? "it." : "them.")
                        : (mails.Count == 1 ? "It" : "They") + " can be moved to the folder " + Quote(NotSearchableFolder.Name)
                        + " at the top of the same mailbox, which searches leave out. Nothing is deleted, and a move back is always possible. " + AskFirst("repair");
                    break;
                case SearchVerdict.Stopped:
                    AboutMailbox(refusal, worst);
                    refusal.Repair = remedy.Fix == null ? null : new SearchFixOffer(remedy.Fix);
                    what = ServiceState(judged) + ". " + MissingOf(worst) + " missing from the index.";
                    help = remedy.Fix == null ? "It does not go on by itself: what stops it is for the user to take away." : RestartHelp;
                    works = WithoutTheIndexWorks;
                    break;
                default:
                    MailboxObstacle? obstacle = mailbox.Obstacles.Count == 0 ? (MailboxObstacle?)null : mailbox.Obstacles[0];
                    bool working = judged.Windows == WindowsSearchCondition.Working;

                    // Outlook gave its number, and the index has more folders than one count goes through.
                    bool tooManyFolders = obstacle == null && folder?.InOutlook != null;
                    refusal.AskAgainInSeconds = tooManyFolders ? null : AskAgainFor(obstacle, working);
                    refusal.Repair = remedy.Fix == null ? null : new SearchFixOffer(remedy.Fix, mailbox.StoreId);
                    what = obstacle == null
                        ? (tooManyFolders
                            ? "the index has more folders than one search can count, so nothing shows that it holds every mail of " + Quote(mailbox.Name) + "."
                            : "Outlook did not give its number of mails for every folder of " + Quote(mailbox.Name) + ".")
                        : MailboxReadiness.Describe(obstacle.Value, mailbox.Name, mailbox.FoldersNotReadBecause);
                    help = Join(
                        obstacle == MailboxObstacle.NotInTheIndex || obstacle == MailboxObstacle.IndexedAtAnotherPlace
                            ? (working ? "Windows Search is working and has not come to it: " + Waiting(judged.Reading) + "." : "Windows Search has nothing more to do, so that does not change by itself.")
                            : null,
                        obstacle == null ? "outlook_health says more." : refusal.ByHand = ForObstacle(obstacle.Value, working),
                        remedy.Fix == null ? null : AskFirst("repair"));
                    break;
            }

            return Refuse(refusal, what, Join(help, OfferLeavingOut(refusal, remedy)), works);
        }

        /// <summary>What a person can do about an obstacle, by hand where nothing here does it.</summary>
        internal static string? ForObstacle(MailboxObstacle obstacle, bool working)
        {
            switch (obstacle)
            {
                case MailboxObstacle.NotOpened:
                    return "Outlook itself says why when the mailbox is opened there; outlook_health says more.";
                case MailboxObstacle.NotKeptOnThisPc:
                    return "Cached Exchange Mode is off for the account. With \"Use Cached Exchange Mode\" on, in Outlook's File > Account Settings, Outlook keeps "
                        + "the mailbox on this PC after a restart, and Windows Search then takes it in, which can take hours.";
                case MailboxObstacle.KeptOnlyPartly:
                    return "After the change and a restart Outlook downloads the rest, which can take hours. By hand: " + CachedModeSettings.KeepAllMailSteps;
                case MailboxObstacle.OutlookNotRestarted:
                    return "The user has to restart Outlook. It then downloads the rest, which can take hours, and it does not say when it is done.";
                case MailboxObstacle.HeadersOnly:
                    return "In Outlook, Send/Receive > Download Preferences > Download Full Items changes that.";
                case MailboxObstacle.LeftOutOfWindowsSearch:
                    return "Indexing Options, in the Windows Control Panel, shows what Windows Search takes in: Microsoft Outlook has to be ticked there.";
                case MailboxObstacle.SharesItsIndexStore:
                    return "Two data files of one name do that, and so does the old copy that stays in the index when Outlook makes a data file anew. Another name "
                        + "in Outlook for one of the two helps in the first case. In the second a rebuild of the index does (Indexing Options, Advanced), which takes hours.";
                case MailboxObstacle.SharedNotInTheIndex:
                    return "For a shared mailbox, \"Download shared folders\" in the account's settings in Outlook keeps it on this PC. An Online Archive always stays on the server.";
                case MailboxObstacle.NotInTheIndex:
                case MailboxObstacle.IndexedAtAnotherPlace:
                    return working ? "The first hours after an account or a data file was added are like that." : null;
                case MailboxObstacle.NotConnected:
                    return "The PC needs a connection, and \"Work Offline\" in Outlook's Send/Receive tab has to be off. Then search again.";
                default:
                    return "If it stays like this, outlook_health says more.";
            }
        }

        private static int? AskAgainFor(MailboxObstacle? obstacle, bool working)
        {
            switch (obstacle)
            {
                case null:
                case MailboxObstacle.FoldersNotAllRead:
                case MailboxObstacle.OfflinePeriodUnknown:
                case MailboxObstacle.ConnectionUnknown:
                case MailboxObstacle.WindowsSearchScopeUnknown:
                    return SoonSeconds;
                case MailboxObstacle.NotInTheIndex:
                case MailboxObstacle.IndexedAtAnotherPlace:
                    return working ? LaterSeconds : (int?)null;
                default:
                    return null;
            }
        }

        private static readonly string RestartHelp =
            "Restarting the Windows Search service cured that before. It harms no mail, and Windows asks for administrator rights. " + AskFirst("repair");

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
                + "every answer then names it as not searched, and it takes part again by itself once it can be searched. " + AskFirst("leaveOut");
        }

        private static void AboutFolder(SearchRefusal refusal, MailboxStanding standing)
        {
            FolderVerdict folder = standing.Folder!;
            refusal.Folder = folder.Path;
            refusal.FolderId = folder.FolderEntryIds.Select(id => OutlookIds.FolderIdFromEntryId(id) ?? id).FirstOrDefault();
            refusal.InOutlook = folder.InOutlook;
            refusal.InIndex = folder.InOutlook - standing.FolderMissing;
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
            switch (judged.Windows)
            {
                case WindowsSearchCondition.NoAnswer:
                    return "Windows Search does not answer (" + (judged.Reading.Error ?? "no reason given").TrimEnd('.', ' ') + ")";
                case WindowsSearchCondition.Stuck:
                    return "Windows Search stopped moving " + Minutes(judged.Standstill) + " ago while " + Waiting(judged.Reading);
                default:
                    return judged.Reading.PausedBecause == null ? "Windows Search is shutting down" : "Windows Search is paused because " + judged.Reading.PausedBecause;
            }
        }

        /// <summary>How long nothing has moved, and from when on the next refusal calls that stuck.</summary>
        private static string? StandingStill(SearchJudgement judged)
        {
            string? soFar = judged.Standstill < TimeSpan.FromMinutes(1) ? null : "Nothing has moved for " + Minutes(judged.Standstill) + ".";
            return judged.Reading.Patience == null || judged.Reading.PausedBecause != null
                ? soFar
                : Join(soFar, "If nothing moves for " + Minutes(judged.Reading.Patience.Value) + ", the next refusal says that it is stuck.");
        }

        /// <summary>The mails by subject and day, the first <see cref="MailsNamed"/> of them.</summary>
        internal static string Named(IReadOnlyList<MissingMailView> mails)
        {
            string named = string.Join("; ", mails.Take(MailsNamed).Select(m =>
                (string.IsNullOrWhiteSpace(m.Subject) ? "a mail without a subject" : Quote(m.Subject!))
                + (m.ReceivedUtc == null ? string.Empty : " of " + m.ReceivedUtc.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))));
            return mails.Count <= MailsNamed ? named : named + "; and " + Number(mails.Count - MailsNamed) + " more";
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
            string? again = refusal.AskAgainInSeconds == null ? null : "Search again in " + Seconds(refusal.AskAgainInSeconds.Value) + ".";
            return new SearchRefusedException(refusal, Opening + Join(what, again, help, also, works));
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

        internal static string Count(long number, string unit)
        {
            return Number(number) + " " + unit + (number == 1 ? string.Empty : "s");
        }

        private static string Minutes(TimeSpan time)
        {
            return Count((long)Math.Max(1, Math.Round(time.TotalMinutes)), "minute");
        }

        internal static string Seconds(int seconds)
        {
            return seconds < 120 ? Count(seconds, "second") : Minutes(TimeSpan.FromSeconds(seconds));
        }
    }
}
