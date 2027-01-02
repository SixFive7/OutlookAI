// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>
    /// Leaves a mailbox that cannot be searched out of searches after the user's yes, and takes it back. Only one that
    /// nothing else helps is left out: a mailbox that needs time or a repair the user has not refused is not given up.
    /// It changes OutlookAI's own list (<see cref="ILeftOutMailboxes"/>) and nothing in the mailbox.
    /// </summary>
    internal sealed class LeaveMailboxOut : ISearchFix
    {
        /// <summary>Refused: a search finds every mail of it. The other words are <see cref="SearchRemedies"/>' reasons.</summary>
        internal const string CanBeSearchedReason = "canBeSearched";

        /// <summary>Refused: it is on the list.</summary>
        internal const string AlreadyLeftOutReason = "alreadyLeftOut";

        /// <summary>Refused: it is to be taken back and is not on the list.</summary>
        internal const string NotLeftOutReason = "notLeftOut";

        private readonly MailService _service;

        internal LeaveMailboxOut(MailService service)
        {
            _service = service ?? throw new ArgumentNullException(nameof(service));
        }

        /// <inheritdoc/>
        public string Name => SearchFixNames.LeaveMailboxOut;

        /// <inheritdoc/>
        public SearchFixPlan Plan(SearchFixRequest request)
        {
            ComStoreDetail store = _service.MailboxToLeaveOut(request.StoreId);
            string name = SearchRefusalTexts.Quote(store.DisplayName);
            LeftOutMailbox? mark = _service.LeftOut.Read().Of(store.StoreId);
            if (request.Undo)
            {
                return mark == null
                    ? throw new SearchFixRefusedException(NotLeftOutReason, name + " is not left out of searches, so there is nothing to take back.")
                    : new SearchFixPlan
                    {
                        Target = MailService.StoreIdOf(store)!,
                        WhatHappens = name + " would take part in searches again.",
                        NeedsYes = false,
                    };
            }

            if (mark != null)
            {
                throw new SearchFixRefusedException(
                    AlreadyLeftOutReason,
                    name + " is left out of searches already, since " + mark.SinceUtc.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + ", because "
                    + LeftOutTexts.Why(mark.Reason) + ". " + LeftOutTexts.BackByItself + ".");
            }

            MailboxStanding standing = OneToLeaveOut(store, name, request.OtherFixRefused);
            string reason = standing.Remedy!.Reason;

            // The mailbox's own number of mails is no part of the state: a mail that comes in would undo the user's yes.
            string missing = standing.Verdict == SearchVerdict.UnreadableMails ? standing.MailsMissing.ToString(CultureInfo.InvariantCulture) : string.Empty;

            // What was compared is all of it only where every folder was read.
            MailboxVerdict compared = standing.Compared;
            long? mails = compared.Folders.Count > 0 && compared.Mailbox.FoldersNotReadBecause == null ? compared.InOutlook : _service.CountMails(store);
            return new SearchFixPlan
            {
                Target = MailService.StoreIdOf(store)!,
                State = reason + "|" + missing,
                WhatHappens = name + " would be left out of searches, because " + LeftOutTexts.Why(reason) + ". "
                    + (mails == null ? "How many mails it holds could not be read" : "Outlook counts " + SearchRefusalTexts.Count(mails.Value, "mail") + " in it")
                    + ". Every answer would then name " + name + " as not searched. " + LeftOutTexts.BackByItself + ", and the "
                    + "user can take it back sooner in OutlookAI Settings. Nothing in the mailbox changes.",
            };
        }

        /// <inheritdoc/>
        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            ComStoreDetail store = _service.MailboxToLeaveOut(plan.Target);
            string name = SearchRefusalTexts.Quote(store.DisplayName);
            return request.Undo ? TakeBack(store, name) : LeaveOut(store, name, plan.State.Split('|')[0]);
        }

        private SearchFixOutcome LeaveOut(ComStoreDetail store, string name, string reason)
        {
            try
            {
                _service.LeftOut.LeaveOut(new LeftOutMailbox
                {
                    StoreEntryId = store.StoreId,
                    Name = store.DisplayName,
                    Reason = reason,
                    SinceUtc = DateTime.UtcNow,
                });
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                throw new OperationOutcomeException(
                    MutationOutcome.Unchanged, name + " was not left out of searches: OutlookAI's list of them could not be written (" + ex.Message + ").", ex);
            }

            return new SearchFixOutcome
            {
                Fix = Name,
                Status = "done",
                Message = name + " is left out of searches from now on, because " + LeftOutTexts.Why(reason) + ". " + LeftOutTexts.BackByItself + ".",
                Advice = new[]
                {
                    "Do the search again. It names " + name + " in notSearched: say so with the result.",
                    "To take the mailbox back sooner: " + SearchFixNames.Tool + " with fix=" + Name + ", this store_id and undo=true.",
                },
            };
        }

        private SearchFixOutcome TakeBack(ComStoreDetail store, string name)
        {
            if (!_service.LeftOut.TakeBackNow(store.StoreId))
            {
                throw new OperationOutcomeException(
                    MutationOutcome.Unchanged, name + " is still left out of searches: OutlookAI's list of them could not be changed.");
            }

            return new SearchFixOutcome
            {
                Fix = Name,
                Status = "done",
                Message = name + " takes part in searches again. When it still cannot be searched, the next search says so.",
            };
        }

        /// <summary>The mailbox as it is now, when it may be left out; what helps instead when it may not.</summary>
        private MailboxStanding OneToLeaveOut(ComStoreDetail store, string name, bool otherFixRefused)
        {
            SearchStanding standing = _service.LookAt(new SearchCheckScope { StoreEntryId = store.StoreId, Looks = MailByMail.Whole });
            MailboxStanding? mailbox = standing.Mailboxes.FirstOrDefault();
            if (mailbox?.CanAnswer == true)
            {
                throw new SearchFixRefusedException(
                    CanBeSearchedReason, name + " was not left out of searches, because it can be searched: the index holds every mail Outlook has in it.");
            }

            LeavingOut may = mailbox?.Remedy!.LeavingOut ?? LeavingOut.Never;
            if (may == LeavingOut.AtOnce || (may == LeavingOut.WhenTheRepairIsRefused && otherFixRefused))
            {
                return mailbox!;
            }

            SearchRefusal wrong = SearchRefusalTexts.Of(standing).Refusal;
            string? repair = wrong.Repair == null
                ? null
                : "What can help is " + SearchFixNames.Tool + " with fix=" + wrong.Repair.Arguments["fix"] + ": ask the user about that first.";
            throw new SearchFixRefusedException(
                wrong.Reason,
                SearchRefusalTexts.Join(
                    name + " was not left out of searches: that is only for a mailbox that neither time nor a repair helps.",
                    Capitalised(wrong.What),
                    SearchRefusalTexts.WhenToSearchAgain(wrong),
                    repair,
                    may == LeavingOut.WhenTheRepairIsRefused
                        ? "Only when the user says no to that, or it cannot be done, call this again with other_fix_refused=true."
                        : null),
                wrong.Repair)
            {
                Waits = wrong.Waits,
            };
        }

        /// <summary>A refusal goes on after a colon there, and starts a sentence here.</summary>
        private static string Capitalised(string text) => text.Length == 0 ? text : char.ToUpperInvariant(text[0]) + text.Substring(1);
    }
}
