using System;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>
    /// Sets an Exchange account to keep all its mail on this PC. It writes the account's own offline period and nothing else:
    /// Outlook takes that over at its next start, which is the user's to do.
    /// </summary>
    internal sealed class KeepAllMail : ISearchFix
    {
        /// <summary>Not known, and said wherever the repair is spoken of: it was measured that Outlook takes the setting over, not what it then does.</summary>
        internal const string NotMeasured =
            "Whether Outlook really downloads the older mail after this change was never measured.";

        private const string AfterTheRestart =
            "Until Outlook has been restarted, searches in this mailbox still refuse. After that Outlook downloads the older mail from the server, which can take hours "
            + "and a lot of disk space. " + NotMeasured + " Outlook does not say when it is done, so in those hours a search can miss older mail without saying so.";

        private readonly MailService _mail;
        private readonly IProfileSectionRegistry _profile;
        private readonly IOfflinePeriodChanges _changes;

        internal KeepAllMail(MailService mail, IProfileSectionRegistry profile, IOfflinePeriodChanges changes)
        {
            _mail = mail;
            _profile = profile;
            _changes = changes;
        }

        public string Name => SearchFixNames.KeepAllMail;

        public SearchFixPlan Plan(SearchFixRequest request)
        {
            ComStoreDetail store = _mail.MailboxToRepair(request.StoreId);
            string name = SearchRefusalTexts.Quote(store.DisplayName);
            SearchStanding standing = _mail.LookAt(new SearchCheckScope { StoreEntryId = store.StoreId, ObstaclesFirst = true });
            MailboxStanding? mailbox = standing.Mailboxes.FirstOrDefault();
            if (mailbox?.Remedy?.Fix != Name)
            {
                throw SearchFixTexts.DoesNotFit(standing, name);
            }

            AddressOf(store, name);
            if (_mail.ReadOfflinePeriods()?.SetByPolicy == true)
            {
                throw NotDone(
                    store,
                    "setByPolicy",
                    "Nothing was changed: a policy on this PC sets how much mail Outlook keeps, for every account, so the setting of " + name + " itself does nothing. "
                    + "An organization sets such a policy, and an earlier version of OutlookAI did. Whoever manages this PC can change it.");
            }

            if (mailbox.Compared.Mailbox.Obstacles.Contains(MailboxObstacle.HeadersOnly))
            {
                throw NotDone(
                    store,
                    "headersOnly",
                    "Nothing was changed: " + MailboxReadiness.Describe(MailboxObstacle.HeadersOnly, store.DisplayName) + " That has to change first, or the older mail comes without its text too. "
                    + SearchRefusalTexts.ForObstacle(MailboxObstacle.HeadersOnly, working: false));
            }

            return new SearchFixPlan
            {
                Target = MailService.StoreIdOf(store) ?? store.StoreId,
                State = mailbox.Remedy.Reason,
                WhatHappens = "The account of " + name + " would be set to keep all its mail on this PC, and not only the mail of the last months. Nothing else is changed. "
                    + "The user then has to restart Outlook. " + AfterTheRestart,
            };
        }

        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            ComStoreDetail store = _mail.MailboxToRepair(request.StoreId);
            string name = SearchRefusalTexts.Quote(store.DisplayName);
            string address = AddressOf(store, name);
            try
            {
                _changes.Note(address);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                throw NotDone(
                    store,
                    "notNoted",
                    "Nothing was changed: OutlookAI could not note that Outlook has to be restarted after it (" + ex.Message.TrimEnd('.', ' ') + "), and without that note searches would answer "
                    + "while the older mail is still missing. " + ByHand);
            }

            AccountOfflinePeriodResult written = AccountOfflinePeriodWriter.Write(_profile, address, OfflinePeriods.All.Months, OfflinePeriods.All.Days);
            switch (written.Outcome)
            {
                case AccountOfflinePeriodOutcome.Written:
                case AccountOfflinePeriodOutcome.AlreadySet:
                    return Outcome("done", "The account of " + name + " is set to keep all its mail on this PC" + Before(written) + ". The user has to restart Outlook now. " + AfterTheRestart);
                case AccountOfflinePeriodOutcome.HalfWritten:
                case AccountOfflinePeriodOutcome.ReadBackMismatch:
                    return Outcome("partly_done", written.Message + " The user should look at the setting in Outlook: " + ByHand);
                default:
                    throw NotDone(store, "notWritten", written.Message + " " + ByHand);
            }
        }

        private const string ByHand = "By hand: " + CachedModeSettings.KeepAllMailSteps;

        private SearchFixOutcome Outcome(string status, string message)
        {
            return new SearchFixOutcome
            {
                Fix = Name,
                Status = status,
                Message = message,
                Advice = new[] { "Do not restart Outlook yourself: tell the user to do it, because it closes the windows they have open." },
            };
        }

        private static string Before(AccountOfflinePeriodResult written)
        {
            string? label = written.Outcome == AccountOfflinePeriodOutcome.Written && written.MonthsBefore.HasValue
                ? AccountOfflinePeriodWriter.LabelOf(written.MonthsBefore.Value, written.DaysBefore ?? 0)
                : null;
            return label == null ? string.Empty : " (it was " + label + ")";
        }

        /// <summary>The address of the account this mailbox belongs to. A shared mailbox has none: it follows the account that opened it.</summary>
        private string AddressOf(ComStoreDetail store, string name)
        {
            ComAccountConnection? account = _mail.AccountOf(store);
            if (account == null)
            {
                throw NotDone(
                    store,
                    "sharedMailbox",
                    "Nothing was changed: " + name + " is a shared mailbox, which has no setting of its own. How much of it Outlook keeps goes by the account that opened it. In OutlookAI "
                    + "Settings the user can set " + SearchRefusalTexts.Quote(CachedModeSettings.Setting(CachedModeSettings.DisableSyncSliderForSharedMailbox).Caption)
                    + " to On, and then restart Outlook.");
            }

            return string.IsNullOrWhiteSpace(account.SmtpAddress)
                ? throw NotDone(store, "accountUnknown", "Nothing was changed: Outlook did not give the address of the account of " + name + ", by which its setting is found. " + ByHand)
                : account.SmtpAddress!;
        }

        private static SearchFixRefusedException NotDone(ComStoreDetail store, string reason, string message)
        {
            SearchFixOffer? instead = SearchFixTexts.LeavingOutInstead(MailService.StoreIdOf(store));
            return new SearchFixRefusedException(reason, SearchRefusalTexts.Join(message, instead == null ? null : SearchFixTexts.AskFirst), instead);
        }
    }
}
