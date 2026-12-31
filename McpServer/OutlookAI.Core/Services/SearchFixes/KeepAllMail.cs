// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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
        /// <summary>
        /// Said before the yes and after it. Measured three times with an Exchange account on 2026-12-29: without a restart nothing came in two minutes, and
        /// after it twelve mails of ten to three hundred days old were all here after 155 seconds in one run, and none of them by themselves after 45 and after
        /// 15 minutes in the others. Then their folder was shown in Outlook, and 11 seconds later all twelve were here.
        /// </summary>
        private const string AfterTheRestart =
            "Until Outlook has been restarted, every search that covers this mailbox still refuses. After that Outlook should fetch the older mail from the "
            + "server, which can take hours and a lot of disk space, but it does not always start on it by itself. As long as the server holds mail that is "
            + "not here yet, a search of this mailbox says how many mails that are and in which folder: Outlook fetches them when that folder is shown in it. Where the "
            + "server cannot be asked, every answer says for three days after the restart that older mail can still be missing from it.";

        private readonly MailService _mail;
        private readonly Func<string, IProfileSectionRegistry> _profileOf;

        /// <summary><paramref name="profileOf"/> gives the sections of the profile with this name.</summary>
        internal KeepAllMail(MailService mail, Func<string, IProfileSectionRegistry> profileOf)
        {
            _mail = mail;
            _profileOf = profileOf;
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

            (int? months, int? days) = _mail.ReadOfflinePeriods(_mail.RunningProfile())?.PeriodOf(AddressOf(store, name)) ?? (null, null);
            return new SearchFixPlan
            {
                Target = MailService.StoreIdOf(store) ?? store.StoreId,
                State = mailbox.Remedy.Reason + "|" + months + "|" + days,
                WhatHappens = "The account of " + name + " would be set to keep all its mail on this PC, and not only the mail of the last months. Nothing else is changed. "
                    + "The user then has to restart Outlook. " + AfterTheRestart,
            };
        }

        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            ComStoreDetail store = _mail.MailboxToRepair(request.StoreId);
            string name = SearchRefusalTexts.Quote(store.DisplayName);
            string address = AddressOf(store, name);
            string? running = _mail.RunningProfile();
            if (string.IsNullOrWhiteSpace(running))
            {
                throw NotDone(store, "profileUnknown", "Nothing was changed: Outlook did not say which profile it runs with, and the setting stands in that one. " + ByHand);
            }

            try
            {
                _mail.PeriodHistory().Note(address);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                throw NotDone(
                    store,
                    "notNoted",
                    "Nothing was changed: OutlookAI could not note that Outlook has to be restarted after it (" + ex.Message.TrimEnd('.', ' ') + "), and without that note searches would answer "
                    + "while the older mail is still missing. " + ByHand);
            }

            AccountCachedModeResult written = AccountCachedMode.Write(_profileOf(running!), address, OfflinePeriods.All, sharedFolders: null);
            return written.Outcome switch
            {
                AccountCachedModeOutcome.NotWritten => throw NotDone(store, "notWritten", written.Message + " " + ByHand),
                AccountCachedModeOutcome.PartlyWritten => Outcome("partly_done", written.Message + " The user should set it in Outlook instead. " + ByHand),
                _ => Outcome("done", "The account of " + name + " is set to keep all its mail on this PC" + Before(written) + ". The user has to restart Outlook now. " + SearchRefusalTexts.CanRunUnseen + " " + AfterTheRestart),
            };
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

        private static string Before(AccountCachedModeResult written)
        {
            string? label = written.Outcome == AccountCachedModeOutcome.Written ? written.Before?.Period?.Label : null;
            return label == null ? string.Empty : " (it was " + label + ")";
        }

        /// <summary>The address of the account this mailbox belongs to. A shared mailbox has none, and is not offered this repair.</summary>
        private string AddressOf(ComStoreDetail store, string name)
        {
            string? address = _mail.AccountOf(store)?.SmtpAddress;
            return string.IsNullOrWhiteSpace(address)
                ? throw NotDone(store, "accountUnknown", "Nothing was changed: Outlook did not give the address of the account of " + name + ", by which its setting is found. " + ByHand)
                : address!;
        }

        private static SearchFixRefusedException NotDone(ComStoreDetail store, string reason, string message)
        {
            SearchFixOffer? instead = SearchFixTexts.LeavingOutInstead(MailService.StoreIdOf(store));
            return new SearchFixRefusedException(reason, SearchRefusalTexts.Join(message, instead == null ? null : SearchFixTexts.AskFirst), instead);
        }
    }
}
