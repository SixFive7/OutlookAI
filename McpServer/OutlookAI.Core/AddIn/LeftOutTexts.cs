// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What a person reads about a mailbox left out of searches (question 270): the mail server's answers and OutlookAI
    /// Settings say it in the same words. Pure.
    /// </summary>
    public static class LeftOutTexts
    {
        /// <summary>When it ends. Not as soon as it can be searched in part: while Outlook may still be fetching its older mail it stays out.</summary>
        public const string BackByItself = "It takes part again by itself as soon as all its mail can be searched";

        /// <summary>
        /// Why a mailbox cannot be searched, as a clause, for a refusal's reason word (<c>SearchRemedies</c>): every reason a
        /// mailbox can be left out for has one. Another word stays as it is.
        /// </summary>
        public static string Why(string reason)
        {
            switch (reason)
            {
                case "notOpened":
                    return "Outlook did not open it";
                case "notKeptOnThisPc":
                    return "it is not kept on this PC";
                case "keptOnlyPartly":
                    return "only a part of it is kept on this PC";
                case "noMailHereYet":
                    return "none of its mail is on this PC";
                case "headersOnly":
                    return "Outlook downloads only its headers";
                case "leftOutOfWindowsSearch":
                    return "Windows Search is set to leave it out";
                case "sharesItsIndexStore":
                    return "the index cannot tell its mail from another mailbox's";
                case "sharedNotInTheIndex":
                    return "the index holds nothing of it";
                case "notInTheIndex":
                    return "the index lacks most or all of its mail";
                case "indexedAtAnotherPlace":
                    return "the index holds it at another place";
                case "unreadableMails":
                    return "Windows Search cannot read some of its mails";
                default:
                    return reason;
            }
        }

        /// <summary>
        /// One mailbox's line in OutlookAI Settings: its name, why, and since which day in <paramref name="zone"/>, written the
        /// way <paramref name="culture"/> writes a date.
        /// </summary>
        public static string Line(LeftOutMailbox mailbox, TimeZoneInfo zone, CultureInfo culture)
        {
            if (mailbox == null)
            {
                throw new ArgumentNullException(nameof(mailbox));
            }

            DateTime since = TimeZoneInfo.ConvertTimeFromUtc(DateTime.SpecifyKind(mailbox.SinceUtc, DateTimeKind.Utc), zone);
            return mailbox.Name + ": " + Why(mailbox.Reason) + ". Left out since " + since.ToString("d", culture) + ".";
        }
    }
}
