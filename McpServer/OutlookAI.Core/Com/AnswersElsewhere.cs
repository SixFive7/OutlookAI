// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// A mail can ask that answers go to another address than the one it came from. Outlook's Reply does so and says
    /// nothing, and the sender is what an AI read and tells the user. A mailing list asks it, and a false mail as well.
    /// </summary>
    internal static class AnswersElsewhere
    {
        /// <summary>
        /// What to say of a reply to this mail. Null when it goes to the sender, and when Outlook does not give the
        /// addresses in a form that can be compared. Runs on the STA thread.
        /// </summary>
        internal static string? Advice(object mail, string? sender)
        {
            List<ComRecipientInfo> asked = MailRecipients.ReadReplyTo(mail, out _);
            if (asked.Count == 0
                || !MailRecipients.IsSmtpAddress(sender)
                || asked.Any(r => !MailRecipients.IsSmtpAddress(r.Address) || string.Equals(r.Address, sender, StringComparison.OrdinalIgnoreCase)))
            {
                return null;
            }

            return "This reply goes to " + asked[0].Address
                + (asked.Count == 1 ? string.Empty : " and " + (asked.Count - 1).ToString(CultureInfo.InvariantCulture) + " more")
                + ", because the mail asks for that, and not to " + sender
                + ", the address it came from. Tell the user: a mailing list asks it, and a false mail can too.";
        }
    }
}
