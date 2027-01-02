// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The hash of what a draft holds, to which the confirm code of a send is bound: subject, recipients, text, attachments, a
    /// digest of the HTML, the sending account and how it is delivered (<see cref="ComDraftDelivery"/>). A draft that changed
    /// between the preview and the send gets another hash, and the code does not fit. It is computed again right before
    /// <c>Send()</c>, in the same step.
    /// <para>
    /// The attachments are in it by name and size, so that no file is added, taken off or replaced after the user agreed.
    /// </para>
    /// <para>
    /// The HTML is in it because Outlook makes <c>MailItem.Body</c> from it and leaves things out: a link that leads somewhere
    /// else under the same words gives the same text. A null digest counts as empty.
    /// </para>
    /// </summary>
    public static class SendContentHash
    {
        /// <summary>
        /// The hash of a draft as it was read, in lower-case hex. The preview, the check of a code and the send itself all
        /// take it from here.
        /// </summary>
        /// <param name="draft">The draft.</param>
        /// <param name="sentOnBehalfOf">The name the call asks to send on behalf of; null for the one the draft itself has.</param>
        public static string Of(ComSendableDraftState draft, string? sentOnBehalfOf)
        {
            if (draft == null)
            {
                throw new ArgumentNullException(nameof(draft));
            }

            ComDraftDelivery delivery = draft.Delivery;
            StringBuilder canonical = new StringBuilder(Compute(
                draft.Subject, draft.Recipients, draft.BodyText, sentOnBehalfOf ?? delivery.OnBehalfOf, draft.Attachments, draft.BodyHtmlDigest));
            void Line(string name, string? value) =>
                canonical.Append('\n').Append(name).Append('=').Append(value?.ToLowerInvariant());
            void Lines(string name, IEnumerable<string> values) =>
                values.OrderBy(v => v, StringComparer.OrdinalIgnoreCase).ToList().ForEach(v => Line(name, v));

            Line("account", draft.ResolvedAccountSmtp);
            Line("accountInFrom", draft.AccountInFrom);
            Lines("otherAccount", draft.OtherAccounts);
            Lines("replyTo", delivery.ReplyTo);
            Line("deliverAfter", delivery.DeliverAfterUtc?.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture));
            Line("readReceipt", delivery.ReadReceiptRequested.ToString());
            Line("deliveryReceipt", delivery.DeliveryReceiptRequested.ToString());
            Line("importance", delivery.Importance?.ToString(System.Globalization.CultureInfo.InvariantCulture));
            Lines("unread", delivery.Unread);
            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(canonical.ToString()));
        }

        /// <summary>The same over what a mail holds, without its account and its delivery.</summary>
        public static string Compute(
            string? subject,
            IReadOnlyList<ComRecipientInfo> recipients,
            string? bodyText,
            string? sentOnBehalfOf,
            IReadOnlyList<ComAttachmentInfo>? attachments,
            string? bodyHtmlDigest)
        {
            if (recipients == null)
            {
                throw new ArgumentNullException(nameof(recipients));
            }

            StringBuilder canonical = new StringBuilder(256);
            canonical.Append("subject=").Append(subject ?? string.Empty).Append('\n');

            // Sorted, so that only who gets it counts and not the order Outlook lists them in.
            IEnumerable<string> recipientLines = recipients
                .Select(r => (r.Kind ?? "to") + ":" + ((r.Address ?? r.Name) ?? string.Empty).ToLowerInvariant())
                .OrderBy(line => line, StringComparer.Ordinal);
            foreach (string line in recipientLines)
            {
                canonical.Append("rcpt=").Append(line).Append('\n');
            }

            canonical.Append("onbehalf=").Append((sentOnBehalfOf ?? string.Empty).Trim().ToLowerInvariant()).Append('\n');

            // Sorted too: Outlook can list the same files in another order once the draft is opened again.
            IEnumerable<string> attachmentLines = (attachments ?? Array.Empty<ComAttachmentInfo>())
                .Select(a => (a.FileName ?? string.Empty).Trim().ToLowerInvariant()
                    + "|" + (a.SizeBytes?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "?"))
                .OrderBy(line => line, StringComparer.Ordinal);
            foreach (string line in attachmentLines)
            {
                canonical.Append("att=").Append(line).Append('\n');
            }

            canonical.Append("htmldigest=").Append((bodyHtmlDigest ?? string.Empty).Trim().ToLowerInvariant()).Append('\n');
            canonical.Append("body=").Append(NormalizeBody(bodyText));

            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(canonical.ToString()));
        }

        /// <summary>The digest of a draft's HTML for <see cref="Compute"/>; null when there is none.</summary>
        public static string? DigestHtml(string? html)
        {
            if (string.IsNullOrEmpty(html))
            {
                return null;
            }

            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(html!));
        }

        /// <summary>The text with one kind of line end: Outlook can give CRLF or LF for the same text.</summary>
        private static string NormalizeBody(string? bodyText)
        {
            if (string.IsNullOrEmpty(bodyText))
            {
                return string.Empty;
            }

            return bodyText!.Replace("\r\n", "\n").Replace('\r', '\n');
        }
    }
}
