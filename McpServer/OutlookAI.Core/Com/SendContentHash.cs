// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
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
    /// The attachments are in it by name, size and content, so that no file is added, taken off or replaced after the user
    /// agreed. Of one whose content did not read the name and the size count, and nothing more is asked of anybody.
    /// </para>
    /// <para>
    /// The HTML is in it because Outlook makes <c>MailItem.Body</c> from it and leaves things out: a link that leads somewhere
    /// else under the same words gives the same text. A null digest counts as empty.
    /// </para>
    /// <para>
    /// A preview says two things that are not of the draft itself: that it lies in Deleted Items, and that a window of Outlook did
    /// not say which mail it shows. A yes counts for those too (<see cref="AsShown"/>).
    /// </para>
    /// </summary>
    public static class SendContentHash
    {
        private static readonly bool[] Yes = { true };

        private static readonly bool[] NoOrYes = { false, true };

        /// <summary>
        /// The hash of what a preview shows: the draft (<see cref="Of"/>), that it lies in Deleted Items, and
        /// <paramref name="windowsNotRead"/>.
        /// </summary>
        public static string AsShown(ComSendableDraftState draft, string? sentOnBehalfOf, bool windowsNotRead) =>
            Covering(draft, sentOnBehalfOf, windowsNotRead)[0];

        /// <summary>
        /// The hashes of every preview after which a yes lets this draft go as it is now: first that of <see cref="AsShown"/>, and
        /// then those with a warning that is over. Who said yes in spite of a warning said yes to the mail without it too, and is not
        /// asked again when the draft was taken out of Deleted Items or the window closed.
        /// </summary>
        public static IReadOnlyList<string> Covering(ComSendableDraftState draft, string? sentOnBehalfOf, bool windowsNotRead)
        {
            string content = Of(draft, sentOnBehalfOf);
            return (from thrownAway in draft.InDeletedItems ? Yes : NoOrYes
                    from notRead in windowsNotRead ? Yes : NoOrYes
                    select !thrownAway && !notRead
                        ? content
                        : Hex.Sha256Lower(Encoding.UTF8.GetBytes(content + "\nthrownAway=" + thrownAway + "\nwindowsNotRead=" + notRead))).ToList();
        }

        /// <summary>
        /// The hash of a draft as it was read, in lower-case hex, without the warnings of <see cref="AsShown"/>.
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
                    + "|" + (a.SizeBytes?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "?")
                    + (a.ContentDigest == null ? string.Empty : "|" + a.ContentDigest))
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
