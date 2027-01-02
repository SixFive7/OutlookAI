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
    /// The hash of what a draft holds, to which the confirm code of a send is bound: subject, recipients, text, the requested
    /// send-on-behalf-of address, attachments and a digest of the HTML. A draft that changed between the preview and the send
    /// gets another hash, and the code does not fit. It is computed again right before <c>Send()</c>, in the same step.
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
        /// <summary>The SHA-256 of it all, in lower-case hex.</summary>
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
