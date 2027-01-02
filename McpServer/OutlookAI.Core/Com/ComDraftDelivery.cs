// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// How a draft goes out, beside who gets it and what it says: in whose name, where the answers go, not before when, and
    /// what it asks of who gets it. A person sets these in Outlook, and none of them shows in the text. So a preview of
    /// <c>send</c> names them and its code covers them (<see cref="SendContentHash"/>).
    /// </summary>
    public sealed class ComDraftDelivery
    {
        /// <summary>A draft that says nothing of the kind.</summary>
        public static readonly ComDraftDelivery Plain = new ComDraftDelivery();

        public ComDraftDelivery(
            string? onBehalfOf = null,
            IReadOnlyList<string>? replyTo = null,
            DateTime? deliverAfterUtc = null,
            bool readReceiptRequested = false,
            bool deliveryReceiptRequested = false,
            int? importance = null,
            IReadOnlyList<string>? unread = null)
        {
            OnBehalfOf = onBehalfOf;
            ReplyTo = replyTo ?? Array.Empty<string>();
            DeliverAfterUtc = deliverAfterUtc;
            ReadReceiptRequested = readReceiptRequested;
            DeliveryReceiptRequested = deliveryReceiptRequested;
            Importance = importance;
            Unread = unread ?? Array.Empty<string>();
        }

        /// <summary>The name in the draft's own From that is not the sending account's; null for none.</summary>
        public string? OnBehalfOf { get; }

        /// <summary>Where the answers go, each as a person writes an address. Empty when they go to the sender.</summary>
        public IReadOnlyList<string> ReplyTo { get; }

        /// <summary>The moment before which it is not delivered; null for none. It can be over.</summary>
        public DateTime? DeliverAfterUtc { get; }

        public bool ReadReceiptRequested { get; }

        public bool DeliveryReceiptRequested { get; }

        /// <summary>OlImportance: 0 low, 1 normal, 2 high; null when it did not read.</summary>
        public int? Importance { get; }

        /// <summary>What Outlook did not give of all this, each in words.</summary>
        public IReadOnlyList<string> Unread { get; }

        /// <summary>
        /// Reads it from an unsent mail, and passes over what Outlook does not give (<see cref="Unread"/>). Runs on the STA
        /// thread.
        /// </summary>
        /// <param name="ownNames">
        /// Gives what the sending account goes by. Outlook can have one of those in the draft's From too, and then the mail is
        /// sent on behalf of nobody else. Asked only when there is a name, because it can take a look in the address book.
        /// </param>
        /// <param name="pcZone">The zone Outlook gives the time in, which is the PC's.</param>
        internal static ComDraftDelivery Read(object mail, Func<IReadOnlyCollection<string>> ownNames, TimeZoneInfo pcZone)
        {
            dynamic item = mail;
            List<string> unread = new List<string>();
            T? Of<T>(string what, Func<T?> read)
            {
                if (ComObjects.TryRead(read, out T? value))
                {
                    return value;
                }

                unread.Add(what);
                return default;
            }

            string? from = Of<string>("the name in From", () => (string?)item.SentOnBehalfOfName)?.Trim();
            if (!string.IsNullOrEmpty(from))
            {
                IReadOnlyCollection<string> own = ownNames();
                string? address = ComObjects.TryGetString(() => ComObjects.GetProperty(mail, OutlookComSession.FromAddressColumn) as string);
                from = own.Contains(from, StringComparer.OrdinalIgnoreCase) || own.Contains(address, StringComparer.OrdinalIgnoreCase) ? null : from;
            }

            List<ComRecipientInfo> replyTo = MailRecipients.ReadReplyTo(mail, out bool replyToRead);
            if (!replyToRead)
            {
                unread.Add("where the answers go");
            }

            return new ComDraftDelivery(
                string.IsNullOrEmpty(from) ? null : from,
                replyTo.Select(Written).ToList(),
                ComDateValue.FromItemValue(Of<DateTime?>("its delivery time", () => TimeOrNone((DateTime)item.DeferredDeliveryTime)), pcZone),
                Of<bool?>("whether it asks for a read receipt", () => (bool)item.ReadReceiptRequested) ?? false,
                Of<bool?>("whether it asks for a delivery receipt", () => (bool)item.OriginatorDeliveryReportRequested) ?? false,
                Of<int?>("its importance", () => (int)item.Importance),
                unread);
        }

        /// <summary>A recipient as a person writes one.</summary>
        internal static string Written(ComRecipientInfo who) =>
            who.Name == null || who.Address == null || string.Equals(who.Name, who.Address, StringComparison.OrdinalIgnoreCase)
                ? who.Address ?? who.Name ?? "somebody Outlook does not name"
                : who.Name + " <" + who.Address + ">";

        /// <summary>Outlook gives the year 4501 for a time that is not set.</summary>
        private static DateTime? TimeOrNone(DateTime time) => time.Year >= 4501 ? (DateTime?)null : time;
    }
}
