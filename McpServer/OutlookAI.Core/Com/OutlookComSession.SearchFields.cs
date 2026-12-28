using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // What a search looks in besides the subject and the text of a new mail (question 260). Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// The most recipients of one new mail that are asked for their address. Each takes four to six questions to
        /// Outlook of some 1.7 ms (Docs/magic-numbers.md), so fifty take a third to half a second. A choice, not a
        /// measurement: a mail to more people counts as not wholly read when it does not match.
        /// </summary>
        internal const int MostRecipientsRead = 50;

        private const string CategoriesProperty = "urn:schemas-microsoft-com:office:office#Keywords";
        private const string PlaceProperty = "http://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/8208001F"; // PidLidLocation
        private const string ToDoTitleProperty = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/85A4001F"; // PidLidToDoTitle

        /// <summary>
        /// The properties a search looks in that no other read of the sweep gives, asked in ONE call a mail: who the
        /// mail is from and who sent it - the name, the address, and the SMTP address where an Exchange one stands in
        /// the address - who it is to, the categories, a meeting's place, a flagged mail's to-do title, and when it was
        /// delivered. An array of objects, as Outlook takes no array of texts here.
        /// </summary>
        private static readonly object[] SearchFieldProperties =
        {
            "http://schemas.microsoft.com/mapi/proptag/0x0042001F", // PR_SENT_REPRESENTING_NAME: From
            "http://schemas.microsoft.com/mapi/proptag/0x0065001F", // PR_SENT_REPRESENTING_EMAIL_ADDRESS
            "http://schemas.microsoft.com/mapi/proptag/0x5D02001F", // PR_SENT_REPRESENTING_SMTP_ADDRESS
            "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F", // PR_SENDER_NAME: Sender
            "http://schemas.microsoft.com/mapi/proptag/0x0C1F001F", // PR_SENDER_EMAIL_ADDRESS
            "http://schemas.microsoft.com/mapi/proptag/0x5D01001F", // PR_SENDER_SMTP_ADDRESS
            "http://schemas.microsoft.com/mapi/proptag/0x0E04001F", // PR_DISPLAY_TO: the names, with ; between them
            "http://schemas.microsoft.com/mapi/proptag/0x0E03001F", // PR_DISPLAY_CC
            "http://schemas.microsoft.com/mapi/proptag/0x0E02001F", // PR_DISPLAY_BCC
            CategoriesProperty,
            PlaceProperty,
            ToDoTitleProperty,
            DeliveryTimeColumn,
        };

        /// <summary>Where the names of the recipients start in <see cref="SearchFieldProperties"/>; before them come the sender's, by turns of three.</summary>
        private const int FirstRecipientProperty = 6;

        /// <summary>Where the other texts start.</summary>
        private const int FirstOtherProperty = 9;

        /// <summary>
        /// The texts of one new mail that a search looks in besides its subject and its text, and which of them Outlook did
        /// not give: such a mail is not "no match" but not checked.
        /// </summary>
        /// <param name="item">The opened mail, or the bounce, receipt or request that came in as one.</param>
        /// <param name="textsRead">Whether Outlook gave its subject and its text.</param>
        /// <param name="attachments">Its attachments.</param>
        /// <param name="attachmentsRead">Whether those are all of them.</param>
        /// <param name="deliveredUtc">When it was delivered; null when Outlook does not say.</param>
        internal static ComSearchFields ReadSearchFields(
            object item, bool textsRead, IReadOnlyList<ComAttachmentInfo> attachments, bool attachmentsRead, out DateTime? deliveredUtc)
        {
            List<string> senderNames = new List<string>();
            List<string> senderAddresses = new List<string>();
            List<string> shownRecipients = new List<string>();
            List<string> others = new List<string>();
            bool senderAddressesKnown = false;
            bool sendersAndOthersRead = false;
            bool shownRecipientsRead = false;
            deliveredUtc = null;
            object? accessor = null;
            try
            {
                accessor = ((dynamic)item).PropertyAccessor;
                Array values = (Array)((dynamic)accessor!).GetProperties(SearchFieldProperties);
                if (values.Length == SearchFieldProperties.Length)
                {
                    sendersAndOthersRead = true;
                    shownRecipientsRead = true;
                    int first = values.GetLowerBound(0);
                    for (int i = 0; i < values.Length - 1; i++)
                    {
                        bool isRecipient = i >= FirstRecipientProperty && i < FirstOtherProperty;
                        bool given = TryReadTexts(values.GetValue(first + i), out IReadOnlyList<string> texts);
                        sendersAndOthersRead &= given || isRecipient;
                        shownRecipientsRead &= given || !isRecipient;
                        if (isRecipient)
                        {
                            shownRecipients.AddRange(texts.SelectMany(ShownNames));
                        }
                        else if (i >= FirstOtherProperty)
                        {
                            others.AddRange(texts);
                        }
                        else if (i % 3 == 0)
                        {
                            senderNames.AddRange(texts);
                        }
                        else
                        {
                            senderAddresses.AddRange(texts.Where(MailRecipients.IsSmtpAddress));
                        }
                    }

                    string? TextAt(int place) => values.GetValue(first + place) as string;
                    senderAddressesKnown = AllHaveAnAddress((TextAt(0), TextAt(1), TextAt(2)), (TextAt(3), TextAt(4), TextAt(5)));
                    deliveredUtc = ComDateValue.FromTableValue(values.GetValue(first + values.Length - 1));
                }
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                sendersAndOthersRead = false;
                shownRecipientsRead = false;
            }
            finally
            {
                Release(accessor);
            }

            List<ComRecipientInfo> people = MailRecipients.Read(item, MostRecipientsRead, out bool allOfThem, out bool addressesKnown);
            List<string> recipientNames = people.Select(p => p.Name).OfType<string>().Where(name => name.Length > 0).ToList();
            List<string> recipientAddresses = people.Select(p => p.Address).OfType<string>().Where(MailRecipients.IsSmtpAddress).ToList();

            // A bounce, a receipt and a task request have no list of recipients, only the names as they are shown. Beside a list a shown
            // name that is not in it is nobody's, such as the "undisclosed-recipients:" of a newsletter, whose list is empty.
            List<string> onlyShown = shownRecipients.Where(name => !recipientNames.Contains(name, StringComparer.OrdinalIgnoreCase)).ToList();
            recipientNames.AddRange(onlyShown);
            recipientAddresses.AddRange(onlyShown.Where(MailRecipients.IsSmtpAddress));

            // An attached mail has no file name, only the name it is shown by.
            others.AddRange(attachments.Select(a => string.IsNullOrEmpty(a.FileName) ? a.DisplayName : a.FileName).OfType<string>().Where(name => name.Length > 0));
            return new ComSearchFields(
                senderNames, senderAddresses, recipientNames, recipientAddresses, others,
                senderAddressesKnown,
                recipientsComplete: allOfThem && (shownRecipientsRead || people.Count > 0),
                recipientAddressesKnown: addressesKnown || (people.Count == 0 && onlyShown.All(MailRecipients.IsSmtpAddress)),
                attachmentsComplete: attachmentsRead && attachments.All(a => !string.IsNullOrEmpty(a.FileName) || a.DisplayName != null),
                othersComplete: textsRead && sendersAndOthersRead);
        }

        /// <summary>
        /// Whether each of these, From and Sender, has an SMTP address: beside the name, beside the same name of the other, or
        /// the name itself is one. Pure.
        /// </summary>
        private static bool AllHaveAnAddress(params (string? Name, string? Address, string? SmtpAddress)[] senders)
        {
            List<string?> known = senders
                .Where(s => MailRecipients.IsSmtpAddress(s.Address) || MailRecipients.IsSmtpAddress(s.SmtpAddress)).Select(s => s.Name).ToList();
            return senders.All(s => string.IsNullOrEmpty(s.Name) || MailRecipients.IsSmtpAddress(s.Name) || known.Contains(s.Name, StringComparer.OrdinalIgnoreCase));
        }

        /// <summary>The names in <c>PR_DISPLAY_TO</c> and its like.</summary>
        private static IEnumerable<string> ShownNames(string shown)
        {
            return shown.Split(';').Select(name => name.Trim()).Where(name => name.Length > 0);
        }

        /// <summary>
        /// The texts in a property's value, one string or the strings of a property with several, and whether Outlook gave
        /// it. A property the mail does not have comes back as an error number that says so: read, and without a text. Any
        /// other error - a text too long for this way of asking is one - is a property that was not read. Pure.
        /// </summary>
        private static bool TryReadTexts(object? value, out IReadOnlyList<string> texts)
        {
            texts = Array.Empty<string>();
            switch (value)
            {
                case null:
                case DBNull _:
                    return true;
                case string text:
                    texts = text.Length == 0 ? texts : new[] { text };
                    return true;
                case Array several:
                    texts = several.OfType<string>().Where(text => text.Length > 0).ToList();
                    return true;
                case int error:
                    return IsNotThere(error);
                case uint error:
                    return IsNotThere(unchecked((int)error));
                case ErrorWrapper error:
                    return IsNotThere(error.ErrorCode);
                default:
                    return false;
            }
        }

        /// <summary>Whether an error number in the place of a property says that the mail does not have it.</summary>
        private static bool IsNotThere(int error)
        {
            const int NoSupport = unchecked((int)0x80040102); // MAPI_E_NO_SUPPORT
            return error == SpecialFolders.MapiENotFound || error == NoSupport;
        }
    }
}
