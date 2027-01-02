// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A mail item's recipients: the kind, the name, and the SMTP address where Outlook knows one.
    /// </summary>
    public static class MailRecipients
    {
        /// <summary>
        /// PR_SMTP_ADDRESS: the SMTP address of a recipient whose <c>Address</c> is an Exchange (X.500) one.
        /// </summary>
        public const string SmtpAddressProperty = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F";

        /// <summary>The recipients of <paramref name="item"/> as <see cref="Read(object, out bool)"/> gives them, for a caller that only shows them.</summary>
        public static List<ComRecipientInfo> Read(object item) => Read(item, out _);

        /// <summary>
        /// The recipients of <paramref name="item"/>, in Outlook's order, and whether they are all of them. A recipient whose type
        /// cannot be read is given as "unknown", because it can be a blind copy, and counts as not read; one whose SMTP address
        /// cannot be read keeps its <c>Address</c>; one Outlook refuses is left out.
        /// </summary>
        /// <param name="complete">
        /// Whether Outlook gave its count and, for each one it counted, its type and a name or an address. An item that is
        /// no mail and has no recipients list at all, a contact or a delivery report, is complete with none.
        /// </param>
        public static List<ComRecipientInfo> Read(object item, out bool complete) => Read(item, int.MaxValue, out complete, out _);

        /// <summary>
        /// The same for the first <paramref name="most"/> recipients; a mail with more is not <paramref name="complete"/>.
        /// <paramref name="addressesKnown"/>: each of those read has the address a person knows, or none at all. False where Outlook
        /// gave no list to read that from, as of a bounce, which has none.
        /// </summary>
        internal static List<ComRecipientInfo> Read(object item, int most, out bool complete, out bool addressesKnown) =>
            Read(item, most, out complete, out addressesKnown, out _);

        /// <param name="total">How many Outlook counted, when that is more than <paramref name="most"/>; else null.</param>
        internal static List<ComRecipientInfo> Read(object item, int most, out bool complete, out bool addressesKnown, out int? total) =>
            Read(item, mail => ((dynamic)mail).Recipients, haveKinds: true, most, out complete, out addressesKnown, out total);

        /// <summary>
        /// Who gets the answers to a mail that asks for them elsewhere than at its sender; empty for one that does not. It is
        /// <paramref name="complete"/> when Outlook gave a name or an address for each; they are of no kind.
        /// </summary>
        internal static List<ComRecipientInfo> ReadReplyTo(object item, out bool complete) =>
            Read(item, mail => ((dynamic)mail).ReplyRecipients, haveKinds: false, int.MaxValue, out complete, out _, out _);

        private static List<ComRecipientInfo> Read(
            object item, Func<object, object?> listOf, bool haveKinds, int most, out bool complete, out bool addressesKnown, out int? total)
        {
            addressesKnown = true;
            total = null;
            List<ComRecipientInfo> recipients = new List<ComRecipientInfo>();
            int unread = 0;
            complete = false;
            object? recipientsObject = null;
            try
            {
                recipientsObject = listOf(item);
                dynamic collection = (dynamic)recipientsObject!;
                int count = collection.Count;
                total = count > most ? count : (int?)null;
                for (int i = 1; i <= Math.Min(count, most); i++)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = collection[i];
                        ComRecipientInfo read = ReadOne(recipient!, out bool known, out bool typeKnown);
                        addressesKnown &= known;
                        recipients.Add(read);
                        if ((haveKinds && !typeKnown) || (read.Name == null && read.Address == null))
                        {
                            unread++;
                        }
                    }
                    catch (Exception ex) when (ComObjects.IsRefusal(ex))
                    {
                        unread++;
                    }
                    finally
                    {
                        ComObjects.Release(recipient);
                    }
                }

                complete = unread == 0 && count <= most;
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                complete = recipientsObject == null && HasNoSuchList(item, ex);
                addressesKnown = false;
            }
            finally
            {
                ComObjects.Release(recipientsObject);
            }

            return recipients;
        }

        /// <summary>One recipient, which is also what Outlook gives for a member of a contact group; a name or an address that does not read is null.</summary>
        internal static ComRecipientInfo ReadOne(object recipient) => ReadOne(recipient, out _, out _);

        /// <param name="addressKnown">Whether its address is the one a person knows, or none at all.</param>
        /// <param name="typeKnown">Whether Outlook said that it is a "to", a "cc" or a "bcc".</param>
        private static ComRecipientInfo ReadOne(object recipient, out bool addressKnown, out bool typeKnown)
        {
            dynamic r = recipient;
            typeKnown = ComObjects.TryRead(() => (int)r.Type, out int type);
            string kind = !typeKnown ? "unknown" : type == 2 ? "cc" : type == 3 ? "bcc" : "to";
            string? name = ComObjects.TryGetString(() => (string?)r.Name);
            string? address = AddressOf(recipient, out addressKnown);
            return new ComRecipientInfo(kind, name, address);
        }

        /// <summary>
        /// Whether <paramref name="item"/> gave no list because its kind has none, as a contact has no recipients: Outlook does
        /// not know the name, and says that the item is something else than a mail (<c>OlObjectClass</c> 43). A list that
        /// Outlook has and refuses, as of an appointment, stays one that was not read.
        /// </summary>
        internal static bool HasNoSuchList(object item, Exception why)
        {
            return why is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException
                && ComObjects.TryRead(() => (int)((dynamic)item).Class, out int kind) && kind != 43;
        }

        /// <summary>
        /// Whether an address is one a person knows. Exchange's own form (<c>/o=...</c>) is not, and nobody searches for it.
        /// </summary>
        public static bool IsSmtpAddress(string? address)
        {
            return address != null && address.IndexOf('@') >= 0 && address[0] != '/';
        }

        /// <summary>
        /// The SMTP address is asked for only where <c>Address</c> is none: every question to Outlook takes time.
        /// <paramref name="known"/> is false for an Exchange address without it, and for one Outlook refused.
        /// </summary>
        private static string? AddressOf(object recipient, out bool known)
        {
            bool given = ComObjects.TryRead(() => (string?)((dynamic)recipient).Address, out string? address);
            string? smtp = IsSmtpAddress(address)
                ? address
                : ComObjects.TryGetString(() => ComObjects.GetProperty(recipient, SmtpAddressProperty) as string);
            known = IsSmtpAddress(smtp) || (given && string.IsNullOrEmpty(address));
            return smtp ?? address;
        }
    }

    public sealed class ComRecipientInfo
    {
        public ComRecipientInfo(string kind, string? name, string? address)
        {
            Kind = kind;
            Name = name;
            Address = address;
        }

        /// <summary>"to", "cc" or "bcc"; "unknown" when Outlook did not say, because it can be a blind copy.</summary>
        public string Kind { get; }

        public string? Name { get; }

        /// <summary>The SMTP address, or, where Outlook does not know it, the address as it gives it.</summary>
        public string? Address { get; }
    }
}
