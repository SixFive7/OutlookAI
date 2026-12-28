using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A mail item's recipients, read once, the one way Core and the add-in read them (the code-sharing
    /// refactor's stage S4, survey groups A08 and S04): the kind, the display name, and the SMTP address
    /// where Outlook knows one. Until then the task pane read <c>Recipient.Address</c>, which for an
    /// Exchange recipient is the X.500 address, and OutlookComSession read the same loop twice.
    /// </summary>
    public static class MailRecipients
    {
        /// <summary>
        /// PR_SMTP_ADDRESS, read through the recipient's PropertyAccessor: the SMTP address of a recipient
        /// whose <c>Address</c> is an Exchange (X.500) one.
        /// </summary>
        public const string SmtpAddressProperty = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F";

        /// <summary>The recipients of <paramref name="item"/> as <see cref="Read(object, out bool)"/> gives them, for a caller that only shows them.</summary>
        public static List<ComRecipientInfo> Read(object item) => Read(item, out _);

        /// <summary>
        /// The recipients of <paramref name="item"/>, in Outlook's order, and whether they are all of them. A
        /// recipient whose type cannot be read counts as "to"; one whose SMTP address cannot be read keeps its
        /// <c>Address</c>; one Outlook refuses is left out, and the rest are still read. Every reference is released.
        /// </summary>
        /// <param name="item">The mail item.</param>
        /// <param name="complete">
        /// Whether Outlook gave its count and, for each one it counted, a name or an address. An item that is
        /// no mail and has no recipients list at all, a contact or a delivery report, is complete with none.
        /// </param>
        public static List<ComRecipientInfo> Read(object item, out bool complete)
        {
            List<ComRecipientInfo> recipients = new List<ComRecipientInfo>();
            int unread = 0;
            complete = false;
            object? recipientsObject = null;
            try
            {
                recipientsObject = ((dynamic)item).Recipients;
                dynamic collection = (dynamic)recipientsObject!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = collection[i];
                        ComRecipientInfo read = ReadOne(recipient!);
                        recipients.Add(read);
                        if (read.Name == null && read.Address == null)
                        {
                            unread++;
                        }
                    }
                    catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                    {
                        unread++;
                    }
                    finally
                    {
                        ComObjects.Release(recipient);
                    }
                }

                complete = unread == 0;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                complete = recipientsObject == null && IsNoMail(item);
            }
            finally
            {
                ComObjects.Release(recipientsObject);
            }

            return recipients;
        }

        /// <summary>One recipient, which is also what Outlook gives for a member of a contact group; a name or an address that does not read is null.</summary>
        internal static ComRecipientInfo ReadOne(object recipient)
        {
            dynamic r = recipient;
            int type = 1;
            try
            {
                type = (int)r.Type;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }

            string kind = type == 2 ? "cc" : type == 3 ? "bcc" : "to";
            string? name = TryGetString(() => (string?)r.Name);
            string? address = TryGetSmtpAddress(recipient) ?? TryGetString(() => (string?)r.Address);
            return new ComRecipientInfo(kind, name, address);
        }

        /// <summary>
        /// Whether Outlook says that <paramref name="item"/> is something else than a mail (<c>OlObjectClass</c> 43),
        /// so that a list it will not give may be one it does not have. False when Outlook does not say.
        /// </summary>
        internal static bool IsNoMail(object item)
        {
            try
            {
                return (int)((dynamic)item).Class != 43;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
        }

        private static string? TryGetSmtpAddress(object recipient)
        {
            object? accessor = null;
            try
            {
                accessor = ((dynamic)recipient).PropertyAccessor;
                object? value = ((dynamic)accessor!).GetProperty(SmtpAddressProperty);
                return value as string;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return null;
            }
            finally
            {
                ComObjects.Release(accessor);
            }
        }

        private static string? TryGetString(Func<string?> getter)
        {
            try
            {
                return getter();
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return null;
            }
        }
    }

    /// <summary>One recipient of a mail item (COM-free data).</summary>
    public sealed class ComRecipientInfo
    {
        /// <summary>Creates a recipient snapshot.</summary>
        public ComRecipientInfo(string kind, string? name, string? address)
        {
            Kind = kind;
            Name = name;
            Address = address;
        }

        /// <summary>"to", "cc" or "bcc".</summary>
        public string Kind { get; }

        /// <summary>Display name.</summary>
        public string? Name { get; }

        /// <summary>SMTP address when resolvable, otherwise the raw provider address.</summary>
        public string? Address { get; }
    }
}
