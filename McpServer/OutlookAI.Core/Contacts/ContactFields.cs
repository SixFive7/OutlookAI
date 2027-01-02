// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Contacts
{
    /// <summary>What a contact's field holds, and so how its value is written as text.</summary>
    public enum ContactFieldKind
    {
        Text,

        /// <summary>A day, as <c>yyyy-MM-dd</c>.</summary>
        Date,

        /// <summary>A moment, as ISO 8601 in UTC.</summary>
        Moment,

        /// <summary>One of <see cref="ContactField.Choices"/>.</summary>
        Choice,

        /// <summary><c>true</c>; a no is an empty field.</summary>
        YesNo,

        /// <summary>Several texts: a list in the tools, one text with <see cref="ContactFields.ListSeparator"/> between them everywhere else.</summary>
        List,
    }

    /// <summary>One field of a contact or a contact group, under the name of Outlook's own property.</summary>
    public sealed class ContactField
    {
        internal ContactField(string name, ContactFieldKind kind = ContactFieldKind.Text)
        {
            Name = name;
            Kind = kind;
        }

        /// <summary>The property's name on <c>ContactItem</c> or <c>DistListItem</c>, which is also what the tools call it.</summary>
        public string Name { get; }

        public ContactFieldKind Kind { get; }

        /// <summary>For <see cref="ContactFieldKind.Choice"/>: each word at the place of Outlook's own number for it, from 0.</summary>
        public IReadOnlyList<string> Choices { get; internal set; } = Array.Empty<string>();

        /// <summary>For <see cref="ContactFieldKind.Choice"/>: the word a contact has when nobody chose, which is left out of what is read.</summary>
        public string? Unchosen { get; internal set; }

        /// <summary>Whether a contact has it.</summary>
        public bool OnContact { get; internal set; } = true;

        /// <summary>Whether a contact group has it.</summary>
        public bool OnGroup { get; internal set; }

        /// <summary>Whether the tools may set it.</summary>
        public bool Writable { get; internal set; } = true;

        /// <summary>Whether <c>list_contacts</c> shows it.</summary>
        public bool Listed { get; internal set; }

        /// <summary>Whether it holds a telephone or fax number.</summary>
        public bool IsNumber { get; internal set; }

        /// <summary>
        /// The name of the first of the fields that Outlook works out from one another, this one among them: a name with its parts,
        /// an address with its parts, an e-mail address with the name shown with it. Null for a field that stands by itself. Setting
        /// one can fill another, so these are put back together.
        /// </summary>
        public string? Family { get; internal set; }
    }

    /// <summary>
    /// Every field of a contact the contact tools read and write: one list for the listing, the reading, the writing, the
    /// check of what an assistant asks for, and the undo. The names are those of Outlook's own object model, which an
    /// assistant knows, so nothing has to be translated or explained.
    /// <para>
    /// <b>The order is the order of writing.</b> Outlook works one field out from another when it is set, so the whole comes
    /// before its parts, and what is worked out before what a person may have typed over it: the full name before the first
    /// name, an address before its street, an e-mail address before the name shown with it.
    /// </para>
    /// <para>
    /// Left out, because they hold nothing of their own: the names Outlook puts together from others (LastNameAndFirstName and
    /// the like), the mailing address (a copy of the one <c>SelectedMailingAddress</c> points at), the business home page (another
    /// name for <c>WebPage</c>), and the subject.
    /// </para>
    /// </summary>
    public static class ContactFields
    {
        /// <summary>What stands between the texts of a <see cref="ContactFieldKind.List"/>.</summary>
        public const char ListSeparator = '\n';

        /// <summary>
        /// The picture, when a contact is written: the full path of a picture file, or empty to take it away. It is not in
        /// what is read: there the picture is one of the attachments.
        /// </summary>
        public const string Photo = "Photo";

        /// <summary>
        /// The notes as they were, when a change is undone: the full path of the copy of their formatted text. The tools
        /// refuse it from an assistant, which sets the notes with <c>Body</c>.
        /// </summary>
        public const string NotesFile = "NotesFile";

        /// <summary>The members of a contact group, each as <c>name &lt;address&gt;</c>.</summary>
        public const string Members = "Members";

        /// <summary>The name of a contact group.</summary>
        public const string GroupName = "DLName";

        private static readonly ContactField[] AllFields = Build().ToArray();

        private static readonly Dictionary<string, ContactField> ByFieldName =
            AllFields.ToDictionary(f => f.Name, StringComparer.OrdinalIgnoreCase);

        /// <summary>Every field, in the order of writing.</summary>
        public static IReadOnlyList<ContactField> All => AllFields;

        /// <summary>The field of this name, in any case; null when there is none.</summary>
        public static ContactField? Find(string name)
        {
            return ByFieldName.TryGetValue(name, out ContactField? field) ? field : null;
        }

        private static IEnumerable<ContactField> Build()
        {
            yield return new ContactField(GroupName) { OnContact = false, OnGroup = true, Listed = true };
            yield return new ContactField(Members, ContactFieldKind.List) { OnContact = false, OnGroup = true };

            yield return new ContactField("FullName") { Listed = true, Family = "FullName" };
            foreach (string name in new[] { "Title", "FirstName", "MiddleName", "LastName", "Suffix", "Initials" })
            {
                yield return new ContactField(name) { Family = "FullName" };
            }

            yield return new ContactField("NickName");
            yield return new ContactField("CompanyName") { Listed = true };
            foreach (string name in new[] { "YomiFirstName", "YomiLastName", "YomiCompanyName" })
            {
                yield return new ContactField(name);
            }

            yield return new ContactField("FileAs") { Family = "FullName" };
            foreach (string name in new[] { "JobTitle", "Department", "OfficeLocation", "Profession", "ManagerName", "AssistantName" })
            {
                yield return new ContactField(name);
            }

            foreach (string slot in new[] { "Email1", "Email2", "Email3" })
            {
                yield return new ContactField(slot + "Address") { Listed = true, Family = slot + "Address" };
                yield return new ContactField(slot + "DisplayName") { Family = slot + "Address" };
            }

            yield return new ContactField("IMAddress");

            foreach (string name in new[]
            {
                "MobileTelephoneNumber", "BusinessTelephoneNumber", "Business2TelephoneNumber", "HomeTelephoneNumber", "Home2TelephoneNumber",
                "OtherTelephoneNumber", "PrimaryTelephoneNumber", "CompanyMainTelephoneNumber", "AssistantTelephoneNumber",
                "CallbackTelephoneNumber", "CarTelephoneNumber", "RadioTelephoneNumber", "PagerNumber", "ISDNNumber", "TelexNumber",
                "TTYTDDTelephoneNumber", "BusinessFaxNumber", "HomeFaxNumber", "OtherFaxNumber",
            })
            {
                yield return new ContactField(name) { Listed = true, IsNumber = true };
            }

            foreach (string address in new[] { "BusinessAddress", "HomeAddress", "OtherAddress" })
            {
                foreach (string part in new[] { "", "Street", "PostalCode", "City", "State", "Country", "PostOfficeBox" })
                {
                    yield return new ContactField(address + part) { Family = address };
                }
            }

            yield return new ContactField("SelectedMailingAddress", ContactFieldKind.Choice)
            {
                Choices = new[] { "none", "home", "business", "other" },
                Unchosen = "none",
            };
            yield return new ContactField("Birthday", ContactFieldKind.Date);
            yield return new ContactField("Anniversary", ContactFieldKind.Date);
            yield return new ContactField("Spouse");
            yield return new ContactField("Children", ContactFieldKind.List);
            yield return new ContactField("Gender", ContactFieldKind.Choice)
            {
                Choices = new[] { "unspecified", "female", "male" },
                Unchosen = "unspecified",
            };
            foreach (string name in new[]
            {
                "Hobby", "Language", "ReferredBy", "WebPage", "PersonalHomePage", "FTPSite",
                "Account", "CustomerID", "GovernmentIDNumber", "OrganizationalIDNumber", "ComputerNetworkName", "BillingInformation",
                "Mileage", "User1", "User2", "User3", "User4",
            })
            {
                yield return new ContactField(name);
            }

            // Outlook goes to this address by itself as soon as the contact is invited to a meeting, also to one of a file server.
            yield return new ContactField("InternetFreeBusyAddress") { Writable = false };

            yield return new ContactField("Companies", ContactFieldKind.List) { OnGroup = true };
            yield return new ContactField("Categories", ContactFieldKind.List) { OnGroup = true };
            yield return new ContactField("Sensitivity", ContactFieldKind.Choice)
            {
                Choices = new[] { "normal", "personal", "private", "confidential" },
                Unchosen = "normal",
                OnGroup = true,
            };
            yield return new ContactField("Importance", ContactFieldKind.Choice)
            {
                Choices = new[] { "low", "normal", "high" },
                Unchosen = "normal",
                OnGroup = true,
            };
            yield return new ContactField("Journal", ContactFieldKind.YesNo);
            yield return new ContactField("NoAging", ContactFieldKind.YesNo) { OnGroup = true };
            yield return new ContactField("Body") { OnGroup = true };

            yield return new ContactField("IsMarkedAsTask", ContactFieldKind.YesNo) { OnGroup = true, Writable = false };
            yield return new ContactField("TaskDueDate", ContactFieldKind.Date) { OnGroup = true, Writable = false };
            yield return new ContactField("ReminderTime", ContactFieldKind.Moment) { OnGroup = true, Writable = false };
        }
    }
}
