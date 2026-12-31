// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The properties of a contact that Outlook refuses here. Outlook refuses one with a COMException, and .NET says of a property an object
/// does not have that the member is missing, which is what a call that never reached Outlook gives (<c>ComObjects.IsRefusal</c>).
/// </summary>
public static partial class StandInContacts
{
    public sealed partial class Contact
    {
        public object Title => throw Failed();
        public object MiddleName => throw Failed();
        public object LastName => throw Failed();
        public object Suffix => throw Failed();
        public object Initials => throw Failed();
        public object NickName => throw Failed();
        public object CompanyName => throw Failed();
        public object YomiFirstName => throw Failed();
        public object YomiLastName => throw Failed();
        public object YomiCompanyName => throw Failed();
        public object FileAs => throw Failed();
        public object JobTitle => throw Failed();
        public object Department => throw Failed();
        public object OfficeLocation => throw Failed();
        public object Profession => throw Failed();
        public object ManagerName => throw Failed();
        public object AssistantName => throw Failed();
        public object Email2Address => throw Failed();
        public object Email3Address => throw Failed();
        public object IMAddress => throw Failed();
        public object BusinessTelephoneNumber => throw Failed();
        public object Business2TelephoneNumber => throw Failed();
        public object HomeTelephoneNumber => throw Failed();
        public object Home2TelephoneNumber => throw Failed();
        public object OtherTelephoneNumber => throw Failed();
        public object PrimaryTelephoneNumber => throw Failed();
        public object CompanyMainTelephoneNumber => throw Failed();
        public object AssistantTelephoneNumber => throw Failed();
        public object CallbackTelephoneNumber => throw Failed();
        public object CarTelephoneNumber => throw Failed();
        public object RadioTelephoneNumber => throw Failed();
        public object PagerNumber => throw Failed();
        public object ISDNNumber => throw Failed();
        public object TelexNumber => throw Failed();
        public object TTYTDDTelephoneNumber => throw Failed();
        public object BusinessFaxNumber => throw Failed();
        public object HomeFaxNumber => throw Failed();
        public object OtherFaxNumber => throw Failed();
        public object BusinessAddress => throw Failed();
        public object BusinessAddressStreet => throw Failed();
        public object BusinessAddressPostalCode => throw Failed();
        public object BusinessAddressCity => throw Failed();
        public object BusinessAddressState => throw Failed();
        public object BusinessAddressCountry => throw Failed();
        public object BusinessAddressPostOfficeBox => throw Failed();
        public object HomeAddress => throw Failed();
        public object HomeAddressStreet => throw Failed();
        public object HomeAddressPostalCode => throw Failed();
        public object HomeAddressCity => throw Failed();
        public object HomeAddressState => throw Failed();
        public object HomeAddressCountry => throw Failed();
        public object HomeAddressPostOfficeBox => throw Failed();
        public object OtherAddress => throw Failed();
        public object OtherAddressStreet => throw Failed();
        public object OtherAddressPostalCode => throw Failed();
        public object OtherAddressCity => throw Failed();
        public object OtherAddressState => throw Failed();
        public object OtherAddressCountry => throw Failed();
        public object OtherAddressPostOfficeBox => throw Failed();
        public object SelectedMailingAddress => throw Failed();
        public object Spouse => throw Failed();
        public object Hobby => throw Failed();
        public object Language => throw Failed();
        public object ReferredBy => throw Failed();
        public object WebPage => throw Failed();
        public object PersonalHomePage => throw Failed();
        public object FTPSite => throw Failed();
        public object InternetFreeBusyAddress => throw Failed();
        public object Account => throw Failed();
        public object CustomerID => throw Failed();
        public object GovernmentIDNumber => throw Failed();
        public object OrganizationalIDNumber => throw Failed();
        public object ComputerNetworkName => throw Failed();
        public object BillingInformation => throw Failed();
        public object Mileage => throw Failed();
        public object User1 => throw Failed();
        public object User2 => throw Failed();
        public object User3 => throw Failed();
        public object User4 => throw Failed();
        public object Sensitivity => throw Failed();
        public object Importance => throw Failed();
        public object NoAging => throw Failed();
        public object IsMarkedAsTask => throw Failed();
        public object TaskDueDate => throw Failed();
    }
}
