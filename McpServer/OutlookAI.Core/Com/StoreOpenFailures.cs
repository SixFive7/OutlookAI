// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// What a store that does not open answered, in words, and whose mailbox it is when that can be told.
    /// <para>
    /// Such a store gives no object to read a name from: <c>Stores.Item(i)</c> itself fails. Known are its place in the profile's
    /// store list and the error. The object model does not link an account to a place, so whose mailbox it is can only be told
    /// when one store does not open and one account's delivery store does not open either, with the same error. Any other match
    /// would be a guess that can name the wrong mailbox.
    /// </para>
    /// </summary>
    public static class StoreOpenFailures
    {
        /// <summary>MAPI_E_LOGON_FAILED: Outlook could not log on to the store.</summary>
        public const int MapiELogonFailed = unchecked((int)0x80040111);

        /// <summary>MAPI_E_FAILONEPROVIDER: one of the profile's providers failed.</summary>
        public const int MapiEFailOneProvider = unchecked((int)0x8004011D);

        /// <summary>MAPI_E_NETWORK_ERROR: the store's server could not be reached.</summary>
        public const int MapiENetworkError = unchecked((int)0x80040115);

        /// <summary>
        /// A store's open failure in words, with the MAPI name and the code. Of an error that is not known here: the failure as
        /// it was recorded.
        /// </summary>
        public static string Describe(string? failure)
        {
            int? hresult = ComObjects.HResultOf(failure);
            string code = hresult.HasValue
                ? "0x" + unchecked((uint)hresult.Value).ToString("X8", CultureInfo.InvariantCulture)
                : string.Empty;
            switch (hresult)
            {
                case MapiELogonFailed:
                    return "Outlook could not log on to it (MAPI_E_LOGON_FAILED, " + code + ") - for a shared or delegate "
                        + "mailbox, usually a permission that was taken away";
                case MapiEFailOneProvider:
                    return "a provider of it would not start (MAPI_E_FAILONEPROVIDER, " + code + ")";
                case MapiENetworkError:
                    return "its server could not be reached (MAPI_E_NETWORK_ERROR, " + code + ")";
                case SpecialFolders.MapiENotFound:
                    return "it could not be found - its data file or mailbox is gone (MAPI_E_NOT_FOUND, " + code + ")";
                default:
                    return "it answered " + (string.IsNullOrEmpty(failure) ? "with an error" : failure);
            }
        }

        /// <summary>"label: what it answered", a store that does not open as an answer lists it.</summary>
        public static string Line(string label, string? failure)
        {
            return label + ": " + Describe(failure);
        }

        /// <summary>The stores that do not open, in profile order.</summary>
        public static IReadOnlyList<ComStoreDetail> Unopened(IReadOnlyList<ComStoreDetail>? stores)
        {
            return stores == null
                ? Array.Empty<ComStoreDetail>()
                : stores.Where(s => s.OpenFailure != null).ToList();
        }

        /// <summary>The stores that opened, in profile order.</summary>
        public static IReadOnlyList<ComStoreDetail> Opened(IReadOnlyList<ComStoreDetail>? stores)
        {
            return stores == null
                ? Array.Empty<ComStoreDetail>()
                : stores.Where(s => s.OpenFailure == null).ToList();
        }

        /// <summary>The accounts whose own delivery store does not open, each by its address or else its name.</summary>
        public static IReadOnlyList<string> AccountsWithUnopenedMailbox(IReadOnlyList<ComAccountInfo>? accounts)
        {
            return accounts == null
                ? Array.Empty<string>()
                : accounts
                    .Where(a => a.DeliveryStoreOpenFailure != null)
                    .Select(AccountName)
                    .Where(n => n != null)
                    .Select(n => n!)
                    .ToList();
        }

        /// <summary>
        /// The account whose mailbox the store that does not open is, or null when that is not certain. Two failures that differ
        /// are as likely of two stores, so they name nobody.
        /// </summary>
        public static string? AccountOfUnopenedStore(IReadOnlyList<ComStoreDetail>? stores, IReadOnlyList<ComAccountInfo>? accounts)
        {
            IReadOnlyList<ComStoreDetail> unopened = Unopened(stores);
            if (unopened.Count != 1 || accounts == null)
            {
                return null;
            }

            List<ComAccountInfo> failed = accounts.Where(a => a.DeliveryStoreOpenFailure != null).ToList();
            return failed.Count == 1 && string.Equals(failed[0].DeliveryStoreOpenFailure, unopened[0].OpenFailure, StringComparison.Ordinal)
                ? AccountName(failed[0])
                : null;
        }

        /// <summary>
        /// One sentence for each store that does not open, with whose mailbox it is where that can be told. Otherwise one
        /// sentence more names the accounts whose own mailbox does not open. Empty when every store opened.
        /// </summary>
        public static IReadOnlyList<string> DescribeUnopened(IReadOnlyList<ComStoreDetail>? stores, IReadOnlyList<ComAccountInfo>? accounts)
        {
            IReadOnlyList<ComStoreDetail> unopened = Unopened(stores);
            if (unopened.Count == 0)
            {
                return Array.Empty<string>();
            }

            int total = stores!.Count;
            string? account = AccountOfUnopenedStore(stores, accounts);
            List<string> lines = new List<string>(unopened.Count + 1);
            foreach (ComStoreDetail store in unopened)
            {
                lines.Add("Store " + PositionText(store, total) + " of the profile would not open: " + Describe(store.OpenFailure)
                    + (account != null ? ". It is the mailbox of the account '" + account + "'" : string.Empty)
                    + ". Until Outlook can open it again, mail only that store holds cannot be opened, and a search that covers it is "
                    + "refused unless the user has it left out of searches.");
            }

            IReadOnlyList<string> candidates = AccountsWithUnopenedMailbox(accounts);
            if (account == null && candidates.Count > 0)
            {
                lines.Add("The account(s) whose own mailbox would not open: " + string.Join(", ", candidates.Select(c => "'" + c + "'"))
                    + ". Outlook's object model does not tell which store above, if any, is whose.");
            }

            return lines;
        }

        private static string PositionText(ComStoreDetail store, int total)
        {
            return store.ProfilePosition.HasValue
                ? store.ProfilePosition.Value.ToString(CultureInfo.InvariantCulture) + " (of "
                    + total.ToString(CultureInfo.InvariantCulture) + ")"
                : "'" + store.DisplayName + "'";
        }

        private static string? AccountName(ComAccountInfo account)
        {
            return !string.IsNullOrWhiteSpace(account.SmtpAddress) ? account.SmtpAddress
                : !string.IsNullOrWhiteSpace(account.DisplayName) ? account.DisplayName
                : null;
        }
    }
}
