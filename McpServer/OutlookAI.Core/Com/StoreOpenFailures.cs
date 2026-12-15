using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// What a store that will not open answered, said in words, and which account's mailbox it is when that can be
    /// told (question 243 (d), decided 2026-11-30). Pure.
    /// <para>
    /// A store Outlook cannot open gives no object to read a name from: <c>Stores.Item(i)</c> itself fails. What is
    /// known of it is its position in the profile's store list and the error it answered with, and those are what
    /// name it. One more thing can be told without a registry read or a second MAPI session, which the decision
    /// ruled out: whose mailbox it is, when it is an account's own delivery store - but only when exactly one store
    /// would not open and exactly one account's delivery store would not open either, with the same failure, because
    /// the object model gives no link between an account and a store's position, and a guess between two would name
    /// the wrong mailbox. Never measured against a real store that will not open: no test machine has one.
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

        private const string ComExceptionPrefix = "COMException 0x";

        /// <summary>
        /// The HRESULT a failure token carries - <c>COMException 0x80040111</c> carries 0x80040111 - or null for a
        /// token that names no HRESULT.
        /// </summary>
        public static int? HResultOf(string? failure)
        {
            if (failure == null || !failure.StartsWith(ComExceptionPrefix, StringComparison.Ordinal))
            {
                return null;
            }

            string hex = failure.Substring(ComExceptionPrefix.Length);
            return hex.Length == 8 && uint.TryParse(hex, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint value)
                ? unchecked((int)value)
                : null;
        }

        /// <summary>
        /// What a store's open failure means: for the errors Outlook gives a store it cannot open, in words, with the
        /// MAPI name and the code; for anything else, the failure as it was recorded.
        /// </summary>
        public static string Describe(string? failure)
        {
            int? hresult = HResultOf(failure);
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

        /// <summary>
        /// "label: what it answered" - the one way a payload's list of stores that would not open gives each: the
        /// search sweep's, list_folders' and find_folder's <c>storesUnopened</c>.
        /// </summary>
        public static string Line(string label, string? failure)
        {
            return label + ": " + Describe(failure);
        }

        /// <summary>The stores of <paramref name="stores"/> that would not open, in profile order.</summary>
        public static IReadOnlyList<ComStoreDetail> Unopened(IReadOnlyList<ComStoreDetail>? stores)
        {
            return stores == null
                ? Array.Empty<ComStoreDetail>()
                : stores.Where(s => s.OpenFailure != null).ToList();
        }

        /// <summary>The stores of <paramref name="stores"/> that opened, in profile order.</summary>
        public static IReadOnlyList<ComStoreDetail> Opened(IReadOnlyList<ComStoreDetail>? stores)
        {
            return stores == null
                ? Array.Empty<ComStoreDetail>()
                : stores.Where(s => s.OpenFailure == null).ToList();
        }

        /// <summary>
        /// The accounts whose own delivery store would not open, each by its address or else its name, in account
        /// order.
        /// </summary>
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
        /// The account whose own mailbox the store that would not open is: only when exactly one store of
        /// <paramref name="stores"/> would not open, exactly one account's delivery store would not open either, and
        /// the two answered with the same failure; null otherwise. Two failures that differ are two different
        /// stores' as likely as one's, so they name nobody.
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
        /// One sentence for each store of <paramref name="stores"/> that would not open - its position, what it
        /// answered and, where it can be told, whose mailbox it is - and one more naming the accounts whose own
        /// mailbox would not open when they cannot be matched to a position. Empty when every store opened.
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
                    + ". Mail only that store holds is left out of every answer until Outlook can open it again.");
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
