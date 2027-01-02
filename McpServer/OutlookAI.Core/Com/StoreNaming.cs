// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// What a store is called when Outlook does not give its name, or does not open it: a label with its place in the profile's
    /// store list, which is all that is known of it. The store stays in the answers under that label, because its folders hold
    /// mail that would otherwise go unmentioned.
    /// <para>
    /// The label is in brackets so that nobody takes it for a name. It is no guess at one either: two stores could get the same,
    /// and a call for the one would answer with the other's mail. It cannot be passed back to choose the store.
    /// </para>
    /// </summary>
    public static class StoreNaming
    {
        /// <summary>How the label of a store without a name begins.</summary>
        public const string UnnamedStorePrefix = "(unnamed store ";

        /// <summary>
        /// The label of a store that opened and did not give its name, by its place in <c>Namespace.Stores</c>, counted from 1.
        /// Adding or removing a store can change that place, so the label holds within one answer only.
        /// </summary>
        public static string LabelForUnnamedStore(int profilePosition)
        {
            if (profilePosition < 1)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(profilePosition), "Store positions are 1-based, as Namespace.Stores is.");
            }

            return UnnamedStorePrefix + profilePosition.ToString(CultureInfo.InvariantCulture) + ")";
        }

        /// <summary>How the label of a store that does not open begins.</summary>
        public const string UnopenedStorePrefix = "(store ";

        /// <summary>
        /// The label of a store that does not open, by its place in <c>Namespace.Stores</c>, counted from 1: <c>(store 3, would
        /// not open)</c>.
        /// </summary>
        public static string LabelForUnopenedStore(int profilePosition)
        {
            if (profilePosition < 1)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(profilePosition), "Store positions are 1-based, as Namespace.Stores is.");
            }

            return UnopenedStorePrefix + profilePosition.ToString(CultureInfo.InvariantCulture) + ", would not open)";
        }

        /// <summary>Whether this is the label of a store without a name, and not a name.</summary>
        public static bool IsUnnamedStoreLabel(string? storeName)
        {
            return storeName != null
                && storeName.StartsWith(UnnamedStorePrefix, StringComparison.Ordinal)
                && storeName.EndsWith(")", StringComparison.Ordinal);
        }
    }
}
