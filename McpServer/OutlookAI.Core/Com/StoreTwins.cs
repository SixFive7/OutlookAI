// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// One mailbox that is in the profile twice. Exchange adds a mailbox the user has Full Access to by itself, read from the
    /// server. When that mailbox is an account of the profile too, its own cached store stands beside it. Both entries have the
    /// same <c>StoreID</c>, byte for byte, and top folders with the same provider UID, so every id made from them names both, and
    /// Outlook cannot tell them apart by it either.
    /// <para>
    /// Such a mailbox is listed once and its ids lead to one entry, the kept one: the one Outlook keeps on this PC (a cached
    /// Exchange store, or one that is not Exchange), then the one that is not a delegate's, then the first in the profile's
    /// order. The other entry is shown only as a second view of the mailbox.
    /// </para>
    /// </summary>
    public static class StoreTwins
    {
        /// <summary>More than one mailbox of the profile has the name, and the name is all that is known of the one that is meant.</summary>
        public const string NameNotUnique = "StoreNameNotUnique";

        /// <summary>
        /// The position of the one mailbox with this name, by its kept entry, for where its id is not known. -1 with an error
        /// when none has the name, and when more than one has it: to take the first would be a guess.
        /// </summary>
        public static int OnlyOneNamed(IReadOnlyList<ComStoreDetail> stores, string? displayName, out string? error)
        {
            int[] keptEntryOf = KeptEntryOf(stores);
            List<int> named = Enumerable.Range(0, stores.Count)
                .Where(i => string.Equals(stores[i].DisplayName, displayName, StringComparison.OrdinalIgnoreCase))
                .Select(i => keptEntryOf[i] < 0 ? i : keptEntryOf[i])
                .Distinct()
                .ToList();
            error = named.Count == 1 ? null : named.Count == 0 ? "StoreNotFound" : NameNotUnique;
            return named.Count == 1 ? named[0] : -1;
        }

        /// <summary>
        /// For each store, in the order given: the position of its mailbox's kept entry when this is another one, or -1 when it
        /// is the kept entry or the only one.
        /// </summary>
        public static int[] KeptEntryOf(IReadOnlyList<ComStoreDetail> stores)
        {
            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            int[] group = new int[stores.Count];
            for (int i = 0; i < stores.Count; i++)
            {
                group[i] = i;
                for (int j = 0; j < i; j++)
                {
                    if (group[j] == j && SameMailbox(stores[i], stores[j]))
                    {
                        group[i] = j;
                        break;
                    }
                }
            }

            int[] kept = new int[stores.Count];
            for (int i = 0; i < stores.Count; i++)
            {
                kept[i] = -1;
            }

            for (int first = 0; first < stores.Count; first++)
            {
                if (group[first] != first)
                {
                    continue;
                }

                int best = first;
                int members = 0;
                for (int k = first; k < stores.Count; k++)
                {
                    if (group[k] != first)
                    {
                        continue;
                    }

                    members++;
                    if (Rank(stores[k]) < Rank(stores[best]))
                    {
                        best = k;
                    }
                }

                if (members < 2)
                {
                    continue;
                }

                for (int k = first; k < stores.Count; k++)
                {
                    if (group[k] == first && k != best)
                    {
                        kept[k] = best;
                    }
                }
            }

            return kept;
        }

        /// <summary>Whether the store at <paramref name="index"/> is another entry than its mailbox's kept one.</summary>
        public static bool IsOtherEntry(IReadOnlyList<ComStoreDetail> stores, int index)
        {
            return KeptEntryOf(stores)[index] >= 0;
        }

        /// <summary>
        /// Whether two store entries are one mailbox: their top folders have the same provider UID, or, when one of these is not
        /// known, their StoreIDs are the same bytes. Without either they are two.
        /// </summary>
        public static bool SameMailbox(ComStoreDetail a, ComStoreDetail b)
        {
            if (a == null)
            {
                throw new ArgumentNullException(nameof(a));
            }

            if (b == null)
            {
                throw new ArgumentNullException(nameof(b));
            }

            string? uidA = OutlookIds.ProviderUidHexOf(a.RootFolderEntryId);
            string? uidB = OutlookIds.ProviderUidHexOf(b.RootFolderEntryId);
            if (uidA != null && uidB != null)
            {
                return string.Equals(uidA, uidB, StringComparison.OrdinalIgnoreCase);
            }

            return !string.IsNullOrEmpty(a.StoreId)
                && !string.IsNullOrEmpty(b.StoreId)
                && Hex.TryDecode(a.StoreId, out byte[] idA)
                && Hex.TryDecode(b.StoreId, out byte[] idB)
                && BytesEqual(idA, idB);
        }

        /// <summary>The lower the better: kept on this PC first, then not a delegate's.</summary>
        private static int Rank(ComStoreDetail store)
        {
            bool local = store.IsCachedExchange == true || store.ExchangeStoreType == StoreTypes.NotExchange;
            bool delegateEntry = store.ExchangeStoreType == StoreTypes.DelegateMailbox;
            return (local ? 0 : 2) + (delegateEntry ? 1 : 0);
        }

        private static bool BytesEqual(byte[] a, byte[] b)
        {
            if (a.Length != b.Length)
            {
                return false;
            }

            for (int i = 0; i < a.Length; i++)
            {
                if (a[i] != b[i])
                {
                    return false;
                }
            }

            return true;
        }
    }
}
