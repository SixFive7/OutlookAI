// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What a short-lived store of the server's - the update_draft intents
    /// (<see cref="DraftUpdateIntents"/>) - does when it prunes: list the entries whose time to live
    /// has run out.
    /// </summary>
    internal static class ExpiringEntries
    {
        /// <summary>
        /// The keys of the entries issued longer than <paramref name="timeToLive"/> before
        /// <paramref name="now"/>, in a list of their own, so that the caller can remove them from
        /// the dictionary it is walking. Call it under the store's lock.
        /// </summary>
        public static List<TKey> ExpiredKeys<TKey, TValue>(
            IEnumerable<KeyValuePair<TKey, TValue>> entries, Func<TValue, DateTime> issuedUtc, DateTime now, TimeSpan timeToLive)
        {
            List<TKey> expired = new List<TKey>();
            foreach (KeyValuePair<TKey, TValue> entry in entries)
            {
                if (now - issuedUtc(entry.Value) > timeToLive)
                {
                    expired.Add(entry.Key);
                }
            }

            return expired;
        }
    }
}
