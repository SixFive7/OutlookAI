// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// Keeps rows without a date (or a size, when that is the order) from taking the places of rows that have one.
    /// <para>
    /// A search asks for <c>SELECT TOP n ... ORDER BY System.Message.DateReceived DESC</c>, and its rows include contacts and other items
    /// without a date of arrival. Were those put first, they could fill the n, and the mail behind them would be missing without a sign.
    /// Windows documents no place for a missing value and WS-SQL has no way to ask for one. On the test machine they came last, in every
    /// mailbox that was measured.
    /// </para>
    /// <para>
    /// So two things are done. <see cref="RankableFirst"/> puts the rows without a date last before the list is cut to the number asked
    /// for. And where the statement was full and had such a row in it (<see cref="NeedsOrderKeyRefetch"/>), it is run again for the rows
    /// with a date alone (<see cref="WsSqlBuilder.BuildOrderKeyPresence"/>), and both answers are put together, which can only add rows.
    /// </para>
    /// </summary>
    public static class IndexOrderGuard
    {
        /// <summary>Whether <paramref name="hit"/> has a value in the column <paramref name="order"/> sorts by.</summary>
        public static bool HasOrderKey(IndexHit hit, IndexOrder order)
        {
            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            switch (order)
            {
                case IndexOrder.SizeDescending:
                    return hit.SizeBytes.HasValue;
                case IndexOrder.DateReceivedDescending:
                    return hit.DateReceivedUtc.HasValue;
                default:
                    throw new ArgumentException("Unknown IndexOrder value.", nameof(order));
            }
        }

        /// <summary>
        /// Whether a row has no value to sort by. Asked of every row the statement gave, because a row that is left out afterwards took a
        /// place in it too.
        /// </summary>
        public static bool AnyRowMissingOrderKey(IReadOnlyList<IndexHit> rows, IndexOrder order)
        {
            if (rows == null)
            {
                throw new ArgumentNullException(nameof(rows));
            }

            for (int i = 0; i < rows.Count; i++)
            {
                if (!HasOrderKey(rows[i], order))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Whether the statement has to be run again for rows that others may have kept out. A statement that gave fewer rows than
        /// <paramref name="sqlTop"/> gave all there are. And when none of its rows lacks the value, none took a place.
        /// </summary>
        public static bool NeedsOrderKeyRefetch(int rowsReturned, int sqlTop, bool anyRowMissingOrderKey)
        {
            if (sqlTop < 1)
            {
                throw new ArgumentException("sqlTop must be positive.", nameof(sqlTop));
            }

            if (rowsReturned < 0)
            {
                throw new ArgumentException("rowsReturned must not be negative.", nameof(rowsReturned));
            }

            return anyRowMissingOrderKey && rowsReturned >= sqlTop;
        }

        /// <summary>Both lists together, each item once, by its address.</summary>
        public static IReadOnlyList<IndexHit> Merge(IReadOnlyList<IndexHit> first, IReadOnlyList<IndexHit> second)
        {
            if (first == null)
            {
                throw new ArgumentNullException(nameof(first));
            }

            if (second == null)
            {
                throw new ArgumentNullException(nameof(second));
            }

            List<IndexHit> merged = new List<IndexHit>(first.Count + second.Count);
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            AppendUnseen(merged, seen, first);
            AppendUnseen(merged, seen, second);
            return merged;
        }

        /// <summary>
        /// <paramref name="hits"/> with those that have a value to sort by first, highest first, and then the others. Equal ones, and those
        /// without a value, stay in the order they came in.
        /// </summary>
        public static IReadOnlyList<IndexHit> RankableFirst(IReadOnlyList<IndexHit> hits, IndexOrder order)
        {
            if (hits == null)
            {
                throw new ArgumentNullException(nameof(hits));
            }

            List<int> ranked = new List<int>(hits.Count);
            List<IndexHit> unranked = new List<IndexHit>();
            for (int i = 0; i < hits.Count; i++)
            {
                if (HasOrderKey(hits[i], order))
                {
                    ranked.Add(i);
                }
                else
                {
                    unranked.Add(hits[i]);
                }
            }

            ranked.Sort((left, right) =>
            {
                int byKey = CompareKeyDescending(hits[left], hits[right], order);
                return byKey != 0 ? byKey : left.CompareTo(right);
            });

            List<IndexHit> ordered = new List<IndexHit>(hits.Count);
            for (int i = 0; i < ranked.Count; i++)
            {
                ordered.Add(hits[ranked[i]]);
            }

            ordered.AddRange(unranked);
            return ordered;
        }

        private static void AppendUnseen(List<IndexHit> target, HashSet<string> seen, IReadOnlyList<IndexHit> source)
        {
            for (int i = 0; i < source.Count; i++)
            {
                IndexHit hit = source[i];
                if (hit == null)
                {
                    continue;
                }

                // One without an address cannot be told from another. IndexRowFilter does not let it through.
                if (string.IsNullOrEmpty(hit.ItemUrl) || seen.Add(hit.ItemUrl))
                {
                    target.Add(hit);
                }
            }
        }

        private static int CompareKeyDescending(IndexHit left, IndexHit right, IndexOrder order)
        {
            switch (order)
            {
                case IndexOrder.SizeDescending:
                    return right.SizeBytes!.Value.CompareTo(left.SizeBytes!.Value);
                case IndexOrder.DateReceivedDescending:
                    return DateTime.Compare(right.DateReceivedUtc!.Value, left.DateReceivedUtc!.Value);
                default:
                    throw new ArgumentException("Unknown IndexOrder value.", nameof(order));
            }
        }
    }
}
