// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// A part of a folder by when its items arrived: those of some periods, and those without a time of arrival. By this the index is
    /// asked for a few items of a folder whose whole list takes long.
    /// </summary>
    public sealed class Arrivals
    {
        private Arrivals(IReadOnlyList<(DateTime FromUtc, DateTime? BeforeUtc)> periods, bool undated)
        {
            Periods = periods;
            Undated = undated;
        }

        /// <summary>Each from a whole second on and up to another; without the second one it has no end.</summary>
        internal IReadOnlyList<(DateTime FromUtc, DateTime? BeforeUtc)> Periods { get; }

        /// <summary>Whether the items without a time of arrival are among them.</summary>
        internal bool Undated { get; }

        /// <summary>All that arrived from this moment on.</summary>
        internal static Arrivals Since(DateTime momentUtc) => new Arrivals(new[] { (momentUtc, (DateTime?)null) }, undated: false);

        /// <summary>
        /// These periods, which stand in their order. Where they are more than one statement takes (<see cref="WsSqlBuilder.MostPeriods"/>), those
        /// nearest to each other are joined: that covers more, and never less.
        /// </summary>
        internal static Arrivals In(IReadOnlyList<(DateTime FromUtc, DateTime BeforeUtc)> periods, bool undated)
        {
            HashSet<int> apart = new HashSet<int>(Enumerable.Range(0, periods.Count).Skip(1)
                .OrderByDescending(i => periods[i].FromUtc - periods[i - 1].BeforeUtc)
                .Take(WsSqlBuilder.MostPeriods - 1));
            List<(DateTime FromUtc, DateTime? BeforeUtc)> joined = new List<(DateTime, DateTime?)>();
            for (int i = 0; i < periods.Count; i++)
            {
                if (i == 0 || apart.Contains(i))
                {
                    joined.Add((periods[i].FromUtc, periods[i].BeforeUtc));
                }
                else
                {
                    joined[joined.Count - 1] = (joined[joined.Count - 1].FromUtc, periods[i].BeforeUtc);
                }
            }

            return new Arrivals(joined, undated);
        }

        /// <summary>Whether an item that arrived then is among them; null is one without a time.</summary>
        internal bool Cover(DateTime? arrivedUtc)
        {
            return arrivedUtc == null ? Undated : Periods.Any(p => arrivedUtc >= p.FromUtc && !(arrivedUtc >= p.BeforeUtc));
        }
    }
}
