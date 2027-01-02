// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The eleven offline periods that Outlook's "Download email for the past" offers (KB 3115009, and the administrative
    /// template's "Cached Exchange Mode Sync Settings"), each as its pair of months and days. Nothing else may be written: for a
    /// value that is missing or not one of these, Outlook takes its default of 12 months. <see cref="CachedModeSettings"/> takes
    /// the period for new accounts from this list, and <see cref="AccountCachedMode"/> that of an account that exists.
    /// </summary>
    public static class OfflinePeriods
    {
        /// <summary>All mail: (0, 0). The default here, and what OutlookAI's search needs.</summary>
        public static readonly OfflinePeriod All = new OfflinePeriod(0, 0, "All");

        // In the slider's order, shortest first: ExistingAccounts compares positions.
        private static readonly OfflinePeriod[] Periods =
        {
            new OfflinePeriod(0, 3, "3 days"),
            new OfflinePeriod(0, 7, "1 week"),
            new OfflinePeriod(0, 14, "2 weeks"),
            new OfflinePeriod(1, 0, "1 month"),
            new OfflinePeriod(3, 0, "3 months"),
            new OfflinePeriod(6, 0, "6 months"),
            new OfflinePeriod(12, 0, "1 year"),
            new OfflinePeriod(24, 0, "2 years"),
            new OfflinePeriod(36, 0, "3 years"),
            new OfflinePeriod(60, 0, "5 years"),
            All,
        };

        public static int Count
        {
            get { return Periods.Length; }
        }

        /// <summary>The period at a position in the slider's order, 0 to 10. Throws outside it.</summary>
        public static OfflinePeriod At(int index)
        {
            return Periods[index];
        }

        /// <summary>The position of this pair in the slider's order, or -1 when it is not one of the eleven.</summary>
        public static int IndexOf(int months, int days)
        {
            for (int i = 0; i < Periods.Length; i++)
            {
                if (Periods[i].Months == months && Periods[i].Days == days)
                    return i;
            }
            return -1;
        }

        /// <summary>Whether this pair is one of the eleven.</summary>
        public static bool IsOffered(int months, int days)
        {
            return IndexOf(months, days) >= 0;
        }
    }

    /// <summary>One of the eleven offline periods: what Outlook calls it, and the pair it is written as.</summary>
    public sealed class OfflinePeriod
    {
        internal OfflinePeriod(int months, int days, string label)
        {
            Months = months;
            Days = days;
            Label = label;
        }

        /// <summary><c>SyncWindowSetting</c>, or profile property 0x6649: 0 for the three periods in days and for All.</summary>
        public int Months { get; }

        /// <summary><c>SyncWindowSettingDays</c>, or profile property 0x665A: 3, 7 or 14, and 0 for every period in months and for All.</summary>
        public int Days { get; }

        public string Label { get; }

        public override string ToString()
        {
            return Label;
        }
    }
}
