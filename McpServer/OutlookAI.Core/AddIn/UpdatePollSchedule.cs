// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// When the add-in's <c>UpdateService</c> looks for an update: the delay before its first check, and how the time between two checks
    /// grows while they fail. Apart from <c>UpdateService</c> so that a test can hold it.
    /// </summary>
    public static class UpdatePollSchedule
    {
        /// <summary>
        /// The time between two checks that succeed. What a person reads of it is made from this
        /// (<c>UpdateService.PollIntervalDescription</c>).
        /// </summary>
        public static readonly TimeSpan BaseInterval = TimeSpan.FromMinutes(10);

        /// <summary>
        /// How long the updater waits after the add-in loads, and after the network comes back. At an Outlook start the mailbox and every
        /// other add-in load at the same time, and Outlook switches off an add-in that makes it start slowly. A network that has just
        /// come up often cannot look up a name yet, so a check at once would fail.
        /// </summary>
        public static readonly TimeSpan SettleDelay = TimeSpan.FromSeconds(30);

        /// <summary>
        /// The failure in a row from which the time between two checks doubles. The ones before it change nothing: a change of Wi-Fi, a
        /// VPN that reconnects or an error of GitHub's gives one or two, and passes within minutes.
        /// </summary>
        public const int FailuresBeforeBackoff = 3;

        /// <summary>
        /// The longest time between two checks: 12 checks a day on a PC that is always offline, where the normal interval would make
        /// 144. It is also how long a PC can take to notice that a proxy, a firewall or GitHub lets it through again. Where the PC's own
        /// network comes back, <c>UpdateService</c> hears that from Windows and checks after <see cref="SettleDelay"/>.
        /// </summary>
        public static readonly TimeSpan MaxInterval = TimeSpan.FromHours(2);

        /// <summary>
        /// Keeps the power of two finite when checks have failed for months. <see cref="MaxInterval"/> is reached long before it.
        /// </summary>
        private const int MaxDoublings = 16;

        /// <summary>
        /// How long to wait before the next check, by how many in a row did not reach the update server: after one failure, two and so
        /// on that is 10, 10, 20, 40, 80, 120 and 120 minutes. So an outage of five minutes is hardly noticed, and two weeks offline
        /// cost little.
        /// </summary>
        /// <param name="consecutiveFailures">The checks that failed since the last one that reached the server; below zero counts as zero.</param>
        public static TimeSpan DelayAfter(int consecutiveFailures)
        {
            if (consecutiveFailures < FailuresBeforeBackoff)
                return BaseInterval;

            int doublings = consecutiveFailures - FailuresBeforeBackoff + 1;
            if (doublings > MaxDoublings)
                doublings = MaxDoublings;

            double minutes = BaseInterval.TotalMinutes * Math.Pow(2, doublings);
            return minutes >= MaxInterval.TotalMinutes ? MaxInterval : TimeSpan.FromMinutes(minutes);
        }

        /// <summary>Whether the time between two checks is longer than <see cref="BaseInterval"/> after this many failures.</summary>
        public static bool IsBackingOff(int consecutiveFailures)
        {
            return consecutiveFailures >= FailuresBeforeBackoff;
        }
    }
}
