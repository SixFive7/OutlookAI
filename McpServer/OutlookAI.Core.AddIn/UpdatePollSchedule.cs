// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// When the add-in's <c>UpdateService</c> looks for an update: the delay before its first check, and the time between two checks,
    /// which is shorter after one that failed and grows while they go on failing. Apart from <c>UpdateService</c> so that a test can
    /// hold it.
    /// </summary>
    public static class UpdatePollSchedule
    {
        /// <summary>
        /// The time between two checks when the first one succeeded. GitHub answers 60 requests an hour for all the PCs behind one
        /// internet address together, and counts the ones it answers with "not modified" too.
        /// </summary>
        public static readonly TimeSpan BaseInterval = TimeSpan.FromHours(1);

        /// <summary><see cref="BaseInterval"/> in a sentence, after "every".</summary>
        public const string BaseIntervalText = "hour";

        /// <summary>
        /// How long the updater waits after the add-in loads, and after the network comes back. At an Outlook start the mailbox and every
        /// other add-in load at the same time, and Outlook switches off an add-in that makes it start slowly. A network that has just
        /// come up often cannot look up a name yet, so a check at once would fail.
        /// </summary>
        public static readonly TimeSpan SettleDelay = TimeSpan.FromSeconds(30);

        /// <summary>
        /// The time to the next check after one that failed. A change of Wi-Fi, a VPN that reconnects or an error of GitHub's gives one
        /// or two of those, and passes within minutes.
        /// </summary>
        public static readonly TimeSpan RetryInterval = TimeSpan.FromMinutes(10);

        /// <summary>The failure in a row from which that time doubles.</summary>
        public const int FailuresBeforeBackoff = 3;

        /// <summary>
        /// The longest time between two checks. It is also how long a PC can take to notice that a proxy, a firewall or GitHub lets it
        /// through again. Where the PC's own network comes back, <c>UpdateService</c> hears that from Windows and checks after
        /// <see cref="SettleDelay"/>.
        /// </summary>
        public static readonly TimeSpan MaxInterval = TimeSpan.FromHours(2);

        /// <summary>
        /// How long to wait before the next check, by how many in a row failed: an hour after none, and after one, two and so on 10, 10,
        /// 20, 40, 80, 120 and 120 minutes. So an outage of five minutes is hardly noticed, and two weeks offline cost little.
        /// </summary>
        /// <param name="consecutiveFailures">The checks that failed since the last one that did not; below zero counts as zero.</param>
        /// <param name="networkCameBack">
        /// Whether the PC's network has come back since the last check began. That check can have failed for want of it, so the next one
        /// comes after <see cref="SettleDelay"/>, whatever went before.
        /// </param>
        public static TimeSpan DelayAfter(int consecutiveFailures, bool networkCameBack = false)
        {
            if (networkCameBack)
                return SettleDelay;
            if (consecutiveFailures <= 0)
                return BaseInterval;

            TimeSpan delay = RetryInterval;
            for (int failure = FailuresBeforeBackoff; failure <= consecutiveFailures && delay < MaxInterval; failure++)
                delay += delay;
            return delay < MaxInterval ? delay : MaxInterval;
        }
    }
}
