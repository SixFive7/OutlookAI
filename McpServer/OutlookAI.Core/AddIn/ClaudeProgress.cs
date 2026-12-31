// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// How long a request has been without a sign of life. It counts only time somebody was looking: a step longer
    /// than <see cref="LongestStep"/> - the PC slept, or every thread stood still - counts as that much and no more, so
    /// a request is not ended the moment a laptop wakes. Pure: the caller brings the clock. Not thread-safe.
    /// </summary>
    public sealed class SilenceWatch
    {
        /// <summary>The most one look can add.</summary>
        public static readonly TimeSpan LongestStep = TimeSpan.FromSeconds(5);

        private readonly TimeSpan _limit;
        private TimeSpan _last;

        /// <param name="limit">How long without a sign of life is too long.</param>
        /// <param name="now">The caller's running clock.</param>
        public SilenceWatch(TimeSpan limit, TimeSpan now)
        {
            _limit = limit;
            _last = now;
        }

        /// <summary>How long it has been silent.</summary>
        public TimeSpan Silent { get; private set; }

        /// <summary>Looks at the clock; true when the silence has reached the limit.</summary>
        /// <param name="now">The caller's running clock.</param>
        /// <param name="signOfLife">Whether anything came since the last look.</param>
        public bool Look(TimeSpan now, bool signOfLife)
        {
            TimeSpan step = now - _last;
            _last = now;
            if (signOfLife)
            {
                Silent = TimeSpan.Zero;
                return false;
            }

            if (step > LongestStep)
                step = LongestStep;
            if (step > TimeSpan.Zero)
                Silent += step;
            return Silent >= _limit;
        }
    }

    /// <summary>The words the pane uses for a running request. Pure.</summary>
    public static class ClaudeProgressText
    {
        /// <summary>
        /// "Working... 3 min 20 s", with what Claude Code last said it was doing when that helps. While it works in what the
        /// person typed since it was last asked, the line says that, in the maintainer's words (question 264). Below it stands
        /// which pictures and attachments went along (<see cref="DraftParcel.Sentence"/>).
        /// </summary>
        public static string Working(TimeSpan running, string? detail, bool incorporating = false, string? files = null)
        {
            string text = (incorporating ? "Incorporating changes since the last AI call... " : "Working... ") + Duration(running);
            if (!string.IsNullOrEmpty(detail))
                text += " (" + detail + ")";
            return string.IsNullOrEmpty(files) ? text : text + "\n" + files;
        }

        /// <summary>What it is doing before Claude is asked, when the draft has pictures or attachments.</summary>
        public const string Reads = "reading your draft";

        /// <summary>"45 s", "3 min 20 s", "1 h 2 min".</summary>
        public static string Duration(TimeSpan time)
        {
            long seconds = time < TimeSpan.Zero ? 0 : (long)time.TotalSeconds;
            if (seconds < 60)
                return Number(seconds) + " s";
            if (seconds < 3600)
                return Number(seconds / 60) + " min " + Number(seconds % 60) + " s";
            return Number(seconds / 3600) + " h " + Number(seconds % 3600 / 60) + " min";
        }

        /// <summary>What the person reads when a request was ended for its silence.</summary>
        public static string NoSignOfLife(TimeSpan limit)
        {
            return "Claude Code gave no sign of life for " + Limit(limit) + ", so OutlookAI stopped it. Your draft stays as you have it. Please try again.";
        }

        /// <summary>What the person reads while the answer waits for a window that Outlook has open over the mail.</summary>
        public const string WaitsForOutlook = "Claude's answer is ready. It goes in once you have closed the window that Outlook has open over this email.";

        /// <summary>What the person reads when a request ended because its reply was closed, popped out or left for another mail.</summary>
        public const string LeftWithItsReply = "Your request ended when its reply left the reading pane, and nothing was put into that reply. Press the button again there if you still want it.";

        /// <summary>What the person reads after pressing Stop.</summary>
        public const string Stopped = "Stopped. Your draft stays as you have it.";

        private static string Limit(TimeSpan limit)
        {
            long seconds = (long)limit.TotalSeconds;
            if (seconds >= 60 && seconds % 60 == 0)
                return seconds == 60 ? "1 minute" : Number(seconds / 60) + " minutes";
            return seconds == 1 ? "1 second" : Number(seconds) + " seconds";
        }

        private static string Number(long value)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }
    }
}
