// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// What outlook_health says of the way Outlook is reached. Only plain values, so that Core needs no reference to the
    /// COM host's assembly.
    /// </summary>
    public sealed class ComHostDiagnostics
    {
        public ComHostDiagnostics(
            string mode,
            string state,
            int? processId = null,
            int restartCount = 0,
            string? lastFailure = null,
            string? injectedFault = null,
            bool unresponsive = false,
            int consecutiveTimeouts = 0,
            long? largestFrameBytes = null,
            long? frameLimitBytes = null,
            int? framesRefusedTooLarge = null)
        {
            Unresponsive = unresponsive;
            ConsecutiveTimeouts = consecutiveTimeouts;
            Mode = mode;
            State = state;
            ProcessId = processId;
            RestartCount = restartCount;
            LastFailure = lastFailure;
            InjectedFault = injectedFault;
            LargestFrameBytes = largestFrameBytes;
            FrameLimitBytes = frameLimitBytes;
            FramesRefusedTooLarge = framesRefusedTooLarge;
        }

        /// <summary>"child-process" when Outlook is reached through the COM host, else "in-process".</summary>
        public string Mode { get; }

        /// <summary>none, starting, ready or faulted.</summary>
        public string State { get; }

        /// <summary>The COM host's process id, when one runs.</summary>
        public int? ProcessId { get; }

        /// <summary>
        /// How many times the COM host was replaced since this server started. A count that climbs means that Outlook keeps
        /// hanging.
        /// </summary>
        public int RestartCount { get; }

        /// <summary>
        /// What went wrong last since this server started, or null. A restart that works does not clear it, so that the
        /// count beside it can be explained.
        /// </summary>
        public string? LastFailure { get; }

        /// <summary>
        /// Whether requests are refused at once because Outlook did not answer several times in a row. Outlook is asked
        /// again after a pause, and one answer ends it.
        /// </summary>
        public bool Unresponsive { get; }

        /// <summary>Calls in a row without an answer in time; 0 once Outlook answers again.</summary>
        public int ConsecutiveTimeouts { get; }

        /// <summary>The fault a test has set, so that it is never taken for a real one.</summary>
        public string? InjectedFault { get; }

        /// <summary>
        /// The largest message that crossed the pipe to the COM host since this server started, in bytes; null without a
        /// pipe. A measurement and no problem: beside <see cref="FrameLimitBytes"/> it shows how much room is left. It
        /// survives a restart of the COM host.
        /// </summary>
        public long? LargestFrameBytes { get; }

        /// <summary>The size that a message may not pass.</summary>
        public long? FrameLimitBytes { get; }

        /// <summary>
        /// How many requests and answers were refused for their size. The caller of each got no answer and has to ask for less.
        /// </summary>
        public int? FramesRefusedTooLarge { get; }
    }
}
