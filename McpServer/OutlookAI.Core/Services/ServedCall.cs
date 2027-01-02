// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Threading;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// One tool call as <see cref="HandedOutOnce"/> sees it: when it came in, and when its answer went out. An AI app can send
    /// several calls side by side, and then it has not read the answer to one of them when the next one runs.
    /// </summary>
    public sealed class ServedCall
    {
        private static readonly AsyncLocal<ServedCall?> Ambient = new AsyncLocal<ServedCall?>();

        // A count and no clock, so that of two moments one is always the earlier.
        private static long _moments;

        private readonly long _cameIn = Interlocked.Increment(ref _moments);
        private long _answered;

        /// <summary>
        /// The call that the code asking is at work for, or null outside the server, as in a test. Set by the server's one place
        /// around every tool.
        /// </summary>
        public static ServedCall? Current
        {
            get => Ambient.Value;
            set => Ambient.Value = value;
        }

        /// <summary>Its answer goes out now. One that several callers wait for goes out with the first.</summary>
        public void Answered()
        {
            Interlocked.CompareExchange(ref _answered, Interlocked.Increment(ref _moments), 0);
        }

        /// <summary>Whether this call came in after the answer to <paramref name="other"/> had gone out.</summary>
        internal bool CameInAfterTheAnswerTo(ServedCall other)
        {
            long answered = Interlocked.Read(ref other._answered);
            return answered != 0 && _cameIn > answered;
        }
    }
}
