// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.ComHost.Protocol
{
    /// <summary>
    /// Records how large the frames on this pipe get. outlook_health reports it beside
    /// <see cref="ComHostProtocol.MaxFrameBytes"/>, so that one can see how much room that limit leaves.
    /// <para>
    /// It counts for the life of the process, also over restarts of the COM host. Each process counts what it built and
    /// what it read back; only the MCP server's count is shown.
    /// </para>
    /// </summary>
    internal sealed class ComHostFrameMeter
    {
        /// <summary>One for the process, because it has to outlive every connection.</summary>
        internal static ComHostFrameMeter Shared { get; } = new ComHostFrameMeter();

        private long _largestFrameBytes;
        private int _framesRefusedTooLarge;

        /// <summary>The largest frame seen, in bytes and without its length prefix; 0 before the first.</summary>
        internal long LargestFrameBytes => Volatile.Read(ref _largestFrameBytes);

        /// <summary>
        /// How many frames were refused for their size. The caller of each was told "too large" and got no answer.
        /// </summary>
        internal int FramesRefusedTooLarge => Volatile.Read(ref _framesRefusedTooLarge);

        /// <summary>Notes a frame that was built or received whole.</summary>
        internal void RecordFrame(long payloadBytes)
        {
            long observed = Volatile.Read(ref _largestFrameBytes);
            while (payloadBytes > observed)
            {
                long previous = Interlocked.CompareExchange(ref _largestFrameBytes, payloadBytes, observed);
                if (previous == observed)
                {
                    return;
                }

                observed = previous;
            }
        }

        /// <summary>
        /// Notes a frame that was refused. It does not count as the largest: that number is about what crossed the pipe,
        /// and the error names the size of the refused one.
        /// </summary>
        internal void RecordRefusal()
        {
            _ = Interlocked.Increment(ref _framesRefusedTooLarge);
        }
    }
}
