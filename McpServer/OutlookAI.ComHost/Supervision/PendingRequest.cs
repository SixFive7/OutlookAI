// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Protocol;

namespace OutlookAI.ComHost.Supervision
{
    /// <summary>
    /// A request that was sent to the child. Its answer, its deadline and the end of the child's connection each end it, and
    /// only the first of them does. So an answer that was given on is never followed by a deadline that ends the child,
    /// which has the next request by then.
    /// </summary>
    internal sealed class PendingRequest : IDisposable
    {
        private int _callerCancelled;
        private int _ended;

        internal PendingRequest(string operation, long deadlineMilliseconds, int generation, bool countsTowardUnresponsive)
        {
            Operation = operation;
            DeadlineMilliseconds = deadlineMilliseconds;
            Generation = generation;
            CountsTowardUnresponsive = countsTowardUnresponsive;
        }

        /// <summary>Whether its caller stopped waiting for it; its deadline still stands.</summary>
        internal bool CallerCancelled => Volatile.Read(ref _callerCancelled) != 0;

        internal void MarkCallerCancelled()
        {
            Volatile.Write(ref _callerCancelled, 1);
        }

        internal string Operation { get; }

        internal long DeadlineMilliseconds { get; }

        /// <summary>The child it was sent to.</summary>
        internal int Generation { get; }

        /// <summary>
        /// Whether its deadline passing says that Outlook hangs
        /// (<see cref="ComHostPolicy.TimeoutIndicatesUnresponsiveness"/>).
        /// </summary>
        internal bool CountsTowardUnresponsive { get; }

        internal CancellationTokenSource DeadlineCts { get; } = new CancellationTokenSource();

        internal TaskCompletionSource<ComHostResponse> Completion { get; } =
            new TaskCompletionSource<ComHostResponse>(TaskCreationOptions.RunContinuationsAsynchronously);

        /// <summary>Whether the caller is the one that ends it, and then completes it.</summary>
        internal bool TryEnd()
        {
            return Interlocked.Exchange(ref _ended, 1) == 0;
        }

        internal void Answer(ComHostResponse response)
        {
            if (TryEnd())
            {
                Completion.SetResult(response);
            }
        }

        public void Dispose()
        {
            _ = TryEnd();
            try
            {
                DeadlineCts.Cancel();
            }
            catch (ObjectDisposedException)
            {
            }

            DeadlineCts.Dispose();
        }
    }
}
