// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Protocol;

namespace OutlookAI.ComHost.Supervision
{
    /// <summary>A request that was sent to the child and has no answer yet.</summary>
    internal sealed class PendingRequest : IDisposable
    {
        private int _callerCancelled;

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

        internal void Answer(ComHostResponse response)
        {
            _ = Completion.TrySetResult(response);
        }

        public void Dispose()
        {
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
