// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Client
{
    /// <summary>
    /// Ambient per-request state for calls that reach the COM host.
    /// <para>
    /// The service layer is synchronous across roughly 4,000 lines and 26 gateway call
    /// sites, and threading a <see cref="CancellationToken"/> through all of it would be
    /// a very large change for a small gain: the MCP SDK suppresses the response of a
    /// cancelled request regardless, so the token's only real job here is to stop the
    /// caller waiting. An <see cref="AsyncLocal{T}"/> carries it instead, set once by the
    /// tool layer and read by the session proxy.
    /// </para>
    /// <para>
    /// The same channel carries the AGGREGATE budget of the enclosing gateway operation.
    /// A per-call deadline bounds one round trip; a gateway operation is a lambda that may
    /// make many of them, and without an aggregate each one independently got a full
    /// budget, so the operation as a whole had no bound. <see cref="RemoteSessionProxy"/>
    /// shrinks every call's deadline to what is left.
    /// </para>
    /// <para>
    /// Note what this deliberately does NOT do: cancelling does not abandon the deadline.
    /// The supervisor keeps its watchdog armed for the abandoned operation, because the
    /// COM host serves requests serially and a wedged-but-unwatched call would otherwise
    /// block every later one.
    /// </para>
    /// </summary>
    public static class ComHostRequestContext
    {
        private static readonly AsyncLocal<CancellationToken> CurrentToken = new AsyncLocal<CancellationToken>();
        private static readonly AsyncLocal<long?> CurrentDeadlineOverride = new AsyncLocal<long?>();
        private static readonly AsyncLocal<AggregateBudget?> CurrentAggregate = new AsyncLocal<AggregateBudget?>();
        private static readonly AsyncLocal<bool> CurrentConnectFloorOptIn = new AsyncLocal<bool>();
        private static readonly AsyncLocal<OperationTrace?> CurrentTrace = new AsyncLocal<OperationTrace?>();

        /// <summary>The cancellation token of the MCP request being served, or None.</summary>
        public static CancellationToken Token => CurrentToken.Value;

        /// <summary>An explicit per-call deadline in milliseconds, or null for the policy default.</summary>
        public static long? DeadlineOverrideMilliseconds => CurrentDeadlineOverride.Value;

        /// <summary>
        /// What is left of the enclosing gateway operation's aggregate budget, or null when
        /// no enclosing operation declared one. Can go negative-in-spirit: the value is
        /// clamped at zero and the proxy refuses to dispatch below the dispatch floor.
        /// </summary>
        public static long? RemainingAggregateMilliseconds => CurrentAggregate.Value?.RemainingMilliseconds;

        /// <summary>
        /// Leaves <paramref name="milliseconds"/> out of the enclosing operation's aggregate budget: time a request waited for
        /// Outlook to start or for its turn. An update_draft that waited five minutes behind a scan would otherwise make its
        /// first step and have no time left for the second.
        /// </summary>
        internal static void DoNotCount(long milliseconds)
        {
            CurrentAggregate.Value?.DoNotCount(milliseconds);
        }

        /// <summary>
        /// True when this call's explicit budget is for its own WORK and the supervisor may
        /// still apply the cold-start connect floor on top of it.
        /// <para>
        /// An explicit budget normally outranks the floor, and it has to: outlook_health's
        /// 5 s probe was once silently widened to the floor, and health took 200 s+ to answer.
        /// But the freshness sweep's explicit budget, 30 s then, was suppressing the floor too,
        /// so on a FRESH host the very first search had to fit the COM attach and the whole
        /// sweep into it - on a machine where attaching to a large OST takes longer than that,
        /// the sweep could never succeed, and each attempt killed the host and restarted
        /// Outlook. So the caller says which it means.
        /// </para>
        /// </summary>
        public static bool AllowConnectFloor => CurrentConnectFloorOptIn.Value;

        /// <summary>
        /// The last <see cref="OutlookAI.Core.Com.IOutlookSession"/> operation this request
        /// dispatched to the COM host, or null when it dispatched none.
        /// <para>
        /// It exists for one job: a raw <see cref="System.Runtime.InteropServices.COMException"/>
        /// or a stray cancellation reaches the tool layer carrying no operation name, and the
        /// advice attached to it used to say "retry" to every caller alike - right for a read
        /// and, for a move or a send, an invitation to do it twice. The name is what
        /// <c>ComSessionOperations.IsRetryable</c> needs in order to answer honestly.
        /// </para>
        /// <para>
        /// It is the LAST call rather than the failing one, which is the best answer
        /// obtainable here and never a worse one: the COM host serves requests serially, so
        /// the last call dispatched is the one that was in flight. A read after a call that changes
        /// something does not take its place: what a failure then says has to cover the change. Null when nothing was
        /// dispatched, and callers must treat null as "do not state an outcome" rather than
        /// as a mutation, because a failure raised before any COM work changed nothing.
        /// </para>
        /// </summary>
        public static string? LastOperationName => CurrentTrace.Value?.Last;

        /// <summary>
        /// Starts recording dispatched operation names for the current logical call. The
        /// recorder is a mutable object held by an <see cref="AsyncLocal{T}"/> rather than a
        /// string value, and that is load-bearing: an AsyncLocal ASSIGNMENT made inside a
        /// <c>Task.Run</c> body does not flow back out to the awaiting caller, so a string
        /// would always read as null exactly where it is needed. The reference flows in, the
        /// proxy mutates the shared object, and the caller reads it after the await.
        /// </summary>
        public static IDisposable TraceOperations()
        {
            TraceScope scope = new TraceScope(CurrentTrace.Value);
            CurrentTrace.Value = new OperationTrace();
            return scope;
        }

        /// <summary>
        /// Records that <paramref name="operationName"/> is being dispatched. A no-op when
        /// nothing is tracing, so the session proxy never has to ask.
        /// </summary>
        public static void NoteOperation(string operationName)
        {
            OperationTrace? trace = CurrentTrace.Value;
            if (trace != null)
            {
                trace.Note(operationName);
            }
        }

        /// <summary>Establishes the ambient context for the current logical call.</summary>
        public static IDisposable Enter(
            CancellationToken cancellationToken,
            long? deadlineOverrideMilliseconds = null,
            long? aggregateBudgetMilliseconds = null,
            bool allowConnectFloor = false)
        {
            Scope scope = new Scope(
                CurrentToken.Value, CurrentDeadlineOverride.Value, CurrentAggregate.Value, CurrentConnectFloorOptIn.Value);
            CurrentToken.Value = cancellationToken;
            CurrentDeadlineOverride.Value = deadlineOverrideMilliseconds;
            CurrentConnectFloorOptIn.Value = allowConnectFloor;

            // Every Enter fully defines the ambient state, including clearing an aggregate
            // it does not declare - a scope that inherited a stale budget would bound work
            // it knows nothing about.
            CurrentAggregate.Value = aggregateBudgetMilliseconds is > 0
                ? new AggregateBudget(Stopwatch.GetTimestamp(), aggregateBudgetMilliseconds.Value)
                : null;

            return scope;
        }

        /// <summary>
        /// The mutable recorder behind <see cref="LastOperationName"/>. Volatile because it
        /// is written on the pool thread the service layer runs on and read on the thread
        /// that awaited it.
        /// </summary>
        private sealed class OperationTrace
        {
            private volatile string? _last;

            internal string? Last => _last;

            internal void Note(string operationName)
            {
                if (!string.IsNullOrWhiteSpace(operationName)
                    && (_last == null || ComSessionOperations.IsRetryable(_last) || !ComSessionOperations.IsRetryable(operationName)))
                {
                    _last = operationName;
                }
            }
        }

        private sealed class TraceScope : IDisposable
        {
            private readonly OperationTrace? _previous;
            private bool _disposed;

            internal TraceScope(OperationTrace? previous)
            {
                _previous = previous;
            }

            public void Dispose()
            {
                if (!_disposed)
                {
                    _disposed = true;
                    CurrentTrace.Value = _previous;
                }
            }
        }

        /// <summary>
        /// An aggregate budget as an absolute start plus a total, so it survives async hops. One object for the whole
        /// operation, so what a request in the supervisor leaves out is left out for the next one too.
        /// </summary>
        private sealed class AggregateBudget
        {
            private readonly long _startTimestamp;
            private long _totalMilliseconds;

            internal AggregateBudget(long startTimestamp, long totalMilliseconds)
            {
                _startTimestamp = startTimestamp;
                _totalMilliseconds = totalMilliseconds;
            }

            internal void DoNotCount(long milliseconds)
            {
                _ = Interlocked.Add(ref _totalMilliseconds, milliseconds);
            }

            internal long RemainingMilliseconds
            {
                get
                {
                    long elapsed = (long)Stopwatch.GetElapsedTime(_startTimestamp).TotalMilliseconds;
                    long remaining = Volatile.Read(ref _totalMilliseconds) - elapsed;
                    return remaining > 0 ? remaining : 0;
                }
            }
        }

        private sealed class Scope : IDisposable
        {
            private readonly CancellationToken _previousToken;
            private readonly long? _previousDeadline;
            private readonly AggregateBudget? _previousAggregate;
            private readonly bool _previousConnectFloorOptIn;
            private bool _disposed;

            internal Scope(
                CancellationToken previousToken,
                long? previousDeadline,
                AggregateBudget? previousAggregate,
                bool previousConnectFloorOptIn)
            {
                _previousToken = previousToken;
                _previousDeadline = previousDeadline;
                _previousAggregate = previousAggregate;
                _previousConnectFloorOptIn = previousConnectFloorOptIn;
            }

            public void Dispose()
            {
                if (_disposed)
                {
                    return;
                }

                _disposed = true;
                CurrentToken.Value = _previousToken;
                CurrentDeadlineOverride.Value = _previousDeadline;
                CurrentAggregate.Value = _previousAggregate;
                CurrentConnectFloorOptIn.Value = _previousConnectFloorOptIn;
            }
        }
    }
}
