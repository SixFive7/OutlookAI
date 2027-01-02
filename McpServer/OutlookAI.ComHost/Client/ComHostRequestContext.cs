// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Client
{
    /// <summary>
    /// What a tool's call carries along to the COM host without a parameter in every method between: the client's
    /// cancellation, the time limits, and the name of the last operation. The tool layer sets it and
    /// <see cref="RemoteSessionProxy"/> reads it.
    /// <para>
    /// A limit per call bounds one round trip. A gateway operation can make many, so it also has an aggregate budget, and
    /// every call's deadline is cut to what is left of that.
    /// </para>
    /// <para>
    /// A cancel stops the waiting and not the deadline. The COM host serves one request at a time, so a call that hangs
    /// with nobody watching it would hold up every later one.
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
        /// What is left of the enclosing gateway operation's aggregate budget, never below 0, or null when none was
        /// declared.
        /// </summary>
        public static long? RemainingAggregateMilliseconds => CurrentAggregate.Value?.RemainingMilliseconds;

        /// <summary>
        /// Leaves <paramref name="milliseconds"/> out of the enclosing operation's aggregate budget: time a request waited
        /// for Outlook to start or for its turn. An update_draft that waited five minutes behind a scan would otherwise
        /// make its first step and have no time left for the second.
        /// </summary>
        internal static void DoNotCount(long milliseconds)
        {
            CurrentAggregate.Value?.DoNotCount(milliseconds);
        }

        /// <summary>
        /// True when the explicit budget of this call is for its own work, so that a fresh COM host may still get the
        /// connect floor on top of it. The check of recent mail sets it: otherwise its first run would have to fit the
        /// connection to Outlook into its own budget. outlook_health does not, because its 5 s are all the time it has.
        /// </summary>
        public static bool AllowConnectFloor => CurrentConnectFloorOptIn.Value;

        /// <summary>
        /// The last <see cref="OutlookAI.Core.Com.IOutlookSession"/> operation this request sent to the COM host, or null
        /// when it sent none. A read after a change does not take the change's place.
        /// <para>
        /// A <see cref="System.Runtime.InteropServices.COMException"/> or a stray cancellation reaches the tool layer
        /// without an operation's name, and the advice to call again is right after a read and wrong after a move or a send
        /// (<c>ComSessionOperations.IsRetryable</c>). Null means that no outcome may be stated: a failure before the first
        /// request changed nothing.
        /// </para>
        /// </summary>
        public static string? LastOperationName => CurrentTrace.Value?.Last;

        /// <summary>
        /// Starts recording the names of the operations that are sent for the current call. The <see cref="AsyncLocal{T}"/>
        /// holds an object that is written to, and not the name itself: what a <c>Task.Run</c> body assigns to an
        /// AsyncLocal does not come back to the caller that awaits it.
        /// </summary>
        public static IDisposable TraceOperations()
        {
            TraceScope scope = new TraceScope(CurrentTrace.Value);
            CurrentTrace.Value = new OperationTrace();
            return scope;
        }

        /// <summary>
        /// Records that <paramref name="operationName"/> is being sent. Does nothing when nobody is tracing.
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

            // Every Enter sets the whole state, so a scope that declares no aggregate does not inherit an older one.
            CurrentAggregate.Value = aggregateBudgetMilliseconds is > 0
                ? new AggregateBudget(Stopwatch.GetTimestamp(), aggregateBudgetMilliseconds.Value)
                : null;

            return scope;
        }

        /// <summary>
        /// The recorder behind <see cref="LastOperationName"/>. Volatile, because it is written on the pool thread that
        /// does the work and read on the thread that awaited it.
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
        /// One object for the whole operation, so that what one request leaves out is left out for the next one too.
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
