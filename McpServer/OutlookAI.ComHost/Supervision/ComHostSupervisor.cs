// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO.Pipes;
using System.Runtime.Versioning;
using System.Text.Json;
using OutlookAI.Core.AddIn;
using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Supervision
{
    /// <summary>
    /// Owns the COM child: starts it, talks to it, limits every request, and ends it when one passes its deadline.
    /// <para>
    /// One request is with the child at a time and the others wait here for their turn (<see cref="_turn"/>). A deadline
    /// starts when its request is sent, so only the request that is running can end the child. One whose wait is up before
    /// its turn was never sent (<see cref="OutlookBusyException"/>).
    /// </para>
    /// <para>
    /// A deadline runs on when the client cancels: the call may hang inside Outlook, and every later request would wait
    /// behind it.
    /// </para>
    /// </summary>
    [SupportedOSPlatform("windows")]
    internal sealed class ComHostSupervisor : IDisposable
    {
        private const string ChildExeName = "OutlookAI.ComHost.exe";

        private readonly Func<bool> _setupIsRunning;
        private readonly Func<OutlookStartObservation> _look;
        private readonly IReadOnlyDictionary<string, string>? _childEnvironment;

        /// <summary>
        /// Held by the one request that is with the child, from before the child is started for it until it is
        /// answered or reclaimed - also after its caller stopped waiting. Never disposed: a request still waiting
        /// for its turn at shutdown must get it and find the supervisor gone, not wait for good.
        /// </summary>
        private readonly SemaphoreSlim _turn = new SemaphoreSlim(1, 1);
        private readonly ConcurrentDictionary<long, PendingRequest> _pending = new ConcurrentDictionary<long, PendingRequest>();
        private readonly object _stateLock = new object();

        private ChildJobObject? _job;
        private Process? _child;
        private NamedPipeServerStream? _pipe;
        private CancellationTokenSource? _childCts;
        private long _nextId;
        private volatile ComHostState _state = ComHostState.None;
        private int _consecutiveStartFailures;
        private long _lastStartFailureTimestamp;
        private int _restartCount;

        /// <summary>
        /// Goes up with every child, and ending one names it, so that a late kill cannot end the child that came after it
        /// (<see cref="TearDownChild"/>).
        /// </summary>
        private int _generation;
        private string? _lastFailureMessage;
        private bool _childHasServed;
        private int _consecutiveTimeouts;
        private long _lastTimeoutTimestamp;
        private long _lastStartAttemptTimestamp;
        private Task<Exception?> _warmUp = Task.FromResult<Exception?>(null);
        private volatile Exception? _warmUpFailure;
        private volatile string? _runningOperation;
        private string? _lastGateLogged;
        private bool _disposed;

        /// <param name="childEnvironment">Test seam: extra variables for the child, e.g. an injected fault. Production passes none.</param>
        /// <param name="forcedLiveness">Test seam: <see cref="LivenessOverrideVariable"/> for this supervisor alone.</param>
        /// <param name="setupIsRunning">Test seam: whether OutlookAI's setup is running. Production asks Windows.</param>
        /// <param name="look">Test seam: what a look at Outlook finds. Production looks.</param>
        internal ComHostSupervisor(
            IReadOnlyDictionary<string, string>? childEnvironment = null,
            OutlookLivenessState? forcedLiveness = null,
            Func<bool>? setupIsRunning = null,
            Func<OutlookStartObservation>? look = null)
        {
            _setupIsRunning = setupIsRunning ?? OutlookComSession.IsInstallerMutexHeld;
            _look = look ?? (() => OutlookStartObserver.Observe());
            _childEnvironment = childEnvironment;
            ForcedLiveness = forcedLiveness ?? LivenessOverride;
        }

        /// <summary>Test seam: the state Outlook is taken to be in, or null to ask Windows. A test changes it while a request waits.</summary>
        internal OutlookLivenessState? ForcedLiveness { get; set; }

        /// <summary>
        /// Raised when what was read from Outlook may be about another one by the next call: the child reports that its Outlook
        /// went away, or the child is gone, which then cannot tell. On the thread that reads the child's answers, so a
        /// listener asks nothing of Outlook and waits for nothing that does.
        /// </summary>
        internal event Action? OutlookGone;

        internal ComHostState State => _state;

        /// <summary>
        /// Whether the child has given an answer from Outlook. Before its first one it may still be connecting, which can take
        /// far longer than any question.
        /// </summary>
        internal bool HasReachedOutlook => _state == ComHostState.Ready && Volatile.Read(ref _childHasServed);

        /// <summary>How many times the child was replaced.</summary>
        internal int RestartCount => Volatile.Read(ref _restartCount);

        /// <summary>Timeouts in a row; 0 once Outlook answers again.</summary>
        internal int ConsecutiveTimeouts => Volatile.Read(ref _consecutiveTimeouts);

        /// <summary>Whether requests are refused at once because Outlook does not answer.</summary>
        internal bool IsUnresponsive => Breaker != BreakerVerdict.Closed;

        private BreakerVerdict Breaker => ComHostPolicy.DecideBreaker(
            ConsecutiveTimeouts, MillisecondsSince(Volatile.Read(ref _lastTimeoutTimestamp)));

        /// <summary>The child's process id, or null when none runs.</summary>
        internal int? ChildProcessId
        {
            get
            {
                lock (_stateLock)
                {
                    try
                    {
                        return _child is { HasExited: false } ? _child.Id : null;
                    }
                    catch (InvalidOperationException)
                    {
                        return null;
                    }
                }
            }
        }

        /// <summary>What went wrong last in this server's life, for outlook_health; null when nothing did.</summary>
        internal string? LastFailureMessage
        {
            get
            {
                lock (_stateLock)
                {
                    return _lastFailureMessage;
                }
            }
        }

        /// <summary>
        /// Test seam: an environment variable with the state Outlook is taken to be in, such as <c>responsive</c>. Without
        /// it the gate would refuse an Outlook that is hung or absent, and the tests of the deadline and the kill would
        /// never get past it.
        /// </summary>
        internal const string LivenessOverrideVariable = "OUTLOOKAI_COMHOST_LIVENESS";

        private static readonly OutlookLivenessState? LivenessOverride = ReadLivenessOverride();

        private static OutlookLivenessState? ReadLivenessOverride()
        {
            string? raw = Environment.GetEnvironmentVariable(LivenessOverrideVariable);
            return Enum.TryParse(raw, ignoreCase: true, out OutlookLivenessState parsed) ? parsed : null;
        }

        /// <summary>
        /// Asks Windows about Outlook before anything is spent on COM. A hung Outlook is refused at once and not at a
        /// deadline. One that is starting is waited for. One that does not run is started, at most once per
        /// <see cref="ComHostPolicy.AutostartCooldownMilliseconds"/>, and not for a request that is
        /// <paramref name="onlyWhileOutlookRuns"/>.
        /// </summary>
        private void GateOutlookLiveness(string operation, bool onlyWhileOutlookRuns)
        {
            // Win32 and the registry only, so nothing here can block on Outlook.
            OutlookStartObservation observation = ForcedLiveness is OutlookLivenessState forced
                ? OutlookStartObservation.AsIf(forced, "forced by " + LivenessOverrideVariable)
                : _look();
            OutlookStartVerdict start = OutlookStartPolicy.Decide(observation.ToFacts());
            OutlookStartRecord.NoteWhatWasSeen(observation, start);
            LogGateTransition(observation, start);

            bool closing = start.ReasonCode == OutlookStartPolicy.ClosingCode;
            if ((closing || start.Stuck == OutlookStuckKind.NotClosed) && ChildProcessId != null && _turn.Wait(0))
            {
                // Told to quit by another program, Outlook does not end before the last one that uses it has let go, and
                // nothing tells the child. While a request is with the child, a later look does this, also when Outlook
                // has taken too long by then: it may be this child that it waits for.
                LetGoOfOutlook(start.ReasonCode);
            }

            bool notRunning = start.State == OutlookStartState.NotRunning;

            // An Outlook on its way out counts as starting. A step of a reading beside the tools ends there, and a question
            // about how things are is told that Outlook is starting.
            if ((notRunning && onlyWhileOutlookRuns)
                || (start.State == OutlookStartState.Settling && ComSessionOperations.NeverStartsOutlook(operation)))
            {
                throw new OutlookUnavailableException("Outlook was closed, or is starting or closing, so it was not asked.");
            }

            if (notRunning && _setupIsRunning())
            {
                // Said here, because the gate would otherwise answer "Outlook is being started" for as long as setup runs.
                throw OutlookUnavailableException.ForSetup();
            }

            switch (start.State)
            {
                case OutlookStartState.Ready:
                    return;

                case OutlookStartState.NotResponding:
                    // The report says how to end that Outlook. The user does that; OutlookAI never does.
                    RecordFailure($"Outlook is not responding ({start.Reason}); requests needing it are refused immediately.");
                    throw new OutlookNotRespondingException(
                        OutlookHangReport.DescribeNow(start, observation), start.RetryAfterSeconds, observation.Windows.ProcessId);

                case OutlookStartState.Settling:
                    if (!closing)
                    {
                        _ = BeginWarmUp(startsOutlook: false);
                    }

                    throw new ComHostStartingException(start.RetryAfterSeconds, start.Reason);
            }

            long untilTheNextStart = ComHostPolicy.AutostartCooldownMilliseconds - MillisecondsSince(Volatile.Read(ref _lastStartAttemptTimestamp));
            if (untilTheNextStart > 0)
            {
                if (_warmUpFailure is { } failure)
                {
                    // So that an Outlook that cannot be started is not "being started" for as long as anybody asks.
                    throw OutlookUnavailableException.StartFailed(failure);
                }

                throw new ComHostStartingException((int)((untilTheNextStart + 999) / 1000), "a start was attempted moments ago");
            }

            _ = BeginWarmUp(startsOutlook: true);
            throw new ComHostStartingException(OutlookStartPolicy.StartRetryAfterSeconds, "Outlook was not running and is being started");
        }

        /// <summary>Writes the gate's verdict to the start log when it changes, and not at every request.</summary>
        private void LogGateTransition(OutlookStartObservation observation, OutlookStartVerdict start)
        {
            string key = (observation.Windows.ProcessId?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "-")
                + "/" + start.ReasonCode;
            lock (_stateLock)
            {
                if (string.Equals(_lastGateLogged, key, StringComparison.Ordinal))
                {
                    return;
                }

                _lastGateLogged = key;
            }

            OutlookStartLog.Write(
                "gate.verdict",
                OutlookStartLog.Field("state", start.ReasonCode),
                OutlookStartLog.Field("outlook", observation.Windows.ProcessId),
                OutlookStartLog.Field("ageMs", observation.AgeMilliseconds),
                OutlookStartLog.Field("liveness", observation.Windows.State.ToString()),
                OutlookStartLog.Field("hasWindow", observation.Windows.ProcessId == null ? null : observation.Windows.HasVisibleWindow),
                OutlookStartLog.Field("addIn", observation.AddIn.Present ? "stamped" : observation.AddIn.Expected ? "expected" : "not-expected"),
                OutlookStartLog.Field("lockHeldElsewhere", observation.ConnectLockHeldElsewhere ? true : (bool?)null),
                OutlookStartLog.Field("lockAbandoned", observation.ConnectLockAbandoned ? true : (bool?)null));
        }

        /// <summary>
        /// Starts the COM host in the background and asks Outlook for its profile's name, the cheapest question there is, which
        /// also connects the host to Outlook. Returns when that has ended, with what went wrong or null; while one is under
        /// way, every caller gets that one. It has the time a connection may take, so a caller that stops waiting for it ends
        /// nothing.
        /// </summary>
        /// <param name="startsOutlook">
        /// Whether Outlook may be started for it. Only where the gate found none: every other question is about an Outlook that
        /// runs, and one that closes meanwhile stays closed.
        /// </param>
        private Task<Exception?> BeginWarmUp(bool startsOutlook)
        {
            lock (_stateLock)
            {
                if (!_warmUp.IsCompleted)
                {
                    return _warmUp;
                }

                _warmUpFailure = null;
                if (startsOutlook)
                {
                    Volatile.Write(ref _lastStartAttemptTimestamp, Stopwatch.GetTimestamp());
                }

                return _warmUp = Task.Run(async () =>
                {
                    try
                    {
                        if (startsOutlook)
                        {
                            OutlookStartLog.Write("gate.start", OutlookStartLog.Field("reason", "not-running"));
                        }

                        _ = await InvokeAsync(
                                nameof(OutlookAI.Core.Com.IOutlookSession.GetProfileName),
                                null,
                                ComHostOperationClass.Connect,
                                null,
                                allowConnectFloor: false,
                                CancellationToken.None,
                                throughGates: false,
                                asksHowThingsAre: !startsOutlook)
                            .ConfigureAwait(false);
                        return null;
                    }
                    catch (Exception ex)
                    {
                        // Of a start, this is what the callers that wait for it are told, and the next start is a cooldown
                        // away from the end of this one. Of an Outlook that ran, it says nothing: the gate looks again, and
                        // starts Outlook when it had been closing.
                        if (startsOutlook)
                        {
                            _warmUpFailure = ex;
                            Volatile.Write(ref _lastStartAttemptTimestamp, Stopwatch.GetTimestamp());
                        }

                        return ex;
                    }
                });
            }
        }

        /// <summary>
        /// Waits for the one question whether Outlook answers, for at most <paramref name="limitMilliseconds"/>, and returns
        /// null when it does, else what <paramref name="operation"/> is refused with. Asked at the end of a pause, when the
        /// caller's own request would cost its whole deadline every time, and for a caller with a limit of its own before its
        /// request goes to a child that may still be connecting. Connecting can take longer than a caller waits here: the
        /// question then goes on, and the next caller waits for the same one.
        /// </summary>
        private async Task<Exception?> AskWhetherOutlookAnswersAsync(
            string operation, long limitMilliseconds, CancellationToken cancellationToken)
        {
            Task<Exception?> question = BeginWarmUp(startsOutlook: false);
            _ = await Task
                .WhenAny(question, Task.Delay(TimeSpan.FromMilliseconds(limitMilliseconds), cancellationToken))
                .ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            return question.IsCompleted
                ? await question.ConfigureAwait(false)
                : new ComHostTimeoutException(operation, limitMilliseconds);
        }

        /// <summary>
        /// The same request from a caller that set no limit of its own, which is every tool but outlook_health. It waits
        /// for an Outlook that is starting and for its turn, and neither wait counts as time the request itself used.
        /// <para>
        /// The gate ends the wait for a start: with Outlook up, with what went wrong, or, once
        /// <see cref="OutlookStartPolicy.StartingLimitMilliseconds"/> have passed, with the report of an Outlook that does
        /// not respond. The limit here (<see cref="ComHostPolicy.LongestWaitFor"/>) is for a start that none of these ends.
        /// </para>
        /// </summary>
        internal async Task<ComHostInvocationResult> InvokeWhenReadyAsync(
            string operation,
            object? arguments,
            ComHostOperationClass operationClass,
            long deadlineMilliseconds,
            bool allowConnectFloor,
            CancellationToken cancellationToken)
        {
            for (long waited = 0; ;)
            {
                try
                {
                    return await InvokeAsync(
                            operation, arguments, operationClass, deadlineMilliseconds, allowConnectFloor, cancellationToken, waitsForItsTurn: true)
                        .ConfigureAwait(false);
                }
                catch (ComHostStartingException) when (waited < ComHostPolicy.LongestWaitFor(deadlineMilliseconds))
                {
                    // Raised at the gate, so nothing was sent.
                    long since = Stopwatch.GetTimestamp();
                    await Task.Delay(OutlookStartPolicy.SettlePollMilliseconds, cancellationToken).ConfigureAwait(false);
                    long paused = MillisecondsSince(since);
                    waited += paused;
                    ComHostRequestContext.DoNotCount(paused);
                }
            }
        }

        /// <summary>
        /// Sends a request to the child and waits for its answer, after the gates: the look at Outlook, the breaker and its
        /// one cheap question. <paramref name="throughGates"/> is false for that question itself, which the gates would refuse.
        /// <para>
        /// <paramref name="asksHowThingsAre"/> is for a caller that wants to know and not to work, as outlook_health: it is
        /// answered within its limit, and Outlook is not started for it. Before such a request, when it only reads, a child
        /// that may still be connecting to Outlook gets the question above, because at the end of a limit that short it
        /// would be ended.
        /// </para>
        /// </summary>
        /// <exception cref="ComHostTimeoutException">
        /// The deadline passed, and the child was ended; or the caller's limit passed, and the child goes on.
        /// </exception>
        /// <exception cref="ComHostUnavailableException">No child could be started.</exception>
        /// <exception cref="OutlookBusyException">
        /// An earlier request kept the child busy until this one's time was up.
        /// </exception>
        /// <exception cref="ComHostStartingException">Outlook is starting; nothing was sent.</exception>
        internal async Task<ComHostInvocationResult> InvokeAsync(
            string operation,
            object? arguments,
            ComHostOperationClass operationClass,
            long? deadlineOverrideMilliseconds,
            bool allowConnectFloor,
            CancellationToken cancellationToken,
            bool throughGates = true,
            bool waitsForItsTurn = false,
            bool asksHowThingsAre = false)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);

            long deadline = ComHostPolicy.DeadlineFor(operationClass, deadlineOverrideMilliseconds);
            bool readsOnly = ComSessionOperations.IsRetryable(operation);
            bool onlyWhileOutlookRuns = asksHowThingsAre || ComSessionOperations.NeverStartsOutlook(operation);

            string? busyWith = null;
            long queuedMilliseconds = 0;
            if (throughGates)
            {
                GateOutlookLiveness(operation, onlyWhileOutlookRuns);

                long askedSince = Stopwatch.GetTimestamp();
                if (Breaker == BreakerVerdict.HalfOpen)
                {
                    _ = await AskWhetherOutlookAnswersAsync(
                            operation, Math.Min(ComHostPolicy.HealthProbeDeadlineMilliseconds, deadline), cancellationToken)
                        .ConfigureAwait(false);
                }

                if (IsUnresponsive)
                {
                    throw DoesNotAnswer();
                }

                // Not behind another request, which connects by itself: its caller is told what Outlook is at work on.
                if (asksHowThingsAre && readsOnly && !HasReachedOutlook && (_turn.CurrentCount > 0 || !_warmUp.IsCompleted)
                    && await AskWhetherOutlookAnswersAsync(operation, deadline, cancellationToken).ConfigureAwait(false) is Exception refusal)
                {
                    throw refusal;
                }

                if (asksHowThingsAre)
                {
                    queuedMilliseconds = MillisecondsSince(askedSince);
                }
            }

            if (!await _turn.WaitAsync(0, cancellationToken).ConfigureAwait(false))
            {
                busyWith = _runningOperation ?? string.Empty;
                long queuedSince = Stopwatch.GetTimestamp();
                long turnWait = waitsForItsTurn ? ComHostPolicy.LongestWaitFor(deadline) : deadline;
                if (!await _turn
                    .WaitAsync(TimeSpan.FromMilliseconds(Math.Max(0, turnWait - queuedMilliseconds)), cancellationToken)
                    .ConfigureAwait(false))
                {
                    throw new OutlookBusyException(operation, busyWith, turnWait);
                }

                queuedMilliseconds += Math.Max(1, MillisecondsSince(queuedSince));
                if (waitsForItsTurn)
                {
                    ComHostRequestContext.DoNotCount(queuedMilliseconds);
                }
            }

            bool leftToWatchdog = false;
            ComHostResponse? response = null;
            try
            {
                if (queuedMilliseconds > 0)
                {
                    RecheckAfterTheQueue(operation, throughGates, onlyWhileOutlookRuns);
                }

                _runningOperation = operation;
                deadline = ComHostPolicy.DeadlineAfterQueue(readsOnly, operationClass, deadline);

                // The first operation on a new child also pays for connecting to Outlook, which may have to start. A caller
                // whose budget is for the work alone, as that of the check of recent mail, says so with allowConnectFloor, and
                // its request gets more time then. The 5 s of outlook_health are for everything together.
                if (allowConnectFloor
                    && !Volatile.Read(ref _childHasServed)
                    && deadline < ComHostPolicy.ConnectFloorMilliseconds)
                {
                    deadline = ComHostPolicy.ConnectFloorMilliseconds;
                }

                // How long the caller still waits. Where it set the limit its time in the queue counts, and a request that
                // only reads never takes longer: outlook_health's 5 s are 5 s of health.
                long patience = ComHostPolicy.PatienceAfterQueue(readsOnly, deadline, waitsForItsTurn ? 0 : queuedMilliseconds);
                if (patience <= 0)
                {
                    throw LimitPassed(operation, busyWith, deadline);
                }

                // The start of a child has a limit of its own, made from this deadline, whose clock starts after it.
                //
                // It takes no notice of a cancel, which the next line answers. Ending the start half way would count as a
                // host that does not start, and three of those pause every start. A host that is up serves whoever comes
                // next.
                bool callerDeclaredBudget = deadlineOverrideMilliseconds is > 0 && !allowConnectFloor;
                await EnsureStartedAsync(ComHostPolicy.HandshakeBudgetFor(deadline, callerDeclaredBudget))
                    .ConfigureAwait(false);

                // The last point where a cancel means it never happened. After it a request that changes something is
                // waited for to its answer or its deadline, whoever has left: the service still has to register the draft,
                // write the audit line and keep the new ids.
                cancellationToken.ThrowIfCancellationRequested();
                CancellationToken stopsTheWait = readsOnly ? cancellationToken : CancellationToken.None;

                long id = Interlocked.Increment(ref _nextId);
                byte[] frame = FrameOf(id, operation, arguments, onlyWhileOutlookRuns);
                PendingRequest pending = new PendingRequest(
                    operation,
                    deadline,
                    CurrentGeneration(),
                    countsTowardUnresponsive: ComHostPolicy.TimeoutIndicatesUnresponsiveness(
                        operationClass, readsOnly ? deadlineOverrideMilliseconds : deadline));
                if (!_pending.TryAdd(id, pending))
                {
                    throw new InvalidOperationException("Duplicate request id.");
                }

                ArmDeadline(pending);

                string outcome = MutationOutcome.Unchanged;
                try
                {
                    NamedPipeServerStream pipe = ConnectedPipe();
                    outcome = MutationOutcome.ForInterrupted(operation);

                    // Not before this: an operation that was never sent, as one that is too large, did nothing.
                    ComHostRequestContext.NoteOperation(operation);
                    await pipe.WriteAsync(frame).ConfigureAwait(false);
                    await pipe.FlushAsync().ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    _ = _pending.TryRemove(id, out _);
                    pending.Dispose();
                    throw new ComHostUnavailableException(
                        "The request could not be sent to the helper process that drives Outlook.", outcome, ex);
                }

                Task<ComHostResponse> answer = pending.Completion.Task;
                await ((Task)answer)
                    .WaitAsync(patience < deadline ? TimeSpan.FromMilliseconds(patience) : Timeout.InfiniteTimeSpan, stopsTheWait)
                    .ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
                if (!answer.IsCompleted)
                {
                    // The caller stopped waiting, but the call may hang inside Outlook. So the request stays registered
                    // with its deadline armed. An answer, the deadline or a lost host ends it, and only then does the next
                    // request get its turn.
                    pending.MarkCallerCancelled();
                    leftToWatchdog = true;
                    _ = answer.ContinueWith(
                        completed =>
                        {
                            _ = _pending.TryRemove(id, out PendingRequest? _);
                            pending.Dispose();
                            ReleaseTurnAfter(completed.IsCompletedSuccessfully ? completed.Result : null);
                        },
                        CancellationToken.None,
                        TaskContinuationOptions.ExecuteSynchronously,
                        TaskScheduler.Default);
                    stopsTheWait.ThrowIfCancellationRequested();
                    throw LimitPassed(operation, busyWith, deadline);
                }

                _ = _pending.TryRemove(id, out _);
                pending.Dispose();
                response = await answer.ConfigureAwait(false);

                if (!response.Ok)
                {
                    throw ComHostErrorMapper.ToException(
                        response.Error
                            ?? new ComHostError { Type = "Exception", Message = "The helper process that drives Outlook reported a failure with no detail." },
                        operation);
                }

                return new ComHostInvocationResult(response.Result, response.Outputs);
            }
            finally
            {
                if (!leftToWatchdog)
                {
                    ReleaseTurnAfter(response);
                }
            }
        }

        /// <summary>
        /// What a request that waited for its turn asks again, because the one before it may have found Outlook hung.
        /// </summary>
        private void RecheckAfterTheQueue(string operation, bool throughGates, bool onlyWhileOutlookRuns)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (!throughGates)
            {
                return;
            }

            GateOutlookLiveness(operation, onlyWhileOutlookRuns);
            if (Breaker == BreakerVerdict.Open)
            {
                throw DoesNotAnswer();
            }
        }

        /// <summary>
        /// What a caller is told whose own limit passed: what Outlook was busy with before it, which took all or part of that
        /// time, or, when that was nothing (<paramref name="busyWith"/> is null), that Outlook did not answer.
        /// </summary>
        private static Exception LimitPassed(string operation, string? busyWith, long limitMilliseconds)
        {
            return busyWith == null
                ? new ComHostTimeoutException(operation, limitMilliseconds)
                : new OutlookBusyException(operation, busyWith, limitMilliseconds);
        }

        private ComHostUnresponsiveException DoesNotAnswer()
        {
            return new ComHostUnresponsiveException(ConsecutiveTimeouts, OutlookStartPolicy.NotRespondingRetryAfterSeconds);
        }

        private void ReleaseTurn()
        {
            _runningOperation = null;
            _ = _turn.Release();
        }

        /// <summary>
        /// Gives the turn on after <paramref name="answer"/>, also when its caller has left. A connection that gave up on
        /// Outlook holds objects that it cannot give back, because that is a call into an Outlook that does not answer. They
        /// go with the child, so it is ended.
        /// </summary>
        private void ReleaseTurnAfter(ComHostResponse? answer)
        {
            if (answer?.Ok == true)
            {
                Volatile.Write(ref _childHasServed, true);

                // Outlook answers again. A call that failed would say nothing about that.
                Volatile.Write(ref _consecutiveTimeouts, 0);
            }

            if (string.Equals(answer?.Error?.Type, nameof(OutlookNotRespondingException), StringComparison.Ordinal))
            {
                LetGoOfOutlook("not-responding");
            }
            else
            {
                ReleaseTurn();
            }
        }

        /// <summary>
        /// Ends the child, so that everything it holds of Outlook is let go, and gives the turn on when it is gone. For a
        /// caller that has the turn, so that no request is with the child. In the background: only the next request waits
        /// for it.
        /// </summary>
        private void LetGoOfOutlook(string why)
        {
            int? child = ChildProcessId;
            _ = Task.Run(() =>
            {
                try
                {
                    lock (_stateLock)
                    {
                        _state = ComHostState.None;
                    }

                    TearDownChild(graceMilliseconds: ShutdownExitGraceMilliseconds);
                }
                finally
                {
                    ReleaseTurn();
                }

                // After it, as every line about the end of a child: a disk that is slow to take it holds up no request.
                OutlookStartLog.Write("host.let-go", OutlookStartLog.Field("reason", why), OutlookStartLog.Field("comHost", child));
            });
        }

        /// <summary>Starts the clock of a request's deadline, which the caller's cancel does not stop.</summary>
        private void ArmDeadline(PendingRequest pending)
        {
            _ = Task.Delay(TimeSpan.FromMilliseconds(pending.DeadlineMilliseconds), pending.DeadlineCts.Token)
                .ContinueWith(
                    _ => DeadlinePassed(pending),
                    CancellationToken.None,
                    TaskContinuationOptions.OnlyOnRanToCompletion | TaskContinuationOptions.ExecuteSynchronously,
                    TaskScheduler.Default);
        }

        /// <summary>Ends a request whose deadline has passed, and the child with it, unless the request has ended.</summary>
        internal void DeadlinePassed(PendingRequest pending)
        {
            // The end of a child that is gone ends its request, and says so.
            if (!IsChildAlive(pending.Generation) || !pending.TryEnd())
            {
                return;
            }

            int? child = ChildProcessId;

            // Nothing else gets a blocked COM call back. The order matters:
            //
            // 1. The replacement is recorded before the caller is let go, because its next request comes at once and must
            // not find a host that still looks ready.
            //
            // 2. The request ends as a timeout before the kill. The kill breaks the connection, which ends every open
            // request as "the host stopped" and would hide the cause.
            //
            // 3. The kill comes after that, because nothing waits for it, and then the line in the log.
            //
            // Only an expiry that says something about Outlook counts toward the breaker. Otherwise two slow searches of a
            // large mailbox would stop every request for a while.
            if (pending.CountsTowardUnresponsive)
            {
                CountTimeout(Stopwatch.GetTimestamp());
            }

            BeginReplacement(pending.Generation, pending.CountsTowardUnresponsive
                ? $"'{pending.Operation}' had no answer within {ComOperationBudgets.InSeconds(pending.DeadlineMilliseconds)}; the helper process was restarted."
                : $"'{pending.Operation}' ran past the {ComOperationBudgets.InSeconds(pending.DeadlineMilliseconds)} its caller set for it, so the "
                  + "helper process was restarted. That alone does not mean that Outlook is not responding.");
            pending.Completion.SetException(
                new ComHostTimeoutException(pending.Operation, pending.DeadlineMilliseconds));
            KillChild(pending.Generation);
            OutlookStartLog.Write(
                "host.killed",
                OutlookStartLog.Field("operation", pending.Operation),
                OutlookStartLog.Field("deadlineMs", pending.DeadlineMilliseconds),
                OutlookStartLog.Field("callerCancelled", pending.CallerCancelled),
                OutlookStartLog.Field("comHost", child));
        }

        /// <summary>Counts a deadline that passed at <paramref name="timestamp"/> toward the breaker.</summary>
        internal void CountTimeout(long timestamp)
        {
            Interlocked.Increment(ref _consecutiveTimeouts);
            Volatile.Write(ref _lastTimeoutTimestamp, timestamp);
        }

        private async Task EnsureStartedAsync(long handshakeBudgetMilliseconds)
        {
            if (_state == ComHostState.Ready)
            {
                return;
            }

            int failures = Volatile.Read(ref _consecutiveStartFailures);
            if (ComHostPolicy.IsInStartBackoff(failures, MillisecondsSince(Volatile.Read(ref _lastStartFailureTimestamp))))
            {
                throw new ComHostUnavailableException(
                    $"The helper process that drives Outlook failed to start {failures} times in a row; "
                    + "further attempts are paused briefly. Check outlook_health.");
            }

            // Only the request that holds the turn comes here, so nobody else is starting a child.
            await StartChildAsync(handshakeBudgetMilliseconds).ConfigureAwait(false);
        }

        /// <summary>The number of the current child.</summary>
        internal int CurrentGeneration()
        {
            lock (_stateLock)
            {
                return _generation;
            }
        }

        private async Task StartChildAsync(long handshakeBudgetMilliseconds)
        {
            TearDownChild();
            Volatile.Write(ref _childHasServed, false);

            string exePath = ResolveChildExecutable();
            string pipeName = ComHostProtocol.NewPipeName();

            NamedPipeServerStream pipe = ComHostProtocol.ListenOn(pipeName);

            ProcessStartInfo startInfo = new ProcessStartInfo(exePath)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardError = true,
                // Without this the child would run in the server's folder, which an app may set to the user's project.
                WorkingDirectory = Path.GetDirectoryName(exePath) ?? Environment.CurrentDirectory,
            };
            startInfo.Environment[ComHostProtocol.PipeNameVariable] = pipeName;
            startInfo.Environment[ComHostProtocol.ParentPidVariable] =
                Environment.ProcessId.ToString(System.Globalization.CultureInfo.InvariantCulture);
            foreach (KeyValuePair<string, string> variable in OwnRuntimeVariables())
            {
                startInfo.Environment[variable.Key] = variable.Value;
            }

            foreach (KeyValuePair<string, string> variable in _childEnvironment ?? new Dictionary<string, string>())
            {
                startInfo.Environment[variable.Key] = variable.Value;
            }

            Process child;
            try
            {
                child = Process.Start(startInfo)
                    ?? throw new ComHostUnavailableException($"Process.Start returned no process for {exePath}.");
            }
            catch (Exception ex) when (ex is not ComHostUnavailableException)
            {
                pipe.Dispose();
                NoteStartFailure(ex.Message);
                throw new ComHostUnavailableException($"The helper process that drives Outlook could not be started: {exePath}.", ex);
            }

            ChildJobObject job = ChildJobObject.CreateOrInert();
            _ = job.TryAssign(child);

            CancellationTokenSource childCts = new CancellationTokenSource();
            TaskCompletionSource<bool> ready = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

            int generation;
            bool disposed;
            lock (_stateLock)
            {
                _pipe = pipe;
                _child = child;
                _job = job;
                _childCts = childCts;
                _state = ComHostState.Starting;
                generation = ++_generation;
                disposed = _disposed;
            }

            if (disposed)
            {
                // This supervisor was disposed while the child started, and found none to end.
                TearDownChild();
                throw new ObjectDisposedException(nameof(ComHostSupervisor));
            }

            DrainStandardError(child);

            // One clock for both halves, connecting and getting ready.
            Stopwatch handshake = Stopwatch.StartNew();
            try
            {
                using CancellationTokenSource connectCts =
                    CancellationTokenSource.CreateLinkedTokenSource(childCts.Token);
                connectCts.CancelAfter(TimeSpan.FromMilliseconds(handshakeBudgetMilliseconds));
                await pipe.WaitForConnectionAsync(connectCts.Token).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                // Says what happened: not every failure here is a timeout.
                string reason = ex is OperationCanceledException
                    ? $"the helper process that drives Outlook did not connect within {ComOperationBudgets.InSeconds(handshakeBudgetMilliseconds)}"
                    : $"the connection to the helper process that drives Outlook failed ({ex.GetType().Name}: {ex.Message})";
                NoteStartFailure(reason);
                TearDownChild();
                throw new ComHostUnavailableException("The helper process that drives Outlook did not connect.", ex);
            }

            _ = Task.Run(() => ReadLoopAsync(pipe, generation, ready, childCts.Token), CancellationToken.None);

            long readyBudget = handshakeBudgetMilliseconds - handshake.ElapsedMilliseconds;
            if (readyBudget < 1)
            {
                readyBudget = 1;
            }

            try
            {
                await ready.Task.WaitAsync(TimeSpan.FromMilliseconds(readyBudget)).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                NoteStartFailure("the helper process that drives Outlook connected but never reported ready");
                TearDownChild();
                throw new ComHostUnavailableException("The helper process that drives Outlook never reported ready.", ex);
            }

            lock (_stateLock)
            {
                if (_state != ComHostState.Starting)
                {
                    NoteStartFailure("the helper process that drives Outlook ended as soon as it was ready");
                    throw new ComHostUnavailableException("The helper process that drives Outlook ended as soon as it was ready.");
                }

                _state = ComHostState.Ready;

                // _lastFailureMessage stays: with the restart count it tells outlook_health's reader what went wrong
                // earlier.
            }

            Volatile.Write(ref _consecutiveStartFailures, 0);
        }

        /// <summary>
        /// Reads what the child of <paramref name="generation"/> sends, until its connection ends. <paramref name="ready"/> is
        /// that child's: the one after it may be starting while this still reads.
        /// </summary>
        internal async Task ReadLoopAsync(
            Stream pipe, int generation, TaskCompletionSource<bool> ready, CancellationToken cancellationToken)
        {
            string how = "closed the connection";
            try
            {
                while (!cancellationToken.IsCancellationRequested)
                {
                    ComHostResponse? response = await ComHostProtocol
                        .ReadFrameAsync<ComHostResponse>(pipe, cancellationToken)
                        .ConfigureAwait(false);
                    if (response == null)
                    {
                        break;
                    }

                    if (!string.IsNullOrEmpty(response.Event))
                    {
                        HandleEvent(response.Event, ready);
                        continue;
                    }

                    // Counted here, because the child's own count is not seen by outlook_health, and the caller may have
                    // left.
                    if (response.Error != null
                        && string.Equals(response.Error.Type, nameof(ComHostResponseTooLargeException), StringComparison.Ordinal))
                    {
                        ComHostFrameMeter.Shared.RecordRefusal();
                    }

                    if (_pending.TryGetValue(response.Id, out PendingRequest? pending))
                    {
                        pending.Answer(response);
                    }

                    // No match: a request that its deadline has ended.
                }
            }
            catch (OperationCanceledException)
            {
                // The child is being ended.
            }
            catch (Exception ex)
            {
                how = "lost the connection (" + ex.Message + ")";
            }
            finally
            {
                _ = ready.TrySetException(new IOException("it " + how));
                OnChildConnectionLost(generation, how);
            }
        }

        private void HandleEvent(string name, TaskCompletionSource<bool> ready)
        {
            if (string.Equals(name, ComHostEvents.Ready, StringComparison.Ordinal))
            {
                _ = ready.TrySetResult(true);
                return;
            }

            if (string.Equals(name, ComHostEvents.OutlookGone, StringComparison.Ordinal))
            {
                OutlookGone?.Invoke();
            }
        }

        private void OnChildConnectionLost(int generation, string how)
        {
            // Whoever ends a child on purpose takes it out of Ready first, and has said why.
            string? cause = null;
            Action? log = null;
            Process? endedByItself = null;
            lock (_stateLock)
            {
                if (_generation == generation)
                {
                    if (_state == ComHostState.Ready)
                    {
                        endedByItself = _child;
                    }

                    if (_state != ComHostState.None)
                    {
                        _state = ComHostState.Faulted;
                    }
                }
            }

            if (endedByItself != null)
            {
                cause = NoteEndedByItself(endedByItself, generation, how, out log);
            }

            // What was with this child fails now, and with the cause: otherwise its caller would wait for good. Only what
            // was with this child, because the request after it may be with the next one.
            foreach (KeyValuePair<long, PendingRequest> entry in _pending.ToArray())
            {
                if (entry.Value.Generation == generation && _pending.TryRemove(entry.Key, out PendingRequest? pending) && pending.TryEnd())
                {
                    pending.Completion.SetException(
                        new ComHostUnavailableException(
                            DescribeInterruption(pending.Operation, cause),
                            MutationOutcome.ForInterrupted(pending.Operation)));
                }
            }

            OutlookGone?.Invoke();
            log?.Invoke();
        }

        /// <summary>
        /// Counts a child that ended without being told to, before the request that was with it fails. Returns what
        /// happened, in a sentence; <paramref name="log"/> writes its line in the start log.
        /// </summary>
        private string NoteEndedByItself(Process child, int generation, string how, out Action log)
        {
            string? operation = _runningOperation;
            int? pid = null;
            int? exitCode = null;
            try
            {
                pid = child.Id;
                exitCode = child.WaitForExit(CleanExitGraceMilliseconds) ? child.ExitCode : null;
            }
            catch (Exception ex) when (ex is InvalidOperationException || ex is System.ComponentModel.Win32Exception)
            {
                // The next request has already taken it away.
            }

            string code = exitCode is int known ? "0x" + known.ToString("X8", System.Globalization.CultureInfo.InvariantCulture) : "unknown";
            string cause = "It " + (exitCode == null ? how : "ended by itself")
                + (operation == null ? " between two calls" : $" while '{operation}' ran")
                + (exitCode == null ? "." : $", with exit code {code}.");
            BeginReplacement(generation, cause);
            log = () => OutlookStartLog.Write(
                "host.ended",
                OutlookStartLog.Field("operation", operation),
                OutlookStartLog.Field("exitCode", code),
                OutlookStartLog.Field("comHost", pid));
            return cause;
        }

        /// <summary>
        /// What a request is told when the child ended under it. A read may be asked again. A change may have happened
        /// already: "retry" after a killed <c>TrySendDraft</c> would be advice to send twice. An operation that
        /// <see cref="ComSessionOperations"/> does not know counts as a change.
        /// </summary>
        internal static string DescribeInterruption(string operation, string? cause)
        {
            string opening = string.IsNullOrEmpty(cause)
                ? $"The helper process that drives Outlook stopped before '{operation}' completed."
                : $"'{operation}' was interrupted because the helper process that drives Outlook was restarted: {cause}";

            return ComSessionOperations.IsRetryable(operation)
                ? opening + " This request itself was not at fault, and it only READ - retrying it is safe."
                : opening + " This request itself was not at fault, but it CHANGES something and that process ended before it "
                    + "answered, so whether it took effect is UNKNOWN. Do not simply retry it: check the current state "
                    + "first (read the item, or search for it) and decide from what you find.";
        }

        /// <summary>The request as it goes over the pipe.</summary>
        /// <exception cref="ArgumentException">It is too large to send.</exception>
        private static byte[] FrameOf(long id, string operation, object? arguments, bool onlyWhileOutlookRuns)
        {
            try
            {
                return ComHostProtocol.EncodeFrame(new ComHostRequest
                {
                    Id = id,
                    Operation = operation,
                    Arguments = arguments == null ? null : JsonSerializer.SerializeToElement(arguments, ComHostProtocol.Json),
                    OnlyWhileOutlookRuns = onlyWhileOutlookRuns,
                });
            }
            catch (ComHostProtocolException ex)
            {
                throw new ArgumentException(
                    $"What this call hands to Outlook is larger than the {ComHostProtocol.MaxFrameBytes / (1024 * 1024)} MB that go in one request. "
                    + "Nothing was sent, so nothing was changed.",
                    ex);
            }
        }

        private NamedPipeServerStream ConnectedPipe()
        {
            lock (_stateLock)
            {
                return _pipe is { IsConnected: true }
                    ? _pipe
                    : throw new ComHostUnavailableException("The helper process that drives Outlook is not connected.");
            }
        }

        /// <summary>
        /// How long a child gets to end by itself after its pipe is closed, before it is ended. In that time it releases
        /// its COM objects, which a kill skips.
        /// <para>
        /// Short, because a caller waits for the child that comes after it. After a deadline it costs nothing: the child is
        /// dead by then. Where it still has to release Outlook it gets <see cref="ShutdownExitGraceMilliseconds"/>.
        /// </para>
        /// </summary>
        private const int CleanExitGraceMilliseconds = 250;

        /// <summary>
        /// The same where the child may still hold Outlook: at the server's end, and when Outlook is let go of
        /// (<see cref="LetGoOfOutlook"/>). It has to run <c>OutlookComSession.Dispose</c> then.
        /// <para>
        /// 26 servers whose client closed the connection were gone with their COM host after 42 to 260 ms
        /// (Docs/magic-numbers.md). There has to be a limit, because against an Outlook that hangs that dispose never ends.
        /// </para>
        /// </summary>
        internal const int ShutdownExitGraceMilliseconds = 2000;

        /// <summary>Whether the child of <paramref name="generation"/> is still the current one and running.</summary>
        private bool IsChildAlive(int generation)
        {
            lock (_stateLock)
            {
                if (_generation != generation || _child == null)
                {
                    return false;
                }

                try
                {
                    return !_child.HasExited;
                }
                catch (Exception ex) when (ex is InvalidOperationException || ex is System.ComponentModel.Win32Exception)
                {
                    return false;
                }
            }
        }

        /// <summary>
        /// Ends the child that passed its deadline.
        /// <para>
        /// A kill is safe here where <c>PumpedStaRunner.Dispose</c> may not abort its thread. An aborted thread leaves a
        /// process that goes on with half-released COM objects. A killed process takes them all with it, and Windows drops
        /// Outlook's references to it.
        /// </para>
        /// <para>
        /// OUTLOOK.EXE is not in the killed tree: COM starts it, so its parent is a service host, and the child starts no
        /// process.
        /// </para>
        /// <para>
        /// What is lost is whether the operation took effect, and its caller is told so. A child that hangs cannot be asked
        /// to stop: <c>ComHostServer.ServeAsync</c> reads nothing while a call runs.
        /// </para>
        /// </summary>
        private void KillChild(int generation)
        {
            Process? child;
            lock (_stateLock)
            {
                if (_generation != generation)
                {
                    return;
                }

                child = _child;
                _state = ComHostState.Faulted;
            }

            if (child == null)
            {
                return;
            }

            try
            {
                if (!child.HasExited)
                {
                    child.Kill(entireProcessTree: true);
                }
            }
            catch (Exception)
            {
                // Gone already, or ending.
            }

            TearDownChild(generation);
        }

        /// <summary>Lets go of the child, its pipe and its job, and ends it when it does not end by itself.</summary>
        /// <param name="onlyGeneration">
        /// Only when that child is still the current one. A deadline lets its caller go before it kills, so the next child
        /// may be there already, and closing its pipe would make its start fail.
        /// </param>
        /// <param name="graceMilliseconds">How long the child may take to end by itself before it is ended.</param>
        private void TearDownChild(int? onlyGeneration = null, int graceMilliseconds = CleanExitGraceMilliseconds)
        {
            Process? child;
            NamedPipeServerStream? pipe;
            CancellationTokenSource? cts;
            ChildJobObject? job;

            lock (_stateLock)
            {
                if (onlyGeneration is int generation && _generation != generation)
                {
                    return;
                }

                child = _child;
                pipe = _pipe;
                cts = _childCts;
                job = _job;
                _child = null;
                _pipe = null;
                _childCts = null;
                _job = null;
                if (_state != ComHostState.None)
                {
                    _state = ComHostState.Faulted;
                }
            }

            try
            {
                cts?.Cancel();
            }
            catch (ObjectDisposedException)
            {
            }

            cts?.Dispose();
            pipe?.Dispose();

            // A closed pipe tells the child to end, and it releases its COM objects on the way out.
            try
            {
                if (child is { HasExited: false })
                {
                    _ = child.WaitForExit(graceMilliseconds);
                }
            }
            catch (Exception)
            {
                // Gone already; the kill below covers the rest.
            }

            try
            {
                if (child is { HasExited: false })
                {
                    child.Kill(entireProcessTree: true);
                }
            }
            catch (Exception)
            {
            }

            child?.Dispose();

            // Closing the job handle terminates anything still in it.
            job?.Dispose();
        }

        private static void DrainStandardError(Process child)
        {
            // Read, so that a full buffer never blocks the child, and passed on to this server's own stderr, where the app
            // shows its log. Never to stdout, which carries the protocol.
            _ = Task.Run(async () =>
            {
                try
                {
                    string? line;
                    while ((line = await child.StandardError.ReadLineAsync().ConfigureAwait(false)) != null)
                    {
                        await Console.Error.WriteLineAsync("[com-host] " + line).ConfigureAwait(false);
                    }
                }
                catch (Exception)
                {
                    // The child ended.
                }
            });
        }

        /// <summary>
        /// DOTNET_ROOT_X64 and DOTNET_ROOT with the .NET this process runs on, so that the child starts on the same one:
        /// setup puts a private one in %LOCALAPPDATA%\OutlookAI\dotnet, which the child would not find by itself. The root
        /// is three folders above System.Private.CoreLib's (shared\Microsoft.NETCore.App\&lt;version&gt;). Empty when that
        /// folder has no host resolver, which leaves the child to its own search.
        /// </summary>
        /// <param name="coreLibDirectory">The folder of System.Private.CoreLib; this process's own when null.</param>
        internal static IReadOnlyList<KeyValuePair<string, string>> OwnRuntimeVariables(string? coreLibDirectory = null)
        {
            string? directory = coreLibDirectory ?? Path.GetDirectoryName(typeof(object).Assembly.Location);
            if (string.IsNullOrEmpty(directory))
            {
                return [];
            }

            string root = Path.GetFullPath(Path.Combine(directory, "..", "..", ".."));
            if (!Directory.Exists(Path.Combine(root, "host", "fxr")))
            {
                return [];
            }

            return [new KeyValuePair<string, string>("DOTNET_ROOT_X64", root), new KeyValuePair<string, string>("DOTNET_ROOT", root)];
        }

        /// <summary>
        /// The child's program, which stands beside this assembly, both installed and in a build. Never the working folder,
        /// which an app may set to the user's project.
        /// </summary>
        private static string ResolveChildExecutable()
        {
            string path = Path.Combine(AppContext.BaseDirectory, ChildExeName);
            if (!File.Exists(path))
            {
                throw new ComHostUnavailableException(
                    $"The program that drives Outlook for OutlookAI is missing: {path}. "
                    + "OutlookAI has to be installed again: tell the user.");
            }

            return path;
        }

        private void NoteStartFailure(string message)
        {
            _ = Interlocked.Increment(ref _consecutiveStartFailures);
            Volatile.Write(ref _lastStartFailureTimestamp, Stopwatch.GetTimestamp());
            RecordFailure(message);
        }

        /// <summary>
        /// Marks that child as not usable and counts the replacement, before a waiting caller is let go: its next request
        /// must not be sent on a pipe that is being closed. The child after it, which may be there already, stays as it is.
        /// </summary>
        internal void BeginReplacement(int generation, string message)
        {
            lock (_stateLock)
            {
                _lastFailureMessage = message;
                if (_generation == generation)
                {
                    _state = ComHostState.Faulted;
                }
            }

            _ = Interlocked.Increment(ref _restartCount);
        }

        private void RecordFailure(string message)
        {
            lock (_stateLock)
            {
                _lastFailureMessage = message;
            }
        }

        private static long MillisecondsSince(long timestamp)
        {
            if (timestamp == 0)
            {
                return long.MaxValue;
            }

            return (long)Stopwatch.GetElapsedTime(timestamp).TotalMilliseconds;
        }

        /// <summary>
        /// Ends the COM host and gives it time to release Outlook first. Requests that are still open fail, as they do when
        /// a child is replaced.
        /// </summary>
        public void Dispose()
        {
            lock (_stateLock)
            {
                // Under the lock that puts a new child in place: a start that is under way either has done that, and the
                // child is ended here, or sees this and ends the child itself.
                if (_disposed)
                {
                    return;
                }

                _disposed = true;
            }

            TearDownChild(graceMilliseconds: ShutdownExitGraceMilliseconds);
        }
    }

    /// <summary>What a request gave back: the return value, and the values of the by-ref parameters.</summary>
    internal readonly record struct ComHostInvocationResult(
        JsonElement? Result,
        IReadOnlyDictionary<string, JsonElement>? Outputs);
}
