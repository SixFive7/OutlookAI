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

        private readonly bool _allowStartingOutlook;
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
        private TaskCompletionSource<bool>? _ready;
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
        private int _warmUpInFlight;
        private string? _warmUpFailure;
        private volatile string? _runningOperation;
        private string _lastLivenessDetail = string.Empty;
        private string? _lastGateLogged;
        private bool _disposed;

        /// <param name="allowStartingOutlook">Whether a request may start Outlook when it is not running.</param>
        /// <param name="childEnvironment">Test seam: extra variables for the child, e.g. an injected fault. Production passes none.</param>
        /// <param name="forcedLiveness">Test seam: <see cref="LivenessOverrideVariable"/> for this supervisor alone.</param>
        /// <param name="setupIsRunning">Test seam: whether OutlookAI's setup is running. Production asks Windows.</param>
        /// <param name="look">Test seam: what a look at Outlook finds. Production looks.</param>
        internal ComHostSupervisor(
            bool allowStartingOutlook,
            IReadOnlyDictionary<string, string>? childEnvironment = null,
            OutlookLivenessState? forcedLiveness = null,
            Func<bool>? setupIsRunning = null,
            Func<OutlookStartObservation>? look = null)
        {
            _setupIsRunning = setupIsRunning ?? OutlookComSession.IsInstallerMutexHeld;
            _look = look ?? (() => OutlookStartObserver.Observe());
            _allowStartingOutlook = allowStartingOutlook;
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

        /// <summary>How many times the child was replaced.</summary>
        internal int RestartCount => Volatile.Read(ref _restartCount);

        /// <summary>Timeouts in a row; 0 once Outlook answers again.</summary>
        internal int ConsecutiveTimeouts => Volatile.Read(ref _consecutiveTimeouts);

        internal OutlookLivenessState Liveness => OutlookLiveness.Probe();

        /// <summary>What the last look at Outlook found.</summary>
        internal string LivenessDetail
        {
            get
            {
                lock (_stateLock)
                {
                    return _lastLivenessDetail;
                }
            }
        }

        /// <summary>Whether requests are refused at once because Outlook does not answer.</summary>
        internal bool IsUnresponsive => ComHostPolicy.DecideBreaker(new BreakerInput(
            Volatile.Read(ref _consecutiveTimeouts),
            MillisecondsSince(Volatile.Read(ref _lastTimeoutTimestamp)))) != BreakerVerdict.Closed;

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
        /// <see cref="ComHostPolicy.AutostartCooldownMilliseconds"/>.
        /// </summary>
        private void GateOutlookLiveness(string operation)
        {
            long sinceStart = MillisecondsSince(Volatile.Read(ref _lastStartAttemptTimestamp));
            LivenessVerdict verdict;
            string reason;
            int retryAfter;
            OutlookStartVerdict? start = null;
            OutlookStartObservation? observation = null;

            if (ForcedLiveness is OutlookLivenessState forced)
            {
                // Windows' plain verdict alone: the start checks below would find no Outlook on the machine that runs the
                // tests.
                reason = "forced by " + LivenessOverrideVariable;
                verdict = ComHostPolicy.DecideLiveness(forced, sinceStart, _allowStartingOutlook);
                retryAfter = ComHostPolicy.RetryAfterSecondsFor(verdict, sinceStart);
            }
            else
            {
                // Win32 and the registry only, so nothing here can block on Outlook.
                observation = _look();
                start = OutlookStartPolicy.Decide(observation.ToFacts());
                OutlookStartRecord.NoteWhatWasSeen(observation, start);
                LogGateTransition(observation, start);
                reason = start.Reason;
                verdict = ComHostPolicy.DecideLiveness(start.State, sinceStart, _allowStartingOutlook);
                retryAfter = verdict == LivenessVerdict.Starting || verdict == LivenessVerdict.Hung
                    ? start.RetryAfterSeconds
                    : ComHostPolicy.RetryAfterSecondsFor(verdict, sinceStart);
            }

            lock (_stateLock)
            {
                _lastLivenessDetail = observation?.Describe() ?? reason;
            }

            bool closing = start?.ReasonCode == OutlookStartPolicy.ClosingCode;
            if (closing && ChildProcessId != null && _turn.Wait(0))
            {
                // Told to quit by another program, Outlook does not end before the last one that uses it has let go, and
                // nothing tells the child. While a request is with the child, the next look does this.
                LetGoOfOutlook(OutlookStartPolicy.ClosingCode);
            }

            bool notRunning = verdict == LivenessVerdict.MayStart || verdict == LivenessVerdict.StartSuppressed;

            // An Outlook on its way out counts as starting: one that ends a moment later would be started again by the wait for it.
            if ((notRunning || verdict == LivenessVerdict.Starting) && ComSessionOperations.NeverStartsOutlook(operation))
            {
                throw new OutlookUnavailableException("Outlook was closed, or is starting or closing, while a folder was read from it.");
            }

            if (notRunning && _setupIsRunning())
            {
                // Said here, because the gate would otherwise answer "Outlook is being started" for as long as setup runs.
                throw new OutlookUnavailableException(OutlookComSession.BeingUpdatedMessage);
            }

            switch (verdict)
            {
                case LivenessVerdict.Proceed:
                    return;

                case LivenessVerdict.Hung:
                    RecordFailure($"Outlook is not responding ({reason}); requests needing it are refused immediately.");
                    if (start != null && observation != null)
                    {
                        // The report says how to end that Outlook. The user does that; OutlookAI never does.
                        throw new OutlookNotRespondingException(
                            OutlookHangReport.DescribeNow(start, observation), retryAfter, observation.Windows.ProcessId);
                    }

                    throw new ComHostUnresponsiveException(reason, retryAfter);

                case LivenessVerdict.Starting:
                    if (!closing)
                    {
                        BeginWarmUp(startsOutlook: false);
                    }

                    throw new ComHostStartingException(retryAfter, reason);

                case LivenessVerdict.StartSuppressed:
                    if (!_allowStartingOutlook)
                    {
                        throw new OutlookUnavailableException(OutlookComSession.MayNotStartMessage);
                    }

                    if (Volatile.Read(ref _warmUpFailure) is string failure)
                    {
                        // So that an Outlook that cannot be started is not "being started" for as long as anybody asks.
                        throw new OutlookUnavailableException("OutlookAI tried to start Outlook a moment ago and could not: " + failure);
                    }

                    throw new ComHostStartingException(retryAfter, "a start was attempted moments ago");

                case LivenessVerdict.MayStart:
                default:
                    Volatile.Write(ref _lastStartAttemptTimestamp, Stopwatch.GetTimestamp());
                    OutlookStartLog.Write("gate.start", OutlookStartLog.Field("reason", "not-running"));
                    BeginWarmUp(startsOutlook: true);
                    throw new ComHostStartingException(
                        ComHostPolicy.StartingRetryAfterSeconds, "Outlook was not running and is being started");
            }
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
        /// Starts the COM host and connects it to Outlook in the background, one at a time: the callers wait at the gate,
        /// and outlook_health answers at once.
        /// </summary>
        private void BeginWarmUp(bool startsOutlook)
        {
            if (Interlocked.CompareExchange(ref _warmUpInFlight, 1, 0) != 0)
            {
                return;
            }

            Volatile.Write(ref _warmUpFailure, null);
            _ = Task.Run(async () =>
            {
                try
                {
                    _ = await InvokeAsync(
                            nameof(OutlookAI.Core.Com.IOutlookSession.GetProfileName),
                            null,
                            ComHostOperationClass.Connect,
                            null,
                            allowConnectFloor: false,
                            CancellationToken.None,
                            throughGates: false)
                        .ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    // Of a start, this is what the callers that wait for it are told, and the next start is a cooldown away
                    // from the end of this one. Of an Outlook that ran, it says nothing: the gate looks again, and starts
                    // Outlook when it had been closing.
                    if (startsOutlook)
                    {
                        Volatile.Write(ref _warmUpFailure, ex.Message);
                        Volatile.Write(ref _lastStartAttemptTimestamp, Stopwatch.GetTimestamp());
                    }
                }
                finally
                {
                    Volatile.Write(ref _warmUpInFlight, 0);
                }
            });
        }

        /// <summary>
        /// Asks an Outlook that did not answer one cheap question. The caller's own request would cost its whole deadline
        /// at the end of every pause.
        /// </summary>
        private async Task<bool> ProbeAliveAsync(CancellationToken cancellationToken)
        {
            try
            {
                _ = await InvokeAsync(
                        nameof(OutlookAI.Core.Com.IOutlookSession.GetProfileName),
                        null,
                        ComHostOperationClass.HealthProbe,
                        ComHostPolicy.HealthProbeDeadlineMilliseconds,
                        allowConnectFloor: false,
                        cancellationToken,
                        throughGates: false)
                    .ConfigureAwait(false);
                return true;
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception)
            {
                return false;
            }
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
        /// one cheap question. <paramref name="throughGates"/> is false for that question itself and for the warm-up, which
        /// the gates would refuse.
        /// </summary>
        /// <exception cref="ComHostTimeoutException">The deadline passed, and the child was ended.</exception>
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
            bool waitsForItsTurn = false)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);

            if (throughGates)
            {
                GateOutlookLiveness(operation);

                BreakerVerdict verdict = ComHostPolicy.DecideBreaker(new BreakerInput(
                    Volatile.Read(ref _consecutiveTimeouts),
                    MillisecondsSince(Volatile.Read(ref _lastTimeoutTimestamp))));

                if (verdict == BreakerVerdict.Open)
                {
                    throw new ComHostUnresponsiveException(
                        Volatile.Read(ref _consecutiveTimeouts), ComHostPolicy.UnresponsiveRetryAfterSeconds);
                }

                if (verdict == BreakerVerdict.HalfOpen && !await ProbeAliveAsync(cancellationToken).ConfigureAwait(false))
                {
                    throw new ComHostUnresponsiveException(
                        Volatile.Read(ref _consecutiveTimeouts), ComHostPolicy.UnresponsiveRetryAfterSeconds);
                }
            }

            long deadline = ComHostPolicy.DeadlineFor(operationClass, deadlineOverrideMilliseconds);

            string? busyWith = null;
            long queuedMilliseconds = 0;
            if (!await _turn.WaitAsync(0, cancellationToken).ConfigureAwait(false))
            {
                busyWith = _runningOperation;
                long queuedSince = Stopwatch.GetTimestamp();
                long turnWait = waitsForItsTurn ? ComHostPolicy.LongestWaitFor(deadline) : deadline;
                if (!await _turn.WaitAsync(TimeSpan.FromMilliseconds(turnWait), cancellationToken).ConfigureAwait(false))
                {
                    throw new OutlookBusyException(operation, busyWith, turnWait);
                }

                queuedMilliseconds = Math.Max(1, MillisecondsSince(queuedSince));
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
                    RecheckAfterTheQueue(operation, throughGates);
                }

                _runningOperation = operation;
                bool readsOnly = ComSessionOperations.IsRetryable(operation);
                deadline = ComHostPolicy.DeadlineAfterQueue(readsOnly, operationClass, deadline);

                // The first operation on a new child also pays for connecting to Outlook, which may have to start, so it
                // gets more time. Not when the caller set the limit, as outlook_health does with its 5 s. A caller whose
                // budget is for the work alone, as that of the check of recent mail, says so with allowConnectFloor.
                if ((deadlineOverrideMilliseconds is not > 0 || allowConnectFloor)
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
                    throw new OutlookBusyException(operation, busyWith, deadline);
                }

                // The start of a child falls under this operation's deadline too, and under a limit the caller set without
                // the floor.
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

                ArmDeadline(id, pending);

                try
                {
                    JsonElement? argumentElement = arguments == null
                        ? null
                        : JsonSerializer.SerializeToElement(arguments, ComHostProtocol.Json);

                    await SendAsync(new ComHostRequest { Id = id, Operation = operation, Arguments = argumentElement })
                        .ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    _ = _pending.TryRemove(id, out _);
                    pending.Dispose();
                    throw new ComHostUnavailableException(
                        "The request could not be sent to the helper process that drives Outlook.", MutationOutcome.ForInterrupted(operation), ex);
                }

                try
                {
                    response = await pending.Completion.Task
                        .WaitAsync(
                            patience < deadline ? TimeSpan.FromMilliseconds(patience) : Timeout.InfiniteTimeSpan,
                            stopsTheWait)
                        .ConfigureAwait(false);
                }
                catch (Exception ex) when (!pending.Completion.Task.IsCompleted && (ex is OperationCanceledException || ex is TimeoutException))
                {
                    // The caller stopped waiting, but the call may hang inside Outlook. So the request stays registered
                    // with its deadline armed. An answer, the deadline or a lost host ends it, and only then does the next
                    // request get its turn.
                    pending.MarkCallerCancelled();
                    leftToWatchdog = true;
                    _ = pending.Completion.Task.ContinueWith(
                        completed =>
                        {
                            _ = _pending.TryRemove(id, out PendingRequest? _);
                            pending.Dispose();
                            ReleaseTurnAfter(completed.IsCompletedSuccessfully ? completed.Result : null);
                        },
                        CancellationToken.None,
                        TaskContinuationOptions.ExecuteSynchronously,
                        TaskScheduler.Default);
                    if (ex is TimeoutException)
                    {
                        throw new OutlookBusyException(operation, busyWith, deadline);
                    }

                    throw;
                }
                finally
                {
                    if (!leftToWatchdog)
                    {
                        _ = _pending.TryRemove(id, out _);
                        pending.Dispose();
                    }
                }

                if (!response.Ok)
                {
                    throw ComHostErrorMapper.ToException(
                        response.Error
                            ?? new ComHostError { Type = "Exception", Message = "The helper process that drives Outlook reported a failure with no detail." },
                        operation);
                }

                Volatile.Write(ref _childHasServed, true);

                // Outlook answers again. A call that failed would say nothing about that.
                Volatile.Write(ref _consecutiveTimeouts, 0);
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
        private void RecheckAfterTheQueue(string operation, bool throughGates)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (!throughGates)
            {
                return;
            }

            GateOutlookLiveness(operation);
            if (ComHostPolicy.DecideBreaker(new BreakerInput(
                    Volatile.Read(ref _consecutiveTimeouts),
                    MillisecondsSince(Volatile.Read(ref _lastTimeoutTimestamp)))) == BreakerVerdict.Open)
            {
                throw new ComHostUnresponsiveException(
                    Volatile.Read(ref _consecutiveTimeouts), ComHostPolicy.UnresponsiveRetryAfterSeconds);
            }
        }

        private void ReleaseTurn()
        {
            _runningOperation = null;
            _ = _turn.Release();
        }

        /// <summary>
        /// Gives the turn on after <paramref name="answer"/>. A connection that gave up on Outlook holds objects that it
        /// cannot give back, because that is a call into an Outlook that does not answer. They go with the child, so it is
        /// ended.
        /// </summary>
        private void ReleaseTurnAfter(ComHostResponse? answer)
        {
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
            _ = Task.Run(() =>
            {
                try
                {
                    OutlookStartLog.Write(
                        "host.let-go", OutlookStartLog.Field("reason", why), OutlookStartLog.Field("comHost", ChildProcessId));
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
            });
        }

        /// <summary>Starts the clock of a request's deadline, which the caller's cancel does not stop.</summary>
        private void ArmDeadline(long id, PendingRequest pending)
        {
            int generation = pending.Generation;
            _ = Task.Delay(TimeSpan.FromMilliseconds(pending.DeadlineMilliseconds), pending.DeadlineCts.Token)
                .ContinueWith(
                    _ =>
                    {
                        if (!_pending.ContainsKey(id))
                        {
                            return;
                        }

                        // This runs when the deadline is over, whatever the stopwatch reads: a timer can fire a millisecond
                        // early.
                        InFlightVerdict inFlight = ComHostPolicy.DecideInFlight(new InFlightInput(
                            Math.Max(pending.ElapsedMilliseconds, pending.DeadlineMilliseconds),
                            pending.DeadlineMilliseconds,
                            IsChildAlive(generation),
                            pending.CallerCancelled));
                        if (inFlight != InFlightVerdict.TimeoutKillChild)
                        {
                            return;
                        }

                        OutlookStartLog.Write(
                            "host.killed",
                            OutlookStartLog.Field("operation", pending.Operation),
                            OutlookStartLog.Field("deadlineMs", pending.DeadlineMilliseconds),
                            OutlookStartLog.Field("callerCancelled", pending.CallerCancelled),
                            OutlookStartLog.Field("comHost", ChildProcessId));

                        // Nothing else gets a blocked COM call back. The order matters:
                        //
                        // 1. The replacement is recorded before the caller is let go, because its next request comes at
                        // once and must not find a host that still looks ready.
                        //
                        // 2. The request ends as a timeout before the kill. The kill breaks the connection, which ends
                        // every open request as "the host stopped" and would hide the cause.
                        //
                        // 3. The kill comes last, because nothing waits for it.
                        //
                        // Only an expiry that says something about Outlook counts toward the breaker. Otherwise two slow
                        // searches of a large mailbox would stop every request for a while.
                        if (pending.CountsTowardUnresponsive)
                        {
                            Interlocked.Increment(ref _consecutiveTimeouts);
                            Volatile.Write(ref _lastTimeoutTimestamp, Stopwatch.GetTimestamp());
                        }

                        BeginReplacement(pending.CountsTowardUnresponsive
                            ? $"'{pending.Operation}' exceeded its {pending.DeadlineMilliseconds} ms budget; the helper process was restarted."
                            : $"'{pending.Operation}' ran past the {pending.DeadlineMilliseconds} ms budget its caller set for it, so the "
                              + "helper process was restarted. That alone does not mean that Outlook is not responding.");
                        pending.Completion.TrySetException(
                            new ComHostTimeoutException(pending.Operation, pending.DeadlineMilliseconds));
                        KillChild($"deadline exceeded on '{pending.Operation}'", generation);
                    },
                    CancellationToken.None,
                    TaskContinuationOptions.OnlyOnRanToCompletion | TaskContinuationOptions.ExecuteSynchronously,
                    TaskScheduler.Default);
        }

        private async Task EnsureStartedAsync(long handshakeBudgetMilliseconds)
        {
            DispatchVerdict verdict = ComHostPolicy.DecideDispatch(new DispatchInput(
                _state,
                Volatile.Read(ref _consecutiveStartFailures),
                MillisecondsSince(Volatile.Read(ref _lastStartFailureTimestamp)),
                _allowStartingOutlook));

            switch (verdict)
            {
                case DispatchVerdict.Dispatch:
                    return;

                case DispatchVerdict.RefuseBackoff:
                    throw new ComHostUnavailableException(
                        $"The helper process that drives Outlook failed to start {Volatile.Read(ref _consecutiveStartFailures)} times in a row; "
                        + "further attempts are paused briefly. Check outlook_health.");

                case DispatchVerdict.RefuseUnavailable:
                    throw new ComHostUnavailableException(
                        "Outlook is not running and this server may not start it, so Outlook has to be started first.");

                case DispatchVerdict.StartThenDispatch:
                default:
                    break;
            }

            // Only the request that holds the turn comes here, so nobody else is starting a child.
            await StartChildAsync(handshakeBudgetMilliseconds).ConfigureAwait(false);
        }

        private int CurrentGeneration()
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

            NamedPipeServerStream pipe = new NamedPipeServerStream(
                pipeName,
                PipeDirection.InOut,
                maxNumberOfServerInstances: 1,
                PipeTransmissionMode.Byte,
                PipeOptions.Asynchronous);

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

            if (!_allowStartingOutlook)
            {
                startInfo.ArgumentList.Add("--no-autostart");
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
            lock (_stateLock)
            {
                _pipe = pipe;
                _child = child;
                _job = job;
                _childCts = childCts;
                _ready = ready;
                _state = ComHostState.Starting;
                generation = ++_generation;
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
                    ? $"the helper process that drives Outlook did not connect within {handshakeBudgetMilliseconds} ms"
                    : $"the connection to the helper process that drives Outlook failed ({ex.GetType().Name}: {ex.Message})";
                NoteStartFailure(reason);
                TearDownChild();
                throw new ComHostUnavailableException("The helper process that drives Outlook did not connect.", ex);
            }

            _ = Task.Run(() => ReadLoopAsync(pipe, generation, childCts.Token), CancellationToken.None);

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

        private async Task ReadLoopAsync(Stream pipe, int generation, CancellationToken cancellationToken)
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
                        HandleEvent(response.Event);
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
                        _ = pending.Completion.TrySetResult(response);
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
                OnChildConnectionLost(generation, how);
            }
        }

        private void HandleEvent(string name)
        {
            if (string.Equals(name, ComHostEvents.Ready, StringComparison.Ordinal))
            {
                TaskCompletionSource<bool>? ready;
                lock (_stateLock)
                {
                    ready = _ready;
                }

                _ = ready?.TrySetResult(true);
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
            Process? endedByItself = null;
            lock (_stateLock)
            {
                if (_generation == generation)
                {
                    if (_state == ComHostState.Ready)
                    {
                        endedByItself = _child;
                    }
                    else if (_state == ComHostState.Starting)
                    {
                        _ = _ready?.TrySetException(new IOException("it " + how));
                    }

                    if (_state != ComHostState.None)
                    {
                        _state = ComHostState.Faulted;
                    }
                }
            }

            if (endedByItself != null)
            {
                cause = NoteEndedByItself(endedByItself, how);
            }

            // What was with this child fails now, and with the cause: otherwise its caller would wait for good. Only what
            // was with this child, because the request after it may be with the next one.
            foreach (KeyValuePair<long, PendingRequest> entry in _pending.ToArray())
            {
                if (entry.Value.Generation == generation && _pending.TryRemove(entry.Key, out PendingRequest? pending))
                {
                    _ = pending.Completion.TrySetException(
                        new ComHostUnavailableException(
                            DescribeInterruption(pending.Operation, cause),
                            MutationOutcome.ForInterrupted(pending.Operation)));
                }
            }

            OutlookGone?.Invoke();
        }

        /// <summary>
        /// Counts and logs a child that ended without being told to, before the request that was with it fails. Returns
        /// what happened, in a sentence.
        /// </summary>
        private string NoteEndedByItself(Process child, string how)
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
            BeginReplacement(cause);
            OutlookStartLog.Write(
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
                : opening + " This request itself was not at fault, but it CHANGES mail and that process ended before it "
                    + "answered, so whether it took effect is UNKNOWN. Do not simply retry it: check the current state "
                    + "first (read the item, or search for it) and decide from what you find.";
        }

        private async Task SendAsync(ComHostRequest request)
        {
            NamedPipeServerStream? pipe;
            lock (_stateLock)
            {
                pipe = _pipe;
            }

            if (pipe == null || !pipe.IsConnected)
            {
                throw new ComHostUnavailableException("The helper process that drives Outlook is not connected.");
            }

            byte[] frame = ComHostProtocol.EncodeFrame(request);
            await pipe.WriteAsync(frame).ConfigureAwait(false);
            await pipe.FlushAsync().ConfigureAwait(false);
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
        private const int ShutdownExitGraceMilliseconds = 2000;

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
        private void KillChild(string why, int generation)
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

            _ = why;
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
                _ready = null;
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
        /// Marks the child as not usable and counts the replacement, before a waiting caller is let go: its next request
        /// must not be sent on a pipe that is being closed.
        /// </summary>
        private void BeginReplacement(string message)
        {
            lock (_stateLock)
            {
                _lastFailureMessage = message;
                _state = ComHostState.Faulted;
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
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            TearDownChild(graceMilliseconds: ShutdownExitGraceMilliseconds);
        }

        private sealed class PendingRequest : IDisposable
        {
            private readonly Stopwatch _clock = Stopwatch.StartNew();
            private int _callerCancelled;

            internal PendingRequest(string operation, long deadlineMilliseconds, int generation, bool countsTowardUnresponsive)
            {
                Operation = operation;
                DeadlineMilliseconds = deadlineMilliseconds;
                Generation = generation;
                CountsTowardUnresponsive = countsTowardUnresponsive;
            }

            internal long ElapsedMilliseconds => _clock.ElapsedMilliseconds;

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

    /// <summary>What a request gave back: the return value, and the values of the by-ref parameters.</summary>
    internal readonly record struct ComHostInvocationResult(
        JsonElement? Result,
        IReadOnlyDictionary<string, JsonElement>? Outputs);
}
