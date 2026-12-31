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
    /// Parent-side owner of the COM child: spawns it, talks to it, bounds every request,
    /// and kills it when a request exceeds its budget.
    /// <para>
    /// The deadline watchdog is armed per request and runs INDEPENDENTLY of whoever is
    /// awaiting the result. That matters: if the MCP client cancels a read, the caller stops
    /// waiting, but the operation may still be wedged inside Outlook. Because the child
    /// serves requests serially, an abandoned-but-wedged operation would block every
    /// later one. Keeping the watchdog armed means the wedge is still reclaimed, even
    /// though nobody is listening any more.
    /// </para>
    /// <para>
    /// One request is with the child at a time, and the others wait here for their turn (<see cref="_turn"/>).
    /// They used to be sent at once and wait in the pipe with their deadlines running, so outlook_health's 5 s
    /// probe, asked during a longer call, ended the child under that call - a move or a draft in the middle
    /// included. A request's deadline now starts when it is sent, so only the request that is running can end
    /// the child; one that still waits when its time is up gives up on its own wait
    /// (<see cref="OutlookBusyException"/>), and nothing was sent.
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
        /// Incremented every time a child is installed. Teardown is scoped to a
        /// generation so a late kill cannot destroy its own replacement - see
        /// <see cref="TearDownChild"/>.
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

        /// <summary>Current lifecycle state, for health reporting.</summary>
        internal ComHostState State => _state;

        /// <summary>How many times the child has been replaced this process lifetime.</summary>
        internal int RestartCount => Volatile.Read(ref _restartCount);

        /// <summary>Consecutive operation timeouts; 0 once Outlook answers again.</summary>
        internal int ConsecutiveTimeouts => Volatile.Read(ref _consecutiveTimeouts);

        /// <summary>Outlook's externally observed state, judged without COM.</summary>
        internal OutlookLivenessState Liveness => OutlookLiveness.Probe();

        /// <summary>Detail behind the last liveness observation, for health output.</summary>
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

        /// <summary>Whether COM requests are currently being failed fast because Outlook is not answering.</summary>
        internal bool IsUnresponsive => ComHostPolicy.DecideBreaker(new BreakerInput(
            Volatile.Read(ref _consecutiveTimeouts),
            MillisecondsSince(Volatile.Read(ref _lastTimeoutTimestamp)))) != BreakerVerdict.Closed;

        /// <summary>The child's PID, or null when no child is running. Used by tests to prove a respawn happened.</summary>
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

        /// <summary>Last failure the supervisor recorded, for health reporting. Null when healthy.</summary>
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
        /// Consults Windows about Outlook before spending anything on COM.
        /// <para>
        /// Three things fall out of one free check. A hung Outlook is refused instantly
        /// instead of after its whole time limit. A starting Outlook produces retry guidance
        /// instead of a long block. And a not-running Outlook is started at most once per
        /// cooldown, which is the anti-churn guard: the 2026-08-16 root-cause analysis
        /// found the wedged instance was one we had started, 39 seconds after starting a
        /// previous one, most likely activating Outlook while the prior instance was still
        /// exiting.
        /// </para>
        /// </summary>
        /// <summary>
        /// Test-only override of the liveness probe, e.g. <c>responsive</c>.
        /// <para>
        /// Needed because the gate is now so effective that it hides the paths beneath it:
        /// on a machine where Outlook is genuinely hung, the gate refuses instantly and the
        /// injected-fault tests for the timeout / kill / respawn machinery never execute.
        /// Forcing the observed state keeps those tests deterministic wherever they run.
        /// </para>
        /// </summary>
        internal const string LivenessOverrideVariable = "OUTLOOKAI_COMHOST_LIVENESS";

        private static readonly OutlookLivenessState? LivenessOverride = ReadLivenessOverride();

        private static OutlookLivenessState? ReadLivenessOverride()
        {
            string? raw = Environment.GetEnvironmentVariable(LivenessOverrideVariable);
            return Enum.TryParse(raw, ignoreCase: true, out OutlookLivenessState parsed) ? parsed : null;
        }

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
                // The test override decides from Windows' plain verdict, as it always has: the supervision
                // tests run where no Outlook exists, and the start checks below would see none.
                reason = "forced by " + LivenessOverrideVariable;
                verdict = ComHostPolicy.DecideLiveness(forced, sinceStart, _allowStartingOutlook);
                retryAfter = ComHostPolicy.RetryAfterSecondsFor(verdict, sinceStart);
            }
            else
            {
                // Q175 (a) and Q176 (c): not only "is Outlook up", but has it settled since it started, is
                // another OutlookAI connection starting it, and has its start run past the limit. Win32 and
                // the registry only - nothing here can block on Outlook.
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
                // D17: Outlook is closed and may not be started while setup runs. The COM host refuses that itself,
                // but its answer never came out: this gate had already said "Outlook is being started", for as long
                // as setup ran.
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
                        // Q177 (a), Q178 (e): what is stuck and why, the process, how to end it and what
                        // that risks - the user ends it; OutlookAI never does.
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
                        // An Outlook that cannot be started was "being started" for as long as anybody asked.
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

        /// <summary>
        /// Writes the gate's verdict to the start log when it changes - per Outlook process and reason, not
        /// per request, so a busy session does not fill the log with one line per tool call.
        /// </summary>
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
        /// Starts the COM host and warms up its Outlook connection in the background: the callers wait for Outlook at
        /// the gate, and outlook_health answers at once. At most one warm-up runs at a time.
        /// </summary>
        /// <param name="startsOutlook">Whether Outlook does not run, so that a warm-up that fails is a start that failed.</param>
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
        /// One cheap liveness probe, used to decide whether a wedged Outlook has come
        /// back. Deliberately GetProfileName on the health budget rather than the caller's
        /// real request: re-probing with a full operation would make every cooldown expiry
        /// cost its whole deadline again, which is the cost this whole mechanism exists to
        /// avoid.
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
        /// The same request from a caller that set no limit of its own, which is every tool but outlook_health. What comes
        /// by itself is waited for (question 267): an Outlook that is starting, and the turn behind an earlier request.
        /// Until 2026-12-28 both were answers, and the agent had to make the call again. Neither wait counts as time the
        /// request itself used.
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
        /// Invokes a contract operation on the child, bounded by its deadline - after the gates: the liveness
        /// check, the breaker, and the half-open probe. The supervisor's own warm-up and that probe pass
        /// <paramref name="throughGates"/> false: the gates call the probe, and the warm-up starts the child they
        /// would only refuse to wait for. One parameter list for all three (the code-sharing refactor's S13, Q154):
        /// the gated call and the call past the gates used to be two methods declaring the same six parameters.
        /// </summary>
        /// <exception cref="ComHostTimeoutException">The deadline expired; the child was killed.</exception>
        /// <exception cref="ComHostUnavailableException">No child could be started.</exception>
        /// <exception cref="OutlookBusyException">An earlier request kept the child busy until this one's time was up.</exception>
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
                    // Fail in microseconds rather than spending another full budget to
                    // rediscover what the last two requests established.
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

                // The first operation on a fresh child also pays for establishing the COM
                // session, which may cold-start OUTLOOK.EXE, so it gets a wider floor than the
                // ordinary budget - otherwise a legitimate cold start looks like a wedge.
                //
                // But ONLY when the caller expressed no opinion, or explicitly opted in. An
                // explicit budget is a deliberate statement of intent and outranks the floor.
                // This was wrong when first written and outlook_health paid for it: its
                // explicit 5 s probe was silently widened to the floor, 90 s then, and against a
                // wedged Outlook health was measured at 200 s+ on 2026-08-16. The one tool that
                // must always answer was the one made to wait longest.
                //
                // The opt-in exists because the OTHER explicit-budget caller wanted the
                // opposite: the freshness sweep's budget is for the SWEEP, and suppressing the
                // floor meant that on a fresh host the first search had to fit the COM attach
                // and the whole sweep into it. While that budget was 30 s, attaching to a large
                // OST could take longer, and that sweep could never succeed - every attempt
                // timed out, killed the host, bumped the restart count and blamed the sweep.
                if ((deadlineOverrideMilliseconds is not > 0 || allowConnectFloor)
                    && !Volatile.Read(ref _childHasServed)
                    && deadline < ComHostPolicy.ConnectFloorMilliseconds)
                {
                    deadline = ComHostPolicy.ConnectFloorMilliseconds;
                }

                // How long the CALLER still waits. Where it set the limit its time in the queue counts, and a request that
                // only reads never takes longer - outlook_health's 5 s are 5 s of health.
                long patience = ComHostPolicy.PatienceAfterQueue(readsOnly, deadline, waitsForItsTurn ? 0 : queuedMilliseconds);
                if (patience <= 0)
                {
                    throw new OutlookBusyException(operation, busyWith, deadline);
                }

                // The child-start handshake used to sit entirely outside the deadline system.
                // It is now bounded by this operation's own deadline (floored, so a test that
                // shortens the budget does not start failing on child startup instead) - and
                // the floor gives way to a budget the CALLER declared, on the same terms as the
                // connect floor above. Without that, outlook_health's explicit 5 s could spend
                // 10 s in handshake before its own clock even started.
                //
                // It takes no notice of a cancel, which the next line answers. A caller that left used to end the start
                // half way, and that counted as a host that would not start: the repeat of its draft was given
                // "the COM host did not connect", and three of them paused every start. A host that is up
                // within a second or two serves whoever comes next.
                bool callerDeclaredBudget = deadlineOverrideMilliseconds is > 0 && !allowConnectFloor;
                await EnsureStartedAsync(ComHostPolicy.HandshakeBudgetFor(deadline, callerDeclaredBudget))
                    .ConfigureAwait(false);

                // The last point where a cancel means it never happened. After it, a request that changes something
                // is waited for to its answer or its deadline, whoever has left: the service still has to register
                // the draft, write the audit line and keep the new ids. Until 2026-12-28 a draft whose app had given
                // up was made and then belonged to nobody - discard_draft refused it, and a repeat made a second.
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
                    // Q179 (b), decided by the maintainer 2026-11-18: the CALLER stopped waiting, but the call
                    // may still be wedged inside Outlook, and the child serves serially. Until now this path
                    // removed the request and disposed its deadline with it, so a wedged call that nobody
                    // awaited any more held the host - and every later request - for good; on 2026-11-15 one
                    // stayed stuck for twelve minutes. The request is now left registered, its deadline armed:
                    // an answer clears it, the deadline reclaims the host, a lost host fails it - each cleans up,
                    // and only then does the next request get its turn.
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

                // A call that succeeded means Outlook is talking again. One that failed says nothing about that.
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
        /// What a request that had to wait for its turn asks again: the supervisor may be gone, and the request
        /// before it may have found Outlook hung or deaf.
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
        /// Gives the turn on after <paramref name="answer"/>. A connection that gave up on Outlook holds objects of it that it cannot
        /// give back, because that is a call into an Outlook that does not answer. They went with the child, whenever that was;
        /// so it goes now.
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
        /// Ends the child, so that everything it holds of Outlook is let go, and gives the turn on when it is gone. For a caller
        /// that has the turn, so no request is with the child, and the next one starts another. In the background: nobody waits
        /// for it but that next one.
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

        /// <summary>
        /// Arms the per-request deadline. Deliberately not tied to the caller's token -
        /// see the class remarks.
        /// </summary>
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

                        // The policy's call, so T1 pins it: past its deadline a request is reclaimed whether
                        // or not its caller is still waiting (Q179 (b)); a host already gone is answered by
                        // the connection-lost path instead.
                        // Its delay IS the deadline, so it is at the deadline whatever a timer's resolution
                        // made the stopwatch read a millisecond early.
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

                        // The operation is still outstanding past its budget. Reclaim it
                        // the only way a blocked COM call can be reclaimed.
                        //
                        // The ordering here is subtle and was wrong twice, in opposite
                        // directions, so it is spelled out:
                        //
                        // 1. Record the decision to replace the host - failure text, state
                        //    and restart count - BEFORE releasing the caller. The caller
                        //    issues its next request the instant it is released, and that
                        //    request must not observe a host that still looks Ready, nor a
                        //    restart count that has not caught up yet.
                        // 2. Complete the request as a TIMEOUT, before the kill. Killing
                        //    first tears down the connection, and teardown fails everything
                        //    outstanding as "the host stopped" - which would win the race
                        //    and report the vaguer cause, hiding both that we ended it and
                        //    why.
                        // 3. Kill last. It is the slowest step and nothing waits on it.
                        //
                        // 4. Count it toward the breaker only when it is EVIDENCE. An
                        //    expiring caller-declared work budget says the work was big;
                        //    an expiring hang detector says Outlook is deaf. Counting both
                        //    meant two ordinary slow searches on a large mailbox opened the
                        //    breaker and failed every request for 30 s - an outage caused
                        //    by nothing but the size of the mailbox. The kill and the
                        //    restart happen either way: a blocked COM call cannot be
                        //    reclaimed any other way, and the child serves serially.
                        // Not `_ =` here: the enclosing lambda's parameter is named _.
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
                // The child inherits the parent's working directory by default, which
                // Claude Code sets to the user's project folder. Anchor it to the exe
                // directory so nothing resolves relative to an arbitrary location.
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

            // ONE budget across BOTH halves of the handshake. Each half used to get a full
            // 30 s of its own, so a slow child start could cost 60 s before any deadline
            // applied at all - outside the deadline system, and unshortenable by
            // OUTLOOKAI_COMHOST_DEADLINE_MS. The handshake is one thing; it gets one clock.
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
                // Name what actually happened. Reporting every failure here as a timeout
                // once masked a disposed-pipe race for several test runs, because the
                // message asserted a cause rather than reporting one.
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

                // _lastFailureMessage is deliberately NOT cleared here. A recovered wedge
                // must still leave a trace: the restart count says one happened, and this
                // says what wedged - which is the actionable half. Clearing it on a
                // successful restart would leave health reporting "restarted once" with no
                // explanation, and invisibility is the exact failure this work exists to
                // end. It reads as "last failure this session", not "current failure".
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

                    // Counted here rather than where the failure reaches the caller: the
                    // child refuses an oversized answer in ITS process, so its own counter
                    // is invisible to health, and a refusal whose caller had already given
                    // up would go unrecorded if this waited for a pending match.
                    if (response.Error != null
                        && string.Equals(response.Error.Type, nameof(ComHostResponseTooLargeException), StringComparison.Ordinal))
                    {
                        ComHostFrameMeter.Shared.RecordRefusal();
                    }

                    if (_pending.TryGetValue(response.Id, out PendingRequest? pending))
                    {
                        _ = pending.Completion.TrySetResult(response);
                    }

                    // An unmatched id is a response to a request whose caller gave up.
                    // Dropping it is correct - the deadline watchdog already decided.
                }
            }
            catch (OperationCanceledException)
            {
                // Normal teardown.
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

            // What was with this child dies with the connection. Failing it explicitly is the whole
            // point: silence is the bug being fixed. Only THIS child's: the request after it may
            // already be with the next one.
            //
            // Say WHY, not just what: "the host stopped" leaves the caller with no idea what was at
            // fault or whether retrying is reasonable. And only what ended THIS child: the last failure
            // on record may be of another one, long ago.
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
        /// Counts and logs a child that ended without being told to, before the request that was with it fails: a crash used to
        /// leave nothing in outlook_health or in the start log, and its request was told the failure before this one. Returns what
        /// happened, in a sentence.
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
                // The next request has it out of the way already.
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
        /// What an interrupted request is told, which depends on WHAT IT WAS DOING.
        /// <para>
        /// This used to end "This request itself was not at fault; retry it." for every
        /// victim alike. That is right for a read and wrong for a mutation: the child was
        /// terminated at an unknown point, so a killed <c>TrySendDraft</c> may already have
        /// submitted the mail and a killed <c>TryUpdateDraft</c> may have applied part of
        /// its ~20-call sequence, and "retry it" is then advice to send twice or to append
        /// the attachments a second time. The classification is the same
        /// <see cref="ComSessionOperations"/> the in-process gateway keys its
        /// disconnect-rebuild on, so there is one answer to "may this be run again" in the
        /// product rather than two, and it fails closed: an unclassified name is treated as
        /// mutating.
        /// </para>
        /// <para>
        /// Pure and internal so T1 can pin both halves without a child process.
        /// </para>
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
        /// How long a child gets to notice its pipe closed and exit on its own before it is
        /// terminated (2026-08-19).
        /// <para>
        /// The child already has a clean-exit path - <c>ComHostServer.ServeAsync</c> returns
        /// on EOF, with the comment "Exiting here is what makes a parent shutdown reliably
        /// take the child with it" - and <see cref="TearDownChild"/> already disposes the
        /// pipe before killing. But the kill followed the dispose in the same statement
        /// block, so the child was terminated microseconds after EOF and that path was dead
        /// code in practice. This gap makes it reachable: on an ORDERLY teardown the child
        /// runs its own finally blocks and releases its COM references, which is what the
        /// kill skips.
        /// </para>
        /// <para>
        /// 250 ms is chosen to be invisible: it is paid only when a child is being REPLACED,
        /// never on a served request, and a caller is waiting through every millisecond of
        /// it. On the DEADLINE path it costs nothing at all, because <see cref="KillChild"/>
        /// has already terminated the process and <c>HasExited</c> is true by the time the
        /// wait is reached. The teardowns in which the child still has to release Outlook get
        /// their own, longer allowance - see <see cref="ShutdownExitGraceMilliseconds"/>.
        /// </para>
        /// </summary>
        private const int CleanExitGraceMilliseconds = 250;

        /// <summary>
        /// The same grace, for the teardowns in which the child may hold a live Outlook session: the server is
        /// shutting down and this <see cref="Dispose"/> is the last thing it does, or Outlook is let go of
        /// (<see cref="LetGoOfOutlook"/>).
        /// <para>
        /// Longer than <see cref="CleanExitGraceMilliseconds"/> because it is spent on a
        /// different job. A replacement only needs the child's process to end. These
        /// need the child to finish <c>OutlookComSession.Dispose</c> first - one dispatch
        /// onto the pumped STA thread, an <c>Unadvise</c>, a <c>Close</c> of the pin
        /// Explorer, four releases, then <c>GC.Collect</c> and
        /// <c>WaitForPendingFinalizers</c> - and 250 ms is not a number anyone chose for
        /// that.
        /// </para>
        /// <para>
        /// 2000 ms was a JUDGEMENT, checked against the product since: on 2026-10-03, on a test
        /// guest, 26 servers whose client closed the connection were gone with their COM host
        /// after 42 to 260 ms (Docs/magic-numbers.md). It is bounded on purpose, and the failure mode if it is too short
        /// is exactly today's behaviour - the child is killed and releases nothing - so a
        /// wrong value here cannot be worse than not having it. Against a WEDGED Outlook the
        /// child's dispose blocks forever (it waits on the STA with no timeout of its own),
        /// so this bound is what stops shutdown hanging, and it is the reason the kill below
        /// stays unconditional rather than becoming a wait.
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
        /// Terminates the child that missed its deadline.
        /// <para>
        /// WHY A HARD KILL, AND WHY THAT DOES NOT CONTRADICT <c>PumpedStaRunner</c>. Inside
        /// this same child, <c>PumpedStaRunner.Dispose</c> refuses to abort its STA thread
        /// on the grounds that "a COM call could be mid-flight". Read side by side the two
        /// disciplines look opposed; they are not, and the difference is which process
        /// survives. <c>Thread.Abort</c> injects an asynchronous exception into a thread in
        /// a process that KEEPS RUNNING, leaving that process holding half-released COM
        /// proxies, a corrupted apartment and an unusable Application reference - a
        /// permanently broken child that still answers the pipe. <c>TerminateProcess</c>
        /// destroys the whole address space at once, and Windows tears down the LRPC
        /// endpoints and Outlook's references to the dead client with it. The child's
        /// refusal protects the child's own remaining life; this kill ends that life, so
        /// there is nothing left to protect.
        /// </para>
        /// <para>
        /// WHAT THE KILL DOES NOT REACH: OUTLOOK.EXE. It is not in the tree, established
        /// four ways (2026-08-18 audit) - there is exactly one <c>Process.Start</c> in this
        /// whole path and it starts the COM host; Outlook is COM-ACTIVATED, so the SCM's
        /// service host is its parent, which this repo already measured on a live wedge
        /// (<c>OUTLOOK.EXE -Embedding</c>, parent <c>svchost.exe</c>, see
        /// <see cref="AutostartCooldownMilliseconds"/>); job membership is inherited only
        /// by processes the job's members create, and the child creates none; and
        /// <c>entireProcessTree</c> walks recorded parentage. So this is a CLIENT death,
        /// not a server kill: no store is left half-written by it.
        /// </para>
        /// <para>
        /// WHAT IT DOES COST is caller certainty, and that is handled elsewhere: the
        /// pending request is completed as a timeout before this runs, its siblings are
        /// told whether their own operation is safe to retry
        /// (<see cref="OnChildConnectionLost"/>), and a killed send is reported with the
        /// Outbox warning by <c>MailService.Send</c>. What no grace period can fix is that
        /// a wedged child cannot answer a polite request at all: <c>ComHostServer.ServeAsync</c>
        /// calls <c>Invoke</c> synchronously inside its read loop, so while wedged the
        /// child is not reading the pipe and a stop frame is structurally undeliverable.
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
                    // Not counted here: BeginReplacement already recorded the decision.
                    // Counting in both places would double-count one reclaimed wedge.
                    child.Kill(entireProcessTree: true);
                }
            }
            catch (Exception)
            {
                // Already gone, or access denied on an exiting process. Either way the
                // connection teardown below covers it.
            }

            _ = why;
            TearDownChild(generation);
        }

        /// <summary>
        /// Tears down the current child, or - when <paramref name="onlyGeneration"/> is
        /// given - only if that is still the current one.
        /// <para>
        /// The scoping is load-bearing. The deadline watchdog releases the waiting caller
        /// BEFORE it kills, so the caller can have started a replacement child by the time
        /// the kill runs. An unscoped teardown would then capture the NEW pipe and dispose
        /// it, and the replacement would fail to connect - reported, misleadingly, as a
        /// connect timeout. That is a real bug this fixes, not a theoretical one.
        /// </para>
        /// </summary>
        /// <param name="onlyGeneration">Tear down only if this is still the current child.</param>
        /// <param name="graceMilliseconds">
        /// How long the child may take to exit on its own after EOF before it is terminated.
        /// Left at its default where the child holds nothing of Outlook, or is dead already.
        /// </param>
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
                    // Superseded: this kill refers to a child that has already been
                    // replaced. Doing nothing is exactly right.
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

            // Closing the pipe is EOF to the child, and the child exits on EOF by design.
            // Give it that chance before terminating it: an orderly exit runs its finally
            // blocks and releases its COM references, which a kill skips. Free on the
            // deadline path (KillChild has already terminated it), and bounded at
            // graceMilliseconds everywhere else.
            try
            {
                if (child is { HasExited: false })
                {
                    _ = child.WaitForExit(graceMilliseconds);
                }
            }
            catch (Exception)
            {
                // Already gone, or the handle is unusable. The kill below covers it.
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
                // Best-effort.
            }

            child?.Dispose();

            // Closing the job handle terminates anything still in it.
            job?.Dispose();
        }

        private static void DrainStandardError(Process child)
        {
            // The child writes diagnostics to stderr. Read them so a full pipe buffer can
            // never block it, and surface them on our own stderr where the MCP client
            // shows server logs. Never stdout - that carries JSON-RPC.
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
                    // The child exited; nothing further to drain.
                }
            });
        }

        /// <summary>
        /// DOTNET_ROOT_X64 and DOTNET_ROOT naming the .NET this process runs on, so that the child's
        /// apphost starts on the same one (Q172): the installed server may run on the private runtime
        /// setup puts in %LOCALAPPDATA%\OutlookAI\dotnet, which the child's default search would not
        /// find - it reads these two before it looks at the machine-wide .NET. The runtime's root is
        /// three folders above System.Private.CoreLib's (shared\Microsoft.NETCore.App\&lt;version&gt;);
        /// none is named when that folder has no host resolver, which leaves the child on the default.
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
        /// Locates the child beside this assembly. Correct in both layouts: installed at
        /// %LOCALAPPDATA%\OutlookAI\Setup\McpServer\, and dev builds where a ProjectReference
        /// copies the child's apphost next to the parent. Never the current working
        /// directory - Claude Code sets that to the user's project folder.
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
        /// Marks the host as no longer usable and counts the replacement, atomically and
        /// BEFORE any waiting caller is released.
        /// <para>
        /// This is what makes the restart observable at the moment it is decided rather
        /// than whenever the kill happens to finish. A caller released first would race
        /// ahead and see a host that still looked Ready - and try to send on a pipe being
        /// torn down underneath it.
        /// </para>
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
        /// Ends the COM host, giving it long enough to release Outlook first.
        /// <para>
        /// The child still holds a live Outlook session here, as in <see cref="LetGoOfOutlook"/>, which is why
        /// both pay <see cref="ShutdownExitGraceMilliseconds"/> rather than
        /// <see cref="CleanExitGraceMilliseconds"/>. The others call
        /// <see cref="TearDownChild"/> either before the child has connected to anything or
        /// after it has already been terminated.
        /// </para>
        /// <para>
        /// Idempotent and callable from any thread. Safe to call with a request in flight:
        /// closing the pipe completes every pending caller through
        /// <c>OnChildConnectionLost</c>, exactly as a replacement does.
        /// </para>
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

            /// <summary>How long the request has been outstanding.</summary>
            internal long ElapsedMilliseconds => _clock.ElapsedMilliseconds;

            /// <summary>Whether its caller stopped waiting for it (Q179 (b): its deadline still stands).</summary>
            internal bool CallerCancelled => Volatile.Read(ref _callerCancelled) != 0;

            /// <summary>Records that the caller stopped waiting.</summary>
            internal void MarkCallerCancelled()
            {
                Volatile.Write(ref _callerCancelled, 1);
            }

            internal string Operation { get; }

            internal long DeadlineMilliseconds { get; }

            /// <summary>The child it was sent to.</summary>
            internal int Generation { get; }

            /// <summary>
            /// Whether this request's deadline expiring is evidence that Outlook is
            /// unresponsive, rather than that the work was bigger than the budget its
            /// caller chose for it. Decided once, at dispatch, by
            /// <see cref="ComHostPolicy.TimeoutIndicatesUnresponsiveness"/> - the watchdog
            /// fires long after the inputs are out of scope.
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

    /// <summary>
    /// One COM-host invocation's outcome: the return value plus any by-ref parameter
    /// values. Returned together rather than stashed on the supervisor, so concurrent
    /// callers cannot read each other's output parameters.
    /// </summary>
    internal readonly record struct ComHostInvocationResult(
        JsonElement? Result,
        IReadOnlyDictionary<string, JsonElement>? Outputs);
}
