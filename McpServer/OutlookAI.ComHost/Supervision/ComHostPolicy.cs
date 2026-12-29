using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Supervision
{
    /// <summary>Lifecycle state of the COM child as the parent understands it.</summary>
    internal enum ComHostState
    {
        /// <summary>No child process exists.</summary>
        None = 0,

        /// <summary>Spawned, handshake not yet complete.</summary>
        Starting = 1,

        /// <summary>Connected and serving operations.</summary>
        Ready = 2,

        /// <summary>Died, was killed, or failed its handshake. Awaiting a restart decision.</summary>
        Faulted = 3,
    }

    /// <summary>What the parent should do when a tool call needs the COM child.</summary>
    internal enum DispatchVerdict
    {
        /// <summary>A ready child exists - send the request.</summary>
        Dispatch = 0,

        /// <summary>No usable child - start one, then send.</summary>
        StartThenDispatch = 1,

        /// <summary>Too many recent start failures; refuse fast instead of thrashing.</summary>
        RefuseBackoff = 2,

        /// <summary>Starting Outlook is forbidden right now (installer mutex held, or autostart disabled).</summary>
        RefuseUnavailable = 3,
    }

    /// <summary>What the parent should do about a request that has not yet answered.</summary>
    internal enum InFlightVerdict
    {
        /// <summary>Still within budget - keep waiting.</summary>
        KeepWaiting = 0,

        /// <summary>Budget exhausted - kill the child and fail this request as a timeout.</summary>
        TimeoutKillChild = 1,

        /// <summary>The child process is gone - fail this request without a kill.</summary>
        FailChildDied = 2,

        /// <summary>
        /// The MCP client cancelled - stop waiting, the SDK suppresses the response - but leave the request
        /// to its deadline, which still reclaims the host if the call is wedged (Q179 (b)).
        /// </summary>
        AbandonClientCancelled = 3,
    }

    /// <summary>Inputs to <see cref="ComHostPolicy.DecideDispatch"/>. A plain value bag so tests can enumerate it.</summary>
    internal readonly record struct DispatchInput(
        ComHostState State,
        int ConsecutiveStartFailures,
        long MillisecondsSinceLastStartFailure,
        bool StartingOutlookAllowed);

    /// <summary>Inputs to <see cref="ComHostPolicy.DecideInFlight"/>.</summary>
    internal readonly record struct InFlightInput(
        long ElapsedMilliseconds,
        long DeadlineMilliseconds,
        bool ChildAlive,
        bool ClientCancelled);

    /// <summary>What to do about an Outlook that has repeatedly failed to answer.</summary>
    internal enum BreakerVerdict
    {
        /// <summary>Outlook is behaving; send the request.</summary>
        Closed = 0,

        /// <summary>Outlook is known unresponsive and the cooldown has not elapsed; fail immediately.</summary>
        Open = 1,

        /// <summary>Cooldown elapsed; run one cheap liveness probe before committing a full request.</summary>
        HalfOpen = 2,
    }

    /// <summary>Inputs to <see cref="ComHostPolicy.DecideBreaker"/>.</summary>
    internal readonly record struct BreakerInput(
        int ConsecutiveTimeouts,
        long MillisecondsSinceLastTimeout);

    /// <summary>What Outlook's externally observable state implies for a request.</summary>
    internal enum LivenessVerdict
    {
        /// <summary>Outlook is up and pumping - go ahead.</summary>
        Proceed = 0,

        /// <summary>Outlook is up but not answering. Fail immediately; a COM call would not return.</summary>
        Hung = 1,

        /// <summary>Outlook is coming up. A tool's request waits for it; outlook_health says so at once.</summary>
        Starting = 2,

        /// <summary>Outlook is not running and may be started now.</summary>
        MayStart = 3,

        /// <summary>
        /// Outlook is not running, but we tried to start one very recently. Starting again
        /// now is the churn that appears to wedge it - wait instead.
        /// </summary>
        StartSuppressed = 4,
    }

    /// <summary>
    /// The supervision decisions, as pure total functions of their inputs.
    /// <para>
    /// Written this way deliberately. The behaviour that matters most here - "a wedged
    /// Outlook call becomes a bounded, structured failure instead of silence" - is
    /// otherwise only observable by wedging a real Outlook, which is neither
    /// reproducible nor safe in CI. Keeping the decision pure lets T1 pin every branch
    /// with a synthetic clock, exactly as SweepWalkBoundsTests does for the sweep
    /// bounds, and leaves only the mechanical act of killing a process to the live tier.
    /// </para>
    /// </summary>
    internal static class ComHostPolicy
    {
        /// <summary>Consecutive failed starts before the parent stops retrying for a while.</summary>
        internal const int StartFailureBackoffThreshold = 3;

        /// <summary>How long to refuse further start attempts once the threshold is reached.</summary>
        internal const long StartBackoffMilliseconds = 30_000;

        /// <summary>
        /// Budget for an ordinary COM operation. Generous - a first search against a cold
        /// multi-store profile legitimately takes seconds, and a full-profile freshness
        /// sweep can take longer - but finite, which is the entire point.
        /// <para>
        /// Derived from <see cref="ComOperationBudgets"/> rather than written here, because
        /// the service layer sizes its INNER budgets against this number and cannot see
        /// this assembly (Core has no dependency on ComHost). Two literals that happen to
        /// agree is how an inner budget once came to equal its outer one.
        /// </para>
        /// </summary>
        internal const long DefaultOperationDeadlineMilliseconds = ComOperationBudgets.OperationDeadlineMs;

        /// <summary>
        /// Budget for establishing the COM session (which may cold-start OUTLOOK.EXE).
        /// Measured on a healthy machine 2026-08-15: attach + health 1.0 s, cold search
        /// 6.2 s. A large OST on a slow disk is far slower, hence the wide margin.
        /// </summary>
        internal const long ConnectDeadlineMilliseconds = ComOperationBudgets.ConnectDeadlineMs;

        /// <summary>
        /// Budget for the health probe. Short on purpose: outlook_health must answer even
        /// when Outlook is wedged, because that is precisely when it is asked. Exceeding
        /// this degrades the report, it never fails it.
        /// <para>
        /// The service layer's <c>MailService.HealthProbeBudgetMs</c> is the same constant,
        /// not a second copy of 5 000.
        /// </para>
        /// </summary>
        internal const long HealthProbeDeadlineMilliseconds = ComOperationBudgets.HealthProbeDeadlineMs;

        /// <summary>
        /// Budget for one freshness check - the search path's folder sweep and
        /// <c>thread</c>'s conversation walk - which get a class of their own rather than
        /// sharing <see cref="DefaultOperationDeadlineMilliseconds"/>.
        /// <para>
        /// It is not a limit on how long the sweep may run: the sweep declares its own
        /// budget and <see cref="DeadlineFor"/> honours a caller-declared budget VERBATIM
        /// and unclamped, so the supervisor already stops it at the sweep's own number. What
        /// this is, is the THRESHOLD <see cref="TimeoutIndicatesUnresponsiveness"/> compares
        /// that budget against. While the sweep shared the ordinary class, pushing its
        /// budget to 600 s against a 300 s threshold would have made every ordinary slow
        /// sweep read as evidence of a wedged Outlook and count toward the breaker - the
        /// self-inflicted outage that rule exists to prevent.
        /// </para>
        /// </summary>
        internal const long FreshnessSweepDeadlineMilliseconds = ComOperationBudgets.FreshnessSweepDeadlineMs;

        /// <summary>
        /// Ceiling on the COM host pipe handshake - the parent's wait for the child to
        /// connect AND report ready, shared with the child's own wait for the parent's pipe
        /// (<c>Program.ConnectTimeoutMs</c>). One handshake, one number.
        /// </summary>
        internal const long HandshakeBudgetMilliseconds = ComOperationBudgets.HandshakeBudgetMs;

        /// <summary>
        /// Floor under the handshake budget when the operation's own deadline is shorter.
        /// <para>
        /// The handshake used to sit entirely outside the deadline system: it was consumed
        /// TWICE (once waiting for the pipe, once waiting for the ready event), so a slow
        /// child start could cost 60 s before any budget applied, and
        /// <see cref="DeadlineVariable"/> could not shorten it. It is now one shared budget
        /// that follows the operation deadline - but never below this floor, because
        /// starting a fresh .NET child on a loaded box legitimately takes seconds and the
        /// only caller that sets a shorter deadline is the test suite, which is testing the
        /// timeout path rather than the start path.
        /// </para>
        /// </summary>
        internal const long HandshakeFloorMilliseconds = 10_000;

        /// <summary>
        /// Floor under any deadline actually sent to the child. A remaining aggregate of a
        /// few milliseconds must not turn into a deadline that kills a perfectly healthy
        /// host before it can answer; below this the caller is told the aggregate is
        /// exhausted instead.
        /// </summary>
        internal const long MinimumDispatchDeadlineMilliseconds = 1_000;

        /// <summary>
        /// How long the child start handshake may take, given the deadline of the operation
        /// that triggered it. Pure so T1 can pin the boundaries.
        /// <para>
        /// <paramref name="callerDeclaredBudget"/> is the fix for the defect this floor
        /// introduced. <c>outlook_health</c> asks for an explicit 5 s and its description
        /// promises the same, but <c>HandshakeBudgetFor(5000)</c> returned the 10 s floor -
        /// and the handshake runs BEFORE the deadline clock starts, so the one tool that
        /// must always answer had the longest cold-host preamble in the product, twice over
        /// because health makes two gateway calls. An explicit budget is a deliberate
        /// statement of intent and already outranks the cold-start CONNECT floor two lines
        /// away in <c>ComHostSupervisor.InvokeAsync</c>; it now outranks this one on
        /// exactly the same terms and with exactly the same opt-out
        /// (<c>allowConnectFloor</c>, which the freshness sweep uses to keep paying for a
        /// cold start).
        /// </para>
        /// <para>
        /// The floor survives untouched for everyone else, which is what it was for: the
        /// only caller that shortens the deadline WITHOUT declaring its own budget is the
        /// test suite via <c>OUTLOOKAI_COMHOST_DEADLINE_MS</c>, and that suite is testing
        /// the timeout path rather than the start path. What a caller with an explicit
        /// budget loses is the ability to start a fresh child on a loaded box inside 5 s;
        /// what it gains is a tool that keeps the promise printed in its own description,
        /// and health's failure mode is a degraded report that says which half could not be
        /// reached, which is health working rather than health failing.
        /// </para>
        /// </summary>
        internal static long HandshakeBudgetFor(long operationDeadlineMilliseconds, bool callerDeclaredBudget = false)
        {
            if (operationDeadlineMilliseconds <= HandshakeFloorMilliseconds && !callerDeclaredBudget)
            {
                return HandshakeFloorMilliseconds;
            }

            // A caller-declared budget of zero or less is not a budget; fall back to the
            // floor rather than to an instant refusal.
            if (callerDeclaredBudget && operationDeadlineMilliseconds < 1)
            {
                return HandshakeFloorMilliseconds;
            }

            return operationDeadlineMilliseconds < HandshakeBudgetMilliseconds
                ? operationDeadlineMilliseconds
                : HandshakeBudgetMilliseconds;
        }

        /// <summary>
        /// The deadline one contract call may actually use, given its own budget and how
        /// much of the enclosing operation's AGGREGATE budget is left.
        /// <para>
        /// The per-call deadline bounds ONE round trip. A gateway operation is a lambda
        /// that may make many - hit location makes 1 + up to 3 + N, the archive path walks
        /// every store - and before this each of those independently got a full budget, so
        /// the operation as a whole had no bound at all. The aggregate is measured from the
        /// start of the lambda and shrinks every call after it.
        /// </para>
        /// <para>
        /// Returns 0 to mean "the aggregate is spent, do not dispatch": a sub-second
        /// deadline would kill a healthy host rather than bound a wedged one, so anything
        /// below <see cref="MinimumDispatchDeadlineMilliseconds"/> is reported as exhausted.
        /// A null aggregate means no enclosing operation declared one.
        /// </para>
        /// <para>
        /// The surviving aggregate is rounded UP to a whole second before it clamps.
        /// Every budget in this system is expressed in whole seconds, and the timeout
        /// message quotes the deadline back to a human ("exceeded its 4000 ms budget"): a
        /// first call must not be told 3 999 merely because a millisecond of its own
        /// aggregate has elapsed since the lambda started. The slack this concedes is under
        /// one second per call, against a defect measured in whole extra budgets.
        /// </para>
        /// </summary>
        internal static long EffectiveDeadlineMilliseconds(long callDeadlineMilliseconds, long? remainingAggregateMilliseconds)
        {
            if (remainingAggregateMilliseconds is not { } remaining)
            {
                return callDeadlineMilliseconds;
            }

            if (remaining < MinimumDispatchDeadlineMilliseconds)
            {
                return 0;
            }

            long wholeSeconds = ((remaining + 999) / 1000) * 1000;
            return wholeSeconds < callDeadlineMilliseconds ? wholeSeconds : callDeadlineMilliseconds;
        }

        /// <summary>Decides whether a tool call can be dispatched to the child.</summary>
        internal static DispatchVerdict DecideDispatch(DispatchInput input)
        {
            if (input.State == ComHostState.Ready)
            {
                return DispatchVerdict.Dispatch;
            }

            // Starting Outlook is gated by D17 (installer mutex / autostart disabled).
            // That gate applies only when we would have to START something; a child that
            // is already up is served regardless, which is why this sits below the Ready
            // check rather than above it.
            if (!input.StartingOutlookAllowed)
            {
                return DispatchVerdict.RefuseUnavailable;
            }

            if (IsInStartBackoff(input.ConsecutiveStartFailures, input.MillisecondsSinceLastStartFailure))
            {
                return DispatchVerdict.RefuseBackoff;
            }

            return DispatchVerdict.StartThenDispatch;
        }

        /// <summary>
        /// True while repeated start failures should suppress further attempts. Exposed so
        /// health reporting can explain the refusal rather than merely emitting it.
        /// </summary>
        internal static bool IsInStartBackoff(int consecutiveStartFailures, long millisecondsSinceLastStartFailure)
        {
            return consecutiveStartFailures >= StartFailureBackoffThreshold
                && millisecondsSinceLastStartFailure < StartBackoffMilliseconds;
        }

        /// <summary>
        /// Minimum gap between attempts to start Outlook.
        /// <para>
        /// This is the anti-churn guard, and it exists because of a specific root-cause
        /// finding on 2026-08-16. The wedged Outlook was one WE started
        /// (<c>OUTLOOK.EXE -Embedding</c>, parent svchost - i.e. COM activation), and the
        /// event log showed two Outlook starts 39 seconds apart, the second of which hung
        /// after loading add-ins and never made a single network call.
        /// </para>
        /// <para>
        /// The suspected mechanism is our own doing: a timeout kills the COM host, that
        /// was the last COM client of an Outlook we had started headlessly, so Outlook
        /// begins shutting down - and the very next request activates it again while the
        /// previous instance is still exiting. Starting Outlook on top of an exiting one
        /// is a well-known way to get a half-initialised, wedged process.
        /// </para>
        /// </summary>
        internal const long AutostartCooldownMilliseconds = 20_000;

        /// <summary>
        /// How long to tell a caller to wait while Outlook is starting: the settle wait every start now
        /// takes before a mailbox is opened (Q175 (a)), plus the connection after it. It was 15 s before
        /// that wait existed.
        /// </summary>
        internal const int StartingRetryAfterSeconds = OutlookStartPolicy.StartRetryAfterSeconds;

        /// <summary>How long to tell a caller to wait while Outlook is unresponsive.</summary>
        internal const int UnresponsiveRetryAfterSeconds = 30;

        /// <summary>
        /// Decides what Outlook's externally observed state means for a request, before any
        /// COM is attempted.
        /// <para>
        /// Asking Windows first is close to free and replaces a 30-120 s discovery with a
        /// microsecond one: it already knows whether a window's thread is servicing its
        /// message queue.
        /// </para>
        /// </summary>
        internal static LivenessVerdict DecideLiveness(
            OutlookLivenessState liveness,
            long millisecondsSinceLastStartAttempt,
            bool startingOutlookAllowed)
        {
            OutlookStartState state = liveness switch
            {
                OutlookLivenessState.Responsive => OutlookStartState.Ready,
                OutlookLivenessState.Hung => OutlookStartState.NotResponding,
                OutlookLivenessState.Starting => OutlookStartState.Settling,
                _ => OutlookStartState.NotRunning,
            };
            return DecideLiveness(state, millisecondsSinceLastStartAttempt, startingOutlookAllowed);
        }

        /// <summary>
        /// The same decision, from the start policy's richer view (<see cref="OutlookStartPolicy"/>): an
        /// Outlook that runs but has not settled since it started (Q175 (a)), or that another connection is
        /// starting, is <see cref="LivenessVerdict.Starting"/> - retry guidance and a warm-up, no call - and
        /// one stuck past the starting limit is <see cref="LivenessVerdict.Hung"/> (Q176 (c)).
        /// </summary>
        internal static LivenessVerdict DecideLiveness(
            OutlookStartState state,
            long millisecondsSinceLastStartAttempt,
            bool startingOutlookAllowed)
        {
            switch (state)
            {
                case OutlookStartState.Ready:
                    return LivenessVerdict.Proceed;

                case OutlookStartState.NotResponding:
                    return LivenessVerdict.Hung;

                case OutlookStartState.Settling:
                    return LivenessVerdict.Starting;

                case OutlookStartState.NotRunning:
                default:
                    if (!startingOutlookAllowed)
                    {
                        // Caller maps this to the existing "may not start Outlook" refusal.
                        return LivenessVerdict.StartSuppressed;
                    }

                    return millisecondsSinceLastStartAttempt < AutostartCooldownMilliseconds
                        ? LivenessVerdict.StartSuppressed
                        : LivenessVerdict.MayStart;
            }
        }

        /// <summary>Retry guidance, in seconds, for a verdict that asks the caller to come back.</summary>
        internal static int RetryAfterSecondsFor(LivenessVerdict verdict, long millisecondsSinceLastStartAttempt)
        {
            switch (verdict)
            {
                case LivenessVerdict.Starting:
                    return StartingRetryAfterSeconds;

                case LivenessVerdict.StartSuppressed:
                    long remaining = AutostartCooldownMilliseconds - millisecondsSinceLastStartAttempt;
                    if (remaining < 1_000)
                    {
                        remaining = 1_000;
                    }

                    return (int)((remaining + 999) / 1000);

                case LivenessVerdict.Hung:
                    return UnresponsiveRetryAfterSeconds;

                default:
                    return 0;
            }
        }

        /// <summary>Consecutive operation timeouts before the parent stops sending full requests.</summary>
        internal const int UnresponsiveTimeoutThreshold = 2;

        /// <summary>How long to keep failing fast before re-probing Outlook.</summary>
        internal const long UnresponsiveCooldownMilliseconds = 30_000;

        /// <summary>
        /// Decides whether to send a request at all, given how Outlook has been behaving.
        /// <para>
        /// Bounding each call individually is necessary but not sufficient. Against an
        /// Outlook that is persistently wedged, every request independently pays its full
        /// budget - measured on this machine at 120 s for search, list_accounts and
        /// list_folders - and each one spawns and kills a child to learn what the previous
        /// one already established. The tenth search in a row should not cost two minutes
        /// to rediscover that Outlook is not answering.
        /// </para>
        /// <para>
        /// So the supervisor remembers. After
        /// <see cref="UnresponsiveTimeoutThreshold"/> consecutive timeouts it fails COM
        /// requests immediately for <see cref="UnresponsiveCooldownMilliseconds"/>, then
        /// allows one cheap liveness probe. Any success closes it again, so a user who
        /// restarts Outlook is picked up within one cooldown rather than having to wait
        /// for a full-budget request to succeed.
        /// </para>
        /// <para>
        /// Crucially this makes SEARCH good rather than merely survivable: with the
        /// breaker open the freshness sweep fails in microseconds, so search returns its
        /// indexed results immediately with advice, instead of stalling two minutes first.
        /// </para>
        /// </summary>
        internal static BreakerVerdict DecideBreaker(BreakerInput input)
        {
            if (input.ConsecutiveTimeouts < UnresponsiveTimeoutThreshold)
            {
                return BreakerVerdict.Closed;
            }

            return input.MillisecondsSinceLastTimeout >= UnresponsiveCooldownMilliseconds
                ? BreakerVerdict.HalfOpen
                : BreakerVerdict.Open;
        }

        /// <summary>
        /// Whether a deadline expiry is evidence that OUTLOOK is unresponsive, or merely
        /// that the WORK ran past a budget its own caller chose. Only the first kind counts
        /// toward <see cref="UnresponsiveTimeoutThreshold"/>.
        /// <para>
        /// WHY THIS EXISTS. Before it, every expiry was evidence. The freshness sweep runs
        /// on an explicit budget on every single search, so two ordinary slow searches on a
        /// large mailbox opened the breaker and every COM request then failed fast for
        /// <see cref="UnresponsiveCooldownMilliseconds"/> - a self-inflicted outage whose
        /// only cause was the size of the mailbox. Observed on the maintainer's real
        /// profile. Raising the budgets makes it rarer without making it wrong.
        /// </para>
        /// <para>
        /// THE RULE. A caller that hands the gateway its own budget is stating how much of
        /// ITS work it is prepared to pay for, and it always has somewhere to degrade to -
        /// the sweep falls back to index-only results and says so. Reaching that budget
        /// says the work was big, not that the host is deaf. The unqualified class
        /// deadlines are the hang detectors, and their expiry does count: the ordinary
        /// operation deadline, the connect deadline, and the health probe - which is dispatched for the
        /// express purpose of finding out, and is the only class whose short budget is
        /// itself the instrument.
        /// </para>
        /// <para>
        /// THE COMPARISON IS PER CLASS, AND THAT IS THE WHOLE POINT OF THE CLASSES. It asks
        /// whether the caller's budget reaches the hang detector standing over THIS
        /// operation, not over some other one. A 600 s sweep judged against the ordinary
        /// 300 s deadline is "at or above" it and would count; judged against
        /// <see cref="FreshnessSweepDeadlineMilliseconds"/> it does not. Collapsing the
        /// classes here - comparing everything against
        /// <see cref="DefaultOperationDeadlineMilliseconds"/>, or against a single largest
        /// deadline - reintroduces exactly one of the two failures the split exists to
        /// prevent: either the sweep opens the breaker on an ordinary large mailbox, or
        /// every quick tool's own hang detection is silently disabled.
        /// </para>
        /// <para>
        /// A caller-declared budget still kills the child on expiry. Nothing else can
        /// reclaim a blocked COM call, and the child serves requests serially, so leaving a
        /// wedged one in place would block every later request. What changes is only what
        /// the supervisor CONCLUDES from it.
        /// </para>
        /// </summary>
        internal static bool TimeoutIndicatesUnresponsiveness(
            ComHostOperationClass operationClass, long? callerBudgetMilliseconds)
        {
            if (operationClass == ComHostOperationClass.HealthProbe)
            {
                return true;
            }

            return callerBudgetMilliseconds is not > 0
                || callerBudgetMilliseconds.Value >= DeadlineFor(operationClass, null);
        }

        /// <summary>
        /// Decides the fate of a request that has not yet answered. The deadline watchdog acts on it.
        /// <para>
        /// <b>A cancellation stops the waiting, never the deadline</b> (Q179 (b), decided by the maintainer
        /// 2026-11-18). This used to put client cancellation above everything, on the grounds that the
        /// SDK suppresses the response anyway - and the cancel path disarmed the request's deadline with
        /// it, against the supervisor's own description. But the call may still be wedged inside Outlook,
        /// and the child serves serially: on 2026-11-15 a request its client gave up on stayed stuck for
        /// twelve minutes and, when that Outlook was ended, its retry started Outlook again. A cancelled
        /// request now stops being awaited, and its deadline still reclaims the host.
        /// </para>
        /// </summary>
        internal static InFlightVerdict DecideInFlight(InFlightInput input)
        {
            if (input.ElapsedMilliseconds >= input.DeadlineMilliseconds)
            {
                return input.ChildAlive ? InFlightVerdict.TimeoutKillChild : InFlightVerdict.FailChildDied;
            }

            if (!input.ChildAlive)
            {
                return InFlightVerdict.FailChildDied;
            }

            return input.ClientCancelled ? InFlightVerdict.AbandonClientCancelled : InFlightVerdict.KeepWaiting;
        }

        /// <summary>
        /// The deadline a request is sent with once it has its turn. One that changes something always gets the
        /// whole deadline of its class. What its caller had left - after its own earlier steps, or after a wait behind another
        /// request - bounds its wait for the turn and no more: at the deadline the child is ended whatever it is doing,
        /// and a draft that had waited 290 s behind a scan was sent with 10 and could be ended half way.
        /// </summary>
        internal static long DeadlineAfterQueue(bool readsOnly, ComHostOperationClass operationClass, long deadlineMilliseconds)
        {
            return readsOnly ? deadlineMilliseconds : Math.Max(deadlineMilliseconds, DeadlineFor(operationClass, null));
        }

        /// <summary>
        /// How long a request whose caller set no limit waits, for its turn or for Outlook to start: as long as the longest
        /// request there is may take. By then the one in front has answered or was ended, and an Outlook that hangs in its
        /// start has long been reported (<see cref="OutlookStartPolicy.StartingLimitMilliseconds"/>).
        /// </summary>
        internal static long LongestWaitFor(long deadlineMilliseconds)
        {
            return Math.Max(deadlineMilliseconds, DeadlineFor(ComHostOperationClass.FreshnessSweep, null));
        }

        /// <summary>
        /// How long a caller still waits for its request once it has its turn, given how long it waited for it.
        /// A request that only reads takes no longer than its deadline in all, and with less than
        /// <see cref="MinimumDispatchDeadlineMilliseconds"/> left it is not worth sending: 0. One that changes
        /// something is never given up on once it is sent, so it keeps the whole deadline. The deadline that ends
        /// the child is a separate clock, and starts when the request is sent.
        /// </summary>
        internal static long PatienceAfterQueue(bool readsOnly, long deadlineMilliseconds, long queuedMilliseconds)
        {
            return readsOnly && queuedMilliseconds > 0
                ? EffectiveDeadlineMilliseconds(deadlineMilliseconds, deadlineMilliseconds - queuedMilliseconds)
                : deadlineMilliseconds;
        }

        /// <summary>
        /// The deadline for an operation, honouring an explicit per-call override.
        /// Non-positive overrides fall back to the default rather than meaning "instant"
        /// - a zero deadline would make every call fail before it began.
        /// </summary>
        internal static long DeadlineFor(ComHostOperationClass operationClass, long? overrideMilliseconds)
        {
            if (overrideMilliseconds is > 0)
            {
                return overrideMilliseconds.Value;
            }

            // When the test override is set it governs EVERY class, including connect.
            // Otherwise the cold-start floor below would silently reimpose the 90 s
            // allowance and any test of the timeout path would take 90 s to observe it.
            if (ConfiguredDefaultDeadline is > 0)
            {
                return ConfiguredDefaultDeadline.Value;
            }

            return operationClass switch
            {
                ComHostOperationClass.Connect => ConnectDeadlineMilliseconds,
                ComHostOperationClass.HealthProbe => HealthProbeDeadlineMilliseconds,
                ComHostOperationClass.FreshnessSweep => FreshnessSweepDeadlineMilliseconds,
                _ => DefaultOperationDeadlineMilliseconds,
            };
        }

        /// <summary>
        /// Environment override for the ordinary operation budget. Its purpose is testing:
        /// the timeout path is only observable by waiting out a deadline, and waiting out
        /// the real two-minute budget in every such test would make the suite unusable.
        /// Unset in production.
        /// </summary>
        internal const string DeadlineVariable = "OUTLOOKAI_COMHOST_DEADLINE_MS";

        private static readonly long? ConfiguredDefaultDeadline = ReadConfiguredDeadline();

        /// <summary>
        /// Floor applied to the first operation on a fresh child, which also pays for
        /// establishing the COM session and possibly cold-starting Outlook. Follows the
        /// test override when one is set.
        /// </summary>
        internal static long ConnectFloorMilliseconds =>
            ConfiguredDefaultDeadline is > 0 ? ConfiguredDefaultDeadline.Value : ConnectDeadlineMilliseconds;

        private static long? ReadConfiguredDeadline()
        {
            string? raw = Environment.GetEnvironmentVariable(DeadlineVariable);
            if (long.TryParse(raw, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long value)
                && value > 0)
            {
                return value;
            }

            return null;
        }
    }
}
