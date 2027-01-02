// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Supervision
{
    /// <summary>How the COM child stands, as the parent sees it.</summary>
    internal enum ComHostState
    {
        /// <summary>There is none.</summary>
        None = 0,

        /// <summary>Started, and not ready yet.</summary>
        Starting = 1,

        Ready = 2,

        /// <summary>It ended, was ended, or did not get ready. The next request starts another.</summary>
        Faulted = 3,
    }

    /// <summary>What to do with a request that needs the COM child.</summary>
    internal enum DispatchVerdict
    {
        Dispatch = 0,

        StartThenDispatch = 1,

        /// <summary>Too many starts in a row failed; refuse at once for a while.</summary>
        RefuseBackoff = 2,

        /// <summary>This server may not start Outlook.</summary>
        RefuseUnavailable = 3,
    }

    /// <summary>What to do about a request that has no answer yet.</summary>
    internal enum InFlightVerdict
    {
        KeepWaiting = 0,

        /// <summary>Past its deadline: end the child and fail the request as a timeout.</summary>
        TimeoutKillChild = 1,

        /// <summary>The child is gone: fail the request.</summary>
        FailChildDied = 2,

        /// <summary>
        /// The client cancelled: stop waiting, and leave the request to its deadline, which still ends a call that hangs.
        /// </summary>
        AbandonClientCancelled = 3,
    }

    /// <summary>What <see cref="ComHostPolicy.DecideDispatch"/> goes by.</summary>
    internal readonly record struct DispatchInput(
        ComHostState State,
        int ConsecutiveStartFailures,
        long MillisecondsSinceLastStartFailure,
        bool StartingOutlookAllowed);

    /// <summary>What <see cref="ComHostPolicy.DecideInFlight"/> goes by.</summary>
    internal readonly record struct InFlightInput(
        long ElapsedMilliseconds,
        long DeadlineMilliseconds,
        bool ChildAlive,
        bool ClientCancelled);

    /// <summary>What to do about an Outlook that did not answer several times in a row.</summary>
    internal enum BreakerVerdict
    {
        /// <summary>Outlook answers; send the request.</summary>
        Closed = 0,

        /// <summary>Outlook does not answer, and the pause is not over; refuse at once.</summary>
        Open = 1,

        /// <summary>The pause is over; ask one cheap question before a request is sent.</summary>
        HalfOpen = 2,
    }

    /// <summary>What <see cref="ComHostPolicy.DecideBreaker"/> goes by.</summary>
    internal readonly record struct BreakerInput(
        int ConsecutiveTimeouts,
        long MillisecondsSinceLastTimeout);

    /// <summary>What Outlook's state, as Windows shows it, means for a request.</summary>
    internal enum LivenessVerdict
    {
        Proceed = 0,

        /// <summary>Outlook runs and does not respond; refuse at once, because a COM call would not return.</summary>
        Hung = 1,

        /// <summary>Outlook is on its way. A tool's request waits for it; outlook_health says so at once.</summary>
        Starting = 2,

        /// <summary>Outlook does not run and may be started now.</summary>
        MayStart = 3,

        /// <summary>
        /// Outlook does not run, and it was started moments ago or may not be started. A start on top of an Outlook that is
        /// still ending can leave one that hangs.
        /// </summary>
        StartSuppressed = 4,
    }

    /// <summary>
    /// The decisions of the supervision, as pure functions, so that tests can go through every branch without an Outlook
    /// that hangs.
    /// </summary>
    internal static class ComHostPolicy
    {
        /// <summary>Failed starts in a row before starts are paused.</summary>
        internal const int StartFailureBackoffThreshold = 3;

        /// <summary>How long starts are paused then.</summary>
        internal const long StartBackoffMilliseconds = 30_000;

        /// <summary>
        /// The deadline of an ordinary COM operation. The value stands in <see cref="ComOperationBudgets"/>, because the
        /// service layer sets its own budgets by it and cannot see this assembly.
        /// </summary>
        internal const long DefaultOperationDeadlineMilliseconds = ComOperationBudgets.OperationDeadlineMs;

        /// <summary>The deadline for connecting to Outlook, which may have to start it.</summary>
        internal const long ConnectDeadlineMilliseconds = ComOperationBudgets.ConnectDeadlineMs;

        /// <summary>
        /// The deadline of the health probe. Short, because outlook_health is asked when Outlook does not respond; running
        /// out of it degrades the report and never fails it.
        /// </summary>
        internal const long HealthProbeDeadlineMilliseconds = ComOperationBudgets.HealthProbeDeadlineMs;

        /// <summary>
        /// The deadline of the check of recent mail and of <c>thread</c>'s walk. Both bring a budget of their own, which is
        /// what ends them; this is what <see cref="TimeoutIndicatesUnresponsiveness"/> compares it with. Against the
        /// ordinary deadline every slow check of a large mailbox would count as an Outlook that hangs.
        /// </summary>
        internal const long FreshnessSweepDeadlineMilliseconds = ComOperationBudgets.FreshnessSweepDeadlineMs;

        /// <summary>
        /// The most that the start of a child may take: connecting to the pipe and reporting ready together. The child
        /// waits as long for the parent's pipe (<c>Program.ConnectTimeoutMs</c>).
        /// </summary>
        internal const long HandshakeBudgetMilliseconds = ComOperationBudgets.HandshakeBudgetMs;

        /// <summary>
        /// The least that the start of a child gets when the operation's deadline is shorter: a new .NET process on a busy
        /// PC can take seconds. Only tests set a deadline that short (<see cref="DeadlineVariable"/>).
        /// </summary>
        internal const long HandshakeFloorMilliseconds = 10_000;

        /// <summary>
        /// The shortest deadline a request is sent with. A few milliseconds left of an aggregate budget would end a healthy
        /// host before it can answer; below this the caller is told that its budget is spent.
        /// </summary>
        internal const long MinimumDispatchDeadlineMilliseconds = 1_000;

        /// <summary>
        /// How long the start of a child may take for an operation with this deadline.
        /// <para>
        /// <paramref name="callerDeclaredBudget"/> takes the floor away: a caller that set the limit itself has to be
        /// answered within it, and the start comes before the deadline's clock runs. outlook_health's 5 s would otherwise
        /// begin after 10 s. It then may not get a child started on a busy PC, and its report says so.
        /// </para>
        /// </summary>
        internal static long HandshakeBudgetFor(long operationDeadlineMilliseconds, bool callerDeclaredBudget = false)
        {
            if (operationDeadlineMilliseconds <= HandshakeFloorMilliseconds && !callerDeclaredBudget)
            {
                return HandshakeFloorMilliseconds;
            }

            // Zero or less is no budget.
            if (callerDeclaredBudget && operationDeadlineMilliseconds < 1)
            {
                return HandshakeFloorMilliseconds;
            }

            return operationDeadlineMilliseconds < HandshakeBudgetMilliseconds
                ? operationDeadlineMilliseconds
                : HandshakeBudgetMilliseconds;
        }

        /// <summary>
        /// The deadline of one call, given its own and what is left of the aggregate budget of the operation around it. 0
        /// means that the aggregate is spent and nothing is to be sent; null, that there is none.
        /// <para>
        /// What is left is rounded up to whole seconds. The message of a timeout names the deadline, and a first call would
        /// otherwise be told 3999 ms of its 4000.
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

        internal static DispatchVerdict DecideDispatch(DispatchInput input)
        {
            if (input.State == ComHostState.Ready)
            {
                return DispatchVerdict.Dispatch;
            }

            // Below the check for a ready child: one that runs is used whether or not Outlook may be started.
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

        /// <summary>Whether starts are paused after several that failed.</summary>
        internal static bool IsInStartBackoff(int consecutiveStartFailures, long millisecondsSinceLastStartFailure)
        {
            return consecutiveStartFailures >= StartFailureBackoffThreshold
                && millisecondsSinceLastStartFailure < StartBackoffMilliseconds;
        }

        /// <summary>
        /// The least time between two starts of Outlook.
        /// <para>
        /// When a deadline ends the COM host, an Outlook without a window can lose its last client and begin to end. A
        /// start on top of that is the likely cause of an Outlook that was started 39 s after an earlier one and hung after
        /// loading its add-ins.
        /// </para>
        /// </summary>
        internal const long AutostartCooldownMilliseconds = 20_000;

        /// <summary>
        /// After how long a start of Outlook is worth looking at again: the time it takes to settle, and the connection
        /// after it.
        /// </summary>
        internal const int StartingRetryAfterSeconds = OutlookStartPolicy.StartRetryAfterSeconds;

        /// <summary>After how long an Outlook that does not respond is worth asking again.</summary>
        internal const int UnresponsiveRetryAfterSeconds = 30;

        /// <summary>
        /// What Outlook's state means for a request, from Windows' plain verdict. Asked before any COM call, because
        /// Windows knows at once what a call would find out only at its deadline.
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
        /// The same from <see cref="OutlookStartPolicy"/>, which also knows an Outlook that has not settled since its start
        /// and one that has been starting for too long.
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
                        // The gate refuses this one with "may not start Outlook".
                        return LivenessVerdict.StartSuppressed;
                    }

                    return millisecondsSinceLastStartAttempt < AutostartCooldownMilliseconds
                        ? LivenessVerdict.StartSuppressed
                        : LivenessVerdict.MayStart;
            }
        }

        /// <summary>How long, in seconds, a caller is told to wait for a verdict.</summary>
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

        /// <summary>Timeouts in a row before requests are refused at once.</summary>
        internal const int UnresponsiveTimeoutThreshold = 2;

        /// <summary>How long requests are refused at once before Outlook is asked again.</summary>
        internal const long UnresponsiveCooldownMilliseconds = 30_000;

        /// <summary>
        /// Whether a request is sent at all, by how Outlook has behaved. Against an Outlook that hangs, every request would
        /// pay its full deadline, minutes for most, and a new child, to learn what the one before it learned. After
        /// <see cref="UnresponsiveTimeoutThreshold"/> timeouts in a row they are refused at once for
        /// <see cref="UnresponsiveCooldownMilliseconds"/>; then one cheap question is asked. Any call that succeeds ends
        /// it.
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
        /// Whether a deadline that passed says that Outlook hangs, and so counts toward
        /// <see cref="UnresponsiveTimeoutThreshold"/>.
        /// <para>
        /// A caller that brings its own budget says how much of its work it will pay for. Running out of it says that the
        /// work was large, as a check of recent mail on a large mailbox is, and refusing every request for that would be an
        /// outage of our own making. The deadline of a class does count, and so does the health probe, which is sent to
        /// find out.
        /// </para>
        /// <para>
        /// The budget is compared with the deadline of its own class. Against the ordinary 300 s the check of recent mail,
        /// with 600 s, would count; against the longest deadline of all, a hang in a quick tool never would.
        /// </para>
        /// <para>
        /// The child is ended either way: nothing else gets a blocked COM call back, and it serves one request at a time.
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
        /// What happens to a request that has no answer yet. A cancel stops the waiting and not the deadline: the call may
        /// hang inside Outlook, and every later request would wait behind it.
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
        /// The deadline a request is sent with once it has its turn. One that changes something always gets the whole
        /// deadline of its class: at the deadline the child is ended whatever it is doing, and a draft that had waited 290
        /// s behind a scan could be ended half way. What its caller had left bounds the wait for the turn and no more.
        /// </summary>
        internal static long DeadlineAfterQueue(bool readsOnly, ComHostOperationClass operationClass, long deadlineMilliseconds)
        {
            return readsOnly ? deadlineMilliseconds : Math.Max(deadlineMilliseconds, DeadlineFor(operationClass, null));
        }

        /// <summary>
        /// How long a request whose caller set no limit waits, for its turn or for Outlook to start: as long as the longest
        /// request there is may take. By then the one in front has answered or was ended, and an Outlook that hangs in its
        /// start has been reported (<see cref="OutlookStartPolicy.StartingLimitMilliseconds"/>).
        /// </summary>
        internal static long LongestWaitFor(long deadlineMilliseconds)
        {
            return Math.Max(deadlineMilliseconds, DeadlineFor(ComHostOperationClass.FreshnessSweep, null));
        }

        /// <summary>
        /// How long a caller still waits for its request once it has its turn. A request that only reads takes no longer
        /// than its deadline in all, and with less than <see cref="MinimumDispatchDeadlineMilliseconds"/> left it is not
        /// worth sending: 0. One that changes something keeps the whole deadline.
        /// </summary>
        internal static long PatienceAfterQueue(bool readsOnly, long deadlineMilliseconds, long queuedMilliseconds)
        {
            return readsOnly && queuedMilliseconds > 0
                ? EffectiveDeadlineMilliseconds(deadlineMilliseconds, deadlineMilliseconds - queuedMilliseconds)
                : deadlineMilliseconds;
        }

        /// <summary>The deadline of an operation: the caller's own when it is above zero, else that of its class.</summary>
        internal static long DeadlineFor(ComHostOperationClass operationClass, long? overrideMilliseconds)
        {
            if (overrideMilliseconds is > 0)
            {
                return overrideMilliseconds.Value;
            }

            // The test's value holds for every class, connecting included: the connect floor would otherwise make a test of
            // a timeout take minutes.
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
        /// Environment variable that shortens every deadline, for tests: a timeout can only be seen by waiting it out.
        /// Unset in production.
        /// </summary>
        internal const string DeadlineVariable = "OUTLOOKAI_COMHOST_DEADLINE_MS";

        private static readonly long? ConfiguredDefaultDeadline = ReadConfiguredDeadline();

        /// <summary>
        /// The least that the first operation on a new child gets, because it also pays for connecting to Outlook, which
        /// may have to start.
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
