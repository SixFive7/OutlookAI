// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

namespace OutlookAI.ComHost.Supervision
{
    /// <summary>
    /// Builds the exception of a failure in the child again on the parent's side. The exception says what the agent reads
    /// (<see cref="IKnownFailure"/>), the mail service catches some by their type, and a disconnect is known by its
    /// HRESULT, so one general exception would lose all three.
    /// </summary>
    internal static class ComHostErrorMapper
    {
        /// <summary>Turns a wire error into the closest equivalent exception.</summary>
        /// <param name="error">The failure as the child described it.</param>
        /// <param name="operation">
        /// The operation the parent sent, when it is known. An answer that was too large to send comes after the work was
        /// done, so whether it may be asked again depends on what the operation does.
        /// </param>
        internal static Exception ToException(ComHostError error, string? operation = null)
        {
            ArgumentNullException.ThrowIfNull(error);

            string message = error.Message ?? string.Empty;

            switch (error.Type)
            {
                case nameof(SendRefusedException):
                    return new SendRefusedException(error.Reason ?? string.Empty, message);

                case nameof(DraftRefusedException):
                    return new DraftRefusedException(error.Reason ?? string.Empty, message);

                case nameof(OutlookUnavailableException):
                    return new OutlookUnavailableException(message, error.Reason);

                case nameof(OutlookNotRespondingException):
                    // The message is the whole report. The retry time does not cross the pipe; the child gave it the same
                    // one.
                    return new OutlookNotRespondingException(message, OutlookStartPolicy.NotRespondingRetryAfterSeconds);

                case nameof(ComHostResponseTooLargeException):
                    // No `throw` in the COM layer names this type: the child puts it on the wire error itself, while it
                    // encodes the answer.
                    return new ComHostResponseTooLargeException(message, operation);

                case nameof(COMException):
                    return error.HResult is int hr
                        ? new COMException(message, hr)
                        : new COMException(message);

                case nameof(InvalidComObjectException):
                    return new InvalidComObjectException(message);

                case nameof(ObjectDisposedException):
                    return new ObjectDisposedException(string.Empty, message);

                case nameof(ArgumentNullException):
                    return new ArgumentNullException(paramName: null, message: message);

                case nameof(ArgumentOutOfRangeException):
                    return new ArgumentOutOfRangeException(paramName: null, message: message);

                case nameof(ArgumentException):
                    return new ArgumentException(message);

                case nameof(InvalidOperationException):
                    return new InvalidOperationException(message);

                case nameof(NotSupportedException):
                    return new NotSupportedException(message);

                case nameof(UnauthorizedAccessException):
                    return new UnauthorizedAccessException(message);

                case nameof(IOException):
                    return new IOException(message);

                case nameof(TimeoutException):
                    return new TimeoutException(message);

                default:
                    // The tool layer reports the child's own type name as the error's type, without an advice. Check 10 in
                    // Tools/Checks/check-pinned-constants.ps1 fails when the COM layer raises a type that is not named above.
                    return new ComHostRemoteException(error.Type, message);
            }
        }
    }

    /// <summary>
    /// A failure in the child whose type <see cref="ComHostErrorMapper"/> does not name. It carries that type's name.
    /// </summary>
    public sealed class ComHostRemoteException : Exception
    {
        public ComHostRemoteException(string remoteType, string message)
            : base(message)
        {
            RemoteType = string.IsNullOrWhiteSpace(remoteType) ? nameof(ComHostRemoteException) : remoteType;
        }

        /// <summary>
        /// The exception's type name in the child. Never blank, because the tool layer reports it as the error's type.
        /// </summary>
        public string RemoteType { get; }
    }

    /// <summary>
    /// Raised when an operation passed its deadline and the COM host was ended for it, or when a caller's own limit passed
    /// before Outlook answered. A <see cref="TimeoutException"/>, so that Core can recognise it without a reference to this
    /// assembly.
    /// </summary>
    public sealed class ComHostTimeoutException : TimeoutException, IKnownFailure
    {
        public ComHostTimeoutException(string operation, long deadlineMilliseconds)
            : base($"Outlook did not answer '{operation}' within {ComOperationBudgets.InSeconds(deadlineMilliseconds)}.")
        {
            Operation = operation;
            DeadlineMilliseconds = deadlineMilliseconds;
        }

        public string Operation { get; }

        public long DeadlineMilliseconds { get; }

        /// <summary>
        /// The child was ended at an unknown point, so a draft or a move that was under way may have taken effect. The advice says
        /// that first, by the operation, and then that the next call starts afresh: that is true of the host alone.
        /// </summary>
        public FailureAnswer Answer
        {
            get
            {
                string outcome = MutationOutcome.ForInterrupted(Operation);
                return new FailureAnswer(
                    "Timeout",
                    MutationOutcome.DescribeInterrupted(Operation)
                        + " Outlook may be busy, showing a dialog, or not responding: outlook_health says which. The next call "
                        + "starts afresh."
                        + (outcome == MutationOutcome.Unknown
                            ? " Before repeating this call, look at the current state (read the item, or search for it)."
                            : string.Empty),
                    outcome);
            }
        }
    }

    /// <summary>Raised at once, without asking Outlook, while it is known not to respond.</summary>
    public sealed class ComHostUnresponsiveException : OutlookNotReadyException, IOutlookAway, IKnownFailure
    {
        public ComHostUnresponsiveException(int consecutiveTimeouts, int retryAfterSeconds)
            : base($"Outlook did not answer {consecutiveTimeouts} call(s) in a row, so a call that needs it is refused at "
                 + "once instead of waiting. That ends by itself as soon as Outlook answers again.")
        {
            ConsecutiveTimeouts = consecutiveTimeouts;
            RetryAfterSeconds = retryAfterSeconds;
        }

        /// <summary>How many calls in a row had no answer.</summary>
        public int ConsecutiveTimeouts { get; }

        /// <inheritdoc />
        public string? NextStep => OutlookNextSteps.LookAtIt;

        public int RetryAfterSeconds { get; }

        /// <inheritdoc />
        public FailureAnswer Answer => new FailureAnswer(
            "OutlookUnresponsive",
            "TELL THE USER that Outlook is not responding and that restarting it would help: that is for them to decide. "
                + "Outlook is looked at again by itself, so the same call can go through later. outlook_health shows the state.",
            retryAfterSeconds: RetryAfterSeconds);
    }

    /// <summary>
    /// Raised at the gate while Outlook is starting up, before anything is sent. A tool's request waits for the start and
    /// tries again (<c>ComHostSupervisor.InvokeWhenReadyAsync</c>), so an agent sees this only where that wait came to its
    /// end. outlook_health, which has to answer within seconds, reports it at once.
    /// </summary>
    public sealed class ComHostStartingException : OutlookNotReadyException, IOutlookAway, IKnownFailure
    {
        public ComHostStartingException(int retryAfterSeconds, string reason)
            : base($"Outlook is starting up ({reason}).")
        {
            RetryAfterSeconds = retryAfterSeconds;
        }

        /// <summary>None: Outlook is on its way.</summary>
        public string? NextStep => null;

        /// <summary>After how many seconds the start is worth looking at again, for a caller that does not wait for it.</summary>
        public int RetryAfterSeconds { get; }

        /// <summary>A call waits for a start, so this is the answer to a start that did not come to an end.</summary>
        public FailureAnswer Answer => new FailureAnswer(
            "OutlookStarting",
            "This call waited for Outlook to finish starting, and it did not. That has to happen first: ask the user to "
                + "look at Outlook for a window that waits for an answer. outlook_health says what the start waits for.");
    }

    /// <summary>
    /// Raised when the COM host could not be started, when starts are paused after several failures, or when it died. It
    /// says what became of the request: nothing was changed when there was no host to send it to, and it depends on the
    /// operation when the host died over it. <see cref="MailService"/> reads that too, which cannot see this type.
    /// </summary>
    public sealed class ComHostUnavailableException : OperationOutcomeException
    {
        /// <summary>For a request that no host was there to take.</summary>
        public ComHostUnavailableException(string message)
            : base(MutationOutcome.Unchanged, message)
        {
        }

        /// <summary>For a request that no host was there to take, with the cause.</summary>
        public ComHostUnavailableException(string message, Exception inner)
            : base(MutationOutcome.Unchanged, message, inner)
        {
        }

        /// <summary>For a request the host was at when it died.</summary>
        /// <param name="message">What the caller is told, from <c>ComHostSupervisor.DescribeInterruption</c>.</param>
        /// <param name="outcome">
        /// The same as a <see cref="OutlookAI.Core.Com.MutationOutcome"/> value, for a program to act on.
        /// </param>
        public ComHostUnavailableException(string message, string outcome)
            : base(outcome, message)
        {
        }

        /// <summary>For a request that broke off on its way to the host, with the cause.</summary>
        public ComHostUnavailableException(string message, string outcome, Exception inner)
            : base(outcome, message, inner)
        {
        }

        /// <inheritdoc />
        public override FailureAnswer Answer => new FailureAnswer(
            "ComHostUnavailable",
            "OutlookAI works with Outlook through a helper process (comHost), and that did not start or stopped. "
                + "outlook_health says what happened to it.",
            Outcome);
    }
}
