// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// A failure of the service that also says whether the operation took effect, as a
    /// <see cref="Com.MutationOutcome"/> value beside the message: a caller can branch on a value and a test can check
    /// it, and neither can do that with a sentence.
    /// <para>
    /// It is an <see cref="InvalidOperationException"/>, so whoever handles a failed operation by that type handles
    /// this too.
    /// </para>
    /// <para>
    /// It never crosses the pipe of the COM host: it is raised in the server, after the host's answer was read.
    /// </para>
    /// </summary>
    public class OperationOutcomeException : InvalidOperationException, IKnownFailure
    {
        /// <summary>Creates the failure.</summary>
        /// <param name="outcome">One of the <see cref="Com.MutationOutcome"/> values.</param>
        /// <param name="message">What the caller is told, remedy included.</param>
        public OperationOutcomeException(string outcome, string message)
            : base(message)
        {
            Outcome = outcome;
        }

        /// <summary>Creates the failure with an inner cause.</summary>
        public OperationOutcomeException(string outcome, string message, Exception inner)
            : base(message, inner)
        {
            Outcome = outcome;
        }

        /// <summary>
        /// Whether what the operation was about was left alone, changed, or nobody can say: <c>unchanged</c>,
        /// <c>applied</c> or <c>unknown</c>.
        /// </summary>
        public string Outcome { get; }

        /// <summary>The message says what happened to the mail, and the outcome says the same as a word.</summary>
        public virtual FailureAnswer Answer => new FailureAnswer("OperationFailed", null, Outcome);
    }
}
