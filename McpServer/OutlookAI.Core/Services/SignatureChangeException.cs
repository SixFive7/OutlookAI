// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// A <c>manage_signature</c> call that failed after it had begun: the message names the backup and what is done, and
    /// <see cref="Done"/> carries the same for the audit line, which a change gets whether or not it was finished.
    /// </summary>
    public sealed class SignatureChangeException : OperationOutcomeException
    {
        /// <summary>Creates the failure.</summary>
        public SignatureChangeException(string outcome, string message, ManageSignatureOutcome done, Exception inner)
            : base(outcome, message, inner)
        {
            Done = done;
        }

        /// <summary>What the call did before it failed.</summary>
        public ManageSignatureOutcome Done { get; }
    }
}
