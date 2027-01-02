// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Thrown when <c>update_draft</c> or <c>discard_draft</c> refuses an item: it is not a mail, it has been sent, it
    /// is not in a Drafts folder, or, for a discard, this server process did not create or update it. The message says
    /// what would make the call succeed.
    /// <para>
    /// <b><see cref="Reason"/> tells whether anything was changed.</b> Most refusals are decided before the first
    /// write. Two are not: <see cref="MailService.ComFailureRefusal"/>, which can come after the body was rewritten or the
    /// delete was issued, and <see cref="DraftNotAsAsked.Reason"/>, which comes after the draft was saved. The
    /// <see cref="Answer"/> goes by it, so that message and advice say the same.
    /// </para>
    /// </summary>
    public sealed class DraftRefusedException : Exception, IKnownFailure
    {
        public DraftRefusedException(string reason, string message)
            : base(message)
        {
            Reason = reason;
        }

        /// <summary>
        /// The refusal's code, such as "not_created_by_this_server". It is in the answer and in the audit log.
        /// </summary>
        public string Reason { get; }

        /// <inheritdoc />
        public FailureAnswer Answer => Reason switch
        {
            DraftNotAsAsked.Reason => Refused(
                "The draft WAS changed, and it is not what was asked. The message says which parts differ and what to do.",
                MutationOutcome.Applied),
            MailService.ComFailureRefusal => Refused(
                "WHETHER THE DRAFT WAS CHANGED IS UNKNOWN - this failure comes from inside the sequence, not from a "
                + "precondition, so read the draft before deciding what to do next. The message says which remedy fits.",
                MutationOutcome.Unknown),
            _ => Refused(
                "Nothing was changed or deleted. Check the draft with read, or create a new draft instead.",
                MutationOutcome.Unchanged),
        };

        private FailureAnswer Refused(string advice, string outcome) => new FailureAnswer("DraftRefused", advice, outcome, Reason);
    }
}
