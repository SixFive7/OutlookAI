// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Thrown when <c>update_draft</c> or <c>discard_draft</c> refuses an item: it is not a mail, it has been sent, it
    /// is not in a Drafts folder, or, for a discard, this server process did not create or update it. The message says
    /// what would make the call succeed.
    /// <para>
    /// <b><see cref="Reason"/> tells whether anything was changed.</b> Most refusals are decided before the first
    /// write. Two are not: <c>MailService.ComFailureRefusal</c>, which can come after the body was rewritten or the
    /// delete was issued, and <see cref="DraftNotAsAsked.Reason"/>, which comes after the draft was saved. The tool
    /// layer chooses its advice by it.
    /// </para>
    /// </summary>
    public sealed class DraftRefusedException : Exception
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
    }
}
