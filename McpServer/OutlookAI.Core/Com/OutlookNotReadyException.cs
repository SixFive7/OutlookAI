// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Outlook was not ready for a call: it is starting, it is stuck, or it is still at work on an earlier one. The call
    /// that raises this changed nothing, because what changes something is refused before it is sent. So a tool that
    /// changes mail lets it through as it is, and never answers it with an unknown outcome.
    /// <para>
    /// Here and not beside the COM host's own two kinds, because <see cref="Services.MailService"/> has to tell this from
    /// a deadline that passed while Outlook had the call. Derives from <see cref="TimeoutException"/>, so every layer that
    /// handles a deadline - a search that is refused because Outlook did not answer - handles this too, with the message
    /// as its reason.
    /// </para>
    /// </summary>
    public abstract class OutlookNotReadyException : TimeoutException
    {
        /// <summary>Creates the exception.</summary>
        protected OutlookNotReadyException(string message)
            : base(message)
        {
        }
    }
}
