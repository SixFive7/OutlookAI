// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Outlook was not ready for a call: it is starting, it is stuck, or it is at work on an earlier one. Nothing was
    /// changed, because what changes something is refused before it is sent, so no tool may answer it with an unknown
    /// outcome.
    /// <para>
    /// In Core, because <see cref="Services.MailService"/> has to tell it from a deadline that passed while Outlook had the
    /// call. A <see cref="TimeoutException"/>, so that everything that handles a deadline handles this too.
    /// </para>
    /// </summary>
    public abstract class OutlookNotReadyException : TimeoutException
    {
        protected OutlookNotReadyException(string message)
            : base(message)
        {
        }
    }
}
