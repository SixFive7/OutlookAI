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
    /// degrades on a deadline - the check of recent mail falls back to index-only results - degrades on this too, with
    /// the message as its reason.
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
