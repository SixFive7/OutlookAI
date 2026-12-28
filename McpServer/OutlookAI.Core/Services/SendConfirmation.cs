using System;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Thrown when <c>send</c> refuses to send: a confirm code that does not fit, an item that is not a
    /// saved unsent draft, an identity that cannot be verified. Nothing was sent when this is thrown.
    /// <see cref="Reason"/> is a machine-readable code that is also written to the audit log.
    /// </summary>
    public sealed class SendRefusedException : Exception
    {
        /// <summary>Creates the refusal.</summary>
        public SendRefusedException(string reason, string message)
            : base(message)
        {
            Reason = reason;
        }

        /// <summary>Machine-readable refusal code (e.g. "draft_changed", "not_an_unsent_draft").</summary>
        public string Reason { get; }
    }
}
