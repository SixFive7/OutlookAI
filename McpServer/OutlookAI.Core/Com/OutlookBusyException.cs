// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Raised when a request gave up on its own wait because an earlier request still had Outlook. The COM
    /// host serves one request at a time, so a request waits for its turn, and its deadline starts when it is
    /// sent: until 2026-12-28 it started while the request still waited, and at its end the host was ended
    /// under the request that was running.
    /// <para>
    /// A request that changes something raises this only before it was sent, and one that only reads changes
    /// nothing, so nothing was changed by the request that raises it.
    /// </para>
    /// </summary>
    public sealed class OutlookBusyException : OutlookNotReadyException
    {
        /// <summary>
        /// What the agent is told to do with it. A tool's call waits for its turn, as long as the longest call may take, so
        /// this reaches an agent only when even that was not enough.
        /// </summary>
        public const string AgentAdvice =
            "Nothing was changed. This call waited for its turn behind earlier calls of this server, and those have to "
            + "finish first. outlook_health says which one Outlook is working on.";

        /// <summary>
        /// Why <paramref name="failure"/> left a question to Outlook without an answer, where a text has room for a few
        /// words in brackets: that Outlook is busy with an earlier call, or else the failure's type.
        /// </summary>
        public static string ShortReason(Exception failure)
        {
            if (failure == null)
            {
                throw new ArgumentNullException(nameof(failure));
            }

            return failure is OutlookBusyException ? "it is still working on an earlier call of this server" : failure.GetType().Name;
        }

        /// <summary>Creates the exception.</summary>
        /// <param name="operation">The request that gave up.</param>
        /// <param name="busyWith">The request it waited behind, when known.</param>
        /// <param name="budgetMilliseconds">How long the request could take, its wait included.</param>
        public OutlookBusyException(string operation, string? busyWith, long budgetMilliseconds)
            : base("'" + operation + "' got no answer within its "
                 + (budgetMilliseconds / 1000.0).ToString("0.#", CultureInfo.InvariantCulture)
                 + " s, because OutlookAI asks Outlook one thing at a time and an earlier request"
                 + (string.IsNullOrEmpty(busyWith) ? string.Empty : ", '" + busyWith + "',")
                 + " was still running. That request goes on, and nothing was changed by this one.")
        {
            Operation = operation;
            BusyWith = busyWith;
        }

        /// <summary>The request that gave up.</summary>
        public string Operation { get; }

        /// <summary>The request it waited behind, when known.</summary>
        public string? BusyWith { get; }
    }
}
