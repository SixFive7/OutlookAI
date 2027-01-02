// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Whether an operation that failed because Outlook went away may run once more on a new session. The failure leaves
    /// open whether the first run took effect, so this is about safety (<see cref="ComSessionOperations"/>).
    /// </summary>
    public enum ComSessionRecovery
    {
        /// <summary>
        /// Never. For everything whose effect the gateway cannot see, and for a lambda of several calls, of which some
        /// succeeded.
        /// </summary>
        None = 0,

        /// <summary>
        /// Once. Only for a caller that knows the operation is a single read (<c>GatewayRoutingProxy</c>).
        /// </summary>
        RebuildOnce = 1,

        /// <summary>
        /// As <see cref="RebuildOnce"/>, but only while Outlook runs; it is never started for it
        /// (<see cref="ComSessionOperations.NeverStartsOutlook"/>).
        /// </summary>
        WhileOutlookRuns = 2,
    }

    /// <summary>
    /// How the service layer reaches Outlook, whether the session is in this process (<see cref="ComGateway"/>, which the
    /// COM host runs) or in the COM host (<c>RemoteComGateway</c>, which the MCP server uses).
    /// <para>
    /// An operation of several session calls is several round trips and no single whole: each can fail after the ones
    /// before it took effect.
    /// </para>
    /// </summary>
    public interface IComGateway : IDisposable
    {
        /// <summary>
        /// Raised when Outlook goes away underneath the session, or the process that holds the session does, so that what was
        /// read from it can be dropped: the next Outlook can run with another profile. A listener asks nothing of Outlook.
        /// </summary>
        event Action? OutlookGone;

        /// <summary>
        /// Whether a session is held. Outlook may have ended meanwhile; <see cref="ProbeConnected"/> asks it.
        /// </summary>
        bool IsConnected { get; }

        /// <summary>Whether the held session hears Outlook's Quit event; null without a session.</summary>
        bool? QuitSinkActive { get; }

        /// <summary>
        /// Whether Outlook answers a question now; null when it was not asked because an earlier request still had it.
        /// </summary>
        bool? ProbeConnected();

        /// <summary>
        /// Runs <paramref name="operation"/> on a live session, and connects first when there is none. Never run twice.
        /// </summary>
        T Run<T>(Func<IOutlookSession, T> operation);

        /// <summary>
        /// Runs <paramref name="operation"/> and says whether it may run once more on a new session when Outlook goes away
        /// under it. Ask for <see cref="ComSessionRecovery.RebuildOnce"/> only for a lambda of exactly one call, and one
        /// that only reads.
        /// </summary>
        T Run<T>(Func<IOutlookSession, T> operation, ComSessionRecovery recovery);

        /// <summary>
        /// Runs <paramref name="operation"/> within a time budget of its own, which holds for the whole lambda.
        /// outlook_health uses it: it has to answer quickly when Outlook does not. The COM host is ended when the budget
        /// runs out; a session in this process is only kept from starting another call.
        /// </summary>
        /// <param name="allowConnectFloor">
        /// Whether the budget is for this operation's own work alone, so that connecting to Outlook on a new COM host gets
        /// more time. False for health. True for the check of recent mail, whose first run would otherwise have to fit the
        /// connection into its budget.
        /// </param>
        T Run<T>(Func<IOutlookSession, T> operation, int budgetMilliseconds, bool allowConnectFloor = false);

        /// <summary>How Outlook is being reached, and the health of that path.</summary>
        ComHostDiagnostics GetDiagnostics();
    }
}
