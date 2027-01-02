// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.Versioning;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Client
{
    /// <summary>
    /// The MCP server's <see cref="IComGateway"/>: it hands the service layer a session that lives in another process.
    /// <para>
    /// It never runs an operation again after a disconnect. The COM host repeats a single call on a rebuilt session, and
    /// only one that reads; here a repeat would be of a whole operation, and <c>TrySendDraft</c> in it would send twice.
    /// </para>
    /// </summary>
    [SupportedOSPlatform("windows")]
    public sealed class RemoteComGateway : IComGateway
    {
        private readonly ComHostSupervisor _supervisor;
        private readonly IOutlookSession _session;
        private bool _disposed;

        /// <summary>Creates the gateway and its supervisor. The child starts lazily, on first use.</summary>
        public RemoteComGateway(bool allowStartingOutlook = true)
            : this(new ComHostSupervisor(allowStartingOutlook))
        {
        }

        /// <summary>Creates the gateway over an explicit supervisor, which it then owns. Test seam.</summary>
        internal RemoteComGateway(ComHostSupervisor supervisor)
        {
            _supervisor = supervisor;
            _session = RemoteSessionProxy.Create(_supervisor);
            _supervisor.OutlookGone += () => OutlookGone?.Invoke();
        }

        /// <inheritdoc />
        public event Action? OutlookGone;

        /// <inheritdoc />
        public bool IsConnected => _supervisor.State == ComHostState.Ready;

        /// <summary>
        /// Always null: the flag lives in the COM host, and only live tests ask for it, of a gateway in their own process.
        /// </summary>
        public bool? QuitSinkActive => null;

        /// <summary>Whether a COM host process is currently running, and its PID.</summary>
        public int? ChildProcessId => _supervisor.ChildProcessId;

        /// <summary>How many times the COM host has been replaced this process lifetime.</summary>
        public int RestartCount => _supervisor.RestartCount;

        /// <summary>The last supervision failure, for health reporting. Null when healthy.</summary>
        public string? LastFailureMessage => _supervisor.LastFailureMessage;

        /// <inheritdoc />
        public bool? ProbeConnected()
        {
            if (_disposed)
            {
                return false;
            }

            // No host, no session. Starting one here could start Outlook, which a question whether it is connected may
            // never do.
            if (_supervisor.State != ComHostState.Ready)
            {
                return false;
            }

            try
            {
                // Asked when Outlook may not respond, so it has to answer within the health probe's budget.
                using (ComHostRequestContext.Enter(CancellationToken.None, ComHostPolicy.HealthProbeDeadlineMilliseconds))
                {
                    _ = _session.GetProfileName();
                    return true;
                }
            }
            catch (OutlookBusyException)
            {
                // An earlier request has the host, so Outlook was not asked: neither yes nor no.
                return null;
            }
            catch (Exception)
            {
                // No answer in time, no child or a dead Outlook: each means "not connected". LastFailureMessage has the
                // reason.
                return false;
            }
        }

        /// <inheritdoc />
        /// <remarks>
        /// The whole lambda shares one budget, the ordinary operation deadline. Without it an operation that makes many calls, as
        /// the archive path does over every store, would have a full deadline for each and no limit of its own.
        /// </remarks>
        public T Run<T>(Func<IOutlookSession, T> operation)
        {
            ArgumentNullException.ThrowIfNull(operation);
            ObjectDisposedException.ThrowIf(_disposed, this);

            using (ComHostRequestContext.Enter(
                ComHostRequestContext.Token,
                deadlineOverrideMilliseconds: null,
                aggregateBudgetMilliseconds: ComHostPolicy.DeadlineFor(ComHostOperationClass.Operation, null)))
            {
                return operation(_session);
            }
        }

        /// <inheritdoc />
        /// <remarks>
        /// <paramref name="recovery"/> is not used: nothing is run again on this side. The COM host's <c>GatewayRoutingProxy</c>
        /// decides it for each call.
        /// </remarks>
        public T Run<T>(Func<IOutlookSession, T> operation, ComSessionRecovery recovery)
        {
            return Run(operation);
        }

        /// <inheritdoc />
        public T Run<T>(Func<IOutlookSession, T> operation, int budgetMilliseconds, bool allowConnectFloor = false)
        {
            ArgumentNullException.ThrowIfNull(operation);
            ObjectDisposedException.ThrowIf(_disposed, this);

            // The budget is for the whole lambda as well as for each call in it: health's 5 s are 5 s of health.
            using (ComHostRequestContext.Enter(
                ComHostRequestContext.Token,
                deadlineOverrideMilliseconds: budgetMilliseconds,
                aggregateBudgetMilliseconds: budgetMilliseconds,
                allowConnectFloor: allowConnectFloor))
            {
                return operation(_session);
            }
        }

        /// <inheritdoc />
        public ComHostDiagnostics GetDiagnostics()
        {
            return new ComHostDiagnostics(
                mode: "child-process",
                state: _supervisor.State.ToString().ToLowerInvariant(),
                processId: _supervisor.ChildProcessId,
                restartCount: _supervisor.RestartCount,
                lastFailure: _supervisor.LastFailureMessage,
                injectedFault: Host.ComHostFaultInjection.IsActive ? Host.ComHostFaultInjection.Description : null,
                unresponsive: _supervisor.IsUnresponsive,
                consecutiveTimeouts: _supervisor.ConsecutiveTimeouts,

                // The process-wide meter, because the pipe outlives every child: a restart does not erase the largest
                // answer seen.
                largestFrameBytes: Protocol.ComHostFrameMeter.Shared.LargestFrameBytes,
                frameLimitBytes: Protocol.ComHostProtocol.MaxFrameBytes,
                framesRefusedTooLarge: Protocol.ComHostFrameMeter.Shared.FramesRefusedTooLarge);
        }

        /// <inheritdoc />
        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _supervisor.Dispose();
        }
    }
}
