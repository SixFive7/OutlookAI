// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Thrown when Outlook is needed and cannot be had: setup runs and keeps it closed, this process may not start it, or
    /// it could not be started. The message says which.
    /// </summary>
    public sealed class OutlookUnavailableException : Exception, IOutlookAway, IKnownFailure
    {
        private const string SetupRuns = "setup_runs";

        private const string NotHandedOver = "not_connected";

        private const string CanGoWellTheNextTime = "ask_again";

        /// <summary>
        /// After how long a call is worth repeating that can go well by itself. A guess; an earlier call costs nothing, because
        /// it is refused before Outlook is asked.
        /// </summary>
        private const int AskAgainAfterSeconds = 30;

        public OutlookUnavailableException(string message)
            : base(message)
        {
        }

        public OutlookUnavailableException(string message, Exception inner)
            : base(message, inner)
        {
        }

        /// <summary>Makes again what another process raised, by its message and its <see cref="Reason"/>.</summary>
        public OutlookUnavailableException(string message, string? reason, Exception? inner = null)
            : base(message, inner)
        {
            Reason = reason;
        }

        /// <summary>The exception for an Outlook that setup keeps closed.</summary>
        public static OutlookUnavailableException ForSetup() => new OutlookUnavailableException(OutlookComSession.BeingUpdatedMessage, SetupRuns);

        /// <summary>The exception for what stands in the way of this call and not of the next one.</summary>
        internal static OutlookUnavailableException ForThisOnce(string message) => new OutlookUnavailableException(message, CanGoWellTheNextTime);

        /// <summary>The exception for a start that failed in the background: what helps is what helped then.</summary>
        public static OutlookUnavailableException StartFailed(Exception cause)
        {
            return new OutlookUnavailableException(
                "OutlookAI tried to start Outlook a moment ago and could not: " + cause.Message, (cause as OutlookUnavailableException)?.Reason, cause);
        }

        /// <summary>The exception for a connection that Windows refused, or that broke off before anything was asked of Outlook.</summary>
        internal static OutlookUnavailableException NotConnected(Exception failure)
        {
            return new OutlookUnavailableException(
                "Windows did not connect OutlookAI to Outlook (" + OutlookComSession.DescribeComFailure(failure) + ").", NotHandedOver, failure);
        }

        /// <summary>
        /// Why Outlook cannot be had, where the next step goes by it; null when Outlook is closed and has to be started. It crosses the COM
        /// host's pipe beside the message.
        /// </summary>
        public string? Reason { get; }

        /// <inheritdoc />
        public string? NextStep => Reason switch
        {
            SetupRuns => null,
            NotHandedOver => OutlookNextSteps.LetItConnect,
            CanGoWellTheNextTime => OutlookNextSteps.AskAgain,
            _ => OutlookNextSteps.StartIt,
        };

        /// <summary>After how many seconds the same call is worth trying again; null when that alone does not help.</summary>
        public int? RetryAfterSeconds => Reason is SetupRuns or CanGoWellTheNextTime ? AskAgainAfterSeconds : (int?)null;

        /// <summary>
        /// Raised before Outlook is asked what the call wanted of it, so nothing was changed. A batch that had moved something by then
        /// answers for each mail instead (<c>MailService.MoveBatch</c>).
        /// </summary>
        public FailureAnswer Answer => new FailureAnswer(
            "OutlookUnavailable",
            (NextStep == null
                ? "Nothing is wrong, and this call did not reach Outlook. Retry after setup has finished."
                : "This call did not reach Outlook. " + NextStep)
            + " outlook_health works meanwhile; search does not, because it compares the index with Outlook.",
            retryAfterSeconds: RetryAfterSeconds);
    }

    /// <summary>
    /// Owns this process's connection to Outlook: one <see cref="OutlookComSession"/>, made at the first call that needs it
    /// and kept. The open session keeps an Outlook without a window alive between calls; one without clients ends by itself
    /// after about 11.5 minutes.
    /// <para>
    /// The session watches Outlook's process and lets go of everything when that ends. A call that fails because Outlook
    /// went away is run once more on a new session where that is allowed (<see cref="ComSessionRecovery"/>).
    /// </para>
    /// <para>
    /// When another program calls Application.Quit while a session is attached, Outlook stays up and answering, and no
    /// event comes. It ends about 6 s after the session lets go. So end the sessions before a program quits Outlook.
    /// </para>
    /// <para>
    /// Outlook is started when it is needed, except while setup runs, and never ended or restarted. Nothing here runs
    /// elevated: a process at another level than Outlook cannot connect to it.
    /// </para>
    /// </summary>
    public sealed class ComGateway : IComGateway, IDisposable
    {
        private readonly object _lock = new object();
        private readonly bool _allowStartingOutlook;
        private readonly Func<bool, Action<OutlookComSession>, OutlookComSession> _connect;
        private OutlookComSession? _session;
        private bool _disposed;

        /// <summary>
        /// Raised on a worker thread when Outlook quits or its process ends. The COM host passes it on, so that the server
        /// drops what it remembers of this Outlook.
        /// </summary>
        public event Action? OutlookGone;

        /// <summary>Creates the gateway, which connects at its first use.</summary>
        public ComGateway(bool allowStartingOutlook = true)
            : this(allowStartingOutlook, (mayStart, onGone) => OutlookComSession.Connect(mayStart, onGone))
        {
        }

        /// <summary>Creates the gateway over another way to connect. Test seam.</summary>
        internal ComGateway(bool allowStartingOutlook, Func<bool, Action<OutlookComSession>, OutlookComSession> connect)
        {
            _allowStartingOutlook = allowStartingOutlook;
            _connect = connect;
        }

        public static bool IsOutlookRunning()
        {
            return OutlookComSession.IsOutlookProcessRunning();
        }

        /// <summary>Whether OutlookAI's setup runs.</summary>
        public static bool IsInstallerMutexHeld()
        {
            return OutlookComSession.IsInstallerMutexHeld();
        }

        /// <summary>
        /// Whether a session is held. Outlook may have ended a moment ago; <see cref="ProbeConnected"/> asks it.
        /// </summary>
        public bool IsConnected
        {
            get
            {
                lock (_lock)
                {
                    return _session != null;
                }
            }
        }

        /// <summary>
        /// Asks the held session for an answer. False without one, and it makes none, because a probe may not start
        /// Outlook. A session that does not answer is let go of.
        /// </summary>
        public bool? ProbeConnected()
        {
            if (_disposed)
            {
                return false;
            }

            OutlookComSession? session;
            lock (_lock)
            {
                session = _session;
            }

            if (session == null)
            {
                return false;
            }

            try
            {
                session.GetProfileName();
                return true;
            }
            catch (Exception ex) when (IsSessionUnusable(ex))
            {
                Invalidate(session);
                return false;
            }
        }

        /// <summary>
        /// Runs <paramref name="operation"/> on a live session, and connects first when there is none. It is never run
        /// twice.
        /// </summary>
        public T Run<T>(Func<IOutlookSession, T> operation)
        {
            return Run(operation, ComSessionRecovery.None);
        }

        /// <summary>
        /// Runs <paramref name="operation"/> on a live session, and connects first when there is none. When Outlook goes
        /// away under it and <paramref name="recovery"/> allows it, it runs once more on a new session.
        /// <para>
        /// The second run can be a second execution: RPC_S_CALL_FAILED (0x800706BE) is among the disconnects
        /// (<see cref="AddIn.ComObjects.IsDisconnectHResult"/>) and leaves open whether Outlook did it. That is harmless
        /// for a read and not for a send, and this method cannot see what the lambda does, so the caller says which it is.
        /// </para>
        /// <para>
        /// The new session only attaches. Outlook went away because the user closed it or it died; starting it again is for
        /// the next request that needs it. Without an Outlook the call fails with the disconnect that ended it.
        /// </para>
        /// </summary>
        public T Run<T>(Func<IOutlookSession, T> operation, ComSessionRecovery recovery)
        {
            if (operation == null)
            {
                throw new ArgumentNullException(nameof(operation));
            }

            if (_disposed)
            {
                throw new ObjectDisposedException(nameof(ComGateway));
            }

            OutlookComSession session = GetOrConnect(mayStartOutlook: recovery != ComSessionRecovery.WhileOutlookRuns);
            try
            {
                return operation(session);
            }
            catch (Exception ex) when (IsDisconnectException(ex))
            {
                Invalidate(session);
                if (recovery == ComSessionRecovery.None)
                {
                    throw;
                }

                OutlookComSession retrySession;
                try
                {
                    retrySession = GetOrConnect(mayStartOutlook: RebuildMayStartOutlook);
                }
                catch (OutlookUnavailableException)
                {
                    // There is no Outlook, and this may not start one: the caller is told what ended its call.
                    ExceptionDispatchInfo.Capture(ex).Throw();
                    throw;
                }

                return operation(retrySession);
            }
        }

        /// <summary>
        /// Runs with a time budget, which is looked at between calls only: this process cannot end a COM call that hangs in
        /// it (<see cref="BudgetedSessionProxy"/>). Only the server can, by ending the COM host.
        /// <para>
        /// The clock starts after the connection is made, so <paramref name="allowConnectFloor"/> gives no more time here. It
        /// says whether Outlook may be started.
        /// </para>
        /// </summary>
        public T Run<T>(Func<IOutlookSession, T> operation, int budgetMilliseconds, bool allowConnectFloor = false)
        {
            if (operation == null)
            {
                throw new ArgumentNullException(nameof(operation));
            }

            if (_disposed)
            {
                throw new ObjectDisposedException(nameof(ComGateway));
            }

            OutlookComSession session = GetOrConnect(mayStartOutlook: allowConnectFloor);
            IOutlookSession budgeted = BudgetedSessionProxy.Wrap(session, budgetMilliseconds);
            try
            {
                return operation(budgeted);
            }
            catch (Exception ex) when (IsDisconnectException(ex))
            {
                // Not run again: it can be several calls, and some of them succeeded.
                Invalidate(session);
                throw;
            }
        }

        /// <inheritdoc />
        public ComHostDiagnostics GetDiagnostics()
        {
            return new ComHostDiagnostics(
                mode: "in-process",
                state: IsConnected ? "ready" : "none",
                processId: System.Diagnostics.Process.GetCurrentProcess().Id);
        }

        /// <summary>
        /// Whether the new session after a disconnect may start Outlook. A constant, so that T1 can name the rule.
        /// </summary>
        internal const bool RebuildMayStartOutlook = false;

        /// <summary>
        /// The live session: a held one that answers, or else a new one. Callers wait here for each other while Outlook
        /// starts.
        /// </summary>
        public OutlookComSession GetOrConnect()
        {
            return GetOrConnect(mayStartOutlook: true);
        }

        /// <summary>
        /// The same, and with <paramref name="mayStartOutlook"/> false it only attaches: without an Outlook it is refused
        /// (<see cref="OutlookUnavailableException"/>) before any COM call.
        /// </summary>
        internal OutlookComSession GetOrConnect(bool mayStartOutlook)
        {
            if (_disposed)
            {
                throw new ObjectDisposedException(nameof(ComGateway));
            }

            lock (_lock)
            {
                if (_session != null)
                {
                    try
                    {
                        _session.GetProfileName();
                        return _session;
                    }
                    catch (Exception ex) when (IsSessionUnusable(ex))
                    {
                        // Outlook went away. Let go of the dead session and connect below.
                        try
                        {
                            _session.Dispose();
                        }
                        catch (Exception)
                        {
                            // A dead session may fail to let go.
                        }

                        _session = null;
                    }
                }

                try
                {
                    _session = _connect(_allowStartingOutlook && mayStartOutlook, HandleSessionGone);
                }
                catch (InvalidOperationException ex)
                {
                    throw new OutlookUnavailableException(ex.Message, ex);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    // Nothing was asked of Outlook yet, so whatever the caller wanted to change is as it was.
                    throw OutlookUnavailableException.NotConnected(ex);
                }

                return _session;
            }
        }

        /// <summary>
        /// Called on a worker thread when the session's Outlook quits or its process ends. Lets go at once, because an
        /// Outlook that ends waits for its clients.
        /// </summary>
        private void HandleSessionGone(OutlookComSession session)
        {
            LastSessionGoneSignal = session.GoneSignal;
            Invalidate(session);
            OutlookGone?.Invoke();
        }

        /// <summary>
        /// What ended this gateway's last session by itself, <see cref="OutlookComSession.GoneByQuitEvent"/> or
        /// <see cref="OutlookComSession.GoneByProcessExit"/>, or null. For tests, which tell a close from a crash by it:
        /// Office LTSC 2024 raises Quit when the user closes its last visible window.
        /// </summary>
        public string? LastSessionGoneSignal { get; private set; }

        private void Invalidate(OutlookComSession session)
        {
            lock (_lock)
            {
                if (!ReferenceEquals(_session, session))
                {
                    return;
                }

                try
                {
                    _session!.Dispose();
                }
                catch (Exception)
                {
                    // A dead session may fail to let go.
                }

                _session = null;
            }
        }

        /// <summary>
        /// Whether Outlook ended, or is ending, under the call: the RPC_E_DISCONNECTED family, and what a call gives whose
        /// objects were let go of meanwhile. Public, because the tool layer tells a draft that failed this way so in the
        /// draft tools' own sentence (<see cref="Services.MailService.DescribeOutlookWentAway"/>).
        /// </summary>
        public static bool IsDisconnectException(Exception ex) => AddIn.ComObjects.IsDisconnect(ex);

        /// <summary>
        /// Whether the session is of no more use after its probe failed this way. The dynamic binder turns some failures of
        /// a dead object into plain .NET exceptions.
        /// </summary>
        private static bool IsSessionUnusable(Exception ex)
        {
            return IsDisconnectException(ex)
                || ex is InvalidOperationException
                || OutlookComSession.IsComCallFailure(ex);
        }

        /// <summary>
        /// The same as <see cref="IsDisconnectException"/>, of a failure that
        /// <see cref="AddIn.ComObjects.DescribeFailure"/> put in words. Public so that T1 holds it to what that method
        /// writes.
        /// </summary>
        public static bool DescribesOutlookEnded(string? failure)
        {
            if (string.IsNullOrEmpty(failure))
            {
                return false;
            }

            if (failure!.IndexOf(nameof(InvalidComObjectException), StringComparison.Ordinal) >= 0)
            {
                return true;
            }

            int? hresult = AddIn.ComObjects.HResultOf(failure);
            return hresult.HasValue && AddIn.ComObjects.IsDisconnectHResult(hresult.Value);
        }

        /// <summary>
        /// Lets go of the session. Outlook goes on, but one without a window ends by itself some time after its last client
        /// has left.
        /// </summary>
        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            lock (_lock)
            {
                _session?.Dispose();
                _session = null;
            }
        }
    }
}
