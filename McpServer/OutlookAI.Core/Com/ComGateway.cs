using System;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Thrown when a COM-requiring operation cannot proceed because Outlook is
    /// unavailable and may not be started right now (D17: the OutlookAISetup installer
    /// mutex is held, or autostart was disabled), or could not be. The message says which.
    /// </summary>
    public sealed class OutlookUnavailableException : Exception, IOutlookAway
    {
        /// <summary>
        /// After how long a call is worth repeating while setup runs. Nobody measured how long setup takes, and an earlier
        /// call costs nothing: it is refused before Outlook is asked.
        /// </summary>
        private const int SetupRetryAfterSeconds = 30;

        /// <summary>Creates the exception.</summary>
        public OutlookUnavailableException(string message)
            : base(message)
        {
        }

        /// <summary>Creates the exception with an inner cause.</summary>
        public OutlookUnavailableException(string message, Exception inner)
            : base(message, inner)
        {
        }

        /// <summary>What the message begins with when Windows did not connect OutlookAI to Outlook.</summary>
        private const string NotConnectedMessage = "Windows did not connect OutlookAI to Outlook";

        /// <summary>The exception for a connection that Windows refused, or that broke off before anything was asked of Outlook.</summary>
        internal static OutlookUnavailableException NotConnected(Exception failure)
        {
            return new OutlookUnavailableException(NotConnectedMessage + " (" + OutlookComSession.DescribeComFailure(failure) + ").", failure);
        }

        /// <summary>Whether it is setup that keeps Outlook closed: only the message crosses the COM host's pipe, and one text says so.</summary>
        private bool IsForSetup => Message == OutlookComSession.BeingUpdatedMessage;

        /// <inheritdoc />
        public string? NextStep => IsForSetup
            ? null
            : Message.StartsWith(NotConnectedMessage, StringComparison.Ordinal) ? OutlookNextSteps.LetItConnect : OutlookNextSteps.StartIt;

        /// <summary>After how many seconds the same call is worth trying again; null when that alone does not help.</summary>
        public int? RetryAfterSeconds => IsForSetup ? SetupRetryAfterSeconds : (int?)null;
    }

    /// <summary>
    /// The single owner of Outlook COM access for a host process (v3.MD section 0.5):
    /// ONE dedicated pumped STA thread (inside <see cref="OutlookComSession"/>) with a
    /// serialized request queue, connected lazily on the first COM-requiring call and
    /// HELD OPEN for the gateway's lifetime - the standing session keeps a headless
    /// COM-started Outlook (and with it, index updating) alive between tool calls;
    /// measured 2026-07-23: after the LAST client releases, a headless Outlook keeps
    /// running for ~11.5 minutes and then exits on its own.
    ///
    /// SF-1/SF-2 lifecycle handling (soak fix): the session watches its OUTLOOK.EXE and
    /// releases every held ref the moment the process exits (user close, crash,
    /// logoff), <see cref="ProbeConnected"/> reports pinged - never stale - liveness,
    /// and the disconnect family of failures triggers a one-shot rebuild inside
    /// <see cref="Run{T}(Func{IOutlookSession, T}, ComSessionRecovery)"/> - for the
    /// operations that may be re-run, which is reads only
    /// (<see cref="ComSessionOperations"/>).
    ///
    /// NOT coverable from this side (probe-measured): an external
    /// client driving Application.Quit while sessions are attached parks Outlook
    /// indefinitely (no Quit event reaches out-of-process sinks, the process stays
    /// alive, COM keeps answering); the park self-heals ~6 s after our refs release
    /// (e.g. the server process ends). Protocol: release/stop server sessions BEFORE
    /// quitting Outlook programmatically.
    ///
    /// D17 rules enforced here: Outlook is started when needed unless the
    /// OutlookAISetup installer mutex is held (clear retry-later error instead); Outlook
    /// is NEVER killed, stopped or restarted by this process; everything runs
    /// non-elevated (S8 - an elevation mismatch breaks the COM attach).
    /// </summary>
    public sealed class ComGateway : IComGateway, IDisposable
    {
        private readonly object _lock = new object();
        private readonly bool _allowStartingOutlook;
        private readonly Func<bool, Action<OutlookComSession>, OutlookComSession> _connect;
        private OutlookComSession? _session;
        private bool _disposed;

        /// <summary>
        /// Raised (on a worker thread) when Outlook signalled Quit or its process exited.
        /// The COM host forwards this to the MCP server so the server can drop cached
        /// store details instead of discovering the loss on the next call.
        /// </summary>
        public event Action? OutlookGone;

        /// <summary>Creates the gateway; connection happens lazily on first use.</summary>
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

        /// <summary>True when an OUTLOOK.EXE process exists for this user.</summary>
        public static bool IsOutlookRunning()
        {
            return OutlookComSession.IsOutlookProcessRunning();
        }

        /// <summary>True while the add-in installer's SetupMutex is held (D17 window).</summary>
        public static bool IsInstallerMutexHeld()
        {
            return OutlookComSession.IsInstallerMutexHeld();
        }

        /// <summary>
        /// True when a COM session is currently held. NOTE: a held session can be stale
        /// (Outlook exited since) - use <see cref="ProbeConnected"/> for a liveness-true
        /// answer (SF-1). The SF-2 watchers release dead sessions within moments, so the
        /// two rarely disagree for long.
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
        /// Whether the held session's Application Quit sink is advised (SF-2 proactive
        /// release); null when no session is held. Diagnostic surface for tests.
        /// </summary>
        public bool? QuitSinkActive
        {
            get
            {
                lock (_lock)
                {
                    return _session?.QuitSinkActive;
                }
            }
        }

        /// <summary>
        /// PROBED liveness (SF-1 fix): false when no session is held; otherwise pings
        /// the held session and returns true only when Outlook actually answers. A dead
        /// session is released immediately (never reconnects - probing must not start
        /// Outlook).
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
        /// Runs <paramref name="operation"/> against a live session, connecting (and
        /// starting Outlook per D17) when necessary. A dead HELD session is still replaced
        /// before the operation starts (<see cref="GetOrConnect"/> pings first), but the
        /// operation itself is never re-run - for that, name the recovery.
        /// </summary>
        public T Run<T>(Func<IOutlookSession, T> operation)
        {
            return Run(operation, ComSessionRecovery.None);
        }

        /// <summary>
        /// Runs <paramref name="operation"/> against a live session, connecting (and
        /// starting Outlook per D17) when necessary. If the session dies UNDER the call and
        /// <paramref name="recovery"/> allows it, the session is rebuilt and the operation
        /// runs exactly once more.
        /// <para>
        /// The re-run is a possible SECOND EXECUTION, not a first one:
        /// <see cref="IsDisconnectHResult"/> includes <c>RPC_S_CALL_FAILED</c> (0x800706BE),
        /// which means precisely that the call may or may not have reached Outlook. That is
        /// harmless for a read and unrecoverable for a send, so the caller has to say which
        /// it has, and the default is <see cref="ComSessionRecovery.None"/>.
        /// </para>
        /// <para>
        /// Why the default is no: this method cannot see what the lambda does. Before the
        /// COM host existed this recovery was reached only through whole SERVICE operations,
        /// several contract calls long, and replaying one replays the steps that already
        /// succeeded. The remote gateway refused to do that for exactly this reason
        /// (<c>RemoteComGateway</c>, "a coarse retry here would quietly undo that"); this
        /// side now refuses on the same grounds. The routing proxy inside the COM host is
        /// the one caller whose lambda is a single classified contract call, so it is the
        /// one caller that can safely opt in - which keeps every production READ covered,
        /// per call, and no write covered at all.
        /// </para>
        /// <para>
        /// A dead session is dropped either way. The difference is only whether the work is
        /// attempted again here or reported to the caller.
        /// </para>
        /// <para>
        /// <b>The rebuild only attaches; it never starts Outlook</b> (Q179 (c), decided by the
        /// maintainer 2026-11-18). On 2026-11-15 a hung Outlook was ended by hand, the read stuck
        /// inside it failed with a disconnect, and this rebuild started Outlook again 67 ms later -
        /// for a request whose client had given up twelve minutes before. Outlook going away under
        /// a call is the user closing it or it dying; bringing it back is for the next request that
        /// needs it, through its own gate (Q150 (a): "on the next call"). With no Outlook to attach
        /// to, the call fails with the disconnect that ended it.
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
                    // No Outlook to attach to, and this rebuild may not start one: the caller is told
                    // what ended its call, exactly as if no rebuild had been allowed.
                    ExceptionDispatchInfo.Capture(ex).Throw();
                    throw;
                }

                return operation(retrySession);
            }
        }

        /// <summary>
        /// Runs with an explicit budget, enforced BETWEEN contract calls.
        /// <para>
        /// This implementation owns the COM session in its own process, so it cannot bound
        /// ONE call: a blocked outbound COM call is not cancellable, and killing the caller
        /// is not an option when the caller is us. Only the out-of-process gateway can do
        /// that, by ending the child. What this one can do - and now does - is bound the
        /// SEQUENCE: <see cref="BudgetedSessionProxy"/> checks the clock before each call
        /// and refuses to start another once the budget is spent.
        /// </para>
        /// <para>
        /// It used to be <c>{ return Run(operation); }</c>, accepting the budget and
        /// discarding it. That reads as harmless - inside the COM host child the parent's
        /// watchdog is the real bound - but <c>MailService.CreateDefault()</c> uses this
        /// gateway too, and every live (T2) fixture is built on <c>CreateDefault()</c>. So
        /// the entire live tier exercised a path with no budget, no aggregate, no breaker
        /// and no hang detector, which is both a coverage hole (anything sized against
        /// those budgets was unverified there by construction) and a hang the tier had
        /// nothing to stop.
        /// </para>
        /// <para>
        /// <paramref name="allowConnectFloor"/> is accepted and has no effect here, for a
        /// reason rather than by omission: the clock starts after the session is connected,
        /// so a cold start is never inside the caller's work budget in this implementation.
        /// The flag exists for the remote gateway, where the connect IS chargeable and the
        /// caller has to say whether to charge it.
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

            OutlookComSession session = GetOrConnect();
            IOutlookSession budgeted = BudgetedSessionProxy.Wrap(session, budgetMilliseconds);
            try
            {
                return operation(budgeted);
            }
            catch (Exception ex) when (IsDisconnectException(ex))
            {
                // Same rule as the no-recovery overload: the dead session is dropped, the
                // work is never re-run. A budgeted operation is a multi-call lambda by
                // assumption, and replaying one replays the steps that already succeeded.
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
        /// Whether the one-shot rebuild after a disconnect may start Outlook: never (Q179 (c)). A
        /// constant rather than a literal at the call so T1 names the rule it pins.
        /// </summary>
        internal const bool RebuildMayStartOutlook = false;

        /// <summary>
        /// Returns the live session, pinging a held one first and reconnecting when the
        /// ping fails. Serialized: concurrent callers queue here while a cold Outlook
        /// start is in progress.
        /// </summary>
        public OutlookComSession GetOrConnect()
        {
            return GetOrConnect(mayStartOutlook: true);
        }

        /// <summary>
        /// <see cref="GetOrConnect()"/>, attaching only when <paramref name="mayStartOutlook"/> is
        /// false: with no Outlook running it then refuses (<see cref="OutlookUnavailableException"/>)
        /// before any COM call. The disconnect rebuild asks this way (Q179 (c)).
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
                        // Outlook went away (it is never stopped by us - user action or
                        // crash). Drop the dead session and reconnect below.
                        try
                        {
                            _session.Dispose();
                        }
                        catch (Exception)
                        {
                            // Best-effort teardown of a dead session.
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
                    // Nothing was asked of Outlook yet, so whatever the caller wanted to change is as it was. This used to come
                    // out as a failure of the change itself, with "it may have been done".
                    throw OutlookUnavailableException.NotConnected(ex);
                }

                return _session;
            }
        }

        /// <summary>
        /// SF-2 fix: invoked (on a worker thread) when the session's Outlook signals
        /// Quit or its process exits - releases ALL held COM refs immediately so (a) a
        /// dying Outlook is never kept alive by our references and (b) the next
        /// COM-needing call reconnects (and autostarts, D17) cleanly.
        /// </summary>
        private void HandleSessionGone(OutlookComSession session)
        {
            LastSessionGoneSignal = session.GoneSignal;
            Invalidate(session);
            OutlookGone?.Invoke();
        }

        /// <summary>
        /// What ended this gateway's last session on its own - <see cref="OutlookComSession.GoneByQuitEvent"/>
        /// or <see cref="OutlookComSession.GoneByProcessExit"/> - or null while none has. Diagnostic
        /// surface for tests, like <see cref="QuitSinkActive"/>: on Office LTSC 2024 the user closing the
        /// last visible window raises Quit (measured 2026-10-03), and a session that started Outlook then
        /// closes its lifetime pin as it leaves, so Outlook ends as the user asked - which the D49 live
        /// test tells apart from a crash by this.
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
                    // Best-effort teardown of a dead session.
                }

                _session = null;
            }
        }

        /// <summary>
        /// The RPC_E_DISCONNECTED family: Outlook exited (or is exiting) under a live
        /// proxy. Includes the RCW-separated and disposed shapes those calls take after
        /// the SF-2 watcher released the refs mid-flight. Public because the server's tool
        /// layer tells a draft that failed this way that Outlook went away, in the draft
        /// tools' own sentence (Q234 (b), <see cref="Services.MailService.DescribeOutlookWentAway"/>);
        /// and <see cref="StoreWalker"/> passes over a store that will not open, but never over this.
        /// </summary>
        public static bool IsDisconnectException(Exception ex)
        {
            if (ex is InvalidComObjectException || ex is ObjectDisposedException)
            {
                return true; // Session refs were force-released (watcher) while a call was staged.
            }

            return ex is COMException com && IsDisconnectHResult(com.HResult);
        }

        /// <summary>
        /// Anything that makes a HELD session worthless for the liveness ping: the
        /// disconnect family plus the late-bound failure shapes (Phase-2 fact 2 - the
        /// dynamic binder maps dead-proxy failures to plain .NET exception types).
        /// </summary>
        private static bool IsSessionUnusable(Exception ex)
        {
            return IsDisconnectException(ex)
                || ex is InvalidOperationException
                || OutlookComSession.IsComCallFailure(ex);
        }

        /// <summary>
        /// Whether a COM failure, as <see cref="AddIn.ComObjects.DescribeFailure"/> describes one, says Outlook went away
        /// under the call: an HRESULT of the disconnect family (<see cref="IsDisconnectHResult"/>), or the detached
        /// reference the process-exit watcher leaves behind (<see cref="InvalidComObjectException"/>). The draft tools
        /// tell an agent plainly that Outlook went away under it (Q234 (b), decided on the maintainer's behalf 2026-11-30;
        /// <see cref="Services.MailService.DescribeOutlookWentAway"/>): a call that failed this way failed because Outlook's
        /// process ended while the call ran, whether it crashed or was closed. Pure, and public so T1 holds it to what
        /// <c>DescribeFailure</c> writes.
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
            return hresult.HasValue && IsDisconnectHResult(hresult.Value);
        }

        internal static bool IsDisconnectHResult(int hresult)
        {
            const int RpcDisconnected = unchecked((int)0x80010108); // RPC_E_DISCONNECTED
            const int RpcServerUnavailable = unchecked((int)0x800706BA); // HRESULT_FROM_WIN32(RPC_S_SERVER_UNAVAILABLE)
            const int RpcCallFailed = unchecked((int)0x800706BE); // RPC_S_CALL_FAILED
            const int RpcServerDied = unchecked((int)0x80010007); // RPC_E_SERVER_DIED
            const int RpcServerDiedDne = unchecked((int)0x80010012); // RPC_E_SERVER_DIED_DNE
            return hresult == RpcDisconnected
                || hresult == RpcServerUnavailable
                || hresult == RpcCallFailed
                || hresult == RpcServerDied
                || hresult == RpcServerDiedDne;
        }

        /// <summary>
        /// Releases the COM session. Outlook keeps running (S7/D17: never stopped by
        /// this process) - but note a HEADLESS Outlook that this gateway itself started
        /// may then exit on its own once its last COM client disconnects.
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
