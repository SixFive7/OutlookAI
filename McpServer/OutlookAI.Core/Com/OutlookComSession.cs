// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The connection to Outlook, and everything OutlookAI asks of it. Every call into Outlook runs on one STA thread
    /// that pumps messages (<see cref="PumpedStaRunner"/>).
    /// <para>
    /// Calls are late bound, without Outlook's interop assembly, because <c>dotnet build</c> has to work without
    /// Office. A session never ends Outlook. It may start it, but not while OutlookAI's setup runs.
    /// </para>
    /// <para>
    /// This file holds the connection, from its start to its end, and after that the small helpers all parts use. Each
    /// other file of the class holds one subject.
    /// </para>
    /// </summary>
    public sealed partial class OutlookComSession : IOutlookSession, IDisposable
    {
        private const int OlMailItemClass = 43;

        private readonly PumpedStaRunner _runner;
        private object? _application;
        private object? _namespace;
        private bool _disposed;
        private Process? _watchedProcess;
        private OutlookQuitSink? _quitSink;
        private OutlookQuitSinkRegistration? _quitSinkRegistration;
        private Action<OutlookComSession>? _onOutlookGone;
        private int _outlookGoneSignaled;

        /// <summary>
        /// The hidden Explorer that keeps an Outlook without a window running when a draft's inspector closes; null
        /// when this session made none. The last session out closes it (<see cref="LeaveRegistry"/>). Only releasing it
        /// would leave it in Outlook, which then never ends by itself.
        /// </summary>
        private object? _composeSurfacePin;

        /// <summary>
        /// False only in a measurement (<see cref="Connect(bool, Action{OutlookComSession}, bool)"/>).
        /// </summary>
        private bool _lifetimePinAllowed = true;

        /// <summary>
        /// What the user's OutlookAI processes share: the sessions attached to each Outlook, their one pin, and whether
        /// a compose window was activated in that Outlook.
        /// </summary>
        private readonly OutlookSessionRegistry _registry = OutlookSessionRegistry.Default;

        /// <summary>
        /// This session's key in the registry; null when it did not join, because its Outlook was not found.
        /// </summary>
        private string? _sessionKey;

        /// <summary>The Outlook process this session joined the registry for; null when it did not join.</summary>
        private ProcessStamp? _outlookStamp;

        /// <summary>
        /// The window of the pin this session made. 0 when it made none, or the window could not be read.
        /// </summary>
        private long _ownPinWindow;

        /// <summary>Decides for each draft how this session gets its Word editor.</summary>
        private DraftEditorGate? _editorGate;

        private OutlookComSession(PumpedStaRunner runner, bool startedOutlook)
        {
            _runner = runner;
            StartedOutlook = startedOutlook;
        }

        /// <summary>
        /// Whether this connection started Outlook. Decided under the start lock: a connection that waited for another
        /// one attaches to the Outlook that one started.
        /// </summary>
        public bool StartedOutlook { get; private set; }

        /// <summary>How the connection went: its waits, and why each ended. Null before it connected.</summary>
        public OutlookConnectTrace? ConnectTrace { get; private set; }

        private static OutlookConnectTrace? _lastConnectTrace;

        /// <summary>
        /// Outlook's objects from connections given up because Outlook stopped answering. They are kept until the
        /// process ends: releasing one is a call into that Outlook, which would block the thread that makes it, or the
        /// finalizer, for good.
        /// </summary>
        private static readonly List<object> AbandonedReferences = new List<object>();

        /// <summary>The process id of the OUTLOOK.EXE this session watches; null when it was not found.</summary>
        public int? OutlookProcessId { get; private set; }

        /// <summary>Whether this session listens to Outlook's Quit event.</summary>
        public bool QuitSinkActive { get; private set; }

        /// <summary>
        /// Whether this session made a pin. False when Outlook had an Explorer already, or when making one failed: see
        /// <see cref="ComposeSurfacePinError"/>.
        /// </summary>
        public bool ComposeSurfacePinned { get; private set; }

        /// <summary>
        /// Why the pin could not be made; null when it was made or not needed. Holds nothing of any mail.
        /// </summary>
        public string? ComposeSurfacePinError { get; private set; }

        /// <summary>This session's key in the registry; null when it did not join.</summary>
        public string? RegistryKey => _sessionKey;

        /// <summary>
        /// The Outlook process this session is attached to, as the registry has it; null when unknown.
        /// </summary>
        public ProcessStamp? RegisteredOutlook => _outlookStamp;

        /// <summary>
        /// How this session's last change to the registry went (<see cref="RegistryAccess"/>); null before the first.
        /// </summary>
        public string? LastRegistryAccess { get; private set; }

        /// <summary>What <see cref="Dispose"/> decided about the pin. A diagnostic.</summary>
        public string? LeaveOutcome { get; private set; }

        /// <summary>
        /// Makes sure that Outlook has a pin when it needs one. Called before a draft is written and by nothing else,
        /// so a session that only reads makes none.
        /// <para>
        /// Without a window, Outlook ends as soon as its only inspector closes (seen with Office LTSC 2021 and 2024),
        /// so closing the inspector of a draft would end the Outlook it is written in. The pin, an Explorer on the
        /// Inbox that is never shown, keeps it running. Outlook can still show a normal window afterwards.
        /// </para>
        /// <para>
        /// One pin serves every session of the user on that Outlook. A recorded pin whose window still exists and is
        /// hidden counts for this session too. Otherwise <see cref="ComposeSurface.TryPinProcess"/> makes one, but only
        /// when Outlook has no Explorer at all. The registry's lock keeps two sessions that draft at the same time from
        /// making two.
        /// </para>
        /// <para>
        /// Runs on the STA thread.
        /// </para>
        /// </summary>
        private void EnsureComposeSurfacePin()
        {
            if (!_lifetimePinAllowed || _application == null || _namespace == null)
            {
                return;
            }

            if (!(_outlookStamp is ProcessStamp outlook) || _sessionKey == null)
            {
                // The Outlook process was not found, so there is no shared record. This session then makes a pin of its
                // own, and Dispose closes it only when this session started Outlook.
                if (_composeSurfacePin == null)
                {
                    _composeSurfacePin = ComposeSurface.TryPinProcess(_application, _namespace, out string? ownError);
                    ComposeSurfacePinned = _composeSurfacePin != null;
                    ComposeSurfacePinError = ownError;
                }

                return;
            }

            string key = _sessionKey;
            _ = _registry.Update(
                state =>
                {
                    RegisteredOutlook record = state.FindOrAdd(outlook);
                    if (record.PinWindow != 0)
                    {
                        if (ComposeSurface.IsHiddenWindowOf(record.PinWindow, outlook.Pid))
                        {
                            // The pin stands, whichever session made it.
                            return 0;
                        }

                        // Its window is gone, or a person can see it now. Either way it is no pin any more.
                        SessionRegistryRules.PinClosed(state, outlook, record.PinWindow);
                    }

                    if (_composeSurfacePin != null && _ownPinWindow == 0)
                    {
                        // This session's own pin stands. Its window could not be read, so it was never recorded.
                        return 0;
                    }

                    if (_composeSurfacePin != null)
                    {
                        // The pin is gone, or its window belongs to a person now: release it, and do not close it.
                        ComposeSurface.ForgetPin(_composeSurfacePin);
                        Release(_composeSurfacePin);
                        _composeSurfacePin = null;
                        _ownPinWindow = 0;
                    }

                    object? pin = ComposeSurface.TryPinProcess(_application!, _namespace!, out string? pinError);
                    ComposeSurfacePinError = pinError;
                    if (pin == null)
                    {
                        // Outlook has an Explorer already and needs no pin, or making one failed and pinError says why.
                        return 0;
                    }

                    _composeSurfacePin = pin;
                    ComposeSurfacePinned = true;
                    _ownPinWindow = ComposeSurface.TryGetWindowHandle(pin);
                    if (_ownPinWindow != 0)
                    {
                        SessionRegistryRules.PinMade(state, outlook, _ownPinWindow, key, DateTime.UtcNow.Ticks);
                    }

                    return 0;
                },
                out RegistryAccess access);
            LastRegistryAccess = access.ToString();
        }

        /// <summary>
        /// Whether this user's Outlook runs: an OUTLOOK.EXE in this Windows session (<see cref="OutlookProcesses"/>).
        /// Another user's Outlook on the same PC does not count.
        /// </summary>
        public static bool IsOutlookProcessRunning()
        {
            return OutlookProcesses.AnyInThisSession();
        }

        /// <summary>
        /// Whether OutlookAI's setup runs. Outlook may not be started then, because setup replaces the add-in's files.
        /// </summary>
        public static bool IsInstallerMutexHeld()
        {
            return InstallerRunning.Now();
        }

        /// <summary>
        /// What a call is told that needs a closed Outlook while setup runs. Used by the gate in front of the COM host
        /// and by the connection inside it.
        /// </summary>
        public const string BeingUpdatedMessage =
            "OutlookAI is being updated and Outlook is closed, so OutlookAI does not start Outlook now. This passes by itself. "
            + "Try again when setup has finished.";

        /// <summary>
        /// What a call is told when Outlook is closed and may not be started. Used in the same two places.
        /// </summary>
        public const string MayNotStartMessage = "Outlook is not running and starting it was not allowed.";

        /// <summary>
        /// Connects to Outlook. Outlook is a single-instance COM server: creating Outlook.Application attaches to the
        /// one that runs, or starts one. With <paramref name="allowStartingOutlook"/> false it refuses to start one. It
        /// never closes or restarts Outlook.
        /// </summary>
        public static OutlookComSession Connect(bool allowStartingOutlook = true, Action<OutlookComSession>? onOutlookGone = null)
        {
            return Connect(allowStartingOutlook, onOutlookGone, lifetimePin: true);
        }

        /// <summary>
        /// As <see cref="Connect(bool, Action{OutlookComSession})"/>, with the pin optional. Only the measurement in
        /// <c>LiveQ149WindowlessComposeTests</c> passes <paramref name="lifetimePin"/> false, to see whether the pin is
        /// what keeps an Outlook without a window running. Internal, so that nothing else can write drafts without one.
        /// </summary>
        internal static OutlookComSession Connect(bool allowStartingOutlook, Action<OutlookComSession>? onOutlookGone, bool lifetimePin)
        {
            // The refusals that need only a list of processes come before the lock and the thread.
            bool wasRunning = IsOutlookProcessRunning();
            if (!wasRunning)
            {
                RefuseStartIfForbidden(allowStartingOutlook);
            }

            PumpedStaRunner runner = new PumpedStaRunner("OutlookAI.ComGateway.Sta");
            OutlookComSession session = new OutlookComSession(runner, startedOutlook: !wasRunning);
            session._onOutlookGone = onOutlookGone;
            session._lifetimePinAllowed = lifetimePin;
            try
            {
                runner.Run(() =>
                {
                    // One connection at a time over all OutlookAI processes of the user, no mailbox opened before
                    // Outlook has settled, and every step in the start record and the start log: see OutlookStartGuard.
                    using (OutlookStartGuard guard = OutlookStartGuard.Enter(wasRunning))
                    {
                        try
                        {
                            ConnectUnderGuard(session, guard, allowStartingOutlook);
                        }
                        catch (Exception ex)
                        {
                            guard.Failed(ex);
                            throw;
                        }
                    }
                });

                // Outlook raises no Quit event when it crashes, so its process is watched too.
                session.WireProcessExitWatch();

                // A session that only reads joins too: the last session out closes the shared pin, and may not close it
                // under a reader.
                session.JoinRegistry();
                return session;
            }
            catch (OutlookNotRespondingException) when (session._application != null)
            {
                // Outlook stopped answering while this connection held its Application. Dispose would release that,
                // which is a call into the same Outlook and would block for good.
                session.AbandonAfterHang();
                throw;
            }
            catch
            {
                session.Dispose();
                throw;
            }
        }

        /// <summary>
        /// The steps of a connection, on the STA thread and under the start lock. Each step is recorded before it is
        /// taken, so a connection that hangs in one leaves its name and its time behind.
        /// </summary>
        private static void ConnectUnderGuard(OutlookComSession session, OutlookStartGuard guard, bool allowStartingOutlook)
        {
            // Checked again under the lock: while this connection waited, another one can have started Outlook, or
            // Outlook can have ended.
            bool running = IsOutlookProcessRunning();
            if (!running)
            {
                RefuseStartIfForbidden(allowStartingOutlook);
            }

            session.StartedOutlook = !running;
            guard.SetStartingOutlook(!running);

            // This wait comes before asking for Outlook.Application, which blocks without a limit when Outlook hangs
            // (Docs/com-host.md). The gate in front of each request looks too, but a caller in this process has no
            // gate.
            if (running)
            {
                guard.AwaitSettled(startedHere: false);
            }

            guard.BeginStep(OutlookStartSteps.CreateApplication);
            session._application = OutlookAutomation.CreateApplication();

            // Outlook now runs without a window and loads its add-ins. Opening a mailbox within its first second has
            // made Outlook hang.
            if (!running)
            {
                guard.AwaitSettled(startedHere: true);
            }

            guard.BeginStep(OutlookStartSteps.Namespace);
            dynamic app = session._application;
            dynamic ns = app.GetNamespace("MAPI");
            session._namespace = (object)ns;
            guard.BeginStep(OutlookStartSteps.Logon);
            try
            {
                // Opens the default profile when this connection started Outlook. It may fail when a profile is open
                // already.
                ns.Logon(Type.Missing, Type.Missing, false, false);
            }
            catch (COMException)
            {
            }

            // The Quit event does not come when another program asks Outlook to quit, so watching the process is what
            // the session rests on. The event does come when a person closes the last window.
            guard.BeginStep(OutlookStartSteps.QuitSink);
            try
            {
                session._quitSink = new OutlookQuitSink(() => session.SignalOutlookGone(GoneByQuitEvent));
                session._quitSinkRegistration = OutlookQuitSink.TryAdvise(session._application, session._quitSink);
                session.QuitSinkActive = session._quitSinkRegistration != null;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                session.QuitSinkActive = false;
            }

            guard.Connected();
            session.ConnectTrace = guard.Trace;
            System.Threading.Volatile.Write(ref _lastConnectTrace, guard.Trace);
        }

        /// <summary>Refuses to start Outlook while setup runs, or when the caller may not start it.</summary>
        private static void RefuseStartIfForbidden(bool allowStartingOutlook)
        {
            if (IsInstallerMutexHeld())
            {
                throw OutlookUnavailableException.ForSetup();
            }

            if (!allowStartingOutlook)
            {
                throw new InvalidOperationException(MayNotStartMessage);
            }
        }

        /// <summary>
        /// Ends this session without a call into Outlook, for a connection that found Outlook not answering. What it
        /// holds goes to <see cref="AbandonedReferences"/>. The STA thread is left idle: when it ends, COM releases
        /// what the thread holds, which is a call into that Outlook.
        /// </summary>
        private void AbandonAfterHang()
        {
            _disposed = true;
            lock (AbandonedReferences)
            {
                if (_application != null)
                {
                    AbandonedReferences.Add(_application);
                }

                if (_namespace != null)
                {
                    AbandonedReferences.Add(_namespace);
                }
            }

            _application = null;
            _namespace = null;
        }

        private void WireProcessExitWatch()
        {
            try
            {
                Process[] processes = OutlookProcesses.InThisSession();
                for (int i = 1; i < processes.Length; i++)
                {
                    processes[i].Dispose();
                }

                if (processes.Length == 0)
                {
                    return;
                }

                _watchedProcess = processes[0];
                OutlookProcessId = _watchedProcess.Id;
                _watchedProcess.EnableRaisingEvents = true;
                _watchedProcess.Exited += OnWatchedProcessExited;
                if (_watchedProcess.HasExited)
                {
                    // Outlook can have ended before the handler was added. A second signal does nothing.
                    SignalOutlookGone(GoneByProcessExit);
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                // ComGateway.GetOrConnect also asks Outlook at each call whether it is still there.
            }
        }

        private void OnWatchedProcessExited(object? sender, EventArgs e)
        {
            SignalOutlookGone(GoneByProcessExit);
        }

        /// <summary>
        /// Records this session in the registry, with the Outlook it is attached to. When the registry cannot be
        /// written the connection still counts.
        /// </summary>
        private void JoinRegistry()
        {
            Process? watched = _watchedProcess;
            ProcessStamp? outlook = watched == null ? null : ProcessStamp.Of(watched);
            if (outlook == null)
            {
                return;
            }

            ProcessStamp self = ProcessStamp.Current();
            string key = OutlookSessionRegistry.NewSessionKey(self);
            RegisteredSession record = new RegisteredSession(key, self, outlook.Value, DateTime.UtcNow.Ticks);
            OutlookSessionRegistry.MarkLiveInThisProcess(key, live: true);
            _sessionKey = key;
            _outlookStamp = outlook;
            _editorGate = new DraftEditorGate(_registry, outlook);
            try
            {
                _ = _registry.Update(
                    state =>
                    {
                        SessionRegistryRules.Join(state, record);
                        return 0;
                    },
                    out RegistryAccess access);
                LastRegistryAccess = access.ToString();
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                LastRegistryAccess = "failed (" + ex.GetType().Name + ")";
            }
        }

        /// <summary>
        /// The gate for this session's drafts; one without a known Outlook when this session did not join the registry.
        /// </summary>
        private DraftEditorGate EditorGate()
        {
            return _editorGate ??= new DraftEditorGate(_registry, null);
        }

        /// <summary><see cref="GoneSignal"/> when Outlook's Quit event came first.</summary>
        public const string GoneByQuitEvent = "quit event";

        /// <summary><see cref="GoneSignal"/> when the end of the process was seen first.</summary>
        public const string GoneByProcessExit = "process exit";

        /// <summary>
        /// What told this session first that Outlook is going: <see cref="GoneByQuitEvent"/>,
        /// <see cref="GoneByProcessExit"/>, or null as long as nothing did. Office LTSC 2024 raises the Quit event when
        /// a person closes the last visible window, even though a hidden Explorer could keep Outlook running. The live
        /// tests tell that from a crash by this.
        /// </summary>
        public string? GoneSignal { get; private set; }

        /// <summary>
        /// Reports once that Outlook is ending or gone. The callback runs on a worker thread, where it can dispose this
        /// session.
        /// </summary>
        private void SignalOutlookGone(string signal)
        {
            if (System.Threading.Interlocked.Exchange(ref _outlookGoneSignaled, 1) != 0)
            {
                return;
            }

            GoneSignal = signal;
            Action<OutlookComSession>? callback = _onOutlookGone;
            if (callback == null)
            {
                return;
            }

            System.Threading.ThreadPool.QueueUserWorkItem(_ =>
            {
                try
                {
                    callback(this);
                }
                catch (Exception)
                {
                    // A failure to let go of Outlook may not end the process.
                }
            });
        }

        /// <summary>
        /// Takes this session out of the registry and closes Outlook's pin when
        /// <see cref="SessionRegistryRules.Leave"/> says so. A session that did not join closes the pin it made itself,
        /// and only when it started Outlook. Called by <see cref="Dispose"/>, on the STA thread.
        /// </summary>
        private void LeaveRegistry()
        {
            string? key = _sessionKey;
            if (key == null || !(_outlookStamp is ProcessStamp outlook))
            {
                if (_composeSurfacePin != null && StartedOutlook)
                {
                    try
                    {
                        ((dynamic)_composeSurfacePin).Close();
                        LeaveOutcome = "own pin closed (not registered; this session started Outlook)";
                    }
                    catch (Exception)
                    {
                        // Outlook can be gone already, and Dispose may not throw.
                    }
                }

                return;
            }

            bool heardQuit = string.Equals(GoneSignal, GoneByQuitEvent, StringComparison.Ordinal);
            bool outlookGone = string.Equals(GoneSignal, GoneByProcessExit, StringComparison.Ordinal);
            try
            {
                LeaveVerdict verdict = _registry.Update(
                    state =>
                    {
                        LeaveVerdict leave = SessionRegistryRules.Leave(state, key, outlook, heardQuit);
                        if (leave.ClosePinWindow != 0 && !outlookGone && _application != null)
                        {
                            if (ClosePin(leave.ClosePinWindow, outlook.Pid, out string? detail))
                            {
                                SessionRegistryRules.PinClosed(state, outlook, leave.ClosePinWindow);
                                LeaveOutcome = "pin closed: " + leave.Reason + (detail == null ? string.Empty : " (" + detail + ")");
                            }
                            else
                            {
                                LeaveOutcome = "pin left for the next session: " + (detail ?? "the close failed");
                            }
                        }
                        else
                        {
                            LeaveOutcome = leave.Reason + "; " + (leave.OthersAttached?.ToString(CultureInfo.InvariantCulture) ?? "unknown how many") + " other session(s) attached";
                        }

                        return leave;
                    },
                    out RegistryAccess access);
                LastRegistryAccess = access.ToString();

                if (_composeSurfacePin != null && _ownPinWindow == 0 && StartedOutlook && verdict.OthersAttached == 0)
                {
                    // This session's pin whose window did not read was never recorded, so no other session will close
                    // it. Where the sessions could not be read it stays: closing it could end Outlook under another.
                    try
                    {
                        ((dynamic)_composeSurfacePin).Close();
                    }
                    catch (Exception)
                    {
                    }
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                // Dispose may not throw. The next session takes over a pin that is left.
                LeaveOutcome = "registry not updated (" + ex.GetType().Name + ")";
            }
            finally
            {
                OutlookSessionRegistry.MarkLiveInThisProcess(key, live: false);
            }
        }

        /// <summary>
        /// Closes the pin with this window, by this session's own reference or by looking for it among Outlook's
        /// Explorers. Only while the window is hidden: once a person can see it, it is theirs and no pin any more.
        /// Returns whether no pin with this window is left.
        /// </summary>
        private bool ClosePin(long window, int outlookPid, out string? detail)
        {
            detail = null;
            if (!ComposeSurface.IsHiddenWindowOf(window, outlookPid))
            {
                detail = "its window is gone or visible now, so it is no longer a pin";
                return true;
            }

            if (_composeSurfacePin != null && _ownPinWindow == window)
            {
                try
                {
                    ((dynamic)_composeSurfacePin).Close();
                    return true;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    detail = DescribeComFailure(ex);
                    return !ComposeSurface.IsHiddenWindowOf(window, outlookPid);
                }
            }

            return ComposeSurface.TryClosePinByWindow(_application!, window, outlookPid, out detail);
        }

        private void EnsureNotDisposed()
        {
            if (_disposed)
            {
                throw new ObjectDisposedException(nameof(OutlookComSession));
            }
        }

        /// <summary>
        /// Lets go of Outlook and ends the STA thread. Outlook itself keeps running. One that was started without a
        /// window ends by itself about 11.5 minutes after the last program let go of it.
        /// </summary>
        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            Process? watched = _watchedProcess;
            _watchedProcess = null;
            if (watched != null)
            {
                try
                {
                    watched.Exited -= OnWatchedProcessExited;
                    watched.EnableRaisingEvents = false;
                }
                catch (Exception)
                {
                    // The process can be gone already.
                }

                watched.Dispose();
            }

            try
            {
                _runner.Run(() =>
                {
                    _quitSinkRegistration?.Unadvise();
                    _quitSinkRegistration = null;
                    _quitSink = null;

                    // A pin that is only released stays in Outlook, which then never ends, not after Application.Quit
                    // and not when the user closes the last window. So the last session out closes it, whoever made it.
                    // While another session is attached it stays. A session that heard Outlook's Quit event closes it
                    // in any case, so that the user's exit counts.
                    LeaveRegistry();

                    _folderTable.Close();
                    ComposeSurface.ForgetPin(_composeSurfacePin);
                    Release(_composeSurfacePin);
                    _composeSurfacePin = null;
                    Release(_namespace);
                    Release(_application);
                    _namespace = null;
                    _application = null;
                });
            }
            catch (Exception)
            {
                // Dispose may not throw. The garbage collector releases what is left.
            }

            // Last, because it can take most of the time this program has left, and the pin has to be closed within
            // that.
            MapiQuestions.LetGo();
            _runner.Dispose();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        /// <summary>
        /// The name of the open profile. <see cref="ComGateway"/> reads it to see whether Outlook still answers.
        /// </summary>
        public string GetProfileName()
        {
            EnsureNotDisposed();
            return _runner.Run(() => (string)((dynamic)_namespace!).CurrentProfileName);
        }

        /// <summary>
        /// The item with this EntryID. With a <paramref name="storeId"/> it opens faster, and the items of some stores
        /// open only with it. Without one, Outlook looks in every store. Throws as <c>GetItemFromID</c> does. Runs on
        /// the STA thread.
        /// </summary>
        private static object OpenItem(object session, string entryIdHex, string? storeId)
        {
            dynamic ns = session;
            return storeId != null ? ns.GetItemFromID(entryIdHex, storeId) : ns.GetItemFromID(entryIdHex);
        }

        private object OpenItem(string entryIdHex, string? storeId) => OpenItem(_namespace!, entryIdHex, storeId);

        /// <summary>
        /// Opens the mail that a call is about and returns null, or why it cannot be used: <c>ItemNotFound</c> only
        /// when it did not open, because the caller then tries the other stores, and <c>NotAMailItem</c> when it is no
        /// mail, unless <paramref name="anyClass"/>. The caller releases <paramref name="item"/>, which is set in the
        /// second case too. Runs on the STA thread.
        /// </summary>
        private string? OpenMailItem(string entryIdHex, string? storeId, out object? item, bool anyClass = false)
        {
            return OpenMailItem(_namespace!, entryIdHex, storeId, out item, anyClass);
        }

        /// <summary>The same over Outlook's session.</summary>
        private static string? OpenMailItem(object session, string entryIdHex, string? storeId, out object? item, bool anyClass)
        {
            item = null;
            try
            {
                item = OpenItem(session, entryIdHex, storeId);
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return ComErrorTokens.ItemNotFound;
            }

            return anyClass || IsMailItem(item) ? null : "NotAMailItem";
        }

        /// <summary>Whether the item is a mail (OlObjectClass 43). Runs on the STA thread.</summary>
        private static bool IsMailItem(object itemObject) => ComObjects.TryGetValue(() => (int)((dynamic)itemObject).Class) == OlMailItemClass;

        /// <summary>
        /// Gets or sets a property whose name is known only at run time. A failure is thrown as Outlook gave it. Runs
        /// on the STA thread.
        /// </summary>
        private static object? InvokeByName(object target, string name, System.Reflection.BindingFlags what, params object[] arguments)
        {
            try
            {
                return target.GetType().InvokeMember(
                    name,
                    what | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance,
                    null,
                    target,
                    arguments,
                    CultureInfo.InvariantCulture);
            }
            catch (System.Reflection.TargetInvocationException ex) when (ex.InnerException != null)
            {
                // Keeps where the failure came from, which a plain throw would lose.
                ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
                throw;
            }
        }

        /// <summary>
        /// The error of a call whose change is one step: a delete, a move or a new folder. Before that step it is
        /// <see cref="ComErrorTokens.NotStarted"/>, so that the caller can say that nothing was changed. After it
        /// nobody knows whether it happened, and the error is the bare failure. Internal for the tests.
        /// </summary>
        internal static string FailureOfChange(bool started, Exception failure)
        {
            return started
                ? DescribeComFailure(failure)
                : ComErrorTokens.With(ComErrorTokens.NotStarted, DescribeComFailure(failure));
        }

        internal static string DescribeComFailure(Exception ex) => ComObjects.DescribeFailure(ex);

        /// <summary><see cref="ComObjects.IsCallFailure"/>.</summary>
        public static bool IsComCallFailure(Exception ex) => ComObjects.IsCallFailure(ex);

        /// <summary><see cref="ComObjects.IsRefusal"/>.</summary>
        internal static bool IsRefusal(Exception ex) => ComObjects.IsRefusal(ex);

        /// <summary><see cref="ComObjects.TryGetString"/>.</summary>
        internal static string? TryGetString(Func<string?> getter) => ComObjects.TryGetString(getter);

        /// <summary>
        /// A text, with an empty one given as null. Outlook gives an empty ConversationID for an item without a
        /// conversation, and <c>thread</c> refuses an empty one, so the answer has to leave it out.
        /// </summary>
        private static string? TryGetNonEmptyString(Func<string?> getter)
        {
            string? value = TryGetString(getter);
            return string.IsNullOrWhiteSpace(value) ? null : value;
        }

        private static object? TryGetProperty(object owner, string schemaName)
        {
            return ComObjects.TryRead(() => ComObjects.GetProperty(owner, schemaName), out object? value) ? value : null;
        }

        private static string? TryGetPropertyString(object owner, string schemaName) => TryGetProperty(owner, schemaName) as string;

        private static long? TryGetPropertyLong(object owner, string schemaName) => TryGetProperty(owner, schemaName) as int?;

        /// <summary>
        /// A binary property in hexadecimal; null when the object does not have it or it does not read.
        /// </summary>
        private static string? TryGetPropertyBinaryHex(object owner, string schemaName)
        {
            byte[]? bytes = BinaryValue(TryGetProperty(owner, schemaName));
            return bytes == null || bytes.Length == 0 ? null : Hex.Upper(bytes);
        }

        /// <summary>
        /// The bytes of a binary value. Outlook gives a byte array, or an object[] of single bytes. Null for anything
        /// else.
        /// </summary>
        private static byte[]? BinaryValue(object? value)
        {
            if (value is byte[] bytes)
            {
                return bytes;
            }

            if (!(value is object[] cells))
            {
                return null;
            }

            byte[] copied = new byte[cells.Length];
            for (int i = 0; i < cells.Length; i++)
            {
                if (!(cells[i] is byte b))
                {
                    return null;
                }

                copied[i] = b;
            }

            return copied;
        }

        private static string EscapeDaslValue(string value)
        {
            return value.Replace("'", "''");
        }

        internal static void Release(object? comObject) => ComObjects.Release(comObject);
    }
}
