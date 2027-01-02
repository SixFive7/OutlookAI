// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    /// <summary>What is known of a mailbox or data file. Holds no COM object.</summary>
    public sealed class ComStoreInfo
    {
        public ComStoreInfo(string displayName, string storeId)
        {
            DisplayName = displayName;
            StoreId = storeId;
        }

        /// <summary>The name in Outlook's folder pane.</summary>
        public string DisplayName { get; }

        /// <summary>The StoreID in hexadecimal, the second argument of <c>Namespace.GetItemFromID</c>.</summary>
        public string StoreId { get; }
    }

    /// <summary>What is known of an opened item. Holds no COM object.</summary>
    public sealed class ComOpenResult
    {
        public ComOpenResult(string entryId, string? subject, DateTime? receivedTime, int? itemClass)
        {
            EntryId = entryId;
            Subject = subject;
            ReceivedTime = receivedTime;
            ItemClass = itemClass;
        }

        /// <summary>The EntryID as Outlook gives it.</summary>
        public string EntryId { get; }

        /// <summary>The subject; null when the item has none.</summary>
        public string? Subject { get; }

        /// <summary>When it came in, in UTC.</summary>
        public DateTime? ReceivedTime { get; }

        /// <summary>The OlObjectClass value (43 = olMail); null when it would not read.</summary>
        public int? ItemClass { get; }
    }

    /// <summary>One item of a walk through a mailbox. Holds no COM object.</summary>
    public sealed class ComWalkedItem
    {
        public ComWalkedItem(string entryId, string? subject, string? body, DateTime? receivedTime, string folderPath, int itemClass)
        {
            EntryId = entryId;
            Subject = subject;
            Body = body;
            ReceivedTime = receivedTime;
            FolderPath = folderPath;
            ItemClass = itemClass;
        }

        /// <summary>The EntryID in hexadecimal.</summary>
        public string EntryId { get; }

        /// <summary>The subject; null when the item has none.</summary>
        public string? Subject { get; }

        /// <summary>The plain text. Ask for it only in the test mailbox.</summary>
        public string? Body { get; }

        /// <summary>When it came in, in UTC; null for one that never did, such as a draft.</summary>
        public DateTime? ReceivedTime { get; }

        /// <summary>The folder's path within the mailbox, its parts joined with '/'.</summary>
        public string FolderPath { get; }

        /// <summary>The OlObjectClass value (43 = olMail).</summary>
        public int ItemClass { get; }
    }

    /// <summary>
    /// The connection to Outlook, and everything OutlookAI asks of it. Every call into Outlook runs on one STA thread
    /// that pumps messages (<see cref="PumpedStaRunner"/>).
    /// <para>
    /// Calls are late bound, without Outlook's interop assembly, because <c>dotnet build</c> has to work without
    /// Office. A session never ends Outlook. It may start it, but not while OutlookAI's setup runs.
    /// </para>
    /// </summary>
    public sealed partial class OutlookComSession : IOutlookSession, IDisposable
    {
        private const int OlMailItemClass = 43;

        /// <summary>
        /// How many of the newest items in Deleted Items are searched for a draft just discarded. Its new EntryID only
        /// makes undoing easier, and that folder can hold tens of thousands of items.
        /// </summary>
        private const int DiscardRelocateScanCap = 40;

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

        /// <summary>
        /// How the last connection in this process went. The live tests measure the wait for Outlook to settle by it.
        /// </summary>
        public static OutlookConnectTrace? LastConnectTrace => System.Threading.Volatile.Read(ref _lastConnectTrace);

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
        /// How the last draft got its Word editor, "Direct" or "Promote"; null before the first. For the live tests.
        /// </summary>
        public string? LastEditorRoute => _editorGate?.LastRoute?.ToString();

        /// <summary>
        /// How this session's last change to the registry went (<see cref="RegistryAccess"/>); null before the first.
        /// </summary>
        public string? LastRegistryAccess { get; private set; }

        /// <summary>What <see cref="Dispose"/> decided about the pin. A diagnostic.</summary>
        public string? LeaveOutcome { get; private set; }

        /// <summary>
        /// Whether this session's reference to the pin still works, which <see cref="ComposeSurfacePinned"/> cannot
        /// say: "none", "held", "separated" (the reference was released somewhere else) or "unreachable (...)". For the
        /// live tests; nothing decides by it.
        /// </summary>
        public string DescribeLifetimePin()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                if (_composeSurfacePin == null)
                {
                    return "none";
                }

                try
                {
                    _ = (string?)((dynamic)_composeSurfacePin).Caption;
                    return "held";
                }
                catch (InvalidComObjectException)
                {
                    return "separated";
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    return "unreachable (" + ex.GetType().Name + ")";
                }
            });
        }

        /// <summary>
        /// Closes every Explorer when no window of Outlook is visible, and returns how many it closed. Returns 0 as
        /// soon as one is visible, because a window that a person can see is not for this method to close.
        /// <para>
        /// Closing the last Explorer ends an Outlook without a window. The live tests need such an end, and the pin
        /// prevents it otherwise.
        /// </para>
        /// </summary>
        public int TryCloseInvisibleExplorers()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                if (ComposeSurface.CountUserVisibleWindows() > 0)
                {
                    return 0;
                }

                object? explorers = null;
                try
                {
                    explorers = ((dynamic)_application!).Explorers;
                    int count = (int)((dynamic)explorers!).Count;
                    int closed = 0;

                    // From the last to the first: closing an Explorer takes it out of the collection.
                    for (int i = count; i >= 1; i--)
                    {
                        object? explorer = null;
                        try
                        {
                            explorer = ((dynamic)explorers!).Item(i);
                            ((dynamic)explorer!).Close();
                            closed++;
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                        finally
                        {
                            Release(explorer);
                        }
                    }

                    ComposeSurface.ForgetPin(_composeSurfacePin);
                    Release(_composeSurfacePin);
                    _composeSurfacePin = null;
                    _ownPinWindow = 0;
                    ComposeSurfacePinned = false;
                    if (_outlookStamp is ProcessStamp outlook)
                    {
                        // Every hidden Explorer is closed, and the recorded pin is one of them.
                        _ = _registry.Update(
                            state =>
                            {
                                SessionRegistryRules.PinClosed(state, outlook, 0);
                                return 0;
                            },
                            out RegistryAccess access);
                        LastRegistryAccess = access.ToString();
                    }

                    return closed;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    return 0;
                }
                finally
                {
                    Release(explorers);
                }
            });
        }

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
                throw new InvalidOperationException(BeingUpdatedMessage);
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

        /// <summary>Lists the stores of the open profile.</summary>
        public IReadOnlyList<ComStoreInfo> GetStores()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComStoreInfo> result = new List<ComStoreInfo>();
                object stores = ns.Stores;
                try
                {
                    foreach (StoreSlot slot in StoreWalker.Walk(stores))
                    {
                        // A store that does not open gets a label and the list goes on.
                        if (!slot.Opened)
                        {
                            result.Add(new ComStoreInfo(StoreNaming.LabelForUnopenedStore(slot.Position), string.Empty));
                            continue;
                        }

                        object store = slot.Store!;
                        string? name = TryGetString(() => (string?)((dynamic)store).DisplayName);
                        result.Add(new ComStoreInfo(
                            string.IsNullOrEmpty(name) ? StoreNaming.LabelForUnnamedStore(slot.Position) : name!,
                            TryGetString(() => (string?)((dynamic)store).StoreID) ?? string.Empty));
                    }
                }
                finally
                {
                    Release(stores);
                }

                return (IReadOnlyList<ComStoreInfo>)result;
            });
        }

        /// <summary>
        /// Opens an item by its EntryID and returns its subject and times. Returns null when it does not open, with the
        /// kind of failure and its HRESULT in <paramref name="error"/> and nothing of any mail.
        /// </summary>
        public ComOpenResult? TryOpenItem(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComOpenResult? result = _runner.Run<ComOpenResult?>(() =>
            {
                object? itemObject = null;
                try
                {
                    itemObject = OpenItem(entryIdHex, storeId);
                    return Snapshot(itemObject);
                }
                catch (Exception ex) when (IsRefusal(ex) || ex is InvalidOperationException)
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The subfolders of a folder with their own names; the name is null when it did not read. The caller releases
        /// every folder returned. <paramref name="allRead"/> is false when a subfolder or a name did not read: then a
        /// name that is not in the list can exist all the same. Runs on the STA thread.
        /// </summary>
        private static IReadOnlyList<(string? Name, object Folder)> ReadChildFolders(object folder, out bool allRead)
        {
            allRead = true;
            List<(string? Name, object Folder)> result = new List<(string? Name, object Folder)>();
            object? children = null;
            try
            {
                children = ((dynamic)folder).Folders;
                dynamic all = children!;
                int count = all.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? child = null;
                    try
                    {
                        child = all[i];
                        if (child != null)
                        {
                            object held = child;
                            string? name = TryGetString(() => (string?)((dynamic)held).Name);
                            allRead &= name != null;
                            result.Add((name, held));
                            child = null;
                        }
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        allRead = false;
                    }
                    finally
                    {
                        Release(child);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                allRead = false;
            }
            finally
            {
                Release(children);
            }

            return result;
        }

        /// <summary>
        /// Walks from a store's top folder along the names in <paramref name="folderPath"/> and returns the folder,
        /// which the caller releases; an empty path gives the top folder. Returns null with a reason that names nothing
        /// of the mailbox. Runs on the STA thread.
        /// </summary>
        private object? WalkToFolder(string storeDisplayName, IReadOnlyList<string> folderPath, out string? error, string? storeEntryId = null)
        {
            dynamic? store = FindStore(storeDisplayName, storeEntryId, out error);
            if (store == null)
            {
                return null;
            }

            object? currentFolder;
            try
            {
                currentFolder = store.GetRootFolder();
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                error = "RootFolderUnavailable";
                return null;
            }
            finally
            {
                Release(store);
            }

            foreach (string segment in folderPath)
            {
                object? next = null;
                dynamic folders = ((dynamic)currentFolder!).Folders;
                try
                {
                    next = folders[segment];
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    error = "FolderNotFound";
                    Release(currentFolder);
                    return null;
                }
                finally
                {
                    Release(folders);
                }

                Release(currentFolder);
                currentFolder = next;
            }

            return currentFolder;
        }

        /// <summary>
        /// Opens an item and returns the file names of its attachments. Do not log them for a mailbox of a person.
        /// </summary>
        public IReadOnlyList<string>? TryGetAttachmentFileNames(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            IReadOnlyList<string>? result = _runner.Run<IReadOnlyList<string>?>(() =>
            {
                object? itemObject = null;
                object? attachments = null;
                try
                {
                    itemObject = OpenItem(entryIdHex, storeId);
                    dynamic item = itemObject!;
                    attachments = item.Attachments;
                    dynamic attachmentCollection = attachments!;
                    int count = attachmentCollection.Count;
                    List<string> names = new List<string>(count);
                    for (int i = 1; i <= count; i++)
                    {
                        object? attachment = null;
                        try
                        {
                            attachment = attachmentCollection[i];
                            names.Add((string)((dynamic)attachment!).FileName);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            // Some kinds of attachment have no file name.
                        }
                        finally
                        {
                            Release(attachment);
                        }
                    }

                    return (IReadOnlyList<string>?)names;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(attachments);
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// How many items wait in the Outbox of all stores together; -1 when that could not be counted, which a caller
        /// treats as "not safe to quit Outlook". A store without an Outbox is passed over.
        /// <see cref="SpecialFolders.Resolve"/> looks it up without making one.
        /// </summary>
        public int CountOutboxItems()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                object? stores = null;
                try
                {
                    stores = (object)ns.Stores;
                    int total = 0;
                    foreach (StoreSlot slot in StoreWalker.Walk(stores!))
                    {
                        // Nobody can read the Outbox of a store that does not open. It counts as none, and its unsent
                        // mail is still there when the store opens again.
                        if (!slot.Opened)
                        {
                            continue;
                        }

                        object store = slot.Store!;
                        object? outbox = null;
                        try
                        {
                            string? storeId = TryGetString(() => (string?)((dynamic)store).StoreID);
                            ComSpecialFolderStore special = new ComSpecialFolderStore(store, (object)ns, storeId);
                            if (SpecialFolders.Resolve(special, SpecialFolders.OlFolderOutbox, out outbox, out _)
                                != DefaultFolderResolution.Resolved)
                            {
                                continue;
                            }

                            object found = outbox!;
                            int? count = ComObjects.TryCount(() => ((dynamic)found).Items);
                            if (count == null)
                            {
                                return -1;
                            }

                            total += count.Value;
                        }
                        finally
                        {
                            Release(outbox);
                        }
                    }

                    return total;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    return -1;
                }
                finally
                {
                    Release(stores);
                }
            });
        }

        /// <summary>
        /// The name of the open profile. <see cref="ComGateway"/> reads it to see whether Outlook still answers.
        /// </summary>
        public string GetProfileName()
        {
            EnsureNotDisposed();
            return _runner.Run(() => (string)((dynamic)_namespace!).CurrentProfileName);
        }

        /// <summary>Whether Outlook says that it works offline.</summary>
        public bool IsNamespaceOffline()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                return ComObjects.TryRead(() => (bool)((dynamic)_namespace!).Offline, out bool offline) && offline;
            });
        }

        /// <summary>
        /// Reads one item: its whole plain text (made from the HTML when Outlook has none), its recipients with their
        /// addresses, its attachments and, on request, its transport headers. MailService cuts the text into pages and
        /// keeps it, so a caller that has it already passes <paramref name="includeBody"/> false. Returns null on
        /// failure, with a reason that holds nothing of the mail.
        /// </summary>
        public ComItemDetail? TryReadItem(string entryIdHex, string? storeId, bool includeHeaders, bool includeBody, out string? error, bool includeHtml = false)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComItemDetail? result = _runner.Run<ComItemDetail?>(() =>
            {
                object? itemObject = null;
                try
                {
                    try
                    {
                        itemObject = OpenItem(entryIdHex, storeId);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        // Only a failure to open the item gets this token, because read then tries the other stores.
                        capturedError = ComErrorTokens.ItemNotFound;
                        return null;
                    }

                    return SnapshotDetail(itemObject!, includeHeaders, includeBody, includeHtml);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Saves one attachment (counted from 1) in <paramref name="targetDirectory"/>, which is made when it does not
        /// exist and has to be OutlookAI's download folder or a folder inside it. An existing file is not overwritten:
        /// the new one gets a number behind its name. Returns the path of the saved file.
        /// <see cref="Services.AttachmentFileWriter"/> writes it.
        /// </summary>
        /// <param name="targetDirectory">
        /// The folder as the caller asked for it; null for the download folder itself. Do not resolve it first: a
        /// network share is refused when a caller asks for one, and the download folder itself may stand on one.
        /// </param>
        /// <param name="leftPath">
        /// The file that a <c>SaveAsFile</c> that failed halfway left behind; null when there is none. The caller
        /// cannot work out its name, because of the number.
        /// </param>
        public string? TrySaveAttachment(
            string entryIdHex,
            string? storeId,
            int attachmentIndex,
            string? targetDirectory,
            out long sizeBytes,
            out string? leftPath,
            out string? error)
        {
            EnsureNotDisposed();
            leftPath = null;
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            // The caller checks the folder too, but this is the process that writes. Done before Outlook is asked
            // anything, so a refused folder opens no item.
            try
            {
                Services.AttachmentFileWriter.CheckFolder(targetDirectory);
            }
            catch (Services.AttachmentFolderRefusedException refused)
            {
                sizeBytes = 0;
                error = ComErrorTokens.With(ComErrorTokens.SaveFolderRefused, refused.Message);
                return null;
            }

            string? capturedError = null;
            string? capturedPath = null;
            long capturedSize = 0;
            string? path = _runner.Run<string?>(() =>
            {
                object? itemObject = null;
                object? attachments = null;
                object? attachment = null;
                try
                {
                    try
                    {
                        itemObject = OpenItem(entryIdHex, storeId);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // Only a failure to open the item gets this token, because save_attachment then tries the other
                        // stores. On any later failure that would save one file for each store.
                        capturedError = ComErrorTokens.ItemNotFound;
                        return null;
                    }

                    dynamic item = itemObject!;
                    attachments = item.Attachments;
                    dynamic attachmentCollection = (dynamic)attachments!;
                    int count = attachmentCollection.Count;
                    if (attachmentIndex < 1 || attachmentIndex > count)
                    {
                        capturedError = string.Format(
                            CultureInfo.InvariantCulture, "AttachmentIndexOutOfRange (count={0})", count);
                        return null;
                    }

                    attachment = attachmentCollection[attachmentIndex];

                    (string savedPath, long savedSize) = Services.AttachmentFileWriter.Save(
                        attachment!, targetDirectory, left => capturedPath = left);
                    capturedSize = savedSize;
                    return savedPath;
                }
                catch (Services.AttachmentFolderRefusedException refused)
                {
                    // The folder changed after the check above. Nothing was made or written.
                    capturedError = ComErrorTokens.With(ComErrorTokens.SaveFolderRefused, refused.Message);
                    return null;
                }
                catch (Exception ex) when (IsComCallFailure(ex) || ex is IOException)
                {
                    capturedError = WhyNotSaved(ex);
                    return null;
                }
                finally
                {
                    Release(attachment);
                    Release(attachments);
                    Release(itemObject);
                }
            });

            sizeBytes = capturedSize;
            leftPath = capturedPath;
            error = capturedError;
            return path;
        }

        /// <summary>
        /// Why a save failed: the kind of failure, then the words of Windows or Outlook, such as a full disk or a
        /// folder this account may not write in. They can hold the file's name, which the caller has read already.
        /// </summary>
        internal static string WhyNotSaved(Exception ex)
        {
            return DescribeComFailure(ex) + ": " + ex.Message;
        }

        /// <summary>The mail accounts of the profile.</summary>
        public IReadOnlyList<ComAccountInfo> GetAccounts()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComAccountInfo> result = new List<ComAccountInfo>();
                object? session = null;
                object? accounts = null;
                try
                {
                    session = ns.Session;
                    accounts = ((dynamic)session!).Accounts;
                    dynamic accountCollection = (dynamic)accounts!;
                    int count = accountCollection.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        object? account = null;
                        object? deliveryStore = null;
                        try
                        {
                            account = accountCollection[i];
                            dynamic acc = (dynamic)account!;
                            string? smtp = TryGetString(() => (string?)acc.SmtpAddress);
                            string? display = TryGetString(() => (string?)acc.DisplayName);
                            string? deliveryName = null;
                            string? deliveryStoreId = null;
                            string? deliveryOpenFailure = null;
                            try
                            {
                                deliveryStore = acc.DeliveryStore;
                            }
                            catch (Exception ex) when (IsRefusal(ex))
                            {
                                // Recorded, because it can name a store that does not open (StoreOpenFailures).
                                deliveryOpenFailure = DescribeComFailure(ex);
                            }

                            if (deliveryStore != null)
                            {
                                object delivery = deliveryStore;
                                deliveryName = TryGetString(() => (string?)((dynamic)delivery).DisplayName);
                                deliveryStoreId = TryGetString(() => (string?)((dynamic)delivery).StoreID);
                            }

                            result.Add(new ComAccountInfo(smtp, display, deliveryName, deliveryStoreId, deliveryOpenFailure));
                        }
                        finally
                        {
                            Release(deliveryStore);
                            Release(account);
                        }
                    }
                }
                finally
                {
                    Release(accounts);
                    Release(session);
                }

                return (IReadOnlyList<ComAccountInfo>)result;
            });
        }

        /// <summary>
        /// Every store of the profile with what list_accounts, outlook_health and the search need to know of it.
        /// </summary>
        public IReadOnlyList<ComStoreDetail> GetStoreDetails()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComStoreDetail> result = new List<ComStoreDetail>();
                int? connectionMode = TryReadConnectionMode((object)ns);
                object stores = ns.Stores;
                try
                {
                    foreach (StoreSlot slot in StoreWalker.Walk(stores))
                    {
                        int i = slot.Position;

                        if (!slot.Opened)
                        {
                            result.Add(UnopenedStoreDetail(i, slot.OpenFailure!));
                            continue;
                        }

                        dynamic store = slot.Store!;
                        try
                        {
                            // The name and the StoreID are read apart, so a store of which one does not read is still
                            // listed.
                            string? readName = TryGetString(() => (string?)store.DisplayName);
                            bool nameUnreadable = string.IsNullOrEmpty(readName);
                            string displayName = nameUnreadable
                                ? StoreNaming.LabelForUnnamedStore(i)
                                : readName!;

                            // Nothing in this store can be opened without the id. Empty when it did not read, so the
                            // store still counts.
                            string storeId = TryGetString(() => (string?)store.StoreID) ?? string.Empty;
                            int? exchangeType = ComObjects.TryGetValue(() => (int)store.ExchangeStoreType);
                            bool? cached = ComObjects.TryGetValue(() => (bool)store.IsCachedExchange);

                            // What ties the store to its part of the search index (StoreHash): the path of its data
                            // file, which is in the entry id of a cached Exchange store, and the two values from which
                            // Microsoft documents the hash of a cached Exchange store. A data file needs only its
                            // StoreID. A store that does not give one of these is still listed.
                            string? filePath = TryGetString(() => (string?)store.FilePath);
                            if (string.IsNullOrEmpty(filePath))
                            {
                                filePath = null;
                            }

                            bool mayBeExchange = exchangeType != StoreTypes.NotExchange;
                            string? mappingSignature = mayBeExchange ? TryGetPropertyBinaryHex(store, MappingSignatureSchema) : null;
                            string? profileSection = mayBeExchange ? TryGetPropertyBinaryHex(store, ExchangeProfileSectionSchema) : null;

                            // The name of the top folder is the one the index files a store under, and the store's ID
                            // is made from that folder's entry id. Reading it takes one call to the server for an
                            // Exchange store that is not cached (2 to 3 ms). A store whose top folder does not read
                            // gets an ID made from its whole StoreID, which changes with its caching mode
                            // (OutlookIds.StoreIdOf), and is tied to no part of the index by its name.
                            string? ownName = null;
                            string? rootFolderEntryId = null;
                            if (ReadsTopFolder(exchangeType, cached, connectionMode))
                            {
                                TryReadRootFolder((object)store, out ownName, out rootFolderEntryId);
                            }

                            result.Add(new ComStoreDetail(
                                displayName, storeId, exchangeType, cached, nameUnreadable, filePath, mappingSignature, profileSection,
                                ownName, rootFolderEntryId, profilePosition: i));
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            // The store opened and then answered nothing at all: listed as one that did not open.
                            result.Add(UnopenedStoreDetail(i, DescribeComFailure(ex)));
                        }
                    }
                }
                finally
                {
                    Release(stores);
                }

                return (IReadOnlyList<ComStoreDetail>)result;
            });
        }

        /// <summary>
        /// The entry of a store that did not open: its <see cref="StoreNaming"/> label, no StoreID, and what it
        /// answered.
        /// </summary>
        internal static ComStoreDetail UnopenedStoreDetail(int profilePosition, string openFailure)
        {
            return new ComStoreDetail(
                StoreNaming.LabelForUnopenedStore(profilePosition), string.Empty, null, null, nameUnreadable: true,
                openFailure: openFailure, profilePosition: profilePosition);
        }

        /// <summary>
        /// Whether a store's top folder is read for its ID. Not for an Exchange store that is not cached while Outlook
        /// says it is offline or disconnected (<c>ExchangeConnectionMode</c> 100 to 400): that read goes to the server
        /// and can wait long when none answers. A folder lookup has waited 26 seconds. When the network is gone and
        /// Outlook still says it is connected, this does not help. A mode that did not read changes nothing.
        /// </summary>
        internal static bool ReadsTopFolder(int? exchangeStoreType, bool? isCachedExchange, int? connectionMode)
        {
            bool uncachedExchange = exchangeStoreType.HasValue && exchangeStoreType.Value != StoreTypes.NotExchange && isCachedExchange != true;
            bool disconnected = connectionMode.HasValue && connectionMode.Value >= 100 && connectionMode.Value <= 400;
            return !(uncachedExchange && disconnected);
        }

        /// <summary>
        /// <c>NameSpace.ExchangeConnectionMode</c>; null when it did not read. Runs on the STA thread.
        /// </summary>
        private static int? TryReadConnectionMode(object ns) => ComObjects.TryGetValue(() => (int)((dynamic)ns).ExchangeConnectionMode);

        /// <summary>
        /// The name of a store's top folder, under which the search index files the store, and its entry id, from which
        /// the store's ID is made. Each is null when it did not read.
        /// </summary>
        internal static void TryReadRootFolder(object store, out string? name, out string? entryId)
        {
            name = null;
            entryId = null;
            object? root = null;
            try
            {
                root = ((dynamic)store).GetRootFolder();
                if (root != null)
                {
                    object rootFolder = root;
                    string? read = TryGetString(() => (string?)((dynamic)rootFolder).Name);
                    name = string.IsNullOrEmpty(read) ? null : read;
                    entryId = TryReadFolderEntryId(rootFolder);
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(root);
            }
        }

        /// <summary>
        /// The stores of the profile, each opened once for a whole operation: what is known of them, and the objects,
        /// held until <see cref="Dispose"/>. Position k in <see cref="Entries"/> and <see cref="Objects"/> is store k +
        /// 1 of <c>Namespace.Stores</c>. The object of a store that did not open is null.
        /// </summary>
        private sealed class HeldStores : IDisposable
        {
            private readonly List<object?> _objects;

            internal HeldStores(IReadOnlyList<ComStoreDetail> entries, List<object?> objects)
            {
                Entries = entries;
                _objects = objects;
                KeptEntryOf = StoreTwins.KeptEntryOf(entries);
            }

            internal IReadOnlyList<ComStoreDetail> Entries { get; }

            internal IReadOnlyList<object?> Objects => _objects;

            /// <summary>
            /// For each entry, the entry that stands for the same mailbox instead, or -1
            /// (<see cref="StoreTwins.KeptEntryOf"/>).
            /// </summary>
            internal int[] KeptEntryOf { get; }

            /// <summary>Hands one store to the caller, who releases it; null when it did not open.</summary>
            internal object? Take(int position)
            {
                object? store = _objects[position];
                _objects[position] = null;
                return store;
            }

            public void Dispose()
            {
                foreach (object? store in Objects)
                {
                    Release(store);
                }
            }
        }

        /// <summary>
        /// Opens every store once and keeps the objects for the caller, who disposes the result. A value that does not
        /// read is left empty. A store that does not open keeps its place under a label, so that positions stay those
        /// of the profile. Runs on the STA thread.
        /// </summary>
        private HeldStores HoldStoreEntries(object stores)
        {
            int? connectionMode = TryReadConnectionMode(_namespace!);
            List<ComStoreDetail> entries = new List<ComStoreDetail>();
            List<object?> objects = new List<object?>();
            try
            {
                foreach (StoreSlot slot in StoreWalker.Walk(stores))
                {
                    int i = slot.Position;
                    if (!slot.Opened)
                    {
                        entries.Add(UnopenedStoreDetail(i, slot.OpenFailure!));
                        objects.Add(null);
                        continue;
                    }

                    object probe = slot.Take();
                    try
                    {
                        string? readName = TryGetString(() => (string?)((dynamic)probe).DisplayName);
                        bool unnamed = string.IsNullOrEmpty(readName);
                        string name = unnamed ? StoreNaming.LabelForUnnamedStore(i) : readName!;
                        string storeId = TryGetString(() => (string?)((dynamic)probe).StoreID) ?? string.Empty;
                        int? type = ComObjects.TryGetValue(() => (int)((dynamic)probe).ExchangeStoreType);
                        bool? cached = ComObjects.TryGetValue(() => (bool)((dynamic)probe).IsCachedExchange);

                        string? rootEntryId = null;
                        if (ReadsTopFolder(type, cached, connectionMode))
                        {
                            TryReadRootFolder(probe, out _, out rootEntryId);
                        }

                        entries.Add(new ComStoreDetail(
                            name, storeId, type, cached, nameUnreadable: unnamed, rootFolderEntryId: rootEntryId, profilePosition: i));
                        objects.Add(probe);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        Release(probe);
                        entries.Add(UnopenedStoreDetail(i, DescribeComFailure(ex)));
                        objects.Add(null);
                    }
                }
            }
            catch
            {
                foreach (object? store in objects)
                {
                    Release(store);
                }

                throw;
            }

            return new HeldStores(entries, objects);
        }

        /// <summary>
        /// Every folder of the stores asked for, with its number of items and unread items. The order is always the
        /// same, so that a page can be taken from it by its position: stores by name, and below each folder its
        /// subfolders by name, without regard to capitals. <paramref name="absoluteWalkCap"/> ends the walk in a
        /// mailbox with an extreme number of folders; MailService cuts the pages.
        /// </summary>
        public ComFolderTree ListFolders(string? storeEntryId, int absoluteWalkCap)
        {
            EnsureNotDisposed();
            if (absoluteWalkCap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(absoluteWalkCap));
            }

            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComFolderInfo> result = new List<ComFolderInfo>();
                List<ComNotRead> notRead = new List<ComNotRead>();
                bool capReached = false;
                object stores = ns.Stores;
                List<(string Name, int Index)> storeOrder = new List<(string, int)>();
                List<ComStoreRoot> walkedStores = new List<ComStoreRoot>();
                List<ComStoreRoot> unopenedStores = new List<ComStoreRoot>();
                HashSet<int> unnamedIndexes = new HashSet<int>();
                int unnamed = 0;
                try
                {
                    // Each store is opened once, because every try at one that does not open costs time.
                    using HeldStores held = HoldStoreEntries(stores);

                    // Exchange can add an online entry for a mailbox that the profile already has as a cached store,
                    // with the same StoreID. StoreTwins picks one of the two, and only that one is listed.
                    for (int k = 0; k < held.Entries.Count; k++)
                    {
                        if (held.KeptEntryOf[k] >= 0)
                        {
                            continue;
                        }

                        ComStoreDetail entry = held.Entries[k];

                        // This store has no tree to walk. A listing of every store reports it beside the tree. A
                        // listing of one store does not, because that store did open and this is another one.
                        if (entry.OpenFailure != null)
                        {
                            if (storeEntryId == null)
                            {
                                unopenedStores.Add(new ComStoreRoot(
                                    entry.DisplayName, null, null, nameUnreadable: true, openFailure: entry.OpenFailure));
                            }

                            continue;
                        }

                        // Compared by entry id: two stores can have the same name, and a store can have none.
                        if (storeEntryId != null
                            && !string.Equals(entry.StoreId, storeEntryId, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        if (entry.NameUnreadable)
                        {
                            // Its folders are listed under a label, and the answer says that the label is no name.
                            unnamed++;
                            unnamedIndexes.Add(k);
                        }

                        storeOrder.Add((entry.DisplayName, k));
                    }

                    // Stores of the same name keep the order of the profile. The same comparison sorts the subfolders.
                    storeOrder.Sort(CompareSiblings);

                    foreach ((string name, int index) in storeOrder)
                    {
                        if (result.Count >= absoluteWalkCap)
                        {
                            // The stores after this one are not walked, so whole trees are missing from the answer.
                            capReached = true;
                            break;
                        }

                        object store = held.Objects[index]!;
                        object? root = null;
                        try
                        {
                            string walkedStoreId = held.Entries[index].StoreId;
                            root = ((dynamic)store).GetRootFolder();
                            walkedStores.Add(new ComStoreRoot(
                                name, walkedStoreId.Length == 0 ? null : walkedStoreId, TryReadFolderEntryId(root!), unnamedIndexes.Contains(index)));
                            capReached |= ListFrom(root!, name, absoluteWalkCap, result, notRead);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            notRead.Add(new ComNotRead(name, null, StoreOpenFailures.Describe(DescribeComFailure(ex))));
                        }
                        finally
                        {
                            Release(root);
                        }
                    }
                }
                finally
                {
                    Release(stores);
                }

                return new ComFolderTree(
                    result, capReached, unnamed, walkedStores, unopenedStores, notRead);
            });
        }

        /// <summary>
        /// Adds every folder of one store below its top folder, in the order that <see cref="ListFolders"/> gives, and
        /// names what does not open. Runs on the STA thread; internal so that a test can hand it folders of its own.
        /// </summary>
        /// <returns>Whether the cap ended it.</returns>
        internal static bool ListFrom(object root, string storeDisplayName, int absoluteWalkCap, List<ComFolderInfo> result, List<ComNotRead> notRead)
        {
            FolderWalk walk = new FolderWalk(
                folder =>
                {
                    result.Add(new ComFolderInfo(
                        storeDisplayName, folder.Path, folder.Facts.Name, folder.Facts.Items,
                        TryGetPropertyLong(folder.Folder, "http://schemas.microsoft.com/mapi/proptag/0x36030003"), folder.Facts.EntryId));
                    return true;
                },
                () => result.Count < absoluteWalkCap,
                byName: true,
                mailbox: storeDisplayName);
            walk.Below(root);
            notRead.AddRange(walk.NotRead);
            return walk.LeftOut > 0;
        }

        /// <summary>
        /// The folders a check for new mail covers when no folder was asked for. Mail arrives in Inbox, Sent Items,
        /// Deleted Items and Junk Email without anybody moving it. Outbox and Drafts are read whole
        /// (<see cref="IsReadWhole"/>). To search another folder for new mail, search in that folder.
        /// <para>
        /// Not every folder of the mailbox: opening one takes about 10 ms, so a whole mailbox would add seconds to each
        /// search.
        /// </para>
        /// </summary>
        public static readonly IReadOnlyList<string> DefaultSweepFolderKinds = new[]
        {
            "inbox", "sent", "deleted", "junk", WholeSweptFolderKind, DraftsFolderKind,
        };

        /// <summary>
        /// How many folders a check of one folder and those below it opens at most (<see cref="ScopedSweepBound"/>).
        /// Each takes about 10 ms.
        /// </summary>
        public const int MaxScopedSweepFolders = 40;

        /// <summary>
        /// How many characters of one mail's text go to the server process. What is longer is cut, and the mail is
        /// marked <see cref="ComMailBrief.BodyTruncated"/>.
        /// <para>
        /// The answer for all folders together is one message to the server process, of at most
        /// <c>ComHostProtocol.MaxFrameBytes</c>. <see cref="SweepBodyBytesBudget"/> keeps it below that. This limit
        /// keeps one enormous mail from using up what the other mails need.
        /// </para>
        /// <para>
        /// Nobody reads these texts: the search looks for its words in them. A word behind the cut is not found, so a
        /// mail that was cut and did not match keeps the search from answering until the index has that mail. The
        /// number is that of <c>MailService.BodyCharsCap</c>, the longest text that <c>read</c> gives in one call; a
        /// long thread has about 80,000 characters.
        /// </para>
        /// </summary>
        public const int SweepBodyCharsCap = 500_000;

        /// <summary>
        /// How many bytes the texts of all mails in one answer may take. When they are used up, the mails that follow
        /// carry less text or none, and are marked <see cref="ComMailBrief.BodyTruncated"/>.
        /// <para>
        /// It is half of <c>ComHostProtocol.MaxFrameBytes</c>, which a test holds because Core cannot see that
        /// assembly. The other half is for the ids, subject, sender and folder of each mail, 1 to 2 KB a mail.
        /// <see cref="SweepBodyCharsCap"/> alone cannot keep the answer small enough, because nothing limits the number
        /// of mailboxes in a profile.
        /// </para>
        /// <para>
        /// It counts bytes because the message writes each character outside ASCII as <c>\uXXXX</c>, six bytes. A
        /// mailbox of 20,000 mails that is not in the index gave 10.2 MB for 758 mails, so five of those would fill a
        /// message.
        /// </para>
        /// </summary>
        public const long SweepBodyBytesBudget = 32L * 1024 * 1024;

        /// <summary>
        /// The most bytes that <paramref name="text"/> can take in a message to the server process. It may be too high,
        /// never too low: too low, and a message could come out larger than may be sent.
        /// <para>
        /// The JSON encoder writes ASCII letters, digits and spaces as they are and most other characters as
        /// <c>\uXXXX</c>, so this counts 1 for the first and 6 for all others. The encoder leaves some more characters
        /// alone; counting those as 6 stays safe when a later version escapes them.
        /// </para>
        /// </summary>
        public static long EncodedBodyByteCeiling(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return 0;
            }

            long bytes = 0;
            for (int i = 0; i < text!.Length; i++)
            {
                bytes += EncodedCharByteCeiling(text[i]);
            }

            return bytes;
        }

        /// <summary>
        /// Cuts the text of one mail to what <see cref="SweepBodyCharsCap"/> and the bytes that are left allow.
        /// <paramref name="truncated"/> says whether anything was cut off.
        /// </summary>
        public static string? CapSweepBody(
            string? body, long bytesRemaining, out long bytesSpent, out bool truncated)
        {
            bytesSpent = 0;
            truncated = false;
            if (string.IsNullOrEmpty(body))
            {
                return body;
            }

            int limit = Math.Min(body!.Length, SweepBodyCharsCap);
            long spent = 0;
            int kept = 0;
            while (kept < limit)
            {
                long cost = EncodedCharByteCeiling(body[kept]);
                if (spent + cost > bytesRemaining)
                {
                    break;
                }

                spent += cost;
                kept++;
            }

            bytesSpent = spent;
            truncated = kept < body.Length;
            return TextCut.Start(body, kept);
        }

        /// <summary>
        /// The most bytes one character can take in a JSON string (<see cref="EncodedBodyByteCeiling"/>).
        /// </summary>
        private static int EncodedCharByteCeiling(char c)
        {
            bool plainAscii = (c >= 'a' && c <= 'z')
                || (c >= 'A' && c <= 'Z')
                || (c >= '0' && c <= '9')
                || c == ' ';
            return plainAscii ? 1 : 6;
        }

        /// <summary>Whether the time for the whole check is up. A budget of 0 or less means no limit.</summary>
        public static bool SweepBudgetSpent(int timeBudgetMs, long elapsedMilliseconds)
        {
            return timeBudgetMs > 0 && elapsedMilliseconds > timeBudgetMs;
        }

        // 6 = olFolderInbox, 5 = olFolderSentMail, 3 = olFolderDeletedItems, 23 = olFolderJunk.
        internal static readonly IReadOnlyList<(int FolderId, string Kind)> DefaultSweepFolders = new[]
        {
            (6, "inbox"), (5, "sent"), (3, "deleted"), (23, "junk"), (SpecialFolders.OlFolderOutbox, WholeSweptFolderKind),
            (SpecialFolders.OlFolderDrafts, DraftsFolderKind),
        };

        /// <summary>What a store answered when it was asked for one of its default folders.</summary>
        public enum DefaultFolderResolution
        {
            /// <summary>The folder opened.</summary>
            Resolved = 0,

            /// <summary>
            /// The store has no such folder, for example a data file without Junk Email. Nothing can be missing from
            /// the answer.
            /// </summary>
            Absent = 1,

            /// <summary>
            /// The store has the folder and did not give it, so mail in it can be missing from the answer.
            /// </summary>
            Unreadable = 2,
        }

        /// <summary>
        /// What one answer of <c>Store.GetDefaultFolder</c> means. Microsoft documents that it returns null when the
        /// store has no such folder, so null is <see cref="DefaultFolderResolution.Absent"/>, and
        /// <paramref name="failure"/>, the exception the call threw, is
        /// <see cref="DefaultFolderResolution.Unreadable"/>.
        /// <para>
        /// An error never counts as "no such folder", also when its code looks like "not found": a folder whose mail is
        /// missing from the answer would then go unmentioned.
        /// </para>
        /// <para>
        /// In a data file <c>GetDefaultFolder</c> can make the folder it is asked for. So whoever only reads asks
        /// <see cref="SpecialFolders.Resolve"/>, which makes the call only where that cannot happen.
        /// </para>
        /// </summary>
        public static DefaultFolderResolution ClassifyDefaultFolder(object? folder, Exception? failure)
        {
            if (failure != null)
            {
                return DefaultFolderResolution.Unreadable;
            }

            return folder == null ? DefaultFolderResolution.Absent : DefaultFolderResolution.Resolved;
        }

        /// <summary>
        /// Finds one of a store's default folders without making it (<see cref="SpecialFolders.Resolve"/>).
        /// <paramref name="folder"/> is set only for <see cref="DefaultFolderResolution.Resolved"/>, and the caller
        /// releases it. Runs on the STA thread.
        /// </summary>
        private static DefaultFolderResolution ResolveDefaultFolder(ISpecialFolderStore store, int olDefaultFolderId, out object? folder)
        {
            return SpecialFolders.Resolve(store, olDefaultFolderId, out folder, out _);
        }

        /// <summary>
        /// The check for new mail: gives the mails in the folders of a search that came in or were sent at or after a
        /// moment, with the EntryIDs by which they open. Texts are read only with <paramref name="includeBodies"/>, and
        /// <paramref name="perFolderCap"/> mails of each folder at most.
        /// <para>
        /// With <paramref name="folderEntryId"/> it covers that folder and, with <paramref name="includeSubfolders"/>,
        /// those below it, because a search of the index covers them too. Without it, it covers
        /// <see cref="DefaultSweepFolderKinds"/> in every store, or in <paramref name="onlyStore"/>. Stores are told
        /// apart by entry id, because two can have the same name.
        /// </para>
        /// <para>
        /// Each store has its own moment in <paramref name="perStoreSinceUtc"/>, by its entry id;
        /// <paramref name="sinceUtc"/> is for a store without one. The index can be days further with one store than
        /// with another.
        /// </para>
        /// <para>
        /// A folder or store that does not open throws nothing and is counted as skipped. A default folder that the
        /// store does not have is counted apart, in <see cref="ComSweepResult.FoldersAbsent"/>, because no mail can be
        /// missing from it (<see cref="ClassifyDefaultFolder"/>).
        /// </para>
        /// </summary>
        public ComSweepResult SweepFoldersNewerThan(
            DateTime sinceUtc,
            int perFolderCap,
            bool includeBodies,
            SweptStore? onlyStore,
            bool includeSubfolders = true,
            IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc = null,
            int timeBudgetMs = 0,
            string? folderEntryId = null,
            IReadOnlyCollection<string>? leaveOut = null)
        {
            EnsureNotDisposed();
            if (perFolderCap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(perFolderCap));
            }

            IReadOnlyDictionary<string, DateTime> windows = NormalizeSweepWindows(perStoreSinceUtc);
            bool Covers(string storeId) =>
                onlyStore != null ? onlyStore.Is(storeId) : leaveOut == null || !leaveOut.Contains(storeId, StringComparer.OrdinalIgnoreCase);

            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                SweepTally tally = new SweepTally(timeBudgetMs);
                List<ComMailBrief> items = new List<ComMailBrief>();
                List<string> sweptFolders = new List<string>();
                int skipped = 0;

                // Only counted for the default folders. A folder that was asked for and does not open is a skipped one.
                int absent = 0;

                if (!string.IsNullOrEmpty(folderEntryId))
                {
                    SweepScopedFolderById(
                        ns, folderEntryId!, windows, sinceUtc, perFolderCap, includeBodies,
                        includeSubfolders, items, sweptFolders, ref skipped, tally);
                    return BuildSweepResult(
                        tally,
                        items,
                        sweptFolders,
                        foldersSkipped: skipped,
                        foldersAbsent: 0);
                }

                object stores = ns.Stores;
                try
                {
                    using HeldStores held = HoldStoreEntries(stores);
                    IReadOnlyDictionary<int, IReadOnlyDictionary<int, DefaultFolder>> known = DefaultFoldersOf(held, windows, Covers, timeBudgetMs);

                    // Of a mailbox that is in the profile twice, one entry is read (StoreTwins). The other has the same
                    // mail.
                    for (int k = 0; k < held.Entries.Count; k++)
                    {
                        if (held.KeptEntryOf[k] >= 0)
                        {
                            continue;
                        }

                        ComStoreDetail entry = held.Entries[k];
                        if (entry.OpenFailure != null)
                        {
                            // Its folders count as skipped, and the search refuses for such a store by itself
                            // (MailboxObstacle.NotOpened). When one store was asked for, this is not that one.
                            if (onlyStore == null)
                            {
                                skipped += DefaultSweepFolders.Count;
                            }

                            continue;
                        }

                        dynamic store = held.Objects[k]!;

                        string storeName = entry.DisplayName;
                        string storeId = entry.StoreId;

                        if (!Covers(storeId))
                        {
                            // A store whose id did not read cannot be told from the one asked for. Reading it could
                            // answer with another mailbox's mail.
                            continue;
                        }

                        // Taken out again when Drafts is read, or turns out not to exist.
                        tally.DraftsNotRead.Add(storeId);

                        // Also checked for each store: in a large profile the time can run out in the first one.
                        if (tally.CheckSweepDeadline())
                        {
                            continue;
                        }

                        // Made once for each store, so that its type is read once. It does not own the store.
                        ISpecialFolderStore special = new ComSpecialFolderStore((object)store, (object)ns, storeId);

                        foreach ((int folderId, string folderKind) in DefaultSweepFolders)
                        {
                            // Stop between two folders and keep what was read. The time limit around this call would
                            // end the whole process and lose all of it.
                            if (tally.CheckSweepDeadline())
                            {
                                break;
                            }

                            DefaultFolder? own = known.TryGetValue(k, out IReadOnlyDictionary<int, DefaultFolder>? itsOwn)
                                && itsOwn.TryGetValue(folderId, out DefaultFolder? said) ? said : null;
                            if (own?.Items == 0)
                            {
                                AddEmptyFolder(own, folderKind, storeName, storeId, sweptFolders, tally);
                                continue;
                            }

                            object? folder = null;
                            try
                            {
                                folder = own == null ? null : TryGetFolder(ns, own.EntryId, storeId);
                                DefaultFolderResolution resolution = folder != null
                                    ? DefaultFolderResolution.Resolved
                                    : ResolveDefaultFolder(special, folderId, out folder);
                                if (folderKind == DraftsFolderKind
                                    && (resolution == DefaultFolderResolution.Absent
                                        || (resolution == DefaultFolderResolution.Unreadable && entry.ExchangeStoreType is StoreTypes.DelegateMailbox or StoreTypes.PublicFolders)))
                                {
                                    tally.DraftsNotRead.Remove(storeId);
                                }

                                if (resolution == DefaultFolderResolution.Absent)
                                {
                                    // No mail can be missing from a folder that does not exist.
                                    absent++;
                                    continue;
                                }

                                if (resolution == DefaultFolderResolution.Unreadable)
                                {
                                    // The folder exists, so mail in it can be missing from the answer.
                                    skipped++;
                                    continue;
                                }

                                string label = own != null ? storeName + "/" + own.Name : DescribeSweptFolder(storeName, folder!, folderKind);
                                SweepOutcome outcome = SweepFolder(
                                    ns, folder!, storeName, storeId, folderKind, null, own,
                                    WindowFor(windows, storeId, sinceUtc), perFolderCap, includeBodies, items,
                                    tally,
                                    out int rowsUnreadable,
                                    out bool sortRefused);
                                tally.SortRefused = AddSortRefusal(tally.SortRefused, sortRefused);

                                // Counted for a folder that failed too: it can have lost rows before it did.
                                tally.RowsUnreadable += rowsUnreadable;
                                if (outcome == SweepOutcome.Failed)
                                {
                                    // Nothing of this folder was read, so it counts as skipped.
                                    skipped++;
                                    tally.Failed++;
                                    continue;
                                }

                                sweptFolders.Add(label);
                                tally.StoresRead.Add(storeId);
                                if (outcome == SweepOutcome.ItemCapped)
                                {
                                    tally.ItemCapped.Add(label);
                                }
                            }
                            catch (Exception ex) when (IsRefusal(ex))
                            {
                                // The folder was found and then did not read.
                                skipped++;
                            }
                            finally
                            {
                                Release(folder);
                            }
                        }
                    }
                }
                finally
                {
                    Release(stores);
                }

                return BuildSweepResult(
                    tally,
                    items,
                    sweptFolders,
                    foldersSkipped: skipped,
                    foldersAbsent: absent);
            });
        }

        /// <summary>
        /// Reads the default folders of every mailbox in one MAPI question, which is faster than asking Outlook for
        /// each. The result is by the position of the mailbox in the list; Outlook is asked for the mailboxes that are
        /// not in it. Runs on the STA thread.
        /// <para>
        /// Two kinds of mailbox are left out. One that is in the profile twice, because an id does not say through
        /// which of the two entries it opens. And one that is read from its server, because a server that does not
        /// answer would keep this question, and every one after it, waiting. A mailbox has a moment in
        /// <paramref name="windows"/> when the index holds mail of it.
        /// </para>
        /// </summary>
        private IReadOnlyDictionary<int, IReadOnlyDictionary<int, DefaultFolder>> DefaultFoldersOf(
            HeldStores held, IReadOnlyDictionary<string, DateTime> windows, Func<string, bool> covers, int timeBudgetMs)
        {
            Dictionary<int, IReadOnlyDictionary<int, DefaultFolder>> known = new Dictionary<int, IReadOnlyDictionary<int, DefaultFolder>>();
            string? profile = TryGetString(() => (string?)((dynamic)_namespace!).CurrentProfileName);
            List<int> asked = Enumerable.Range(0, held.Entries.Count)
                .Where(k => held.Entries[k].OpenFailure == null && held.Entries[k].StoreId.Length > 0 && held.KeptEntryOf[k] < 0 && !held.KeptEntryOf.Contains(k)
                    && covers(held.Entries[k].StoreId) && held.Entries[k].IsOnThisPc(windows.ContainsKey(held.Entries[k].StoreId)))
                .ToList();
            if (string.IsNullOrEmpty(profile) || asked.Count == 0)
            {
                return known;
            }

            IReadOnlyList<IReadOnlyDictionary<int, DefaultFolder>> read = DefaultFolders.Read(
                profile!,
                asked.Select(k => new ComMailboxToCount(
                    held.Entries[k].StoreId, held.Entries[k].RootFolderEntryId, isShared: held.Entries[k].ExchangeStoreType == StoreTypes.DelegateMailbox)).ToList(),
                DefaultSweepFolders.Select(f => f.FolderId).ToList(),
                timeBudgetMs > 0 ? Math.Min(timeBudgetMs, MapiQuestions.TimeLimitMs) : MapiQuestions.TimeLimitMs);
            for (int i = 0; i < asked.Count; i++)
            {
                known.Add(asked[i], read[i]);
            }

            return known;
        }

        /// <summary>Counts a folder without mail as read to its end.</summary>
        private static void AddEmptyFolder(
            DefaultFolder folder, string folderKind, string storeName, string storeId, List<string> sweptFolders, SweepTally tally)
        {
            sweptFolders.Add(storeName + "/" + folder.Name);
            _ = tally.StoresRead.Add(storeId);
            if (IsReadWhole(folderKind))
            {
                tally.ReadWhole.Add(folder.EntryId);
            }

            if (folderKind == DraftsFolderKind)
            {
                _ = tally.DraftsNotRead.Remove(storeId);
            }
        }

        /// <summary>The folder with this id; null when Outlook does not open it.</summary>
        private static object? TryGetFolder(dynamic ns, string entryId, string storeId)
        {
            try
            {
                return ns.GetFolderFromID(entryId, storeId);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
        }

        /// <summary>
        /// Makes the result of both kinds of check from the counters in <paramref name="tally"/>. It is one method,
        /// because a counter that one of two copies forgets to pass would report 0, which is also what a healthy
        /// profile reports. <c>SweepRefusalTelemetryTests</c> calls it by reflection.
        /// </summary>
        private static ComSweepResult BuildSweepResult(
            SweepTally tally,
            IReadOnlyList<ComMailBrief> items,
            IReadOnlyList<string> sweptFolders,
            int foldersSkipped,
            int foldersAbsent)
        {
            return new ComSweepResult(
                items,
                sweptFolders.Count,
                foldersSkipped,
                sweptFolders,
                tally.Failed,
                tally.ItemCapped,
                foldersAbsent,
                tally.StoresRead.ToList(),
                tally.RowsUnreadable,
                tally.SortRefused,
                tally.StoppedEarly,
                tally.ReadWhole,
                tally.DraftsNotRead.ToList());
        }

        /// <summary>
        /// The moment for each store, by entry id without regard to capitals: JSON does not keep the comparer of the
        /// dictionary it was made from. A store that was not found here would silently get the moment meant for all
        /// stores. When two keys differ only in capitals, the earlier moment counts, because that cannot hide mail.
        /// </summary>
        public static IReadOnlyDictionary<string, DateTime> NormalizeSweepWindows(
            IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc)
        {
            if (perStoreSinceUtc == null || perStoreSinceUtc.Count == 0)
            {
                return EmptySweepWindows;
            }

            Dictionary<string, DateTime> normalized =
                new Dictionary<string, DateTime>(perStoreSinceUtc.Count, StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, DateTime> entry in perStoreSinceUtc)
            {
                if (entry.Key == null)
                {
                    continue;
                }

                if (normalized.TryGetValue(entry.Key, out DateTime existing) && existing <= entry.Value)
                {
                    continue;
                }

                normalized[entry.Key] = entry.Value;
            }

            return normalized;
        }

        /// <summary>
        /// The moment from which a store is checked: its own, or <paramref name="fallbackUtc"/> when it has none.
        /// </summary>
        public static DateTime WindowFor(
            IReadOnlyDictionary<string, DateTime> windows, string storeEntryId, DateTime fallbackUtc)
        {
            if (windows == null)
            {
                throw new ArgumentNullException(nameof(windows));
            }

            return storeEntryId != null && windows.TryGetValue(storeEntryId, out DateTime since)
                ? since
                : fallbackUtc;
        }

        private static readonly IReadOnlyDictionary<string, DateTime> EmptySweepWindows =
            new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// What a check for new mail counts while it runs, so that the answer can say what it did not read.
        /// </summary>
        internal sealed class SweepTally
        {
            private readonly Stopwatch _clock = Stopwatch.StartNew();
            private readonly int _timeBudgetMs;

            internal SweepTally(int timeBudgetMs)
            {
                _timeBudgetMs = timeBudgetMs;
            }

            /// <summary>
            /// The Outbox and Drafts of the store in which one folder is checked, by entry id, with their kinds. One
            /// that the store does not have or did not name is not in it. Empty when the default folders are checked,
            /// because those are known by kind.
            /// </summary>
            internal Dictionary<string, string> FoldersToReadWhole { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>See <see cref="ComSweepResult.FoldersReadWhole"/>.</summary>
            internal List<string> ReadWhole { get; } = new List<string>();

            /// <summary>See <see cref="ComSweepResult.DraftsNotRead"/>.</summary>
            internal HashSet<string> DraftsNotRead { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>See <see cref="ComSweepResult.StoresRead"/>.</summary>
            internal HashSet<string> StoresRead { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// Whether the time for the whole check is up. Asked before each store and folder, because a folder without
            /// new mail reaches no inner loop, and between two mails, each of which takes some tens of milliseconds and
            /// half a second when it is to many people.
            /// </summary>
            internal bool CheckSweepDeadline() => SweepBudgetSpent(_timeBudgetMs, _clock.ElapsedMilliseconds);

            /// <summary>
            /// The folders, by entry id, that were not read to their last mail, because of the cap or the time.
            /// </summary>
            internal List<string> StoppedEarly { get; } = new List<string>();

            internal int Failed { get; set; }

            /// <summary>Rows of a folder's table that did not read.</summary>
            internal int RowsUnreadable { get; set; }

            internal List<string> ItemCapped { get; } = new List<string>();

            /// <summary>
            /// Folders in which the date column was added and sorting by it was refused, over all folders read.
            /// Microsoft documents that a table sorts by a property's name and not by its namespace, and this check
            /// passes a namespace. Should Outlook refuse that, this counts every folder.
            /// </summary>
            internal int SortRefused { get; set; }

            /// <summary>
            /// How many bytes of text this check may still return (<see cref="SweepBodyBytesBudget"/>).
            /// </summary>
            internal long BodyBytesRemaining { get; set; } = SweepBodyBytesBudget;

            /// <summary>
            /// Cuts one mail's text to both limits and takes what it cost from what is left. Whether it was cut goes
            /// with the mail, in <see cref="ComMailBrief.BodyTruncated"/>.
            /// </summary>
            internal string? SpendOnBody(string? body, out bool truncated)
            {
                string? kept = CapSweepBody(body, BodyBytesRemaining, out long spent, out truncated);
                BodyBytesRemaining -= spent;
                return kept;
            }
        }

        /// <summary>Why the reading of one folder stopped.</summary>
        internal enum SweepOutcome
        {
            /// <summary>Every mail from the moment on was read.</summary>
            Complete = 0,

            /// <summary>There were more mails than the cap allows; the newest were read.</summary>
            ItemCapped = 1,

            /// <summary>
            /// The folder's table did not read, or stopped early without being sorted. Nothing of the folder counts as
            /// read.
            /// </summary>
            Failed = 2,

            /// <summary>
            /// The time was up between two mails; the newest were read (<see cref="SweepTally.StoppedEarly"/>).
            /// </summary>
            OutOfTime = 3,
        }

        /// <summary>
        /// Checks one folder, by its entry id, and with <paramref name="includeSubfolders"/> those below it, until
        /// <see cref="ScopedSweepBound"/> ends it. Only folders for mail are read, but the ones below any other kind of
        /// folder are visited too. A folder that does not open counts as one skipped. Runs on the STA thread.
        /// </summary>
        private void SweepScopedFolderById(
            dynamic ns,
            string folderEntryId,
            IReadOnlyDictionary<string, DateTime> windows,
            DateTime sinceUtc,
            int perFolderCap,
            bool includeBodies,
            bool includeSubfolders,
            List<ComMailBrief> items,
            List<string> sweptFolders,
            ref int skipped,
            SweepTally tally)
        {
            object? folder = OpenFolderByEntryId(ns, folderEntryId, null);
            if (folder == null)
            {
                skipped++;
                return;
            }

            object? store = null;
            try
            {
                object opened = folder;
                store = ((dynamic)opened).Store;
                object storeObject = store!;
                string storeName = TryGetString(() => (string?)((dynamic)storeObject).DisplayName) ?? string.Empty;
                string storeId = TryGetString(() => (string?)((dynamic)storeObject).StoreID) ?? string.Empty;
                TryReadRootFolder(storeObject, out _, out string? rootEntryId);
                (List<string> segments, bool complete, _) = ReadPathSegments(opened, TryReadFolderEntryId(opened) ?? folderEntryId, rootEntryId);
                ComSpecialFolderStore special = new ComSpecialFolderStore(storeObject, (object)ns, storeId);
                foreach ((int folderId, string folderKind) in DefaultSweepFolders.Where(f => IsReadWhole(f.Kind)))
                {
                    if (SpecialFolderGuards.ResolveEntryId(special, folderId, out string? wholeEntryId) == DefaultFolderResolution.Resolved)
                    {
                        tally.FoldersToReadWhole[wholeEntryId!] = folderKind;

                        // The walk starts at the top of the mailbox, so it has to come by Drafts.
                        if (folderKind == DraftsFolderKind && includeSubfolders && complete && segments.Count == 0 && special.ExchangeStoreType is not (StoreTypes.DelegateMailbox or StoreTypes.PublicFolders))
                        {
                            tally.DraftsNotRead.Add(storeId);
                        }
                    }
                }

                int failed = 0;
                FolderWalk walk = new FolderWalk(
                    folder =>
                    {
                        string path = string.Join("/", segments.Concat(folder.Names));

                        // Only when the path reaches the top of the store. A shorter one would name another folder.
                        string? hitFolderPath = complete ? path : null;

                        // A search says how many mails of this folder the index lacks. A mail read only in part here
                        // would make it refuse.
                        if (SearchCheck.NotSearchableFolder.Holds(hitFolderPath))
                        {
                            return false;
                        }

                        if (folder.Facts.IsMailFolder)
                        {
                            string label = storeName + "/" + path;
                            SweepOutcome outcome = SweepFolder(
                                ns, folder.Folder, storeName, storeId, null, string.IsNullOrEmpty(hitFolderPath) ? null : hitFolderPath, null,
                                WindowFor(windows, storeId, sinceUtc), perFolderCap, includeBodies, items,
                                tally,
                                out int rowsUnreadable,
                                out bool sortRefused);
                            tally.SortRefused = AddSortRefusal(tally.SortRefused, sortRefused);
                            tally.RowsUnreadable += rowsUnreadable;
                            if (outcome == SweepOutcome.Failed)
                            {
                                failed++;
                            }
                            else
                            {
                                sweptFolders.Add(label);
                                tally.StoresRead.Add(storeId);
                                if (outcome == SweepOutcome.ItemCapped)
                                {
                                    tally.ItemCapped.Add(label);
                                }
                            }
                        }

                        return includeSubfolders;
                    },
                    ScopedSweepBound(tally));
                walk.From(opened);
                tally.Failed += failed;

                // A folder the walk did not reach counts as skipped, and the search then goes by the index's own count
                // of it.
                skipped += failed + walk.NotRead.Count + walk.LeftOut;
            }
            finally
            {
                Release(store);
                Release(folder);
            }
        }

        /// <summary>
        /// What ends the check of a folder and those below it: <see cref="MaxScopedSweepFolders"/> folders, the first
        /// one included, or the time. Every folder that is asked for counts, also one that is not for mail or does not
        /// open. Internal for the tests.
        /// </summary>
        internal static Func<bool> ScopedSweepBound(SweepTally tally)
        {
            int folders = 1;
            return () => ++folders <= MaxScopedSweepFolders && !tally.CheckSweepDeadline();
        }

        private static string DescribeSweptFolder(string storeName, object folderObject, string fallbackKind)
        {
            string? name = TryGetString(() => (string?)((dynamic)folderObject).Name);
            return storeName + "/" + (string.IsNullOrEmpty(name) ? fallbackKind : name!);
        }

        // ------------------------------------------------------------------ show-me

        /// <summary>
        /// For open_in_outlook: opens an item in a window of its own, on a monitor (<see cref="OpenedWindows"/>). Works
        /// without a main window too. Returns what was opened, or null with a reason that holds nothing of the mail.
        /// </summary>
        public ComOpenResult? TryDisplayItem(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComOpenResult? result = _runner.Run<ComOpenResult?>(() =>
            {
                object? itemObject = null;
                try
                {
                    try
                    {
                        itemObject = OpenItem(entryIdHex, storeId);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // Only a failure to open the item gets this token, because the caller then tries the other
                        // stores. Display puts a window on the screen and can mark the mail as read, so it may not be
                        // tried again in each store.
                        capturedError = ComErrorTokens.ItemNotFound;
                        return null;
                    }

                    ComOpenResult snapshot = Snapshot(itemObject);
                    object item = itemObject!;
                    OpenedWindows.Open(() => ((dynamic)item).Display());
                    return snapshot;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>The pause before a window is asked again which folder it shows.</summary>
        private const int ExplorerFolderSettleDelayMs = 250;

        /// <summary>How often a window is asked again before it counts as showing another folder.</summary>
        private const int ExplorerFolderSettleAttempts = 6;

        /// <summary>
        /// Sends a window to a folder and returns its state once it shows that folder, or null with what it shows
        /// instead. A window that was just made can show no folder for a moment. The wait pumps messages, because the
        /// window needs them to get there: <c>Thread.Sleep</c> on this thread would stop it. Runs on the STA thread;
        /// internal for the tests.
        /// </summary>
        internal static ComExplorerState? ShowFolder(object explorer, object folder, out string? error)
        {
            string? asked = TryReadFolderEntryId(folder);
            ((dynamic)explorer).CurrentFolder = folder;
            for (int attempt = 0; ; attempt++)
            {
                ComExplorerState state = SnapshotExplorer(explorer);
                if (asked != null && string.Equals(state.CurrentFolderEntryId, asked, StringComparison.OrdinalIgnoreCase))
                {
                    error = null;
                    return state;
                }

                if (attempt == ExplorerFolderSettleAttempts)
                {
                    error = string.IsNullOrEmpty(state.CurrentFolderPath)
                        ? "Outlook does not say which folder its window shows"
                        : "Outlook's window shows '" + state.CurrentFolderPath + "'";
                    return null;
                }

                PumpedStaRunner.PumpedWait(ExplorerFolderSettleDelayMs);
            }
        }

        /// <summary>
        /// For goto_folder: shows a folder in Outlook's main window, or the store's Inbox when no folder is given, or
        /// its top folder when it has no Inbox. Opens a window when there is none. Returns the window's state once it
        /// shows the folder (<see cref="ShowFolder"/>).
        /// </summary>
        public ComExplorerState? TryGotoFolder(string? folderEntryId, string? storeEntryId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(folderEntryId) && string.IsNullOrWhiteSpace(storeEntryId))
            {
                throw new ArgumentException("A folder or a store to navigate to is required.", nameof(folderEntryId));
            }

            string? capturedError = null;
            ComExplorerState? result = _runner.Run<ComExplorerState?>(() =>
            {
                object? folder = null;
                object? explorer = null;
                try
                {
                    folder = ResolveNavigationFolder(folderEntryId, storeEntryId, out string? folderError);
                    if (folder == null)
                    {
                        capturedError = folderError;
                        return null;
                    }

                    explorer = EnsureVisibleExplorer(folder, out string? explorerError);
                    if (explorer == null)
                    {
                        capturedError = explorerError;
                        return null;
                    }

                    return ShowFolder(explorer!, folder!, out capturedError);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(explorer);
                    Release(folder);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// For show_search_results: shows a folder or store first when one is given, then runs the query in Outlook's
        /// own search box. Outlook fills the results in later, so the state returned says nothing of them. A scope that
        /// Outlook does not support comes back as an error.
        /// </summary>
        public ComExplorerState? TryShowSearchResults(
            string query,
            int olSearchScope,
            string? folderEntryId,
            string? storeEntryId,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(query))
            {
                throw new ArgumentException("Query must not be blank.", nameof(query));
            }

            string? capturedError = null;
            ComExplorerState? result = _runner.Run<ComExplorerState?>(() =>
            {
                object? folder = null;
                object? explorer = null;
                try
                {
                    if (folderEntryId != null || storeEntryId != null)
                    {
                        folder = ResolveNavigationFolder(folderEntryId, storeEntryId, out string? folderError);
                        if (folder == null)
                        {
                            capturedError = folderError;
                            return null;
                        }
                    }

                    explorer = EnsureVisibleExplorer(folder, out string? explorerError);
                    if (explorer == null)
                    {
                        capturedError = explorerError;
                        return null;
                    }

                    // Wait until the window shows the folder: a search of one folder covers the folder that is shown.
                    if (folder != null && ShowFolder(explorer!, folder, out capturedError) == null)
                    {
                        return null;
                    }

                    ((dynamic)explorer!).Search(query, olSearchScope);
                    return SnapshotExplorer(explorer!);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(explorer);
                    Release(folder);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>Ends a search in Outlook's window. For the live tests.</summary>
        public bool TryClearSearch(out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            bool result = _runner.Run(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return false;
                    }

                    ((dynamic)explorer).ClearSearch();
                    return true;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return false;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>The state of the active window; null when there is none. For the live tests.</summary>
        public ComExplorerState? TryGetActiveExplorerState(out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            ComExplorerState? result = _runner.Run<ComExplorerState?>(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return null;
                    }

                    return SnapshotExplorer(explorer);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>The open mail windows with the EntryID of what each shows. For the live tests.</summary>
        public IReadOnlyList<ComInspectorInfo> GetOpenInspectors()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                List<ComInspectorInfo> result = new List<ComInspectorInfo>();
                try
                {
                    FindInspector(_application!, (_, item) =>
                    {
                        dynamic current = item;
                        result.Add(new ComInspectorInfo(
                            TryGetString(() => (string?)current.EntryID),
                            TryGetString(() => (string?)current.Subject),
                            ComObjects.TryGetValue(() => (int)current.Class)));
                        return false;
                    });
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // Outlook gave no list of windows.
                }

                return (IReadOnlyList<ComInspectorInfo>)result;
            });
        }

        /// <summary>
        /// Hands each open mail window and its item to <paramref name="found"/> until that says yes, and returns
        /// whether it did. A window whose item does not read is passed over. Throws when Outlook gives no list of
        /// windows. Runs on the STA thread.
        /// </summary>
        private static bool FindInspector(object application, Func<object, object, bool> found)
        {
            object? inspectors = null;
            try
            {
                inspectors = ((dynamic)application).Inspectors;
                dynamic collection = (dynamic)inspectors!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? inspector = null;
                    object? item = null;
                    try
                    {
                        inspector = collection[i];
                        item = ((dynamic)inspector!).CurrentItem;
                        if (found(inspector!, item!))
                        {
                            return true;
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                    finally
                    {
                        Release(item);
                        Release(inspector);
                    }
                }

                return false;
            }
            finally
            {
                Release(inspectors);
            }
        }

        /// <summary>
        /// Closes the window that shows this item and saves nothing. For the live tests, which close only windows they
        /// opened.
        /// </summary>
        public bool TryCloseInspectorByEntryId(string entryIdHex, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            bool result = _runner.Run(() =>
            {
                try
                {
                    bool closed = FindInspector(_application!, (inspector, item) =>
                    {
                        if (!SameId(TryGetString(() => (string?)((dynamic)item).EntryID), entryIdHex))
                        {
                            return false;
                        }

                        ((dynamic)inspector).Close(1); // 1 = olDiscard
                        return true;
                    });
                    capturedError = closed ? null : "InspectorNotFound";
                    return closed;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return false;
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Whether a pane of Outlook's window shows (OlPane: 4 = navigation pane, 5 = to-do bar). For the live tests.
        /// </summary>
        public bool? TryGetExplorerPaneVisible(int pane, out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            bool? result = _runner.Run<bool?>(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return null;
                    }

                    return (bool)((dynamic)explorer).IsPaneVisible(pane);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Shows or hides a pane of Outlook's window. The live tests hide the navigation pane before a screenshot, so
        /// that no folder names of another mailbox are in it.
        /// </summary>
        public bool TrySetExplorerPaneVisible(int pane, bool visible, out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            bool result = _runner.Run(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return false;
                    }

                    ((dynamic)explorer).ShowPane(pane, visible);
                    return true;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return false;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The folder for <see cref="TryGotoFolder"/> and <see cref="TryShowSearchResults"/>: the one asked for, else
        /// the store's Inbox, else its top folder. <see cref="SpecialFolders.Resolve"/> finds the Inbox without making
        /// one. The caller releases it; null with a reason when there is none. Runs on the STA thread.
        /// </summary>
        private object? ResolveNavigationFolder(string? folderEntryId, string? storeEntryId, out string? error)
        {
            if (!string.IsNullOrEmpty(folderEntryId))
            {
                object? byId = OpenFolderByEntryId(_namespace!, folderEntryId!, storeEntryId);
                error = byId == null ? "FolderNotFound" : null;
                return byId;
            }

            error = null;
            dynamic? store = null;
            try
            {
                store = ((dynamic)_namespace!).GetStoreFromID(storeEntryId);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                store = null;
            }

            if (store == null)
            {
                error = "StoreNotFound";
                return null;
            }

            try
            {
                string? storeId = TryGetString(() => (string?)store.StoreID);
                ComSpecialFolderStore special = new ComSpecialFolderStore((object)store, _namespace!, storeId);
                if (SpecialFolders.Resolve(special, SpecialFolders.OlFolderInbox, out object? inbox, out _)
                    == DefaultFolderResolution.Resolved)
                {
                    return inbox;
                }

                // Some shared mailboxes and data files have no Inbox.
                try
                {
                    return store.GetRootFolder();
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = "RootFolderUnavailable";
                    return null;
                }
            }
            finally
            {
                Release(store);
            }
        }

        /// <summary>
        /// The top folder of the store that <paramref name="folder"/> is in; null when it does not read. Runs on the
        /// STA thread.
        /// </summary>
        private static object? TryGetStoreRootFolder(object folder)
        {
            object? store = null;
            try
            {
                store = ((dynamic)folder).Store;
                return ((dynamic)store!).GetRootFolder();
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                Release(store);
            }
        }

        /// <summary>
        /// Outlook's active main window, restored when minimized, brought to the front and onto a monitor
        /// (<see cref="OpenedWindows"/>). Without one it opens a window on <paramref name="preferredFolder"/>, or on
        /// the Inbox. The caller releases it; null with a reason when there is none. Runs on the STA thread.
        /// </summary>
        private object? EnsureVisibleExplorer(object? preferredFolder, out string? error)
        {
            error = null;
            dynamic app = _application!;
            object? explorer = null;
            try
            {
                explorer = app.ActiveExplorer();
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            // ActiveExplorer can return a pin. Showing that would make it the person's window, and closing the window
            // would then end the pin. The pin can belong to another session, in this process or in another, so both are
            // asked.
            if (explorer != null && (ComposeSurface.IsPin(explorer) || IsRecordedPin(explorer)))
            {
                Release(explorer);
                explorer = null;
            }

            if (explorer == null)
            {
                object? defaultFolder = null;
                object? explorers = null;
                try
                {
                    object? folderToShow = preferredFolder;
                    if (folderToShow == null)
                    {
                        defaultFolder = ((dynamic)_namespace!).GetDefaultFolder(6);
                        folderToShow = defaultFolder;
                    }

                    explorers = app.Explorers;
                    object collection = explorers!;
                    object target = folderToShow!;

                    // Explorers.Add on the folder that the pin shows returns the pin itself (seen with Office LTSC
                    // 2024). AddShowMeExplorer then opens the window on another folder, and it is sent to the right one
                    // below.
                    explorer = ComposeSurface.AddShowMeExplorer(
                        f => ((dynamic)collection).Add(f, 0), // 0 = olFolderDisplayNormal
                        () => ComObjects.TryCount(() => app.Explorers) ?? -1,
                        target,
                        () => TryGetStoreRootFolder(target),
                        out bool rerouted,
                        out string? addError);
                    if (explorer == null)
                    {
                        error = addError;
                        return null;
                    }

                    object opened = explorer;
                    OpenedWindows.Open(() => ((dynamic)opened).Display());
                    if (rerouted)
                    {
                        ((dynamic)explorer!).CurrentFolder = target;
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = DescribeComFailure(ex);
                    Release(explorer);
                    return null;
                }
                finally
                {
                    Release(explorers);
                    Release(defaultFolder);
                }
            }

            dynamic e = explorer!;
            OpenedWindows.Raise(() =>
            {
                ComposeSurface.ShowAgainWhereItStood(NativeWindows.WindowOf(explorer));

                try
                {
                    e.Activate();
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }
            });

            return explorer;
        }

        /// <summary>
        /// Whether this Explorer is the pin that the registry has for this Outlook. Any OutlookAI process can have made
        /// it, and <see cref="ComposeSurface.IsPin"/> knows only those of this process. After a person closed the last
        /// window, <c>ActiveExplorer()</c> has returned the hidden pin. Reads without the registry's lock, so that
        /// showing a folder never waits for it.
        /// </summary>
        private bool IsRecordedPin(object explorer)
        {
            if (!(_outlookStamp is ProcessStamp outlook))
            {
                return false;
            }

            long recorded = _registry.TryRead()?.Find(outlook)?.PinWindow ?? 0;
            return recorded != 0 && ComposeSurface.TryGetWindowHandle(explorer) == recorded;
        }

        /// <summary>The window's title, folder and state. Runs on the STA thread.</summary>
        private static ComExplorerState SnapshotExplorer(object explorerObject)
        {
            dynamic explorer = explorerObject;
            string? caption = TryGetString(() => (string?)explorer.Caption);
            int? windowState = null;
            try
            {
                windowState = (int)explorer.WindowState;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            string? folderPath = null;
            string? folderName = null;
            string? folderEntryId = null;
            object? current = null;
            try
            {
                current = explorer.CurrentFolder;
                if (current != null)
                {
                    folderPath = TryGetString(() => (string?)((dynamic)current).FolderPath);
                    folderName = TryGetString(() => (string?)((dynamic)current).Name);
                    folderEntryId = TryReadFolderEntryId(current);
                }
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }
            finally
            {
                Release(current);
            }

            return new ComExplorerState(caption, folderPath, folderName, windowState, folderEntryId);
        }

        internal static string DescribeComFailure(Exception ex) => ComObjects.DescribeFailure(ex);

        // ------------------------------------------------------------------ drafts

        /// <summary>
        /// For new_draft: makes a mail in the Drafts folder of the sending account, with the account set first, the
        /// signature Outlook or the caller chose, and the text above it. Saved, and shown to the user with
        /// <paramref name="display"/>.
        /// <para>
        /// The mail is added to that Drafts folder because <c>CreateItem</c> would save it in the Drafts of the default
        /// store.
        /// </para>
        /// </summary>
        /// <param name="savedDraftEntryId">
        /// The draft that was saved, also when this returns null after a failure. The caller needs it to discard the
        /// draft.
        /// </param>
        public ComDraftCreateResult? TryCreateNewDraft(
            string accountSmtpAddress,
            IReadOnlyList<string> toRecipients,
            string subject,
            ComDraftBody body,
            bool display,
            ComSignatureOverride? signatureOverride,
            ComDraftOptions? options,
            out string? savedDraftEntryId,
            out string? error)
        {
            EnsureNotDisposed();
            savedDraftEntryId = null;
            if (string.IsNullOrWhiteSpace(accountSmtpAddress))
            {
                throw new ArgumentException("Account SMTP address must not be blank.", nameof(accountSmtpAddress));
            }

            if (toRecipients == null)
            {
                throw new ArgumentNullException(nameof(toRecipients));
            }

            if (subject == null)
            {
                throw new ArgumentNullException(nameof(subject));
            }

            if (body == null)
            {
                throw new ArgumentNullException(nameof(body));
            }

            string? capturedError = null;
            string? capturedSavedEntryId = null;
            ComDraftCreateResult? result = _runner.Run<ComDraftCreateResult?>(() =>
            {
                // Without a pin, closing the draft's inspector can end an Outlook that has no window.
                EnsureComposeSurfacePin();
                object? account = null;
                object? deliveryStore = null;
                object? draftsFolder = null;
                object? items = null;
                object? mail = null;

                // Becomes true just before the first step that can save a draft. A failure before it can then say that
                // no draft exists.
                bool draftMayExist = false;
                try
                {
                    account = FindAccountBySmtp(accountSmtpAddress);
                    if (account == null)
                    {
                        capturedError = "AccountNotFound";
                        return null;
                    }

                    // Read now, for when the sending account does not read back from the saved draft (SnapshotDraft).
                    string? pinnedAccountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);

                    try
                    {
                        deliveryStore = ((dynamic)account).DeliveryStore;
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }

                    if (deliveryStore == null)
                    {
                        capturedError = "AccountHasNoDeliveryStore";
                        return null;
                    }

                    // Read now as well: shortly after Outlook started, the store of a saved draft can fail to read.
                    string? deliveryStoreName = TryGetString(() => (string?)((dynamic)deliveryStore!).DisplayName);
                    string? deliveryStoreId = TryGetString(() => (string?)((dynamic)deliveryStore!).StoreID);

                    // A POP3, IMAP or data-file store without a Drafts folder gets one here. That is meant: the draft
                    // goes into it.
                    try
                    {
                        draftsFolder = ((dynamic)deliveryStore).GetDefaultFolder(SpecialFolders.OlFolderDrafts);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // Nothing was saved yet, so no draft exists.
                        capturedError = ComErrorTokens.With(ComErrorTokens.DraftsFolderUnavailable, DescribeComFailure(ex));
                        return null;
                    }

                    if (draftsFolder == null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.DraftsFolderUnavailable, "no folder returned");
                        return null;
                    }

                    // Read now, for when the folder does not read back from the saved draft (SnapshotDraft).
                    string? draftsFolderName = TryGetString(() => (string?)((dynamic)draftsFolder!).Name);
                    string? draftsFolderEntryId = TryGetString(() => (string?)((dynamic)draftsFolder!).EntryID);

                    items = ((dynamic)draftsFolder!).Items;
                    mail = ((dynamic)items!).Add(0); // olMailItem
                    dynamic draft = mail!;

                    // Before anything else touches the mail. Without it Outlook uses the default account without saying
                    // so, and a string does not work here.
                    SetSendUsingAccount(mail!, account);

                    // Decided before the compose, so that a refusal leaves no draft.
                    AddIn.SignatureDecision signature = DecideSignature(signatureOverride, account, mail!, replyOrForward: false);
                    if (signature.Refusal != null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.SignatureRefused, signature.Refusal);
                        return null;
                    }

                    // The compose saves the draft first and then opens it again.
                    draftMayExist = true;
                    (bool signatureInjected, long textBefore, long textAfter, bool overrideApplied, string? overrideError, bool wordPlaced, bool surfacePromoted, ComSignatureOutcome signatureOutcome) =
                        ComposeReopened(ref mail, deliveryStoreId, body, signature, justDerived: false, ref capturedSavedEntryId, out DraftBefore before);
                    draft = mail!;
                    draft.Subject = subject;
                    List<string> unresolved = new List<string>();
                    AddRecipients(draft, toRecipients, 1, unresolved);
                    AddRecipients(draft, options?.CcRecipients ?? Array.Empty<string>(), 2, unresolved);
                    AddRecipients(draft, options?.BccRecipients ?? Array.Empty<string>(), 3, unresolved);
                    ApplyDraftOptions(draft, options);

                    // After the compose closed its inspector, because adding a file renders the mail anew and the text
                    // has to be saved by then. ReadBack names a file that Outlook refused.
                    (_, List<string> failedToAttach) = AddAttachmentsToDraft((object)draft, options?.AttachmentPaths);
                    draft.Save();

                    // Also for when a later step fails: discard_draft only discards a draft whose id the caller
                    // registered, and a failed new_draft would leave one that no tool can remove.
                    capturedSavedEntryId = TryGetString(() => (string?)draft.EntryID) ?? capturedSavedEntryId;


                    mail = RelocateToFolderIfNeeded(mail!, draftsFolder!, out bool moved, out string? initialFolder, out bool inDraftsFolder);

                    // A move gives the draft a new EntryID.
                    if (moved)
                    {
                        capturedSavedEntryId = TryGetString(() => (string?)((dynamic)mail!).EntryID) ?? capturedSavedEntryId;
                    }

                    // Read the draft back before anybody sees it. One that is not what was asked is an error.
                    capturedError = ReadBack(ref mail, capturedSavedEntryId, TryGetItemStoreId(mail!) ?? deliveryStoreId, new DraftExpectation
                    {
                        Text = CharactersOf(body),
                        Signature = wordPlaced && (signatureInjected || overrideApplied),
                        Subject = subject,
                        Recipients = before.CountsWith(
                            toRecipients.Count, options?.CcRecipients?.Count ?? 0, options?.BccRecipients?.Count ?? 0),
                        Attachments = options?.AttachmentPaths?.Count ?? 0,
                        RefusedFiles = failedToAttach,
                    });
                    if (capturedError != null)
                    {
                        return null;
                    }

                    if (display)
                    {
                        object draftToShow = mail!;
                        OpenedWindows.Open(() => ((dynamic)draftToShow).Display());
                    }

                    string? folderFallbackName = inDraftsFolder ? draftsFolderName : null;
                    string? folderFallbackId = inDraftsFolder ? draftsFolderEntryId : null;
                    ComDraftInfo info = SnapshotDraft(
                        mail!,
                        deliveryStoreName,
                        deliveryStoreId,
                        folderFallbackName,
                        folderFallbackId,
                        pinnedAccountSmtp);
                    info = ResnapshotIfRecipientsEmpty(
                        info, deliveryStoreName, deliveryStoreId, folderFallbackName, folderFallbackId, pinnedAccountSmtp);
                    return new ComDraftCreateResult(
                        info,
                        accountResolved: true,
                        signatureInjected,
                        textBefore,
                        textAfter,
                        moved,
                        initialFolder,
                        display,
                        signature.Name,
                        overrideApplied,
                        overrideError,
                        wordPlaced,
                        unresolved,
                        conversationTopicPreserved: null,
                        attachments: SnapshotAttachments(mail!),
                        composeSurfacePromoted: surfacePromoted,
                        composeSurfaceError: wordPlaced ? null : overrideError ?? ComErrorTokens.NoWordEditor,
                        signatureOutcome: signatureOutcome);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DraftFailure(draftMayExist, ex);
                    return null;
                }
                finally
                {
                    Release(mail);
                    Release(items);
                    Release(draftsFolder);
                    Release(deliveryStore);
                    Release(account);
                }
            });

            savedDraftEntryId = capturedSavedEntryId;
            error = capturedError;
            return result;
        }

        /// <summary>
        /// For reply_draft, replyall_draft and forward_draft: lets Outlook make the draft with <c>Reply()</c>,
        /// <c>ReplyAll()</c> or <c>Forward()</c>, which is what keeps it in the thread and quotes the mail. The account
        /// that delivers into the mailbox of the source mail is set before the signature goes in. The text goes above
        /// the quoted mail, and the draft is saved in the Drafts folder of that mailbox. Shown to the user with
        /// <paramref name="display"/>.
        /// </summary>
        /// <param name="savedDraftEntryId">
        /// The draft that was saved, also when this returns null after a failure. The caller needs it to discard the
        /// draft.
        /// </param>
        public ComDraftCreateResult? TryCreateDerivedDraft(
            string sourceEntryIdHex,
            string? sourceStoreId,
            ComDerivedDraftKind kind,
            IReadOnlyList<string> toRecipients,
            ComDraftBody body,
            bool display,
            ComSignatureOverride? signatureOverride,
            ComDraftOptions? options,
            out string? savedDraftEntryId,
            out string? error)
        {
            EnsureNotDisposed();
            savedDraftEntryId = null;
            if (string.IsNullOrWhiteSpace(sourceEntryIdHex))
            {
                throw new ArgumentException("Source EntryID must not be blank.", nameof(sourceEntryIdHex));
            }

            if (toRecipients == null)
            {
                throw new ArgumentNullException(nameof(toRecipients));
            }

            if (body == null)
            {
                throw new ArgumentNullException(nameof(body));
            }

            string? capturedError = null;
            string? capturedSavedEntryId = null;
            ComDraftCreateResult? result = _runner.Run<ComDraftCreateResult?>(() =>
            {
                // Without a pin, closing the draft's inspector can end an Outlook that has no window.
                EnsureComposeSurfacePin();
                object? source = null;
                object? sourceParent = null;
                object? sourceStore = null;
                object? account = null;
                object? draftsFolder = null;
                object? mail = null;

                // Becomes true just before the first step that can save a draft, as in TryCreateNewDraft.
                bool draftMayExist = false;
                try
                {
                    try
                    {
                        source = OpenItem(sourceEntryIdHex, sourceStoreId);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // Only a failure to open the source mail gets this token, because the caller then tries the
                        // other stores (MailService.CreateDerived). Nothing was made yet. After any later failure,
                        // another try would repeat what was already done.
                        capturedError = ComErrorTokens.ItemNotFound;
                        return null;
                    }

                    // The mailbox of the source mail decides the sending account and the Drafts folder.
                    string? sourceStoreIdActual = null;
                    string? sourceStoreName = null;
                    try
                    {
                        sourceParent = ((dynamic)source!).Parent;
                        if (sourceParent != null)
                        {
                            sourceStore = ((dynamic)sourceParent).Store;
                            if (sourceStore != null)
                            {
                                sourceStoreIdActual = TryGetString(() => (string?)((dynamic)sourceStore!).StoreID);
                                sourceStoreName = TryGetString(() => (string?)((dynamic)sourceStore!).DisplayName);
                            }
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }

                    // Outlook makes the reply in the hidden window it keeps. A window that had a picture in it can
                    // crash Outlook.
                    KeptComposeWindow.Renew(_application!);
                    dynamic sourceItem = source!;
                    mail = kind switch
                    {
                        ComDerivedDraftKind.Reply => sourceItem.Reply(),
                        ComDerivedDraftKind.ReplyAll => sourceItem.ReplyAll(),
                        ComDerivedDraftKind.Forward => sourceItem.Forward(),
                        _ => throw new ArgumentOutOfRangeException(nameof(kind)),
                    };
                    dynamic draft = mail!;

                    // A shared mailbox has no account that delivers into it. Outlook then chooses the account, and the
                    // answer says so.
                    bool accountResolved = false;
                    string? pinnedAccountSmtp = null;
                    if (sourceStoreIdActual != null || sourceStoreName != null)
                    {
                        account = FindAccountByDeliveryStore(sourceStoreIdActual, sourceStoreName);
                        if (account != null)
                        {
                            SetSendUsingAccount(mail!, account);
                            accountResolved = true;

                            // Read now, for when the sending account does not read back from the saved draft
                            // (SnapshotDraft).
                            pinnedAccountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                        }
                    }

                    // Decided before the compose, so that a refusal leaves no draft. In a shared mailbox it goes by the
                    // account that Outlook chose.
                    AddIn.SignatureDecision signature = DecideSignature(signatureOverride, account, mail!, replyOrForward: true);
                    if (signature.Refusal != null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.SignatureRefused, signature.Refusal);
                        return null;
                    }

                    // The compose saves the draft.
                    draftMayExist = true;
                    (bool signatureInjected, long textBefore, long textAfter, bool overrideApplied, string? overrideError, bool wordPlaced, bool surfacePromoted, ComSignatureOutcome signatureOutcome) =
                        ComposeReopened(ref mail, null, body, signature, justDerived: true, ref capturedSavedEntryId, out DraftBefore before);
                    draft = mail!;
                    List<string> unresolved = new List<string>();
                    if (kind == ComDerivedDraftKind.Forward)
                    {
                        AddRecipients(draft, toRecipients, 1, unresolved);
                    }

                    // Added to those that reply-all put there.
                    AddRecipients(draft, options?.CcRecipients ?? Array.Empty<string>(), 2, unresolved);
                    AddRecipients(draft, options?.BccRecipients ?? Array.Empty<string>(), 3, unresolved);
                    ApplyDraftOptions(draft, options);

                    // A new subject would take the draft out of its thread. MailTitle puts the topic of the source mail
                    // and the draft's own place in the thread back before the draft is saved.
                    bool? topicPreserved = null;
                    string? subjectOverride = string.IsNullOrWhiteSpace(options?.SubjectOverride) ? null : options!.SubjectOverride;
                    if (subjectOverride != null)
                    {
                        string? sourceTopic = TryGetString(() => (string?)sourceItem.ConversationTopic)
                            ?? TryGetPropertyString(sourceItem, MailTitle.ConversationTopicProperty);
                        string? childIndex = TryGetString(() => (string?)draft.ConversationIndex);
                        topicPreserved = MailTitle.Set((object)draft, subjectOverride, sourceTopic, childIndex, answers: true);
                    }

                    // After the compose closed its inspector, as in TryCreateNewDraft.
                    (_, List<string> failedToAttach) = AddAttachmentsToDraft((object)draft, options?.AttachmentPaths);
                    draft.Save();

                    // Read again, as in TryCreateNewDraft.
                    capturedSavedEntryId = TryGetString(() => (string?)draft.EntryID) ?? capturedSavedEntryId;


                    bool moved = false;
                    string? initialFolder = null;
                    bool inDraftsFolder = false;
                    string? draftsFolderName = null;
                    string? draftsFolderEntryId = null;
                    if (sourceStore != null)
                    {
                        // A POP3, IMAP or data-file store without a Drafts folder gets one here, as in
                        // TryCreateNewDraft.
                        try
                        {
                            draftsFolder = ((dynamic)sourceStore).GetDefaultFolder(SpecialFolders.OlFolderDrafts);
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                            // Some shared mailboxes have no Drafts folder. The draft then stays where Outlook saved it.
                        }
                    }

                    if (draftsFolder != null)
                    {
                        // Read now, for when the folder does not read back from the saved draft (SnapshotDraft).
                        draftsFolderName = TryGetString(() => (string?)((dynamic)draftsFolder).Name);
                        draftsFolderEntryId = TryGetString(() => (string?)((dynamic)draftsFolder).EntryID);
                        mail = RelocateToFolderIfNeeded(mail!, draftsFolder, out moved, out initialFolder, out inDraftsFolder);
                        if (moved)
                        {
                            // A move gives the draft a new EntryID.
                            capturedSavedEntryId = TryGetString(() => (string?)((dynamic)mail!).EntryID) ?? capturedSavedEntryId;
                        }
                    }

                    // Read the draft back before anybody sees it, as in TryCreateNewDraft. The quoted mail has to be
                    // there too.
                    capturedError = ReadBack(ref mail, capturedSavedEntryId, TryGetItemStoreId(mail!) ?? sourceStoreIdActual, new DraftExpectation
                    {
                        Text = CharactersOf(body),
                        Signature = wordPlaced && (signatureInjected || overrideApplied),
                        Quote = before.Everything,
                        Subject = subjectOverride ?? before.Subject,
                        Recipients = before.CountsWith(
                            kind == ComDerivedDraftKind.Forward ? toRecipients.Count : 0,
                            options?.CcRecipients?.Count ?? 0,
                            options?.BccRecipients?.Count ?? 0),
                        Attachments = options?.AttachmentPaths?.Count ?? 0,
                        RefusedFiles = failedToAttach,
                    });
                    if (capturedError != null)
                    {
                        return null;
                    }

                    if (display)
                    {
                        object draftToShow = mail!;
                        OpenedWindows.Open(() => ((dynamic)draftToShow).Display());
                    }

                    string? folderFallbackName = inDraftsFolder ? draftsFolderName : null;
                    string? folderFallbackId = inDraftsFolder ? draftsFolderEntryId : null;
                    string? smtpFallback = accountResolved ? pinnedAccountSmtp : null;
                    ComDraftInfo info = SnapshotDraft(
                        mail!,
                        sourceStoreName,
                        sourceStoreIdActual,
                        folderFallbackName,
                        folderFallbackId,
                        smtpFallback);
                    info = ResnapshotIfRecipientsEmpty(
                        info, sourceStoreName, sourceStoreIdActual, folderFallbackName, folderFallbackId, smtpFallback);
                    return new ComDraftCreateResult(
                        info,
                        accountResolved,
                        signatureInjected,
                        textBefore,
                        textAfter,
                        moved,
                        initialFolder,
                        display,
                        signature.Name,
                        overrideApplied,
                        overrideError,
                        wordPlaced,
                        unresolved,
                        topicPreserved,
                        SnapshotAttachments(mail!),
                        composeSurfacePromoted: surfacePromoted,
                        composeSurfaceError: wordPlaced ? null : overrideError ?? ComErrorTokens.NoWordEditor,
                        signatureOutcome: signatureOutcome);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DraftFailure(draftMayExist, ex);
                    return null;
                }
                finally
                {
                    Release(mail);
                    Release(draftsFolder);
                    Release(account);
                    Release(sourceStore);
                    Release(sourceParent);
                    Release(source);
                }
            });

            savedDraftEntryId = capturedSavedEntryId;
            error = capturedError;
            return result;
        }

        /// <summary>
        /// Opens a mail again and reads what is stored of it: its sending account, its folder, its recipients and its
        /// place in the thread.
        /// </summary>
        public ComDraftInfo? TryGetMailInfo(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComDraftInfo? result = _runner.Run<ComDraftInfo?>(() =>
            {
                object? itemObject = null;
                try
                {
                    try
                    {
                        itemObject = OpenItem(entryIdHex, storeId);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        // Only a failure to open the mail gets this token, because archive_mail then tries the other
                        // stores.
                        capturedError = ComErrorTokens.ItemNotFound;
                        return null;
                    }

                    return SnapshotDraft(itemObject!);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The HTML of a mail as it is stored. The live tests need it to see that the text of a draft stands above an
        /// unbroken signature.
        /// </summary>
        public string? TryGetHtmlBody(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            string? result = _runner.Run<string?>(() =>
            {
                object? itemObject = null;
                try
                {
                    itemObject = OpenItem(entryIdHex, storeId);
                    return TryGetString(() => (string?)((dynamic)itemObject!).HTMLBody);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The EntryID and the name of one of a store's default folders (6 = Inbox, 16 = Drafts). The live tests
        /// compare by the EntryID, because the names are in Outlook's language. Makes nothing: the error is
        /// <c>DefaultFolderAbsent</c> when the store has no such folder, and <c>DefaultFolderUnreadable</c> when that
        /// could not be found out.
        /// </summary>
        public ComDefaultFolderInfo? TryGetDefaultFolderInfo(string storeDisplayName, int olDefaultFolderId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            string? capturedError = null;
            ComDefaultFolderInfo? result = _runner.Run<ComDefaultFolderInfo?>(() =>
            {
                dynamic? store = FindStore(storeDisplayName, null, out capturedError);
                if (store == null)
                {
                    return null;
                }

                object? folder = null;
                try
                {
                    string? storeId = TryGetString(() => (string?)store.StoreID);
                    ComSpecialFolderStore special = new ComSpecialFolderStore((object)store, _namespace!, storeId);
                    DefaultFolderResolution resolution = SpecialFolders.Resolve(special, olDefaultFolderId, out folder, out _);
                    if (resolution != DefaultFolderResolution.Resolved)
                    {
                        capturedError = resolution == DefaultFolderResolution.Absent
                            ? "DefaultFolderAbsent"
                            : "DefaultFolderUnreadable";
                        return null;
                    }

                    dynamic f = folder!;
                    return new ComDefaultFolderInfo((string)f.EntryID, (string)f.Name);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(folder);
                    Release(store);
                }
            });

            error = capturedError;
            return result;
        }

        // ------------------------------------------------------------ move + archive

        /// <summary>
        /// A folder's path within its store, from <c>Folder.FolderPath</c>: <c>\\Store name\A\B</c> gives <c>A/B</c>,
        /// and the top folder an empty text. <c>FolderPath</c> writes the characters <c>%</c>, <c>\</c> and <c>/</c> in
        /// a name as <c>%25</c>, <c>%5C</c> and <c>%2F</c>, and this undoes that, so that a folder called <c>a/b</c>
        /// reads the same here as in list_folders.
        /// </summary>
        public static string ToStoreRelativeFolderPath(string? folderPath, string? storeDisplayName)
        {
            if (string.IsNullOrEmpty(folderPath))
            {
                return string.Empty;
            }

            string path = folderPath!;
            if (path.StartsWith("\\\\", StringComparison.Ordinal))
            {
                path = path.Substring(2);
                bool stripped = false;
                if (!string.IsNullOrEmpty(storeDisplayName)
                    && path.StartsWith(storeDisplayName!, StringComparison.OrdinalIgnoreCase))
                {
                    string remainder = path.Substring(storeDisplayName!.Length);

                    // Only a whole first part: one store's name can be the start of another's.
                    if (remainder.Length == 0 || remainder[0] == '\\')
                    {
                        path = remainder;
                        stripped = true;
                    }
                }

                if (!stripped)
                {
                    // Not the name of this store: take the first part off all the same.
                    int firstSeparator = path.IndexOf('\\');
                    path = firstSeparator < 0 ? string.Empty : path.Substring(firstSeparator);
                }
            }

            string relative = path.TrimStart('\\');
            if (relative.IndexOf('%') < 0)
            {
                return relative.Replace('\\', '/');
            }

            string[] names = relative.Split('\\');
            for (int i = 0; i < names.Length; i++)
            {
                names[i] = UnescapeFolderPathName(names[i]);
            }

            return string.Join("/", names);
        }

        /// <summary>
        /// One name from a <c>Folder.FolderPath</c> as the folder has it. Only <c>%25</c>, <c>%5C</c> and <c>%2F</c>
        /// are undone, because Outlook writes no other character that way.
        /// </summary>
        public static string UnescapeFolderPathName(string? name)
        {
            if (string.IsNullOrEmpty(name) || name!.IndexOf('%') < 0)
            {
                return name ?? string.Empty;
            }

            StringBuilder unescaped = new StringBuilder(name.Length);
            for (int i = 0; i < name.Length; i++)
            {
                if (name[i] == '%' && i + 2 < name.Length)
                {
                    string code = name.Substring(i + 1, 2);
                    char? decoded = string.Equals(code, "25", StringComparison.Ordinal) ? '%'
                        : string.Equals(code, "5C", StringComparison.OrdinalIgnoreCase) ? '\\'
                        : string.Equals(code, "2F", StringComparison.OrdinalIgnoreCase) ? '/'
                        : (char?)null;
                    if (decoded.HasValue)
                    {
                        _ = unescaped.Append(decoded.Value);
                        i += 2;
                        continue;
                    }
                }

                _ = unescaped.Append(name[i]);
            }

            return unescaped.ToString();
        }

        /// <summary>
        /// Finds the folder to which Outlook's own Archive button sends mail, without making it, and checks that it is
        /// a mail folder of this store and not another default folder. It is found by what the mailbox says and never
        /// by its name, which depends on the language. The error is <c>NoDesignatedArchiveFolder</c> when the store has
        /// none. See <see cref="ArchiveFolderResolution.ResolveReadOnly"/>.
        /// </summary>
        public ComArchiveFolderInfo? TryResolveArchiveFolder(string storeDisplayName, out string? error)
        {
            return ResolveArchiveFolderCore(storeDisplayName, null, allowCreate: false, out _, out error);
        }

        /// <summary>
        /// The same for archive_mail, which may let Outlook make the folder, because the caller asked to move mail into
        /// it. <paramref name="createdFolderPath"/> names a folder that this call made, also when the folder was then
        /// refused. See <see cref="ArchiveFolderResolution.ResolveForMove"/>.
        /// </summary>
        public ComArchiveFolderInfo? TryResolveOrCreateArchiveFolder(
            string storeDisplayName,
            string? storeEntryId,
            out string? createdFolderPath,
            out string? error)
        {
            return ResolveArchiveFolderCore(storeDisplayName, storeEntryId, allowCreate: true, out createdFolderPath, out error);
        }

        private ComArchiveFolderInfo? ResolveArchiveFolderCore(
            string storeDisplayName,
            string? storeEntryId,
            bool allowCreate,
            out string? createdFolderPath,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            string? capturedError = null;
            string? capturedCreated = null;
            ComArchiveFolderInfo? result = _runner.Run<ComArchiveFolderInfo?>(() =>
            {
                dynamic? store = FindStore(storeDisplayName, storeEntryId, out capturedError);
                if (store == null)
                {
                    return null;
                }

                try
                {
                    string storeId = (string)store.StoreID;
                    ComSpecialFolderStore special = new ComSpecialFolderStore((object)store, _namespace!, storeId);
                    ArchiveFolderAnswer answer = allowCreate
                        ? ArchiveFolderResolution.ResolveForMove(special, storeId)
                        : ArchiveFolderResolution.ResolveReadOnly(special, storeId);

                    if (answer.Created)
                    {
                        capturedCreated = ToStoreRelativeFolderPath(answer.FolderPath, storeDisplayName);
                    }

                    if (answer.Error != null)
                    {
                        capturedError = answer.Error;
                        return null;
                    }

                    if (answer.EntryId == null || answer.Name == null)
                    {
                        capturedError = "ArchiveFolderVerificationFailed:probe";
                        return null;
                    }

                    return new ComArchiveFolderInfo(
                        storeDisplayName,
                        storeId,
                        answer.EntryId,
                        answer.Name,
                        ToStoreRelativeFolderPath(answer.FolderPath, storeDisplayName),
                        answer.Via ?? ArchiveFolderResolution.ViaOutlookDefaultFolder);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(store);
                }
            });

            createdFolderPath = capturedCreated;
            error = capturedError;
            return result;
        }

        /// <summary>
        /// Moves one mail into another folder of its own store. Refused with a token: a target in another store
        /// (<c>CrossStoreTarget:&lt;store&gt;</c>), the top folder (<c>TargetIsStoreRoot</c>), Deleted Items and what
        /// is below it (that would be deleting), the Outbox, a folder that is not for mail, and the folder the mail is
        /// in. Makes no folder.
        /// <para>
        /// A move gives the mail a new EntryID. The result has the old and the new one, and the folder it came from, so
        /// that the move can be undone.
        /// </para>
        /// </summary>
        public ComMoveItemResult? TryMoveItemToFolder(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            out string? error,
            bool anyClass = false)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            if (string.IsNullOrWhiteSpace(targetFolderEntryId))
            {
                throw new ArgumentException("Target folder entry id must not be blank.", nameof(targetFolderEntryId));
            }

            string? capturedError = null;
            ComMoveItemResult? result = _runner.Run<ComMoveItemResult?>(() =>
            {
                dynamic ns = _namespace!;
                object? item = null;
                object? parent = null;
                object? itemStore = null;
                object? targetFolder = null;
                object? targetStore = null;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out item, anyClass);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    MoveOrigin origin = ReadMoveOrigin(item!, out parent, out itemStore);
                    dynamic ownStore = itemStore!;

                    targetFolder = OpenFolderByEntryId(ns, targetFolderEntryId, origin.StoreId);
                    if (targetFolder == null)
                    {
                        capturedError = "TargetFolderNotFound";
                        return null;
                    }

                    object openedTarget = targetFolder;
                    targetStore = ((dynamic)openedTarget).Store;
                    object targetStoreObject = targetStore!;
                    string? targetStoreId = TryGetString(() => (string?)((dynamic)targetStoreObject).StoreID);
                    if (!string.Equals(targetStoreId, origin.StoreId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "CrossStoreTarget:" + origin.StoreName;
                        return null;
                    }

                    TryReadRootFolder(itemStore!, out _, out string? rootEntryId);
                    if (rootEntryId != null
                        && string.Equals(TryReadFolderEntryId(openedTarget), rootEntryId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "TargetIsStoreRoot";
                        return null;
                    }

                    string? guardError = VerifyMoveTarget(ownStore, (object)ns, openedTarget, origin.FolderEntryId);
                    if (guardError != null)
                    {
                        capturedError = guardError;
                        return null;
                    }

                    return ExecuteMove((object)ns, ref item, openedTarget, entryIdHex, origin, out capturedError);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = FailureOfChange(started: false, ex);
                    return null;
                }
                finally
                {
                    Release(targetStore);
                    Release(targetFolder);
                    Release(itemStore);
                    Release(parent);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>Reads one folder by its entry id, and whether a mail may be moved into it. Makes nothing.</summary>
        public ComFolderDetail? TryDescribeFolder(string folderEntryId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(folderEntryId))
            {
                throw new ArgumentException("Folder entry id must not be blank.", nameof(folderEntryId));
            }

            string? capturedError = null;
            ComFolderDetail? result = _runner.Run<ComFolderDetail?>(() =>
            {
                object? folder = OpenFolderByEntryId(_namespace!, folderEntryId, null);
                if (folder == null)
                {
                    capturedError = "FolderNotFound";
                    return null;
                }

                try
                {
                    ComFolderDetail? described = DescribeFolderObject(_namespace!, folder, out string? describeError);
                    capturedError = describeError;
                    return described;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(folder);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// For create_folder: makes one folder directly below another, for mail below a mail folder and for contacts
        /// below a contacts folder (<see cref="ChildFolderType"/>). A <c>/</c> in <paramref name="name"/> is part of
        /// the name.
        /// <para>
        /// Everything is checked before anything is made: that the parent opens, that it may be a parent (the same
        /// refusals as for a move), and that it has no subfolder of this name, which Outlook compares without regard to
        /// capitals. When the subfolders did not all read, the name may be taken, and that is refused too.
        /// <see cref="AddChildFolder"/> has the tokens, and says what it means when <c>Folders.Add</c> fails.
        /// </para>
        /// </summary>
        public ComFolderDetail? TryCreateFolder(string parentFolderEntryId, string name, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(parentFolderEntryId))
            {
                throw new ArgumentException("Parent folder entry id must not be blank.", nameof(parentFolderEntryId));
            }

            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException("Folder name must not be blank.", nameof(name));
            }

            string? capturedError = null;
            ComFolderDetail? result = _runner.Run<ComFolderDetail?>(() =>
            {
                object session = _namespace!;
                object? parent = null;
                object? store = null;
                object? children = null;
                object? created = null;
                try
                {
                    parent = OpenFolderByEntryId(_namespace!, parentFolderEntryId, null);
                    if (parent == null)
                    {
                        capturedError = "ParentFolderNotFound";
                        return null;
                    }

                    object parentFolder = parent;

                    // A cached Exchange store opens an id that no folder has as an empty object (DescribeFolderObject).
                    if (FolderHasRecordKey(parentFolder) == false)
                    {
                        capturedError = "ParentFolderNotFound";
                        return null;
                    }

                    string parentEntryId = TryReadFolderEntryId(parentFolder) ?? parentFolderEntryId;
                    int? itemType = ComObjects.TryGetValue(() => (int)((dynamic)parentFolder).DefaultItemType);
                    int? childType = ChildFolderType(parentFolder, itemType);
                    store = ((dynamic)parentFolder).Store;
                    string? refusal = TargetRefusal(store!, session, parentFolder, parentEntryId, childType.HasValue);
                    if (refusal != null)
                    {
                        capturedError = refusal;
                        return null;
                    }

                    children = ((dynamic)parentFolder).Folders;
                    (object? made, string? madeAnyway, string? addError) = AddChildFolder(children!, name, childType!.Value);
                    if (addError != null)
                    {
                        capturedError = addError;
                        return null;
                    }

                    // From here on the folder exists, and every failure has to say so.
                    capturedError = "CreatedUnreadable:" + madeAnyway;
                    created = made;
                    if (created == null)
                    {
                        // Folders.Add failed and the folder is there all the same. There was none of this name just
                        // before, so this call made it.
                        created = OpenFolderByEntryId(_namespace!, madeAnyway!, null);
                        if (created == null)
                        {
                            return null;
                        }
                    }

                    capturedError = "CreatedUnreadable:" + (TryReadFolderEntryId(created!) ?? madeAnyway);
                    ComFolderDetail? described = DescribeFolderObject(session, created!, out _);
                    if (described != null)
                    {
                        capturedError = null;
                    }

                    return described;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // AddChildFolder reports its own failures, so this one came before it, or after it and is reported
                    // above.
                    capturedError ??= FailureOfChange(started: false, ex);
                    return null;
                }
                finally
                {
                    Release(created);
                    Release(children);
                    Release(store);
                    Release(parent);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>The type for a mail folder in <c>Folders.Add</c> (<c>olFolderInbox</c>).</summary>
        internal const int OlFolderMailType = 6;

        /// <summary>The type for a contacts folder in <c>Folders.Add</c> (<c>olFolderContacts</c>).</summary>
        internal const int OlFolderContactsType = 10;

        /// <summary>
        /// The type of the folders that create_folder makes below this one: mail below a mail folder, contacts below a
        /// contacts folder that is not one of Outlook's hidden ones, and null for any other, below which it makes none.
        /// Runs on the STA thread.
        /// </summary>
        internal static int? ChildFolderType(object parentFolder, int? defaultItemType)
        {
            switch (defaultItemType)
            {
                case 0:
                    return OlFolderMailType;
                case 2:
                    FolderFacts parent = ReadFolderFacts(parentFolder);
                    return parent.IsContactsFolder && !parent.Hidden ? OlFolderContactsType : (int?)null;
                default:
                    return null;
            }
        }

        /// <summary>
        /// Opens a folder by its entry id. Without a store's id, <c>GetFolderFromID</c> opens the folders of data
        /// files, but a shared mailbox needs its own store's id, so each store's is tried last. The caller releases the
        /// folder; null when nothing opens it. Makes nothing. Runs on the STA thread.
        /// </summary>
        private static object? OpenFolderByEntryId(dynamic ns, string folderEntryId, string? storeEntryIdHint)
        {
            if (!string.IsNullOrEmpty(storeEntryIdHint))
            {
                try
                {
                    return ns.GetFolderFromID(folderEntryId, storeEntryIdHint);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
            }

            try
            {
                return ns.GetFolderFromID(folderEntryId);
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }

            object? stores = null;
            try
            {
                stores = ns.Stores;

                foreach (StoreSlot slot in StoreWalker.Walk(stores!))
                {
                    if (!slot.Opened)
                    {
                        continue;
                    }

                    object probe = slot.Store!;
                    string? storeId = TryGetString(() => (string?)((dynamic)probe).StoreID);
                    if (string.IsNullOrEmpty(storeId)
                        || string.Equals(storeId, storeEntryIdHint, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    try
                    {
                        return ns.GetFolderFromID(folderEntryId, storeId);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(stores);
            }

            return null;
        }

        /// <summary>
        /// What the tools say of a folder: its names from the top folder down, its store, its counts, and whether mail
        /// may be moved into it. Null with an <paramref name="error"/> when its entry id does not read, or when no such
        /// folder exists. Runs on the STA thread.
        /// </summary>
        private static ComFolderDetail? DescribeFolderObject(object session, object folderObject, out string? error)
        {
            error = null;
            string? entryId = TryReadFolderEntryId(folderObject);
            if (entryId == null)
            {
                error = "FolderUnreadable";
                return null;
            }

            // A cached Exchange store does not refuse an id that no folder has. It gives an empty object with that id,
            // without a name or a parent, which would pass for the top folder, and a search in it would cover the whole
            // mailbox. Every real folder has a record key, and this object has none.
            if (FolderHasRecordKey(folderObject) == false)
            {
                error = "FolderNotFound";
                return null;
            }

            string name = TryGetString(() => (string?)((dynamic)folderObject).Name) ?? string.Empty;
            int? defaultItemType = ComObjects.TryGetValue(() => (int)((dynamic)folderObject).DefaultItemType);

            long? itemCount = TryGetPropertyLong(folderObject, "http://schemas.microsoft.com/mapi/proptag/0x36020003");
            long? unread = TryGetPropertyLong(folderObject, "http://schemas.microsoft.com/mapi/proptag/0x36030003");

            object? store = null;
            try
            {
                store = ((dynamic)folderObject).Store;
                object storeObject = store!;
                string storeName = TryGetString(() => (string?)((dynamic)storeObject).DisplayName) ?? string.Empty;
                string? storeEntryId = TryGetString(() => (string?)((dynamic)storeObject).StoreID);
                TryReadRootFolder(storeObject, out _, out string? rootEntryId);
                (List<string> segments, bool complete, bool shared) = ReadPathSegments(
                    folderObject, entryId, rootEntryId, checkSiblings: true);
                bool isRoot = rootEntryId != null && string.Equals(entryId, rootEntryId, StringComparison.OrdinalIgnoreCase);
                string? refused = TargetRefusal(storeObject, session, folderObject, entryId, defaultItemType == 0);
                return new ComFolderDetail(
                    entryId, name, segments, storeName, storeEntryId, rootEntryId, defaultItemType, itemCount, unread, isRoot,
                    refused, complete, shared,
                    HoldsMailToSend(new ComSpecialFolderStore(storeObject, session, storeEntryId), folderObject, entryId, typeRead: defaultItemType != null, refused));
            }
            finally
            {
                Release(store);
            }
        }

        /// <summary>
        /// Whether a folder is the Outbox, or Drafts or below it; null when that cannot be told.
        /// <paramref name="refusedAsTarget"/> is what <see cref="TargetRefusal"/> said of it. That has looked for the
        /// Outbox already, unless the folder is not for mail or, by <paramref name="typeRead"/>, its type did not read.
        /// Runs on the STA thread.
        /// </summary>
        private static bool? HoldsMailToSend(ISpecialFolderStore special, object folderObject, string entryId, bool typeRead, string? refusedAsTarget)
        {
            if (refusedAsTarget == SpecialFolderGuards.TargetIsOutbox)
            {
                return true;
            }

            switch (SpecialFolderGuards.DraftsFolderRefusal(
                special, draftsEntryId => SpecialFolderGuards.IsOrIsUnder(special, folderObject, entryId, draftsEntryId)))
            {
                case null:
                    return true;
                case SpecialFolderGuards.NotInDraftsFolder when typeRead && refusedAsTarget != SpecialFolderGuards.TargetGuardUnreadable:
                    return false;
                default:
                    return null;
            }
        }

        /// <summary>PR_RECORD_KEY, which every folder has.</summary>
        private const string RecordKeySchema = "http://schemas.microsoft.com/mapi/proptag/0x0FF90102";

        /// <summary>
        /// Whether the folder that Outlook opened exists: false for the empty object that a cached Exchange store gives
        /// for an id no folder has, and null when the property did not read, which tells nothing. Runs on the STA
        /// thread.
        /// </summary>
        private static bool? FolderHasRecordKey(object folderObject)
        {
            PropertyRead key = ComSpecialFolderStore.ReadProperty(folderObject, RecordKeySchema);
            return key.Status == PropertyReadStatus.Failed ? (bool?)null : key.Value != null;
        }

        /// <summary>
        /// The names from a store's top folder down to this folder, without the top folder. They are read by going up
        /// through <c>Parent</c>, because <c>FolderPath</c> writes some characters in a name as codes. It ends at the
        /// folder <paramref name="rootEntryId"/>, or, when that is not known, where the parent has no entry id.
        /// Complete is false when it did not get there: a parent did not answer, or the folder is more than
        /// <see cref="FolderWalkDepthGuard"/> deep. Runs on the STA thread.
        /// </summary>
        /// <param name="checkSiblings">
        /// Whether Shared has to say that a folder on the way has a sibling of the same name.
        /// </param>
        private static (List<string> Segments, bool Complete, bool Shared) ReadPathSegments(
            object folderObject, string folderEntryId, string? rootEntryId, bool checkSiblings = false)
        {
            List<string> names = new List<string>();
            bool shared = false;
            object? above = null;
            try
            {
                object current = folderObject;
                string? currentEntryId = folderEntryId;
                for (int depth = 0; depth <= FolderWalkDepthGuard; depth++)
                {
                    if (rootEntryId != null && string.Equals(currentEntryId, rootEntryId, StringComparison.OrdinalIgnoreCase))
                    {
                        names.Reverse();
                        return (names, true, shared);
                    }

                    object here = current;
                    string? name = TryGetString(() => (string?)((dynamic)here).Name);
                    object? up = null;
                    try
                    {
                        up = ((dynamic)here).Parent;
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        up = null;
                    }

                    string? upEntryId = up == null ? null : TryReadFolderEntryId(up);
                    if (upEntryId == null)
                    {
                        // Above the top folder stands the session, which has no entry id. When the top folder is known
                        // and did not match, the walk stopped short.
                        Release(up);
                        names.Reverse();
                        return (names, rootEntryId == null, shared);
                    }

                    // Two folders of one name side by side have the same address in the index, so a search in one
                    // covers both.
                    if (checkSiblings && !shared && name != null)
                    {
                        shared = HasSameNamedSibling(up!, name, currentEntryId!);
                    }

                    names.Add(name ?? string.Empty);
                    Release(above);
                    above = up;
                    current = up!;
                    currentEntryId = upEntryId;
                }

                names.Reverse();
                return (names, false, shared);
            }
            finally
            {
                Release(above);
            }
        }

        /// <summary>
        /// Whether <paramref name="parentObject"/> has another subfolder than <paramref name="ownEntryId"/> that is
        /// called <paramref name="name"/>, without regard to capitals. False when the subfolders do not read. Runs on
        /// the STA thread.
        /// </summary>
        private static bool HasSameNamedSibling(object parentObject, string name, string ownEntryId)
        {
            object? children = null;
            try
            {
                children = ((dynamic)parentObject).Folders;
                dynamic all = children!;
                int count = all.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? child = null;
                    try
                    {
                        child = all[i];
                        object probe = child!;
                        string? childName = TryGetString(() => (string?)((dynamic)probe).Name);
                        if (string.Equals(childName, name, StringComparison.OrdinalIgnoreCase)
                            && !string.Equals(TryReadFolderEntryId(probe), ownEntryId, StringComparison.OrdinalIgnoreCase))
                        {
                            return true;
                        }
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                    }
                    finally
                    {
                        Release(child);
                    }
                }

                return false;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return false;
            }
            finally
            {
                Release(children);
            }
        }

        /// <summary>
        /// What a search for one name among a folder's subfolders found (<see cref="FindChildFolder"/>).
        /// </summary>
        internal enum ChildFolderLookupKind
        {
            /// <summary>Every subfolder was read, and none has the name.</summary>
            Absent,

            /// <summary>A subfolder has the name. Its entry id comes with it when that read.</summary>
            Found,

            /// <summary>None that was read has the name, but not all were read, so there may be one.</summary>
            Unreadable,
        }

        /// <summary>
        /// Looks for a subfolder by its name, compared as Outlook does when it refuses a second one: the whole name,
        /// without regard to capitals. It reads every name, because <c>Folders[name]</c> gives the wrong folder for a
        /// name with a <c>/</c> in it. When nothing was found and something did not read, the result is
        /// <see cref="ChildFolderLookupKind.Unreadable"/> with what did not read. Runs on the STA thread.
        /// </summary>
        /// <param name="folderCollection">The folder's <c>Folders</c>.</param>
        internal static (ChildFolderLookupKind Kind, string? EntryId, string? Unreadable) FindChildFolder(object folderCollection, string name)
        {
            dynamic children = folderCollection;
            int count;
            try
            {
                count = children.Count;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return (ChildFolderLookupKind.Unreadable, null, "the number of its folders: " + DescribeComFailure(ex));
            }

            string? unreadable = null;
            for (int i = 1; i <= count; i++)
            {
                object? child = null;
                try
                {
                    child = children[i];
                    object probe = child!;
                    string? childName = (string?)((dynamic)probe).Name;
                    if (childName == null)
                    {
                        unreadable ??= "the name of its folder " + i.ToString(CultureInfo.InvariantCulture) + " of " + count.ToString(CultureInfo.InvariantCulture);
                        continue;
                    }

                    if (string.Equals(childName, name, StringComparison.OrdinalIgnoreCase))
                    {
                        return (ChildFolderLookupKind.Found, TryReadFolderEntryId(probe), null);
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    unreadable ??= "its folder " + i.ToString(CultureInfo.InvariantCulture) + " of " + count.ToString(CultureInfo.InvariantCulture)
                        + ": " + DescribeComFailure(ex);
                }
                finally
                {
                    Release(child);
                }
            }

            return unreadable == null
                ? (ChildFolderLookupKind.Absent, null, null)
                : (ChildFolderLookupKind.Unreadable, null, unreadable);
        }

        /// <summary>
        /// Makes a subfolder when the name is free, and otherwise returns a token that says why not. The caller
        /// releases the folder. Runs on the STA thread.
        /// <para>
        /// Nothing is made when a subfolder has the name (<c>FolderExists:</c> and its entry id), or when not all of
        /// them read (<c>SiblingsUnreadable:</c>). In the second case the name may be taken, and a folder found after a
        /// failed <c>Folders.Add</c> could be an old one.
        /// </para>
        /// <para>
        /// When <c>Folders.Add</c> fails, the subfolders are read again. None of this name: <c>CreateFailed:</c>. One
        /// of this name: this call made it, because there was none before, and its entry id is returned, or
        /// <c>CreatedUnreadable:</c> when that does not read. Not all read: <c>CreateUnconfirmed:</c>, because nobody
        /// can tell.
        /// </para>
        /// </summary>
        /// <param name="children">The <c>Folders</c> of the folder to make it in. A test passes a stand-in.</param>
        /// <param name="type">
        /// What the folder is for: <see cref="OlFolderMailType"/> or <see cref="OlFolderContactsType"/>.
        /// </param>
        internal static (object? Created, string? MadeAnywayEntryId, string? Error) AddChildFolder(object children, string name, int type = OlFolderMailType)
        {
            (ChildFolderLookupKind before, string? existingEntryId, string? unreadable) = FindChildFolder(children, name);
            if (before == ChildFolderLookupKind.Found)
            {
                return (null, null, "FolderExists:" + (existingEntryId ?? string.Empty));
            }

            if (before == ChildFolderLookupKind.Unreadable)
            {
                return (null, null, "SiblingsUnreadable:" + unreadable);
            }

            try
            {
                object? created = ((dynamic)children).Add(name, type);
                return (created, null, null);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                string failure = DescribeComFailure(ex);
                (ChildFolderLookupKind after, string? madeEntryId, _) = FindChildFolder(children, name);
                switch (after)
                {
                    case ChildFolderLookupKind.Absent:
                        return (null, null, "CreateFailed:" + failure);
                    case ChildFolderLookupKind.Found when madeEntryId != null:
                        return (null, madeEntryId, null);
                    case ChildFolderLookupKind.Found:
                        return (null, null, "CreatedUnreadable:");
                    default:
                        return (null, null, "CreateUnconfirmed:" + failure);
                }
            }
        }

        /// <summary>
        /// Moves one mail into a folder that the caller has checked already; archive_mail does so with the folder from
        /// <see cref="TryResolveOrCreateArchiveFolder"/>. Refused when the mail is in another store than
        /// <paramref name="targetStoreId"/>, or is in that folder already. The result is as for
        /// <see cref="TryMoveItemToFolder"/>.
        /// </summary>
        public ComMoveItemResult? TryMoveItemToFolderId(
            string entryIdHex,
            string? storeId,
            string targetFolderEntryId,
            string targetStoreId,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            if (string.IsNullOrWhiteSpace(targetFolderEntryId) || string.IsNullOrWhiteSpace(targetStoreId))
            {
                throw new ArgumentException("Target folder identity must not be blank.", nameof(targetFolderEntryId));
            }

            string? capturedError = null;
            ComMoveItemResult? result = _runner.Run<ComMoveItemResult?>(() =>
            {
                dynamic ns = _namespace!;
                object? item = null;
                object? parent = null;
                object? itemStore = null;
                object? targetFolder = null;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out item);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    MoveOrigin origin = ReadMoveOrigin(item!, out parent, out itemStore);
                    if (!string.Equals(origin.StoreId, targetStoreId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "CrossStoreTarget:" + origin.StoreName;
                        return null;
                    }

                    if (string.Equals(origin.FolderEntryId, targetFolderEntryId, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "AlreadyInTargetFolder";
                        return null;
                    }

                    try
                    {
                        targetFolder = ns.GetFolderFromID(targetFolderEntryId, targetStoreId);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        capturedError = "TargetFolderNotFound";
                        return null;
                    }

                    return ExecuteMove((object)ns, ref item, targetFolder!, entryIdHex, origin, out capturedError);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = FailureOfChange(started: false, ex);
                    return null;
                }
                finally
                {
                    Release(targetFolder);
                    Release(itemStore);
                    Release(parent);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Why a mail may not be moved into this folder, or null: it is there already, or <see cref="TargetRefusal"/>
        /// refuses it. Runs on the STA thread.
        /// </summary>
        private static string? VerifyMoveTarget(dynamic store, object session, object targetFolderObject, string sourceParentEntryId)
        {
            dynamic target = targetFolderObject;
            string targetEntryId = (string)target.EntryID;
            if (string.Equals(targetEntryId, sourceParentEntryId, StringComparison.OrdinalIgnoreCase))
            {
                return "AlreadyInTargetFolder";
            }

            int? itemType = null;
            try
            {
                itemType = (int)target.DefaultItemType;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            return TargetRefusal((object)store, session, targetFolderObject, targetEntryId, itemType == 0);
        }

        /// <summary>
        /// Why no mail may go into this folder, and no folder be made below it, or null. Refused are a folder of
        /// another kind, also when its kind did not read, and the Outbox, Deleted Items and everything below it,
        /// because moving mail there is deleting it. Both are looked up without making them. A lookup or a parent
        /// folder that does not read refuses too (<see cref="SpecialFolderGuards.MoveTargetRefusal"/>). Runs on the STA
        /// thread.
        /// </summary>
        private static string? TargetRefusal(object storeObject, object session, object targetFolderObject, string targetEntryId, bool rightKind)
        {
            if (!rightKind)
            {
                return "TargetNotAMailFolder";
            }

            string? storeId = TryGetString(() => (string?)((dynamic)storeObject).StoreID);
            ComSpecialFolderStore special = new ComSpecialFolderStore(storeObject, session, storeId);

            // A folder below Deleted Items counts as Deleted Items.
            return SpecialFolderGuards.MoveTargetRefusal(
                special,
                targetEntryId,
                deletedItemsEntryId => SpecialFolderGuards.IsOrIsUnder(special, targetFolderObject, targetEntryId, deletedItemsEntryId));
        }

        private static string? TryReadFolderEntryId(object folder) => TryGetString(() => (string?)((dynamic)folder).EntryID);

        /// <summary>
        /// Moves the item and returns what is known of it afterwards, with its new EntryID. When the move itself fails,
        /// <see cref="FindAfterFailedMove"/> looks where the item is now; it is not moved a second time. A failure
        /// before the move goes to the caller, for whom nothing was moved then. Runs on the STA thread; internal so
        /// that a test can pass a stand-in.
        /// </summary>
        internal static ComMoveItemResult? ExecuteMove(
            object session, ref object? item, object targetFolderObject, string oldEntryId, MoveOrigin origin, out string? error)
        {
            error = null;
            dynamic mail = item!;
            dynamic target = targetFolderObject;
            string toFolderPath = ToStoreRelativeFolderPath((string?)target.FolderPath, origin.StoreName);
            string? toFolderEntryId = TryReadFolderEntryId(targetFolderObject);
            string? newEntryId;
            object? moved = null;
            try
            {
                moved = mail.Move(target);
                newEntryId = (string)((dynamic)moved!).EntryID;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                // Outlook can go on showing an item that is still held as it was before the move.
                Release(item);
                item = null;
                newEntryId = FindAfterFailedMove(session, oldEntryId, origin.StoreId, origin.FolderEntryId, toFolderEntryId, ex, out error);
                if (newEntryId == null)
                {
                    return null;
                }
            }
            finally
            {
                Release(moved);
            }

            return new ComMoveItemResult(
                oldEntryId,
                newEntryId,
                origin.StoreName,
                ToStoreRelativeFolderPath(origin.FolderPath, origin.StoreName),
                toFolderPath,
                Array.Empty<string>(),
                origin.FolderEntryId,
                toFolderEntryId);
        }

        /// <summary>
        /// Where a mail or a contact is after Outlook reported that moving it failed. When it is in the target folder
        /// it was moved all the same, and this returns its EntryID. Otherwise null, with
        /// <see cref="ComErrorTokens.NotMoved"/> in <paramref name="error"/> when it is still in its old folder, or the
        /// bare failure when it was found in neither: an item that was moved does not open by its old EntryID, so
        /// nobody can tell. Runs on the STA thread.
        /// </summary>
        private static string? FindAfterFailedMove(
            object session, string oldEntryId, string? storeId, string? fromFolderEntryId, string? toFolderEntryId, Exception failure, out string? error)
        {
            error = DescribeComFailure(failure);
            object? found = null;
            object? folder = null;
            try
            {
                found = OpenItem(session, oldEntryId, storeId);
                folder = ((dynamic)found).Parent;
                string? now = (string?)((dynamic)folder!).EntryID;
                if (SameId(now, fromFolderEntryId))
                {
                    error = ComErrorTokens.With(ComErrorTokens.NotMoved, error);
                }
                else if (SameId(now, toFolderEntryId))
                {
                    string newEntryId = (string)((dynamic)found).EntryID;
                    error = null;
                    return newEntryId;
                }
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                // It was not found. The failure of the move stands.
            }
            finally
            {
                Release(folder);
                Release(found);
            }

            return null;
        }

        /// <summary>
        /// When a person has this draft open in a window, saves what they changed there, so that a send shows and sends
        /// the draft as it is in the window. Returns whether anything was saved.
        /// </summary>
        public bool TrySaveOpenDraft(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            bool saved = _runner.Run(() =>
            {
                object? item = null;
                object? inWindow = null;
                try
                {
                    item = OpenItem(entryIdHex, storeId);
                    bool savedNow = false;
                    if (IsMailItem(item!) && !ReadsSentOrSubmitted(item!))
                    {
                        capturedError = SaveItsWindow(entryIdHex, storeId, ref item, out inWindow, out savedNow);
                    }

                    return savedNow;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return false;
                }
                finally
                {
                    Release(inWindow);
                    Release(item);
                }
            });

            error = capturedError;
            return saved;
        }

        /// <summary>
        /// Saves the window that shows <paramref name="item"/> when it holds something unsaved. <paramref name="item"/>
        /// is then opened again, because it still has the mail as it was before. Returns why Outlook did not save it,
        /// or null.
        /// </summary>
        /// <param name="inWindow">
        /// The mail in that window, which the caller releases; null when no window shows it.
        /// </param>
        private string? SaveItsWindow(string entryIdHex, string? storeId, ref object? item, out object? inWindow, out bool saved)
        {
            saved = false;
            inWindow = OpenDraftWindow.MailIn(_application!, item!, out _, out object? mainWindow);
            Release(mainWindow);
            if (inWindow == null || !OpenDraftWindow.HoldsUnsaved(item!, inWindow))
            {
                return null;
            }

            string? error = OpenDraftWindow.Save(inWindow);
            if (error != null)
            {
                return error;
            }

            Release(item);
            item = null;
            item = OpenItem(entryIdHex, storeId);
            saved = true;
            return null;
        }

        /// <summary>
        /// What the send tool needs to know of a draft: what it shows, whether it was sent already, and the account
        /// that delivers into its mailbox. Changes nothing.
        /// </summary>
        public ComSendableDraftState? TryGetSendableDraftState(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComSendableDraftState? result = _runner.Run<ComSendableDraftState?>(() =>
            {
                object? item = null;
                object? account = null;
                try
                {
                    // Only a failure to open the draft gives ItemNotFound, because the caller then tries the other
                    // stores. What goes wrong later is about a draft that was found.
                    capturedError = OpenMailItem(entryIdHex, storeId, out item);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    ComDraftInfo info = SnapshotDraft(item!);
                    bool isSent = ReadsSentOrSubmitted(item!);

                    string? accountSmtp = null;
                    if (info.StoreId != null || info.StoreDisplayName != null)
                    {
                        account = FindAccountByDeliveryStore(info.StoreId, info.StoreDisplayName);
                        if (account != null)
                        {
                            accountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                        }
                    }

                    return ReadSendable(item!, info, isSent, accountSmtp, !isSent && IsInDeletedItems(item!, _namespace!));
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(account);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Reads what a send shows and what its content hash covers, and which parts Outlook did not give
        /// (<see cref="ComSendableDraftState.UnreadPart"/>). The preview and the send itself both use it.
        /// </summary>
        internal static ComSendableDraftState ReadSendable(
            object item, ComDraftInfo info, bool isSent, string? accountSmtp, bool inDeletedItems = false)
        {
            // Read here and not taken from SnapshotDraft, which gives a subject that did not read as none. The preview
            // shows the text and the hash covers the HTML, so when one of them did not read, the text counts as unread.
            bool subjectRead = ComObjects.TryRead(() => (string?)((dynamic)item).Subject, out string? subject);
            bool textRead = ComObjects.TryRead(() => (string?)((dynamic)item).Body, out string? body)
                & ComObjects.TryRead(() => (string?)((dynamic)item).HTMLBody, out string? html);
            IReadOnlyList<ComAttachmentInfo> attachments = SnapshotAttachments(item, out bool attachmentsComplete);
            return new ComSendableDraftState(
                info.EntryId,
                info.StoreId,
                info.StoreDisplayName,
                info.ParentFolderName,
                subject,
                isSent,
                body,
                accountSmtp,
                info.Recipients,
                attachments,
                SendContentHash.DigestHtml(html),
                info.RecipientsComplete,
                attachmentsComplete,
                subjectRead,
                textRead,
                inDeletedItems);
        }

        /// <summary>
        /// Why an approved send may not go ahead, from the draft as it reads just before <c>Send()</c>, or null. A
        /// draft that did not read whole is stopped before the hashes are compared: two reads that miss the same
        /// recipient give the same hash, and the mail would still go to that recipient. The hash covers the attachments
        /// and the HTML too.
        /// </summary>
        internal static string? WhatStopsTheSend(ComSendableDraftState now, string expectedContentHash, string? sentOnBehalfOfName)
        {
            string? unread = now.UnreadPart();
            if (unread != null)
            {
                return DraftNotReadWholePrefix + unread;
            }

            string currentHash = SendContentHash.Compute(
                now.Subject, now.Recipients, now.BodyText, sentOnBehalfOfName, now.Attachments, now.BodyHtmlDigest);
            return string.Equals(currentHash, expectedContentHash, StringComparison.Ordinal) ? null : "ContentChangedSinceToken";
        }

        /// <summary>The error when Outlook did not give the whole draft. The part it did not give follows.</summary>
        public const string DraftNotReadWholePrefix = "DraftNotReadWhole:";

        /// <summary>
        /// The name to write in the draft's <c>SentOnBehalfOfName</c>, and to report as the one sent for; null for
        /// none. A name is written as the caller spelled it. <c>SentOnBehalfOfName</c> has an effect only with Exchange
        /// and a right to that mailbox, which no live test has, so a test without Outlook holds this.
        /// </summary>
        internal static string? OnBehalfOfToApply(string? requested)
        {
            return string.IsNullOrWhiteSpace(requested) ? null : requested;
        }

        /// <summary>
        /// Sends a draft that the user approved. It all happens in one piece on the STA thread, so that no other call
        /// of this session comes in between. Before the send it saves the window the user has the draft open in, checks
        /// that the draft was not sent, and compares its content with <paramref name="expectedContentHash"/>.
        /// <para>
        /// The sending account is the one that delivers into the draft's own mailbox, never one from the caller. It is
        /// set and then read back, because Outlook sends from the default account when setting it failed.
        /// </para>
        /// <para>
        /// Every refusal comes before the send. When <c>Send()</c> itself fails, the error starts with
        /// <see cref="SendCallFailedDraftUnsentPrefix"/> when the draft still reads as unsent, and with
        /// <see cref="SendCallFailedPrefix"/> when nobody can tell.
        /// </para>
        /// </summary>
        public ComSendResult? TrySendDraft(
            string entryIdHex,
            string? storeId,
            string expectedContentHash,
            string? sentOnBehalfOfName,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            if (string.IsNullOrWhiteSpace(expectedContentHash))
            {
                throw new ArgumentException("Expected content hash must not be blank.", nameof(expectedContentHash));
            }

            string? capturedError = null;
            ComSendResult? result = _runner.Run<ComSendResult?>(() =>
            {
                object? item = null;
                object? inWindow = null;
                object? account = null;
                try
                {
                    item = OpenItem(entryIdHex, storeId);

                    if (!IsMailItem(item!))
                    {
                        capturedError = "NotAMailItem";
                        return null;
                    }

                    if (ReadsSentOrSubmitted(item!))
                    {
                        capturedError = "AlreadySent";
                        return null;
                    }

                    // What the user typed in the draft's window after approving it counts: the hash then differs, and
                    // the send stops.
                    string? notSaved = SaveItsWindow(entryIdHex, storeId, ref item, out inWindow, out _);
                    if (notSaved != null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.OpenWindowNotSaved, notSaved);
                        return null;
                    }

                    // Read again just before the send.
                    ComDraftInfo info = SnapshotDraft(item!);
                    ComSendableDraftState now = ReadSendable(item!, info, isSent: false, accountSmtp: null);
                    capturedError = WhatStopsTheSend(now, expectedContentHash, sentOnBehalfOfName);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    account = FindAccountByDeliveryStore(info.StoreId, info.StoreDisplayName);
                    if (account == null)
                    {
                        capturedError = "NoSendingAccountForStore";
                        return null;
                    }

                    string? accountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                    if (string.IsNullOrWhiteSpace(accountSmtp))
                    {
                        capturedError = "NoSendingAccountForStore";
                        return null;
                    }

                    // Send the mail of the window itself. Sending another object of it would leave the window open with
                    // a draft that was sent, and saving that window would put the draft back.
                    object toSend = inWindow ?? item!;

                    // Read it back: when it did not take, the default account would send.
                    SetSendUsingAccount(toSend, account);
                    string? readback = null;
                    object? pinned = null;
                    try
                    {
                        pinned = ((dynamic)toSend).SendUsingAccount;
                        if (pinned != null)
                        {
                            readback = TryGetString(() => (string?)((dynamic)pinned!).SmtpAddress);
                        }
                    }
                    finally
                    {
                        Release(pinned);
                    }

                    if (!string.Equals(readback, accountSmtp, StringComparison.OrdinalIgnoreCase))
                    {
                        capturedError = "SendIdentityVerificationFailed";
                        return null;
                    }

                    // Only now that the account is right: a refusal above may not leave this name on the user's draft.
                    string? onBehalfOf = OnBehalfOfToApply(sentOnBehalfOfName);
                    if (onBehalfOf != null)
                    {
                        ((dynamic)toSend).SentOnBehalfOfName = onBehalfOf;
                    }

                    // Made before the send, because the draft can no longer be read after it.
                    ComSendResult sendResult = new ComSendResult(
                        info.EntryId,
                        info.StoreDisplayName,
                        accountSmtp!,
                        onBehalfOf,
                        now.Subject,
                        now.Recipients);

                    try
                    {
                        ((dynamic)toSend).Send();
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // When the draft still reads as unsent, Outlook did not hand it on, and the caller can say so.
                        capturedError = (ReadsSentOrSubmitted(toSend) ? SendCallFailedPrefix : SendCallFailedDraftUnsentPrefix)
                            + DescribeComFailure(ex);
                        return null;
                    }

                    return sendResult;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(account);
                    Release(inWindow);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The start of the error when <c>Send()</c> failed and the draft reads as sent, or does not read.
        /// </summary>
        public const string SendCallFailedPrefix = "SendCallFailed:";

        /// <summary>The start of the error when <c>Send()</c> failed and the draft still reads as unsent.</summary>
        public const string SendCallFailedDraftUnsentPrefix = "SendCallFailedDraftUnsent:";

        /// <summary>
        /// Whether an item was sent (<c>Sent</c>, also true for a mail that was received) or handed on for sending and
        /// usually waiting in the Outbox (<c>Submitted</c>). One that does not read counts as sent, because a mail may
        /// not be sent twice.
        /// </summary>
        private static bool ReadsSentOrSubmitted(object item)
        {
            try
            {
                dynamic mail = item;
                return (bool)mail.Sent || (bool)mail.Submitted;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return true;
            }
        }

        // ------------------------------------------------------------------ update / discard drafts

        /// <summary>
        /// For update_draft: changes an unsent draft where it is. A new text replaces the old one and leaves the
        /// signature and the quoted mail as they are. A list of recipients replaces the list of that kind. A new
        /// subject keeps the draft in its thread. Only a mail that was not sent and is in a Drafts folder is changed.
        /// <para>
        /// When Word's editor cannot be had, the update is refused and the draft stays as it was. The creators then put
        /// the text into the HTML at the top, but here that would leave the old text below the new one.
        /// </para>
        /// <para>
        /// The process can be ended between any two steps, when a call takes too long. No <c>finally</c> runs then, and
        /// the draft is left half changed. So that the same call can be made again, <paramref name="resume"/> holds
        /// what the draft had before the first try. Attachments are brought to the state asked for and not added once
        /// more (<see cref="DraftAttachmentPlan"/>), and the place in the thread comes from that record, because the
        /// first try can have changed it in the draft already. It does not matter whether Outlook kept what the first
        /// try did.
        /// </para>
        /// </summary>
        public ComDraftUpdateResult? TryUpdateDraft(
            string entryIdHex,
            string? storeId,
            ComDraftBody? body,
            string? subject,
            IReadOnlyList<string>? toRecipients,
            IReadOnlyList<string>? ccRecipients,
            IReadOnlyList<string>? bccRecipients,
            int? importance,
            bool? requestReadReceipt,
            ComSignatureOverride? signatureOverride,
            IReadOnlyList<string> attachmentsToAdd,
            IReadOnlyList<string> attachmentsToRemove,
            ComDraftUpdateResume? resume,
            bool display,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComDraftUpdateResult? result = _runner.Run<ComDraftUpdateResult?>(() =>
            {
                // Without a pin, closing the draft's inspector can end an Outlook that has no window.
                EnsureComposeSurfacePin();
                dynamic ns = _namespace!;
                object? item = null;
                object? fresh = null;
                object? mainWindow = null;
                try
                {
                    try
                    {
                        item = OpenItem(entryIdHex, storeId);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // Only a failure to open the draft gets this token, because the caller then tries the other
                        // stores.
                        capturedError = ComErrorTokens.ItemNotFound;
                        return null;
                    }

                    capturedError = CheckEditableDraft(item!, (object)ns);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    // A draft that the user has open, in a window of its own or in the reading pane, is changed through
                    // the mail in that window, and the window stays open.
                    object? inWindow = OpenDraftWindow.MailIn(_application!, item!, out IntPtr openWindow, out mainWindow);
                    if (inWindow != null)
                    {
                        Release(item);
                        item = inWindow;
                    }

                    List<string> changed = new List<string>();
                    List<string> unresolved = new List<string>();

                    if (openWindow == IntPtr.Zero && (body != null || signatureOverride != null))
                    {
                        LoadWordUnseen(ref item, entryIdHex, storeId);
                    }

                    // For the read-back at the end.
                    DraftBefore before = DraftBefore.Read(item!);
                    DraftExpectation expected = new DraftExpectation();
                    DraftAsOpened? opened = null;
                    bool bodyReplaced = false;
                    bool wordPlaced = false;
                    bool overrideApplied = false;
                    DraftWriteReport objects = DraftWriteReport.Nothing;

                    // The order matters for a draft that is saved already. Its inspector edits an object of its own, so
                    // saving the one held here afterwards would write the old text back over the new one. Changing and
                    // saving the properties first does not work either: right after a save a new inspector has no Word
                    // editor. So the text goes in first on a draft that was just opened, the inspector saves and
                    // closes, and the other changes are made on the draft opened once more.
                    //
                    // Pictures are counted before and after, so that the answer can say that one got lost. Word drops a
                    // picture that is linked to a file and not embedded.
                    int imagesBefore = 0;
                    bool countImages = body != null || signatureOverride != null;
                    if (countImages)
                    {
                        imagesBefore = OutlookAI.Core.Text.HtmlBodyComposer.CountInlineImages(
                            TryGetString(() => (string?)((dynamic)item!).HTMLBody));
                    }

                    // Decided before the editor is touched, so that a refusal leaves the draft as it was.
                    AddIn.SignatureDecision? signature = null;
                    ComSignatureOverride? toInsert = null;
                    ComSignatureOutcome? signatureOutcome = null;
                    if (signatureOverride != null)
                    {
                        signature = DecideSignatureForDraft(item!, signatureOverride);
                        if (signature.Refusal != null)
                        {
                            capturedError = ComErrorTokens.With(ComErrorTokens.SignatureRefused, signature.Refusal);
                            return null;
                        }

                        toInsert = signature.FilePath != null ? new ComSignatureOverride(signature.Name!, signature.FilePath) : null;
                    }

                    if (body != null || signatureOverride != null)
                    {
                        (bool ok, string? composeError) = ReviseHeldDocument(
                            item!, body, toInsert, measureSignatureInjection: false, out _, out _, signatureIsAccountDefault: false, out _,
                            removeSignature: signature?.RemoveExisting == true, out bool signatureRemoved, out _, EditorGate(), justDerived: false,
                            before, mainWindow, out opened, out bool saveStarted, out objects);
                        if (!ok)
                        {
                            capturedError = RevisionFailure(saveStarted, composeError ?? "BodyReplaceFailed");
                            return null;
                        }

                        wordPlaced = true;
                        bodyReplaced = body is { LeavesText: false };
                        overrideApplied = toInsert != null;
                        if (bodyReplaced)
                        {
                            changed.Add("body");
                        }

                        if (objects.Removed.Count > 0)
                        {
                            changed.Add("objectsRemoved");
                        }

                        if (toInsert != null || signatureRemoved)
                        {
                            changed.Add("signature");
                        }

                        if (signature != null)
                        {
                            signatureOutcome = ComSignatureOutcome.From(
                                signature, toInsert?.Name, signature.RemoveExisting ? signatureRemoved : (bool?)null);
                        }

                        // Without a new text the old one has to be there still, without a new signature the old one,
                        // and the quoted mail always.
                        expected = DraftExpectation.OfAnUpdate(
                            bodyReplaced ? CharactersOf(body!) : null, toInsert != null, signature?.RemoveExisting == true, before, opened!,
                            objects);
                    }

                    // Opened again after the inspector saved, so that this object has the new text. The mail in an open
                    // window has it already.
                    if (inWindow != null)
                    {
                        fresh = item;
                        item = null;
                    }
                    else
                    {
                        fresh = OpenItem(entryIdHex, storeId);
                    }

                    dynamic draft = fresh!;
                    if (inWindow != null || opened?.OnScreen == true)
                    {
                        if (!wordPlaced)
                        {
                            // A name typed in the window's To line becomes a recipient when the mail is saved.
                            draft.Save();
                        }

                        before.TakeHeadOf(fresh!);
                    }

                    // Add first, then remove. When the process is ended in between, the draft then has a file twice,
                    // which the user can see and undo. The other way round it would have lost one. Outlook adds at the
                    // end, so the files that were there before have the lowest positions, and those are the ones the
                    // plan removes.
                    //
                    // The names are read only when the call is about attachments, because that is a call to Outlook for
                    // each file.
                    IReadOnlyList<string> namesNow = attachmentsToAdd.Count == 0 && attachmentsToRemove.Count == 0
                        ? Array.Empty<string>()
                        : AttachmentFileNames((object)draft) ?? Array.Empty<string>();
                    DraftAttachmentWork plan = DraftAttachmentPlan.BuildForAttempt(
                        resume, namesNow, attachmentsToAdd, attachmentsToRemove);

                    // Files that got lost with the change of the text. Not counted when a picture was meant to go.
                    int lost = toInsert == null && signature?.RemoveExisting != true && objects.Removed.Count == 0 && objects.ShapesRemoved == 0
                        ? before.FilesLostIn(AttachmentFileNames(fresh!))
                        : 0;
                    (List<string> added, List<string> failedToAttach, List<string> removed) = ApplyAttachments((object)draft, plan);
                    expected.Attachments = Math.Max(added.Count, lost + (AttachmentFileNames(fresh!)?.Count ?? 0));

                    // What an earlier, interrupted try did already is reported as done, because the caller asked for an
                    // end state.
                    added.AddRange(plan.AlreadyAttached);
                    removed.AddRange(plan.AlreadyRemoved);
                    if (removed.Count > 0)
                    {
                        changed.Add("attachmentsRemoved");
                    }

                    if (added.Count > 0)
                    {
                        changed.Add("attachmentsAdded");
                    }

                    // A kind of recipient the caller did not name stays as it is.
                    if (toRecipients != null)
                    {
                        ReplaceRecipients(draft, 1, toRecipients, unresolved);
                        changed.Add("to");
                    }

                    if (ccRecipients != null)
                    {
                        ReplaceRecipients(draft, 2, ccRecipients, unresolved);
                        changed.Add("cc");
                    }

                    if (bccRecipients != null)
                    {
                        ReplaceRecipients(draft, 3, bccRecipients, unresolved);
                        changed.Add("bcc");
                    }

                    // A reply or a forward stays in its thread. A new mail keeps nothing of its earlier subject
                    // (MailTitle).
                    bool? topicPreserved = null;
                    if (subject != null)
                    {
                        // Setting a subject gives the draft a new place in the thread. An interrupted try can have done
                        // that already, so the record of before it is what counts.
                        string? currentTopic = ComDraftUpdateResume.ThreadTopicFor(
                            resume,
                            TryGetString(() => (string?)draft.ConversationTopic)
                                ?? TryGetPropertyString(draft, MailTitle.ConversationTopicProperty));
                        string? currentIndex = ComDraftUpdateResume.ThreadIndexFor(
                            resume, TryGetString(() => (string?)draft.ConversationIndex));

                        topicPreserved = MailTitle.Set((object)draft, subject, currentTopic, currentIndex);
                        changed.Add("subject");
                    }

                    if (importance != null)
                    {
                        try
                        {
                            draft.Importance = importance.Value;
                            changed.Add("importance");
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                    }

                    if (requestReadReceipt != null)
                    {
                        try
                        {
                            draft.ReadReceiptRequested = requestReadReceipt.Value;
                            changed.Add("requestReadReceipt");
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                    }

                    draft.Save();

                    expected.Subject = subject ?? before.Subject;
                    expected.Recipients = before.CountsReplacing(toRecipients?.Count, ccRecipients?.Count, bccRecipients?.Count);
                    capturedError = ReadBack(ref fresh, entryIdHex, storeId, expected);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    bool displayed = false;
                    if (display)
                    {
                        object draftToShow = fresh!;
                        try
                        {
                            if (openWindow == IntPtr.Zero)
                            {
                                displayed = OpenedWindows.Open(() => ((dynamic)draftToShow).Display());
                            }
                            else
                            {
                                ComposeSurface.ShowAgainWhereItStood(openWindow);

                                // Display would take a reply out of the reading pane into a window of its own.
                                object? main = mainWindow;
                                if (main == null)
                                {
                                    OpenedWindows.Raise(() => ((dynamic)draftToShow).Display());
                                }
                                else
                                {
                                    OpenedWindows.Raise(() => ((dynamic)main).Activate());
                                }
                            }
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                    }

                    // A window the user had open shows the draft, also when it was not brought to the front.
                    displayed |= openWindow != IntPtr.Zero && NativeWindows.IsWindowVisible(openWindow);

                    int imagesDropped = 0;
                    if (countImages)
                    {
                        int imagesAfter = OutlookAI.Core.Text.HtmlBodyComposer.CountInlineImages(
                            TryGetString(() => (string?)((dynamic)fresh!).HTMLBody));

                        // A picture that was meant to go was not lost.
                        imagesDropped = Math.Max(0, imagesBefore - imagesAfter - objects.ShapesRemoved);
                    }

                    ComDraftInfo info = SnapshotDraft(fresh!);
                    return new ComDraftUpdateResult(
                        info,
                        changed,
                        unresolved,
                        SnapshotAttachments(fresh!),
                        added,
                        removed,
                        failedToAttach,
                        bodyReplaced,
                        wordPlaced,
                        displayed,
                        signatureOverride?.Name,
                        overrideApplied,
                        null,
                        topicPreserved,
                        imagesDropped,
                        signatureOutcome,
                        body == null ? null : objects);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(fresh);
                    Release(item);
                    Release(mainWindow);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// For discard_draft, the only code that deletes a mail: moves an unsent draft to Deleted Items, as the Delete
        /// key in Outlook does. Nothing is destroyed: <c>PermanentlyDelete</c> is never called and Deleted Items never
        /// emptied. The caller has checked that this server made or changed the draft (<c>ServerDraftRegistry</c>).
        /// This checks again that it is a mail, unsent and in a Drafts folder. The result has the draft's new EntryID
        /// when it was found, so that the discard can be undone.
        /// </summary>
        public ComDraftDiscardResult? TryDiscardDraft(
            string entryIdHex,
            string? storeId,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComDraftDiscardResult? result = _runner.Run<ComDraftDiscardResult?>(() =>
            {
                dynamic ns = _namespace!;
                object? item = null;
                object? inWindow = null;
                object? parent = null;
                object? parentStore = null;

                // Becomes true just before the delete. A failure before it can then say that the draft was not deleted.
                bool deleteStarted = false;
                try
                {
                    try
                    {
                        item = OpenItem(entryIdHex, storeId);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // Only a failure to open the draft gets this token, because the caller then tries the other
                        // stores.
                        capturedError = ComErrorTokens.ItemNotFound;
                        return null;
                    }

                    capturedError = CheckEditableDraft(item!, (object)ns);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    // The user is writing in it. What they typed since the last save would be lost, because Deleted
                    // Items gets the saved draft.
                    inWindow = OpenDraftWindow.MailIn(_application!, item!, out IntPtr window, out object? mainWindow);
                    bool ownWindow = inWindow != null && mainWindow == null;
                    Release(mainWindow);
                    if (inWindow != null && OpenDraftWindow.HoldsUnsaved(item!, inWindow))
                    {
                        capturedError = ComErrorTokens.OpenWithUnsavedChanges;
                        return null;
                    }

                    ComDraftInfo info = SnapshotDraft(item!);

                    // Read before the delete: after it, the draft's folder is Deleted Items.
                    string? deletedItemsName = null;
                    string? deletedItemsEntryId = null;
                    bool exchangeStore = true; // when it does not read, it counts as Exchange
                    parent = ((dynamic)item!).Parent;
                    if (parent != null)
                    {
                        parentStore = ((dynamic)parent!).Store;
                        if (parentStore != null)
                        {
                            try
                            {
                                exchangeStore = SpecialFolders.IsExchangeStore((int)((dynamic)parentStore!).ExchangeStoreType);
                            }
                            catch (Exception ex) when (IsComCallFailure(ex))
                            {
                            }

                            object? deleted = null;
                            try
                            {
                                // A POP3, IMAP or data-file store without Deleted Items gets it here. That is meant:
                                // the draft goes into it.
                                deleted = ((dynamic)parentStore!).GetDefaultFolder(SpecialFolders.OlFolderDeletedItems);
                                if (deleted != null)
                                {
                                    deletedItemsName = TryGetString(() => (string?)((dynamic)deleted!).Name);
                                    deletedItemsEntryId = TryGetString(() => (string?)((dynamic)deleted!).EntryID);
                                }
                            }
                            catch (Exception ex) when (IsComCallFailure(ex))
                            {
                                // The draft is deleted all the same. Only its new EntryID stays unknown.
                            }
                            finally
                            {
                                Release(deleted);
                            }
                        }
                    }

                    // Delete, and never PermanentlyDelete. The mail of the draft's own window is the one to delete, so
                    // that no window stays open with a draft that is gone.
                    object toDelete = inWindow ?? item!;
                    deleteStarted = true;
                    ((dynamic)toDelete).Delete();

                    string? newEntryId = deletedItemsEntryId == null
                        ? null
                        : TryFindDiscardedCopy(deletedItemsEntryId, info.Subject, info.EntryId, exchangeStore);
                    if (ownWindow && NativeWindows.IsWindowVisible(window))
                    {
                        CloseDiscarding(inWindow!);
                    }

                    return new ComDraftDiscardResult(
                        info.EntryId,
                        newEntryId,
                        info.StoreDisplayName,
                        info.ParentFolderName,
                        deletedItemsName,
                        info.Subject,
                        info.ParentFolderEntryId);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = FailureOfChange(deleteStarted, ex);
                    return null;
                }
                finally
                {
                    Release(parentStore);
                    Release(parent);
                    Release(inWindow);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Closes the window of a draft that was discarded and that held nothing unsaved. One that does not close stays
        /// open.
        /// </summary>
        private static void CloseDiscarding(object mail)
        {
            try
            {
                ((dynamic)mail).Close(1); // olDiscard
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }
        }

        /// <summary>
        /// The error of a draft tool that failed somewhere. Before anything could be saved it is
        /// <see cref="ComErrorTokens.DraftNotStarted"/>, so that the caller can say that no draft exists. Internal for
        /// the tests.
        /// </summary>
        internal static string DraftFailure(bool draftMayExist, Exception failure)
        {
            return draftMayExist
                ? DescribeComFailure(failure)
                : ComErrorTokens.With(ComErrorTokens.DraftNotStarted, DescribeComFailure(failure));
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

        /// <summary>
        /// Why update_draft and discard_draft may not touch this item, or null: it is no mail, it was sent, or it is
        /// not in a Drafts folder.
        /// </summary>
        private static string? CheckEditableDraft(object itemObject, object session)
        {
            if (!IsMailItem(itemObject))
            {
                return "NotAMailItem";
            }

            bool isSent = true; // one that does not read counts as sent
            try
            {
                isSent = (bool)((dynamic)itemObject).Sent;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            if (isSent)
            {
                return "AlreadySent";
            }

            return CheckInDraftsFolder(itemObject, session);
        }

        /// <summary>
        /// Null when the item is in its store's Drafts folder or below it, and otherwise why not. Folders are compared
        /// by EntryID, because the name depends on the language, and Drafts is looked up without making it
        /// (<see cref="SpecialFolderGuards.DraftsFolderRefusal"/>). A folder that does not read has an error of its
        /// own, which does not claim that the item is somewhere else.
        /// </summary>
        private static string? CheckInDraftsFolder(object itemObject, object session)
        {
            return AskOfItemFolder<string?>(
                itemObject, session, (store, isOrIsUnder) => SpecialFolderGuards.DraftsFolderRefusal(store, isOrIsUnder),
                noFolder: SpecialFolderGuards.ItemFolderUnreadable, unreadable: SpecialFolderGuards.DraftsFolderUnreadable);
        }

        /// <summary>
        /// Whether the item is in its store's Deleted Items or below it
        /// (<see cref="SpecialFolderGuards.IsInDeletedItems"/>).
        /// </summary>
        private static bool IsInDeletedItems(object itemObject, object session)
        {
            return AskOfItemFolder(itemObject, session, SpecialFolderGuards.IsInDeletedItems, noFolder: false, unreadable: false);
        }

        /// <summary>
        /// Asks <paramref name="question"/> of the store an item is in. The question also gets a function that says
        /// whether the item's folder or one above it has a given EntryID, or null when that did not read.
        /// </summary>
        /// <param name="noFolder">The answer when the item has no folder.</param>
        /// <param name="unreadable">The answer when its folder or store did not read.</param>
        private static T AskOfItemFolder<T>(
            object itemObject, object session, Func<ISpecialFolderStore, Func<string, bool?>, T> question, T noFolder, T unreadable)
        {
            object? folder = null;
            object? store = null;
            try
            {
                folder = ((dynamic)itemObject).Parent;
                if (folder == null)
                {
                    return noFolder;
                }

                store = ((dynamic)folder!).Store;
                if (store == null)
                {
                    return unreadable;
                }

                object storeObject = store;
                object itemFolder = folder;
                string? storeId = TryGetString(() => (string?)((dynamic)storeObject).StoreID);
                ComSpecialFolderStore special = new ComSpecialFolderStore(storeObject, session, storeId);
                return question(special, entryId => SpecialFolderGuards.IsOrIsUnder(special, itemFolder, null, entryId));
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return unreadable;
            }
            finally
            {
                Release(store);
                Release(folder);
            }
        }

        /// <summary>
        /// The error of update_draft after <see cref="ReviseHeldDocument"/> failed. Before the save began it is marked
        /// <see cref="ComErrorTokens.RevisionNotSaved"/>, unless the error itself already says that the draft is
        /// unchanged.
        /// </summary>
        internal static string RevisionFailure(bool saveStarted, string error)
        {
            bool saysSoItself = error == "SignatureFileMissing" || error == "NoInspector" || error == ComErrorTokens.EditNotKept
                || ComErrorTokens.TryRead(error, ComErrorTokens.NoWordEditor, out _)
                || ComErrorTokens.TryRead(error, ComErrorTokens.ActivateFailed, out _)
                || ComErrorTokens.TryRead(error, ComErrorTokens.PartNotInEditor, out _);

            // Without the editor's own mail nothing can have been saved.
            bool saved = saveStarted && !error.StartsWith("NoCurrentItem", StringComparison.Ordinal);
            return saved || saysSoItself ? error : ComErrorTokens.With(ComErrorTokens.RevisionNotSaved, error);
        }

        /// <summary>
        /// Writes a text and a signature in a draft through Word's editor. Every draft goes through here: update_draft
        /// calls it, and the creators through <see cref="ComposeReopened"/>. In order: get the one inspector and its
        /// editor, mark a quoted mail and a signature that Outlook left unmarked, refuse an update when the editor does
        /// not show where one of them is (<see cref="DraftBefore.NotShownIn"/>), write, save, and read the draft again
        /// to see whether the edit was kept (<see cref="DraftEdit.WasKept"/>).
        /// <para>
        /// When anything fails before the save, the inspector is closed without saving, so that no half-written text
        /// reaches the draft. That does not hold when the process is ended meanwhile, because no <c>finally</c> runs
        /// then.
        /// </para>
        /// <para>
        /// A window that the user has the draft open in is never closed. The edit is one step there, which the user's
        /// Ctrl+Z takes back, and which is taken back here after a failure, because what the user typed since the last
        /// save is nowhere else. The same goes for a reply in the reading pane of <paramref name="mainWindow"/>, which
        /// has no inspector (<see cref="OpenDraftWindow.InReadingPane"/>).
        /// </para>
        /// </summary>
        /// <param name="justDerived">
        /// Whether this is a reply or forward that Outlook has just made, in which nobody has written anything yet.
        /// </param>
        private (bool Ok, string? Error) ReviseHeldDocument(
            object draftObject,
            ComDraftBody? body,
            ComSignatureOverride? signatureOverride,
            bool measureSignatureInjection,
            out long textBeforeTouch,
            out long textAfterTouch,
            bool signatureIsAccountDefault,
            out bool accountDefaultApplied,
            bool removeSignature,
            out bool signatureRemoved,
            out bool promotedWindowless,
            DraftEditorGate editorGate,
            bool justDerived,
            DraftBefore? stored,
            object? mainWindow,
            out DraftAsOpened? opened,
            out bool saveStarted,
            out DraftWriteReport objects)
        {
            saveStarted = false;
            objects = DraftWriteReport.Nothing;
            textBeforeTouch = 0;
            textAfterTouch = 0;
            accountDefaultApplied = false;
            signatureRemoved = false;
            promotedWindowless = false;
            opened = null;
            dynamic draft = draftObject;
            object? inspector = null;
            object? document = null;
            string? error = null;
            bool flushed = false;
            bool openOnScreen = false;
            bool saving = false;
            string? storedBefore = null;
            string wordBefore = string.Empty;
            string wordAfter = string.Empty;
            DraftEditorRoute route = DraftEditorRoute.Promote;
            try
            {
                if (signatureOverride != null && !File.Exists(signatureOverride.FilePath))
                {
                    if (!signatureIsAccountDefault)
                    {
                        return (false, "SignatureFileMissing");
                    }

                    // The account's default signature has no file any more, so there is none, as in Outlook itself.
                    signatureOverride = null;
                }

                // Ask for the inspector once and hold it. Each GetInspector makes another hidden inspector, and a
                // second one after the first was released has made an Outlook without a window hang for good.
                //
                // This is the moment at which Outlook could put in the account's default signature itself, which the
                // length of the text before and after tells. It has done that only in an inspector on the object a
                // creator returned, which is never opened (ComposeReopened).
                if (measureSignatureInjection)
                {
                    textBeforeTouch = CountNonWhitespaceText(TryGetString(() => (string?)draft.HTMLBody) ?? string.Empty);
                }

                // To see at the end whether the edit was kept.
                storedBefore = (string?)draft.Body;

                try
                {
                    inspector = mainWindow == null ? draft.GetInspector : OpenDraftWindow.InReadingPane(mainWindow);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }

                if (inspector == null)
                {
                    return (false, "NoInspector");
                }

                // Only an update can find a window of the user: nobody has seen a draft that is still being made.
                openOnScreen = mainWindow != null || (stored != null && NativeWindows.IsWindowVisible(NativeWindows.WindowOf(inspector)));

                if (measureSignatureInjection)
                {
                    textAfterTouch = CountNonWhitespaceText(TryGetString(() => (string?)draft.HTMLBody) ?? string.Empty);
                }

                if (signatureIsAccountDefault && textAfterTouch > textBeforeTouch)
                {
                    // Outlook put in the default signature itself, so it is not added a second time.
                    signatureOverride = null;
                }

                // The editor comes by one of two routes (ComposeSurface.ObtainWordEditor). Direct: read it from an
                // inspector that is never activated. This works when Outlook shows a window, or after one window was
                // activated in it. Promote: activate the inspector and hide its window again, needed once in an Outlook
                // without a window. Each route needs its own way to save below.
                //
                // In a window of the user the editor is only read: activating would take the keyboard to that window.
                bool windowless = false;
                document = openOnScreen
                    ? ComposeSurface.ReadEditorDirectly(inspector!, out string? editorError)
                    : ComposeSurface.ObtainWordEditor(inspector!, editorGate, out route, out windowless, out editorError);
                if (document == null)
                {
                    error = editorError ?? ComErrorTokens.NoWordEditor;
                }
                else
                {
                    // Reported only when Outlook had no window that a person could see.
                    promotedWindowless = route == DraftEditorRoute.Promote && windowless;
                    wordBefore = ComposeDocument.ReadWholeText(document!);
                }

                // Outlook marks no quoted mail in a plain-text draft. Without a mark all of it would count as the text
                // to be replaced. In a reply or forward that Outlook has just made, everything there is the quoted
                // mail. In a saved draft the user's text stands above it, so the line that Outlook puts above a quote
                // tells where it begins, and a signature is known by its words. This has to come before anything is
                // written.
                if (error == null && justDerived)
                {
                    _ = UnmarkedQuote.MarkWhatIsThere(document!);
                }
                else if (error == null)
                {
                    UnmarkedDraft.Mark(document!, draftObject);
                }

                if (error == null && stored != null)
                {
                    // What an update does not replace has to be there afterwards, also when the update fails.
                    opened = DraftAsOpened.Read(document!, openOnScreen);

                    // The part exists and is not marked, so the new text would take its place.
                    string? notShown = stored.NotShownIn(opened);
                    error = notShown == null ? null : ComErrorTokens.With(ComErrorTokens.PartNotInEditor, notShown);
                }

                if (error == null)
                {
                    object written = document!;
                    ComSignatureOverride? signature = signatureOverride;
                    DraftAsOpened? held = opened;
                    void ReadTextAfter()
                    {
                        if (held != null && body != null)
                        {
                            held.TextAfter = DraftAsOpened.Read(written, openOnScreen).TextAsStored;
                        }
                    }

                    if (openOnScreen)
                    {
                        // The window stays open, so the mail in it is saved. Saving is part of the one step, so that a
                        // failed save takes the text back too.
                        (error, signatureRemoved, accountDefaultApplied, objects) = AsOneStep(
                            written, held!, signature == null && !removeSignature,
                            () => WriteInto(written, body, signature, signatureIsAccountDefault, removeSignature),
                            () =>
                            {
                                ReadTextAfter();
                                string? refused = DraftEdit.MarkChanged(inspector!);
                                saving = refused == null;
                                return refused ?? DraftEdit.Save(inspector!);
                            });
                        flushed = error == null;
                    }
                    else
                    {
                        (error, signatureRemoved, accountDefaultApplied, objects) =
                            WriteInto(written, body, signature, signatureIsAccountDefault, removeSignature);
                        wordAfter = ComposeDocument.ReadWholeText(written);
                        if (error == null)
                        {
                            ReadTextAfter();
                        }
                    }
                }

                if (error == null && !openOnScreen && route == DraftEditorRoute.Direct)
                {
                    // Close(olSave) keeps the edit only when the inspector's own mail was changed first.
                    // CurrentItem.Save() keeps nothing in an inspector that was never activated.
                    error = DraftEdit.MarkChanged(inspector!);
                    if (error == null)
                    {
                        saving = true;
                        ((dynamic)inspector!).Close(ComposeSurface.OlSave);
                        flushed = true;
                    }
                }
                else if (error == null && !openOnScreen)
                {
                    // After an activation it is the other way round: Close(olSave) keeps nothing of a draft that was
                    // saved before, and saving the inspector's own mail does. So save it, and close without saving,
                    // because a second save would write the draft anew from the mail.
                    saving = true;
                    error = DraftEdit.Save(inspector!);
                    flushed = error == null;
                    if (flushed)
                    {
                        try
                        {
                            ((dynamic)inspector!).Close(ComposeSurface.OlDiscard);
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                    }
                }

                if (flushed && !openOnScreen && !DraftEdit.WasKept(wordBefore, wordAfter, storedBefore, ReadStoredText(draftObject)))
                {
                    if (route == DraftEditorRoute.Direct)
                    {
                        ComposeSurface.DirectEditNotKept(editorGate);
                    }

                    return (false, ComErrorTokens.EditNotKept);
                }

                return (flushed, error);
            }
            catch (Exception ex) when (!flushed && IsComCallFailure(ex))
            {
                // Not after the save. Then only reading the draft back is left, and when that fails nobody knows
                // whether the text is in it. The caller has to report an error, because a creator that is told "not
                // placed" puts the text in a second time.
                return (false, DescribeComFailure(ex));
            }
            finally
            {
                saveStarted = saving;
                if (!flushed && inspector != null && !openOnScreen)
                {
                    // Close without saving, so that a failed edit leaves the draft as it was. After a success the
                    // inspector is closed already.
                    try
                    {
                        ((dynamic)inspector!).Close(ComposeSurface.OlDiscard);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                }

                Release(document);
                Release(inspector);
            }
        }

        /// <summary>
        /// Runs <paramref name="write"/> and then <paramref name="save"/> in a window that the user has open, as one
        /// step for the user's Ctrl+Z. When either is refused, all of it is taken back. The same when the user typed
        /// there meanwhile, because the text goes to places that were read before. The error says what the window shows
        /// afterwards.
        /// </summary>
        internal static (string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects) AsOneStep(
            object document,
            DraftAsOpened opened,
            bool signatureStays,
            Func<(string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects)> write,
            Func<string?> save)
        {
            (string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects) written = default;
            OneUndoStep.Outcome step = OneUndoStep.Run(document, "OutlookAI", () =>
            {
                written = write();
                return written.Error ?? (opened.StandsBelowTheTextOf(document, signatureStays) ? save() : TypedMeanwhile);
            });
            string? error = step.Error == null ? null : step.Error + (step.PartlyChanged ? StillThere : TakenBack);
            return (error, written.SignatureRemoved, written.AccountDefaultApplied, written.Objects ?? DraftWriteReport.Nothing);
        }

        private const string TypedMeanwhile =
            "the user typed in the draft's open window while it was being changed. Ask them to leave it for a moment, and try again";

        private const string TakenBack =
            "; the draft's open window shows the text of before again, without what was typed there during the change";

        private const string StillThere = "; the draft's open window still shows the change, or a part of it";

        /// <summary>
        /// Writes in the draft's document, in this order: the signature that goes, the one that comes, and the text, or
        /// without a text only what has to go. Returns what became of the signature and of the objects in the draft.
        /// </summary>
        private static (string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects) WriteInto(
            object document,
            ComDraftBody? body,
            ComSignatureOverride? signature,
            bool signatureIsAccountDefault,
            bool removeSignature)
        {
            bool removed = false;
            DraftWriteReport objects = DraftWriteReport.Nothing;
            if (removeSignature)
            {
                // In a new draft this is the signature that Outlook put in itself.
                (bool removedOk, bool wasThere, string? removeError) = ComposeDocument.RemoveSignature(document);
                removed = wasThere;
                if (!removedOk)
                {
                    return (removeError ?? "SignatureRemoveFailed", removed, false, objects);
                }
            }

            if (signature != null)
            {
                (bool sigOk, string? sigError) = ComposeDocument.ApplySignature(document, signature.FilePath);
                if (!sigOk)
                {
                    return (sigError ?? "SignatureInsertFailed", removed, false, objects);
                }
            }

            bool defaultApplied = signature != null && signatureIsAccountDefault;
            if (body != null)
            {
                // Up to the end: a draft with neither a signature nor a quoted mail has nothing that marks where its
                // text ends.
                (bool bodyOk, string? bodyError) = body.LeavesText
                    ? ComposeDocument.TakeOutOfDraft(document, body.Options, out objects)
                    : body.IsHtml
                    ? ComposeDocument.WriteDraftHtml(document, body.Html, replaceToEndWhenNoBoundary: true, body.Options, out objects)
                    : ComposeDocument.WriteDraftText(
                        document, body.Text, DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true, body.Options, out objects);
                if (!bodyOk)
                {
                    return (bodyError ?? "BodyInsertFailed", removed, defaultApplied, objects);
                }
            }

            // A picture above the quoted mail that is still linked to a file is embedded now, because Word would drop
            // it when the draft is written anew.
            _ = ComposeDocument.EmbedLinkedPictures(document);
            return (null, removed, defaultApplied, objects);
        }

        /// <summary>
        /// Loads Word through this draft before its first text is written, in an Outlook that shows no window
        /// (<see cref="ComposeSurface.LoadWordUnseen"/>), and then opens the draft again. While that runs, nothing here
        /// may hold the draft. It is skipped when Outlook has no Explorer, not even a pin: closing its only inspector
        /// would end Outlook before the text is in.
        /// </summary>
        private void LoadWordUnseen(ref object? draft, string entryId, string? storeId)
        {
            object? held = draft;
            bool opened = ComObjects.TryCount(() => ((dynamic)_application!).Explorers) > 0 && ComposeSurface.LoadWordUnseen(
                EditorGate(),
                () =>
                {
                    Release(held);
                    held = null;
                    return OpenItem(entryId, storeId);
                });
            draft = held;
            if (opened)
            {
                draft = OpenItem(entryId, storeId);
            }
        }

        /// <summary>
        /// The text that is stored of this draft. Opened again by its EntryID, because the object held here has what
        /// was written to it, stored or not.
        /// </summary>
        private string? ReadStoredText(object item)
        {
            object? stored = null;
            try
            {
                stored = OpenItem((string)((dynamic)item).EntryID, TryGetItemStoreId(item));
                return (string?)((dynamic)stored!).Body;
            }
            finally
            {
                Release(stored);
            }
        }

        /// <summary>
        /// Replaces all recipients of one kind by these addresses, and leaves the other kinds as they are. Removed from
        /// the last to the first, because <c>Recipients.Remove</c> renumbers the rest.
        /// </summary>
        private static void ReplaceRecipients(dynamic mail, int type, IReadOnlyList<string> addresses, ICollection<string> unresolved)
        {
            object? recipients = null;
            try
            {
                recipients = mail.Recipients;
                dynamic collection = (dynamic)recipients!;
                int count = collection.Count;
                List<int> doomed = new List<int>();
                for (int i = 1; i <= count; i++)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = collection[i];
                        int recipientType = (int)((dynamic)recipient!).Type;
                        if (recipientType == type)
                        {
                            doomed.Add(i);
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                    finally
                    {
                        Release(recipient);
                    }
                }

                for (int i = doomed.Count - 1; i >= 0; i--)
                {
                    try
                    {
                        collection.Remove(doomed[i]);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                }
            }
            finally
            {
                Release(recipients);
            }

            AddRecipients(mail, addresses, type, unresolved);
        }

        /// <summary>
        /// Adds the files of a plan first and then removes. A file is not removed when Outlook refused the new one of
        /// that name, so that a failed replacement leaves the old file.
        /// </summary>
        internal static (List<string> Added, List<string> Failed, List<string> Removed) ApplyAttachments(
            object draft, DraftAttachmentWork plan)
        {
            (List<string> added, List<string> failed) = AddAttachmentsToDraft(draft, plan.PathsToAdd);
            List<string> removed = RemoveAttachments(
                draft, plan.Removals.Where(r => !failed.Contains(r.FileName, StringComparer.OrdinalIgnoreCase)).ToList());
            return (added, failed, removed);
        }

        /// <summary>
        /// Attaches these files and returns the names that were attached and those that Outlook refused.
        /// <c>DraftAttachments.Validate</c> has checked the paths already. The caller has to report a refused file,
        /// because nobody would notice that it is missing from the draft.
        /// </summary>
        private static (List<string> Added, List<string> Failed) AddAttachmentsToDraft(dynamic mail, IReadOnlyList<string>? paths)
        {
            List<string> added = new List<string>();
            List<string> failed = new List<string>();
            if (paths == null || paths.Count == 0)
            {
                return (added, failed);
            }

            object? attachments = null;
            try
            {
                attachments = mail.Attachments;
                dynamic collection = (dynamic)attachments!;
                foreach (string path in paths)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection.Add(path);
                        added.Add(Path.GetFileName(path));
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // What is left after that check is a file over the 20 MB that an internet account takes. The
                        // draft exists by now, so this goes on and names the file, where an error would say that
                        // nothing happened.
                        failed.Add(Path.GetFileName(path));
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }
            finally
            {
                Release(attachments);
            }

            return (added, failed);
        }

        /// <summary>
        /// The file names of a draft's attachments in their order; null when Outlook does not give the list. A name
        /// that does not read stays as an empty one, because the plan goes by position, and a shorter list would make
        /// it remove the wrong file.
        /// </summary>
        internal static IReadOnlyList<string>? AttachmentFileNames(object mail)
        {
            List<string> names = new List<string>();
            object? attachments = null;
            try
            {
                attachments = ((dynamic)mail).Attachments;
                dynamic collection = (dynamic)attachments!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection[i];
                        names.Add(TryGetString(() => (string?)((dynamic)attachment!).FileName) ?? string.Empty);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        names.Add(string.Empty);
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return null;
            }
            finally
            {
                Release(attachments);
            }

            return names;
        }

        /// <summary>
        /// Removes the first N attachments of each name in the plan, and returns the names that were removed. The
        /// first, because new files are added at the end before this runs, so the first N are the ones that were there.
        /// From the last to the first, because <c>Attachments.Delete</c> renumbers the rest.
        /// </summary>
        private static List<string> RemoveAttachments(dynamic mail, IReadOnlyList<DraftAttachmentRemoval> removals)
        {
            List<string> removed = new List<string>();
            if (removals == null || removals.Count == 0)
            {
                return removed;
            }

            Dictionary<string, int> budget = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (DraftAttachmentRemoval removal in removals)
            {
                budget[removal.FileName] = removal.Count;
            }

            object? attachments = null;
            try
            {
                attachments = mail.Attachments;
                dynamic collection = (dynamic)attachments!;
                int count = collection.Count;
                List<int> doomed = new List<int>();
                List<string> doomedNames = new List<string>();
                for (int i = 1; i <= count; i++)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection[i];
                        string? fileName = TryGetString(() => (string?)((dynamic)attachment!).FileName);
                        if (fileName != null && budget.TryGetValue(fileName, out int remaining) && remaining > 0)
                        {
                            budget[fileName] = remaining - 1;
                            doomed.Add(i);
                            doomedNames.Add(fileName);
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }

                for (int i = doomed.Count - 1; i >= 0; i--)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection[doomed[i]];
                        ((dynamic)attachment!).Delete();
                        removed.Add(doomedNames[i]);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }
            finally
            {
                Release(attachments);
            }

            removed.Reverse();
            return removed;
        }

        /// <summary>The attachments of an item with their name, size and position, counted from 1.</summary>
        private static IReadOnlyList<ComAttachmentInfo> SnapshotAttachments(object itemObject) => SnapshotAttachments(itemObject, out _);

        /// <summary>
        /// The same, and in <paramref name="complete"/> whether these are all of them: Outlook gave the number, and of
        /// each at least a name or a size. Some attachments have no file name. One that does not read is left out, and
        /// the others keep their position.
        /// </summary>
        internal static IReadOnlyList<ComAttachmentInfo> SnapshotAttachments(object itemObject, out bool complete)
        {
            List<ComAttachmentInfo> infos = new List<ComAttachmentInfo>();
            int unread = 0;
            complete = false;
            object? attachments = null;
            try
            {
                attachments = ((dynamic)itemObject).Attachments;
                dynamic collection = (dynamic)attachments!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection[i];
                        dynamic a = (dynamic)attachment!;
                        string? fileName = TryGetString(() => (string?)a.FileName);
                        long? size = ComObjects.TryGetValue(() => (int)a.Size);
                        string? shownAs = string.IsNullOrEmpty(fileName) && ComObjects.TryRead(() => (string?)a.DisplayName, out string? shown)
                            ? shown ?? string.Empty
                            : null;
                        infos.Add(new ComAttachmentInfo(i, fileName, size, shownAs));
                        if (fileName == null && size == null)
                        {
                            unread++;
                        }
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        unread++;
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }

                complete = unread == 0;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                complete = attachments == null && MailRecipients.IsNoMail(itemObject);
            }
            finally
            {
                Release(attachments);
            }

            return infos;
        }

        /// <summary>
        /// Returns <paramref name="entryId"/> when it still opens an item, and that item is in the folder
        /// <paramref name="folderEntryId"/>; otherwise null. A data file leaves a mail its EntryID when it goes to
        /// Deleted Items.
        /// </summary>
        private string? TryKeptEntryIdInFolder(string entryId, string folderEntryId)
        {
            object? item = null;
            object? parent = null;
            try
            {
                item = ((dynamic)_namespace!).GetItemFromID(entryId);
                parent = item == null ? null : ((dynamic)item).Parent;
                string? parentId = parent == null ? null : TryGetString(() => (string?)((dynamic)parent).EntryID);
                return parentId != null && string.Equals(parentId, folderEntryId, StringComparison.OrdinalIgnoreCase)
                    ? entryId
                    : null;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                Release(parent);
                Release(item);
            }
        }

        /// <summary>
        /// Looks in Deleted Items for the draft that was just discarded and returns its EntryID there: a new one on
        /// Exchange, the same one in a data file. Null when it is not found; nothing depends on it.
        /// </summary>
        private string? TryFindDiscardedCopy(string deletedItemsEntryId, string? subject, string oldEntryId, bool exchangeStore)
        {
            // A data file keeps the EntryID, so one look is enough, and the search below, which passes over the old id,
            // could find another draft of the same subject. Exchange gives a new id, and the old one can still open for
            // a moment, so there only the search is used.
            if (!exchangeStore)
            {
                string? kept = TryKeptEntryIdInFolder(oldEntryId, deletedItemsEntryId);
                if (kept != null)
                {
                    return kept;
                }
            }

            object? folder = null;
            object? items = null;
            try
            {
                dynamic ns = _namespace!;
                folder = ns.GetFolderFromID(deletedItemsEntryId);
                if (folder == null)
                {
                    return null;
                }

                items = ((dynamic)folder!).Items;
                dynamic collection = (dynamic)items!;
                try
                {
                    collection.Sort("[LastModificationTime]", true);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }

                int count = collection.Count;
                int scanned = 0;
                for (int i = 1; i <= count && scanned < DiscardRelocateScanCap; i++, scanned++)
                {
                    object? candidate = null;
                    try
                    {
                        candidate = collection[i];
                        if (!IsMailItem(candidate!))
                        {
                            continue;
                        }

                        string? candidateSubject = TryGetString(() => (string?)((dynamic)candidate!).Subject);
                        if (!string.Equals(candidateSubject ?? string.Empty, subject ?? string.Empty, StringComparison.Ordinal))
                        {
                            continue;
                        }

                        string? candidateId = TryGetString(() => (string?)((dynamic)candidate!).EntryID);
                        if (candidateId != null
                            && !string.Equals(candidateId, oldEntryId, StringComparison.OrdinalIgnoreCase))
                        {
                            return candidateId;
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                    finally
                    {
                        Release(candidate);
                    }
                }

                return null;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                Release(items);
                Release(folder);
            }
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
            item = null;
            try
            {
                item = OpenItem(entryIdHex, storeId);
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return ComErrorTokens.ItemNotFound;
            }

            return anyClass || IsMailItem(item) ? null : "NotAMailItem";
        }

        /// <summary>The folder and the store that an item is in before it is moved.</summary>
        internal readonly struct MoveOrigin
        {
            public MoveOrigin(string folderPath, string folderEntryId, string storeName, string storeId)
            {
                FolderPath = folderPath;
                FolderEntryId = folderEntryId;
                StoreName = storeName;
                StoreId = storeId;
            }

            public string FolderPath { get; }

            public string FolderEntryId { get; }

            public string StoreName { get; }

            public string StoreId { get; }
        }

        /// <summary>
        /// Reads where an item is now. The caller releases <paramref name="parent"/> and <paramref name="store"/>,
        /// which are set as soon as each was read, so also when a later read throws. Runs on the STA thread.
        /// </summary>
        private static MoveOrigin ReadMoveOrigin(object mailItem, out object? parent, out object? store)
        {
            store = null;
            parent = ((dynamic)mailItem).Parent;
            dynamic folder = parent!;
            string folderPath = (string)folder.FolderPath;
            string folderEntryId = (string)folder.EntryID;
            store = folder.Store;
            dynamic ownStore = store!;
            return new MoveOrigin(folderPath, folderEntryId, (string)ownStore.DisplayName, (string)ownStore.StoreID);
        }

        /// <summary>Whether the item is a mail (OlObjectClass 43). Runs on the STA thread.</summary>
        private static bool IsMailItem(object itemObject) => ComObjects.TryGetValue(() => (int)((dynamic)itemObject).Class) == OlMailItemClass;

        /// <summary>
        /// Sets the account that a mail is sent from. <c>MailItem.SendUsingAccount</c> has to be set by reference
        /// (PROPERTYPUTREF). An ordinary late-bound assignment does nothing and gives no error, and the mail then goes
        /// out from the default account. A failure here throws.
        /// </summary>
        internal static void SetSendUsingAccount(object mailObject, object accountObject)
        {
            InvokeByName(mailObject, "SendUsingAccount", System.Reflection.BindingFlags.PutRefDispProperty, accountObject);
        }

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
                throw ex.InnerException;
            }
        }

        /// <summary>
        /// Writes the text and the signature in a draft that <c>Items.Add</c>, <c>Reply</c>, <c>ReplyAll</c> or
        /// <c>Forward</c> has just returned. It saves that object, opens the draft again by its EntryID, which replaces
        /// <paramref name="mail"/>, and writes there as update_draft does (<see cref="ReviseHeldDocument"/>). Without
        /// Word's editor the text goes into the HTML of the same draft.
        /// <para>
        /// Never open an inspector on the object that one of those four returned. Closing it can crash Outlook: an
        /// access violation in <c>OLMAPI32.DLL</c>, in about one of 40 new drafts, however the inspector was used and
        /// closed. It did not happen in 1,600 drafts that were opened again first.
        /// <c>T1/ComposeOnReopenedDraftTests</c> holds this.
        /// </para>
        /// <para>
        /// The two lengths are those of the text before and after the inspector opened, where Outlook can put in a
        /// signature of its own. SignatureInjected says that it did, or that OutlookAI put in the account's default.
        /// <paramref name="savedEntryId"/> is set from the first save on, also when this throws.
        /// </para>
        /// </summary>
        private (bool SignatureInjected, long TextBefore, long TextAfter, bool OverrideApplied, string? OverrideError, bool BodyPlacedViaWordEditor, bool SurfacePromoted, ComSignatureOutcome Signature) ComposeReopened(
            ref object? mail,
            string? storeId,
            ComDraftBody body,
            AddIn.SignatureDecision signature,
            bool justDerived,
            ref string? savedEntryId,
            out DraftBefore before)
        {
            dynamic created = mail!;
            created.Save();
            string? entryId = TryGetString(() => (string?)created.EntryID);

            // From here on there is a draft in the mailbox. The caller has to be able to name it, whatever fails below.
            savedEntryId = entryId;
            string? reopenStoreId = storeId ?? TryGetItemStoreId(mail!);
            object? reopened = null;
            if (entryId != null)
            {
                try
                {
                    reopened = OpenItem(entryId, reopenStoreId);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    reopened = null;
                }
            }

            if (reopened == null)
            {
                // The draft did not open again. The text goes into the HTML of the object held here, and no inspector
                // is opened on it.
                before = DraftBefore.Read(mail!);
                ComposeByHtmlSplice(created, body);
                return (false, 0, 0, false, "DraftNotReopenable", false, false,
                    ComSignatureOutcome.From(signature, null));
            }

            Release(mail);
            mail = reopened;
            LoadWordUnseen(ref mail, entryId!, reopenStoreId);
            dynamic draft = mail!;
            before = DraftBefore.Read(mail!);

            // Outlook puts in the account's default signature only in an inspector on the object it returned itself,
            // which is never opened here. So OutlookAI puts it in, from the files and settings that Outlook reads, and
            // leaves it out when Outlook did it after all (ReviseHeldDocument).
            ComSignatureOverride? toInsert = signature.FilePath != null
                ? new ComSignatureOverride(signature.Name!, signature.FilePath)
                : null;
            (bool placed, string? error) = ReviseHeldDocument(
                mail!, body, toInsert, measureSignatureInjection: true,
                out long textBefore, out long textAfter, signatureIsAccountDefault: signature.IsDefault, out bool defaultApplied,
                removeSignature: signature.RemoveExisting, out bool _, out bool promotedWindowless, EditorGate(), justDerived, stored: null, mainWindow: null,
                out DraftAsOpened? _, out bool _, out DraftWriteReport _);
            if (!placed)
            {
                // Without the editor the text is still not lost. The draft is as it was saved, without a signature, and
                // the answer says so.
                ComposeByHtmlSplice(draft, body);
            }

            // Promoted means that Outlook showed no window and one had to be activated for the editor.
            bool outlookInjected = placed && textAfter > textBefore && !signature.RemoveExisting;
            bool applied = placed && toInsert != null;
            return (outlookInjected || defaultApplied, textBefore, textAfter, applied, placed ? null : error, placed, placed && promotedWindowless,
                ComSignatureOutcome.From(signature, applied || (outlookInjected && signature.IsDefault) ? signature.Name : null));
        }

        /// <summary>
        /// Which signature a draft gets, by the account that <paramref name="mail"/> goes out from
        /// (<see cref="SignatureAccountOf"/>) and the profile Outlook runs on. The settings and the signature folder
        /// are read anew each time.
        /// </summary>
        private AddIn.SignatureDecision DecideSignature(ComSignatureOverride? requested, object? delivering, object mail, bool? replyOrForward)
        {
            AddIn.SignatureRequest request = requested == null
                ? AddIn.SignatureRequest.AccountDefault
                : requested.None ? AddIn.SignatureRequest.NoSignature : AddIn.SignatureRequest.Named(requested.Name);
            string? runningProfile = TryGetString(() => (string?)((dynamic)_namespace!).CurrentProfileName);
            return AddIn.SignatureSelector.Decide(
                AddIn.SignatureEnvironment.ReadCurrent(), request, SignatureAccountOf(delivering, mail), replyOrForward, runningProfile);
        }

        /// <summary>
        /// The account whose signature a mail gets: <paramref name="delivering"/>, which delivers into the mailbox that
        /// the mail is in or answers. A shared mailbox has no such account. Then it is the account that Outlook gave
        /// the mail, because Outlook itself uses that one's default signature there. Null when Outlook names none.
        /// Internal for the tests.
        /// </summary>
        internal static AddIn.SignatureSendingAccount? SignatureAccountOf(object? delivering, object mail)
        {
            object? outlooks = delivering == null ? TryGetSendUsingAccount(mail) : null;
            try
            {
                object? account = delivering ?? outlooks;
                return account == null
                    ? null
                    : new AddIn.SignatureSendingAccount(
                        TryGetString(() => (string?)((dynamic)account).SmtpAddress),
                        TryGetString(() => (string?)((dynamic)account).DisplayName));
            }
            finally
            {
                Release(outlooks);
            }
        }

        /// <summary>
        /// The account Outlook sends an item from, which the caller releases; null when it names none.
        /// </summary>
        private static object? TryGetSendUsingAccount(object item) =>
            ComObjects.TryRead(() => (object?)((dynamic)item).SendUsingAccount, out object? account) ? account : null;

        /// <summary>
        /// <see cref="DecideSignature"/> for a draft that exists, by the account that delivers into its mailbox, which
        /// is also the one send uses. Whether the draft is a reply is not known here, so a policy that forces a
        /// signature for either kind counts.
        /// </summary>
        private AddIn.SignatureDecision DecideSignatureForDraft(object draft, ComSignatureOverride requested)
        {
            object? parent = null;
            object? store = null;
            object? account = null;
            try
            {
                try
                {
                    parent = ((dynamic)draft).Parent;
                    store = parent == null ? null : ((dynamic)parent).Store;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    store = null;
                }

                string? storeId = store == null ? null : TryGetString(() => (string?)((dynamic)store!).StoreID);
                string? storeName = store == null ? null : TryGetString(() => (string?)((dynamic)store!).DisplayName);
                account = storeId != null || storeName != null ? FindAccountByDeliveryStore(storeId, storeName) : null;
                return DecideSignature(requested, account, draft, replyOrForward: null);
            }
            finally
            {
                Release(account);
                Release(store);
                Release(parent);
            }
        }

        /// <summary>The characters that a draft's own text has to have when it is read back.</summary>
        private static string CharactersOf(ComDraftBody body)
        {
            // The marks by which a text names the draft's own pictures and tables are not written in the draft.
            return body.IsHtml ? DraftCharacters.OfHtml(body.Html)
                : DraftCharacters.Of(body.Options.ReadsTokens ? ObjectTokens.Any.Replace(body.Text, string.Empty) : body.Text);
        }

        /// <summary>The pauses, in milliseconds, before a draft that read back differently is read again.</summary>
        private static readonly int[] ReadBackPauses = { 250, 500, 1000 };

        /// <summary>
        /// Opens a draft again after its last save and compares it with what was asked (<see cref="DraftReadBack"/>).
        /// Returns null, or <see cref="ComErrorTokens.DraftNotAsAsked"/> with the parts that differ. The object the
        /// draft was written through is released first, because it could still show what was never stored;
        /// <paramref name="draft"/> is then the one opened again.
        /// <para>
        /// An Outlook that is still starting gives empty answers for a moment, so a difference has to stay for 1.75
        /// seconds before it counts. Throws when the draft still does not open by then.
        /// </para>
        /// </summary>
        private string? ReadBack(ref object? draft, string? entryId, string? storeId, DraftExpectation expected)
        {
            for (int attempt = 0; ; attempt++)
            {
                bool last = attempt == ReadBackPauses.Length;
                try
                {
                    if (entryId != null)
                    {
                        Release(draft);
                        draft = null;
                        draft = OpenItem(entryId, storeId);
                    }

                    IReadOnlyList<string> parts = DraftReadBack.Differences(expected, DraftBefore.ReadStored(draft!));
                    if (parts.Count == 0)
                    {
                        return null;
                    }

                    if (last)
                    {
                        return ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, DraftReadBack.Write(parts, expected));
                    }
                }
                catch (Exception ex) when (!last && IsComCallFailure(ex))
                {
                }

                PumpedStaRunner.PumpedWait(ReadBackPauses[attempt]);
            }
        }

        /// <summary>
        /// Puts the text at the top of the draft's HTML, for when Word's editor cannot be had. Needs no inspector.
        /// </summary>
        private static void ComposeByHtmlSplice(dynamic draft, ComDraftBody body)
        {
            string html = TryGetString(() => (string?)draft.HTMLBody) ?? string.Empty;
            string fragment = body.IsHtml
                ? "<div>" + body.Html + "</div>"
                : OutlookAI.Core.Text.HtmlBodyComposer.ToHtmlFragment(body.Text);
            draft.HTMLBody = OutlookAI.Core.Text.HtmlBodyComposer.InsertAtBodyTop(
                html.Length > 0 ? html : null, fragment);
        }

        /// <summary>The StoreID of the store an item is in; null when it does not read.</summary>
        private static string? TryGetItemStoreId(object item)
        {
            object? parent = null;
            object? store = null;
            try
            {
                parent = ((dynamic)item).Parent;
                store = parent == null ? null : ((dynamic)parent).Store;
                return store == null ? null : TryGetString(() => (string?)((dynamic)store!).StoreID);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                Release(store);
                Release(parent);
            }
        }

        private static long CountNonWhitespaceText(string html)
        {
            if (html.Length == 0)
            {
                return 0;
            }

            string text = OutlookAI.Core.AddIn.HtmlToText.Convert(html);
            long count = 0;
            foreach (char c in text)
            {
                if (!char.IsWhiteSpace(c))
                {
                    count++;
                }
            }

            return count;
        }

        /// <summary>
        /// Adds recipients of one kind (1 = To, 2 = Cc, 3 = Bcc) to those the draft has. An address that Outlook does
        /// not resolve stays on the draft, where the user can correct it, and is added to
        /// <paramref name="unresolved"/>. Runs on the STA thread.
        /// </summary>
        private static void AddRecipients(dynamic mail, IReadOnlyList<string> addresses, int type, ICollection<string>? unresolved = null)
        {
            if (addresses.Count == 0)
            {
                return;
            }

            object? recipients = null;
            try
            {
                recipients = mail.Recipients;
                dynamic collection = (dynamic)recipients!;
                foreach (string address in addresses)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = collection.Add(address);
                        ((dynamic)recipient!).Type = type;

                        bool resolved;
                        try
                        {
                            // One by one and not with ResolveAll, so that the answer is about this address.
                            resolved = (bool)((dynamic)recipient).Resolve();
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                            resolved = false;
                        }

                        if (!resolved)
                        {
                            unresolved?.Add(address);
                        }
                    }
                    finally
                    {
                        Release(recipient);
                    }
                }
            }
            finally
            {
                Release(recipients);
            }
        }

        /// <summary>
        /// Sets the importance and the read receipt when asked for. A failure is passed over, because the draft is good
        /// without them and the answer gives the values that <see cref="SnapshotDraft"/> reads back. Runs on the STA
        /// thread.
        /// </summary>
        private static void ApplyDraftOptions(dynamic draft, ComDraftOptions? options)
        {
            if (options == null)
            {
                return;
            }

            if (options.Importance != null)
            {
                try
                {
                    draft.Importance = options.Importance.Value;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }
            }

            if (options.RequestReadReceipt != null)
            {
                try
                {
                    draft.ReadReceiptRequested = options.RequestReadReceipt.Value;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }
            }
        }

        /// <summary>
        /// Moves a saved draft to <paramref name="targetFolder"/> when it is in another folder, and returns the object
        /// to use from now on. A move gives the draft a new EntryID. Runs on the STA thread.
        /// </summary>
        private static object RelocateToFolderIfNeeded(object mailObject, object targetFolder, out bool moved, out string? initialFolderName, out bool inTargetFolder)
        {
            moved = false;
            initialFolderName = null;
            inTargetFolder = false;
            object? parent = null;
            try
            {
                parent = ((dynamic)mailObject).Parent;
                string? parentEntryId = null;
                if (parent != null)
                {
                    initialFolderName = TryGetString(() => (string?)((dynamic)parent).Name);
                    parentEntryId = TryGetString(() => (string?)((dynamic)parent).EntryID);
                }

                string? targetEntryId = TryGetString(() => (string?)((dynamic)targetFolder).EntryID);
                if (parentEntryId != null && targetEntryId != null
                    && string.Equals(parentEntryId, targetEntryId, StringComparison.OrdinalIgnoreCase))
                {
                    inTargetFolder = true;
                    return mailObject;
                }

                object movedItem = ((dynamic)mailObject).Move(targetFolder);
                Release(mailObject);
                moved = true;
                inTargetFolder = true;
                return movedItem;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                // The draft stays where Outlook saved it, and the answer names that folder.
                return mailObject;
            }
            finally
            {
                Release(parent);
            }
        }

        /// <summary>
        /// The pause before a new draft that showed no recipients is read again
        /// (<see cref="ResnapshotIfRecipientsEmpty"/>).
        /// </summary>
        private const int RecipientResnapshotDelayMs = 1500;

        /// <summary>
        /// Reads a new draft once more when it shows no recipients. Every new draft has at least one, so none means
        /// that Outlook is still starting or busy with its stores: it then gives the subject of a mail and nothing of
        /// its lists. The draft is opened anew for this. When the second reading has none either, the first one stands.
        /// </summary>
        private ComDraftInfo ResnapshotIfRecipientsEmpty(
            ComDraftInfo info,
            string? fallbackStoreName,
            string? fallbackStoreId,
            string? fallbackFolderName,
            string? fallbackFolderEntryId,
            string? fallbackSendUsingSmtp)
        {
            if (info.Recipients.Count > 0)
            {
                return info;
            }

            // The wait pumps messages. Thread.Sleep on this thread would keep Outlook from finishing what is waited
            // for.
            PumpedStaRunner.PumpedWait(RecipientResnapshotDelayMs);
            object? reopened = null;
            try
            {
                reopened = OpenItem(info.EntryId, info.StoreId);
                ComDraftInfo retry = SnapshotDraft(
                    reopened!, fallbackStoreName, fallbackStoreId, fallbackFolderName, fallbackFolderEntryId, fallbackSendUsingSmtp);
                return retry.Recipients.Count > 0 ? retry : info;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return info;
            }
            finally
            {
                Release(reopened);
            }
        }

        /// <summary>The pause before an attachment that shows size 0 is read again.</summary>
        private const int AttachmentSizeSettleDelayMs = 250;

        /// <summary>How often the attachments are read before a size of 0 is reported as it is.</summary>
        private const int AttachmentSizeSettleAttempts = 4;

        /// <summary>
        /// The attachments of a draft that was just made. The object through which a draft was written gives size 0 for
        /// a picture that Outlook put in meanwhile, and so does the draft opened again within the same call. By the
        /// next call the size is right. So this is a call of its own, made after the one that made the draft, and the
        /// caller keeps the better of the two lists (<see cref="AttachmentSnapshotMerge"/>).
        /// </summary>
        public IReadOnlyList<ComAttachmentInfo> SnapshotAttachmentsById(string entryId, string? storeId)
        {
            IReadOnlyList<ComAttachmentInfo> best = Array.Empty<ComAttachmentInfo>();
            if (string.IsNullOrEmpty(entryId))
            {
                return best;
            }

            for (int attempt = 0; attempt < AttachmentSizeSettleAttempts; attempt++)
            {
                if (attempt > 0)
                {
                    // Wait only when a size is still missing. The wait pumps messages, because Thread.Sleep on this
                    // thread would keep Outlook from storing the attachment.
                    if (!AttachmentSnapshotMerge.HasUnsizedAttachment(best))
                    {
                        break;
                    }

                    PumpedStaRunner.PumpedWait(AttachmentSizeSettleDelayMs);
                }

                object? reopened = null;
                try
                {
                    reopened = OpenItem(entryId, string.IsNullOrEmpty(storeId) ? null : storeId);
                    IReadOnlyList<ComAttachmentInfo> fresh = SnapshotAttachments(reopened!);
                    if (AttachmentSnapshotMerge.IsBetter(fresh, best))
                    {
                        best = fresh;
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    break;
                }
                finally
                {
                    Release(reopened);
                }

                if (!AttachmentSnapshotMerge.HasUnsizedAttachment(best))
                {
                    break;
                }
            }

            return best;
        }

        /// <summary>
        /// What is stored of a mail: its subject, folder, sending account, recipients and place in the thread. The
        /// fallbacks are used for what does not read. Runs on the STA thread.
        /// </summary>
        internal static ComDraftInfo SnapshotDraft(object itemObject, string? fallbackStoreName = null, string? fallbackStoreId = null, string? fallbackFolderName = null, string? fallbackFolderEntryId = null, string? fallbackSendUsingSmtp = null)
        {
            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            string? subject = TryGetString(() => (string?)item.Subject);
            string? conversationIndex = TryGetString(() => (string?)item.ConversationIndex);
            string? conversationId = TryGetNonEmptyString(() => (string?)item.ConversationID);
            string? conversationTopic = TryGetString(() => (string?)item.ConversationTopic)
                ?? TryGetPropertyString(item, MailTitle.ConversationTopicProperty);
            int? importance = ComObjects.TryGetValue(() => (int)item.Importance);
            bool readReceiptRequested = ComObjects.TryGetValue(() => (bool)item.ReadReceiptRequested) ?? false;

            string? sendUsingSmtp = null;
            object? sendUsingAccount = TryGetSendUsingAccount(itemObject);
            if (sendUsingAccount != null)
            {
                sendUsingSmtp = TryGetString(() => (string?)((dynamic)sendUsingAccount).SmtpAddress);
                Release(sendUsingAccount);
            }

            string? folderName = null;
            string? folderEntryId = null;
            string? storeName = null;
            string? storeId = null;
            object? parent = null;
            object? parentStore = null;
            try
            {
                parent = item.Parent;
                if (parent != null)
                {
                    folderName = TryGetString(() => (string?)((dynamic)parent).Name);
                    folderEntryId = TryGetString(() => (string?)((dynamic)parent).EntryID);
                    parentStore = ((dynamic)parent).Store;
                    if (parentStore != null)
                    {
                        storeName = TryGetString(() => (string?)((dynamic)parentStore).DisplayName);
                        storeId = TryGetString(() => (string?)((dynamic)parentStore).StoreID);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(parentStore);
                Release(parent);
            }

            // The folder and the store can fail to read for a moment, shortly after Outlook started or while it is
            // busy. The caller then knows them. It passes the folder only when it saw the draft there
            // (RelocateToFolderIfNeeded).
            storeName ??= fallbackStoreName;
            storeId ??= fallbackStoreId;
            folderName ??= fallbackFolderName;
            folderEntryId ??= fallbackFolderEntryId;
            sendUsingSmtp ??= fallbackSendUsingSmtp; // passed only when the caller set this account on the mail

            List<ComRecipientInfo> recipients = MailRecipients.Read(itemObject, out bool recipientsComplete);

            return new ComDraftInfo(
                entryId,
                storeName,
                storeId,
                folderName,
                folderEntryId,
                subject,
                sendUsingSmtp,
                conversationIndex,
                conversationId,
                recipients,
                conversationTopic,
                importance,
                readReceiptRequested,
                recipientsComplete);
        }

        /// <summary>
        /// The account of the profile with this address, which the caller releases; null when there is none. Runs on
        /// the STA thread.
        /// </summary>
        private object? FindAccountBySmtp(string smtpAddress)
        {
            dynamic ns = _namespace!;
            object? session = null;
            object? accounts = null;
            try
            {
                session = ns.Session;
                accounts = ((dynamic)session!).Accounts;
                dynamic collection = (dynamic)accounts!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? account = collection[i];
                    string? smtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                    if (smtp != null && string.Equals(smtp, smtpAddress, StringComparison.OrdinalIgnoreCase))
                    {
                        return account;
                    }

                    Release(account);
                }

                return null;
            }
            finally
            {
                Release(accounts);
                Release(session);
            }
        }

        /// <summary>
        /// The account that delivers into this store (<see cref="AccountDeliveringInto"/>), which the caller releases;
        /// null when there is none. Runs on the STA thread.
        /// </summary>
        private object? FindAccountByDeliveryStore(string? storeId, string? storeDisplayName)
        {
            dynamic ns = _namespace!;
            object? session = null;
            object? accounts = null;
            List<object?> found = new List<object?>();
            List<(string? StoreId, string? Name)> deliveryStores = new List<(string?, string?)>();
            try
            {
                session = ns.Session;
                accounts = ((dynamic)session!).Accounts;
                dynamic collection = (dynamic)accounts!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? account = collection[i];
                    found.Add(account);
                    object? deliveryStore = ComObjects.TryRead(() => (object?)((dynamic)account!).DeliveryStore, out object? read) ? read : null;
                    deliveryStores.Add(deliveryStore == null
                        ? (null, null)
                        : (TryGetString(() => (string?)((dynamic)deliveryStore).StoreID), TryGetString(() => (string?)((dynamic)deliveryStore).DisplayName)));
                    Release(deliveryStore);
                }

                int at = AccountDeliveringInto(storeId, storeDisplayName, deliveryStores, IsOneMailboxesName);
                object? delivers = at < 0 ? null : found[at];
                if (at >= 0)
                {
                    found[at] = null;
                }

                return delivers;
            }
            finally
            {
                found.ForEach(Release);
                Release(accounts);
                Release(session);
            }
        }

        /// <summary>Whether exactly one store of the profile has this name. Runs on the STA thread.</summary>
        private bool IsOneMailboxesName(string displayName)
        {
            object? store = FindStore(displayName, null, out _);
            Release(store);
            return store != null;
        }

        /// <summary>
        /// The position of the account that delivers into a store, by what each account's delivery store read as; -1
        /// for none. This decides from which account a mail is sent, and with which one a reply or forward is made. A
        /// mailbox that is no account of the profile, such as a shared one, has none, so send refuses a draft there.
        /// <para>
        /// The StoreID is compared first, over all accounts. The same store can have another StoreID when it is reached
        /// another way, so the name is the second try, and only when one store of the profile has it: otherwise a draft
        /// could go out from the account of another mailbox of that name. What did not read matches nothing. Internal
        /// for the tests, because no live test has a shared mailbox to write in.
        /// </para>
        /// </summary>
        internal static int AccountDeliveringInto(
            string? storeId,
            string? storeDisplayName,
            IReadOnlyList<(string? StoreId, string? Name)> deliveryStores,
            Func<string, bool> isOneMailboxesName)
        {
            int First(string? value, Func<(string? StoreId, string? Name), string?> of) => value == null
                ? -1
                : deliveryStores.ToList().FindIndex(d => string.Equals(of(d), value, StringComparison.OrdinalIgnoreCase));

            int byId = First(storeId, d => d.StoreId);
            int byName = byId >= 0 ? -1 : First(storeDisplayName, d => d.Name);
            return byName >= 0 && isOneMailboxesName(storeDisplayName!) ? byName : byId;
        }

        // ------------------------------------------------------------------ folder tables: sort, dates, the check of one folder

        /// <summary>
        /// The properties by which a folder's table is sorted from new to old, in the order they are tried. Microsoft
        /// documents that <c>Table.Sort</c> takes a property by its name and not by its namespace, and Outlook refused
        /// the namespace in every store tried. It comes last, for a provider that does take it.
        /// <c>sweep.sortRefusedFolders</c> shows when a sort was refused.
        /// </summary>
        private static readonly string[] DateSortProperties = { "ReceivedTime", "urn:schemas:httpmail:datereceived" };

        /// <summary>
        /// The same for Sent Items. A sent mail was submitted and can lack a delivery time. Sorted by
        /// <c>ReceivedTime</c> it would come last, and would be the first to fall behind the cap.
        /// </summary>
        private static readonly string[] SentDateSortProperties =
        {
            "SentOn", "ReceivedTime", "urn:schemas:httpmail:date", "urn:schemas:httpmail:datereceived",
        };

        /// <summary>
        /// The properties to sort a folder by in a check for new mail, in the order they are tried. The first is always
        /// a name and never a namespace, which a test holds.
        /// </summary>
        /// <param name="folderKind">
        /// One of <see cref="DefaultSweepFolderKinds"/>; null for a folder that the caller named. Whether that is a
        /// copy of Sent Items is not looked up, because that takes calls to Outlook for each folder and its name
        /// depends on the language.
        /// </param>
        public static IReadOnlyList<string> SweepSortProperties(string? folderKind)
        {
            return string.Equals(folderKind, "sent", StringComparison.OrdinalIgnoreCase)
                ? SentDateSortProperties
                : DateSortProperties;
        }

        /// <summary>
        /// Whether Outlook refused to sort a folder by a column that it had accepted. A column that it did not accept
        /// does not count, because then no sort was asked for. <c>sweep.sortRefusedFolders</c> counts these.
        /// </summary>
        public static bool SweepSortWasRefused(bool columnAdded, bool sortApplied)
        {
            return columnAdded && !sortApplied;
        }

        /// <summary>Counts one folder's refused sort.</summary>
        public static int AddSortRefusal(int refusedSoFar, bool sortRefused)
        {
            return sortRefused ? refusedSoFar + 1 : refusedSoFar;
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

        /// <summary>
        /// Adds the column with the delivery time to a table and returns its position; -1 when Outlook accepts none of
        /// its names. <paramref name="property"/> is the name it was accepted under.
        /// </summary>
        private int TryAddDateColumn(dynamic table, out string? property)
        {
            property = null;
            for (int i = 0; i < DateSortProperties.Length; i++)
            {
                object? columns = null;
                object? column = null;
                try
                {
                    columns = table.Columns;

                    // Columns.Add returns the column, which has to be released before the table is.
                    column = ((dynamic)columns!).Add(DateSortProperties[i]);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    continue;
                }
                finally
                {
                    Release(column);
                    Release(columns);
                }

                int index = FindTableColumn(table, DateSortProperties[i]);
                if (index >= 0)
                {
                    // The name decides whether the column gives local time or UTC (ComDateValue.FromTableValue).
                    property = DateSortProperties[i];
                    return index;
                }
            }

            return -1;
        }

        /// <summary>
        /// Sorts a table from new to old by the first property that Outlook accepts both as a column and to sort by.
        /// <paramref name="columnAdded"/> tells a refused sort from a property that the table does not take at all
        /// (<see cref="SweepSortWasRefused"/>).
        /// </summary>
        private static void TryOrderSweptTable(
            dynamic table,
            IReadOnlyList<string> properties,
            out bool columnAdded,
            out bool sortApplied)
        {
            columnAdded = false;
            sortApplied = false;
            for (int i = 0; i < properties.Count; i++)
            {
                object? columns = null;
                object? column = null;
                try
                {
                    columns = table.Columns;
                    column = ((dynamic)columns!).Add(properties[i]);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // The table does not take this property, so it was not asked to sort by it.
                    continue;
                }
                finally
                {
                    Release(column);
                    Release(columns);
                }

                columnAdded = true;
                try
                {
                    table.Sort(properties[i], true);
                    sortApplied = true;
                    return;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // The column is there and the sort was refused. Try the next one; the caller counts the folder when
                    // none works.
                }
            }
        }

        /// <summary>
        /// The position of the column with the delivery time when the table has it already; -1 otherwise.
        /// <paramref name="property"/> is the name it is under.
        /// </summary>
        private int FindDateColumn(dynamic table, out string? property)
        {
            property = null;
            for (int i = 0; i < DateSortProperties.Length; i++)
            {
                int index = FindTableColumn(table, DateSortProperties[i]);
                if (index >= 0)
                {
                    property = DateSortProperties[i];
                    return index;
                }
            }

            return -1;
        }

        /// <summary>
        /// When the mail of a row came in, in UTC; null when the column is not there or has no usable value. The name
        /// of the column counts: <c>ReceivedTime</c> gives local time and the namespace gives UTC
        /// (<see cref="ComDateValue.FromTableValue(object?, string)"/>).
        /// </summary>
        private static DateTime? ReadRowDate(object[] values, int dateIndex, string? dateProperty)
        {
            if (dateIndex < 0 || dateIndex >= values.Length)
            {
                return null;
            }

            return dateProperty == null
                ? ComDateValue.FromTableValue(values[dateIndex])
                : ComDateValue.FromTableValue(values[dateIndex], dateProperty);
        }

        /// <summary>
        /// Reads the new mail of one folder, and returns whether that was all of it. <paramref name="own"/> is what the
        /// mailbox itself said of the folder; null when it was not asked, and Outlook is asked then.
        /// <para>
        /// A table sorted from new to old matters only when the reading stops before its end (<see cref="StopEarly"/>).
        /// That <c>Sort</c> did not throw is the only sign that it was sorted.
        /// </para>
        /// </summary>
        /// <param name="rowsUnreadable">
        /// Rows that gave no mail: without an EntryID, or with one that does not open. The result alone would say that
        /// such a folder was read whole.
        /// </param>
        /// <param name="folderPath">
        /// The folder's path within its store, as the tools print it; null when it is not known.
        /// </param>
        private SweepOutcome SweepFolder(
            dynamic ns,
            object folderObject,
            string storeName,
            string storeId,
            string? folderKind,
            string? folderPath,
            DefaultFolder? own,
            DateTime sinceUtc,
            int cap,
            bool includeBodies,
            List<ComMailBrief> results,
            SweepTally tally,
            out int rowsUnreadable,
            out bool sortRefused)
        {
            rowsUnreadable = 0;
            sortRefused = false;
            dynamic folder = folderObject;
            string? sweptFolderEntryId = own?.EntryId ?? TryReadFolderEntryId(folderObject);

            // Read once for a folder, and only when it has a hit.
            string? PathForHits()
            {
                string path = folderPath ?? ToStoreRelativeFolderPath(TryGetString(() => (string?)folder.FolderPath), storeName);
                return path.Length == 0 ? null : path;
            }

            string? wholeKind = IsReadWhole(folderKind) ? folderKind : null;
            if (wholeKind != null || (sweptFolderEntryId != null && tally.FoldersToReadWhole.TryGetValue(sweptFolderEntryId, out wholeKind)))
            {
                SweepOutcome waiting = ReadWaitingMail(
                    folderObject, wholeKind!, storeName, storeId, sweptFolderEntryId, PathForHits(), results, tally, out rowsUnreadable);
                if (waiting == SweepOutcome.Complete && rowsUnreadable == 0 && sweptFolderEntryId != null)
                {
                    tally.ReadWhole.Add(sweptFolderEntryId);
                }

                if (wholeKind == DraftsFolderKind)
                {
                    _ = waiting == SweepOutcome.Failed ? tally.DraftsNotRead.Add(storeId) : tally.DraftsNotRead.Remove(storeId);
                }

                return waiting;
            }

            // A date that Outlook reads wrongly here would find nothing, while the answer says that the folder was
            // checked. So the date is written in a form that reads the same everywhere (DaslDateLiteral).
            string filter = "@SQL=(\"urn:schemas:httpmail:datereceived\" >= '" + DaslDateLiteral.FormatUtc(sinceUtc)
                + "') OR (\"urn:schemas:httpmail:date\" >= '" + DaslDateLiteral.FormatUtc(sinceUtc) + "')";

            object? table = null;
            try
            {
                table = folder.GetTable(filter);
                dynamic t = (dynamic)table!;
                if ((bool)t.EndOfTable)
                {
                    // No new mail, as in nearly every folder. Saves some twenty calls to Outlook.
                    return SweepOutcome.Complete;
                }

                string? folderName = own?.Name ?? TryGetString(() => (string?)folder.Name);
                folderPath = PathForHits();

                TryOrderSweptTable(t, SweepSortProperties(folderKind), out bool columnAdded, out bool sortApplied);
                sortRefused = SweepSortWasRefused(columnAdded, sortApplied);

                int entryIdIndex = FindTableColumn(t, "EntryID");
                if (entryIdIndex < 0)
                {
                    return SweepOutcome.Failed;
                }

                // Rows that give no mail count too, or a folder of mails that do not open would be read to its end
                // whatever the cap.
                int rowsTried = 0;
                int readBefore = results.Count;
                while (!(bool)t.EndOfTable && rowsTried < cap)
                {
                    if (rowsTried > 0 && tally.CheckSweepDeadline())
                    {
                        return StopEarly(SweepOutcome.OutOfTime, results, readBefore, sortApplied, sweptFolderEntryId, tally);
                    }

                    rowsTried++;
                    object? row = null;
                    object? member = null;
                    try
                    {
                        row = t.GetNextRow();
                        object[] values = (object[])((dynamic)row!).GetValues();
                        if (entryIdIndex >= values.Length || values[entryIdIndex] is not string entryId || entryId.Length == 0)
                        {
                            // A new mail that will not be in the answer.
                            rowsUnreadable++;
                            continue;
                        }

                        try
                        {
                            member = ns.GetItemFromID(entryId, storeId);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            rowsUnreadable++;
                            continue;
                        }

                        // Items of every class are taken. One that does not read costs only itself and not the whole
                        // folder.
                        ComMailBrief brief;
                        try
                        {
                            brief = SnapshotBrief(
                                ns, member!, folderKind, folderName, includeBodies, storeName, storeId, tally, sweptFolderEntryId, folderPath);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            rowsUnreadable++;
                            continue;
                        }

                        results.Add(brief);
                    }
                    finally
                    {
                        Release(member);
                        Release(row);
                    }
                }

                // At the cap, mails are missing only when the table has more rows.
                return (bool)t.EndOfTable
                    ? SweepOutcome.Complete
                    : StopEarly(SweepOutcome.ItemCapped, results, readBefore, sortApplied, sweptFolderEntryId, tally);
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                // Nothing of this folder was read.
                return SweepOutcome.Failed;
            }
            finally
            {
                Release(table);
            }
        }

        /// <summary>
        /// Ends the reading of a folder before its last mail. In a sorted table nothing is missing from the oldest mail
        /// that was read up to now. In an unsorted one nobody knows which mails are missing, so what was read is taken
        /// out again and the folder counts as not read.
        /// </summary>
        private static SweepOutcome StopEarly(
            SweepOutcome why, List<ComMailBrief> results, int readBefore, bool sorted, string? folderEntryId, SweepTally tally)
        {
            if (sorted && folderEntryId != null)
            {
                tally.StoppedEarly.Add(folderEntryId);
                return why;
            }

            results.RemoveRange(readBefore, results.Count - readBefore);
            return SweepOutcome.Failed;
        }

        /// <summary>
        /// What a search or a thread needs to know of one mail. The hints are what the caller knows already, so that
        /// they are not read again for each mail. Runs on the STA thread.
        /// </summary>
        /// <param name="folderPathHint">
        /// The folder's path within its store, as the tools print it. Without it the path is read, but only when the
        /// mail's folder is read anyway.
        /// </param>
        /// <param name="bodyBudget">
        /// The check for new mail this is for, which limits how much text is returned; null for no limit.
        /// </param>
        /// <param name="receivedHint">The time to give a draft, which never came in.</param>
        internal static ComMailBrief SnapshotBrief(
            dynamic ns,
            object itemObject,
            string? folderKind,
            string? folderName,
            bool includeBody,
            string? storeNameHint = null,
            string? storeIdHint = null,
            SweepTally? bodyBudget = null,
            string? folderEntryIdHint = null,
            string? folderPathHint = null,
            DateTime? receivedHint = null)
        {
            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            // Tells a bounce or a meeting request from a mail. Null only when the item does not read at all.
            string? messageClass = TryGetString(() => (string?)item.MessageClass);
            bool subjectRead = ComObjects.TryRead(() => (string?)item.Subject, out string? subject);
            string? senderName = TryGetString(() => (string?)item.SenderName);
            string? senderAddress = TryGetSenderSmtp(item);
            bool? isRead = ComObjects.TryGetValue(() => !(bool)item.UnRead);
            long? size = ComObjects.TryGetValue(() => (int)item.Size);

            int? attachmentCount = ComObjects.TryCount(() => item.Attachments);
            bool? hasAttachments = attachmentCount.HasValue ? attachmentCount > 0 : null;

            string? storeName = storeNameHint;
            string? storeId = storeIdHint;
            string? resolvedFolderName = folderName;
            string? folderEntryId = folderEntryIdHint;
            string? folderPath = folderPathHint;
            if (storeName == null || resolvedFolderName == null || folderEntryId == null)
            {
                object? parent = null;
                object? parentStore = null;
                try
                {
                    parent = item.Parent;
                    if (parent != null)
                    {
                        resolvedFolderName ??= TryGetString(() => (string?)((dynamic)parent).Name);
                        folderEntryId ??= TryReadFolderEntryId(parent);
                        string? outlookFolderPath = folderPath == null
                            ? TryGetString(() => (string?)((dynamic)parent).FolderPath)
                            : null;
                        if (storeName == null)
                        {
                            parentStore = ((dynamic)parent).Store;
                            if (parentStore != null)
                            {
                                storeName = TryGetString(() => (string?)((dynamic)parentStore).DisplayName);
                                storeId ??= TryGetString(() => (string?)((dynamic)parentStore).StoreID);
                            }
                        }

                        // Written as read writes it (MailService.DescribeReadFolder). The top folder gives an empty
                        // path.
                        if (outlookFolderPath != null)
                        {
                            folderPath = ToStoreRelativeFolderPath(outlookFolderPath, storeName);
                        }
                    }
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
                finally
                {
                    Release(parentStore);
                    Release(parent);
                }
            }

            // Only here is a text cut before it goes to the server process, because one answer holds the texts of a
            // whole check (SweepBodyCharsCap, SweepBodyBytesBudget).
            string? body = null;
            bool? bodyTruncated = null;
            ComSearchFields? searchFields = null;
            DateTime? deliveredUtc = null;
            if (includeBody)
            {
                bool bodyRead = ComObjects.TryRead(() => (string?)item.Body, out body);
                bool attachmentsRead = true;
                IReadOnlyList<ComAttachmentInfo> attached = hasAttachments == false
                    ? Array.Empty<ComAttachmentInfo>()
                    : SnapshotAttachments(itemObject, out attachmentsRead);
                searchFields = ReadSearchFields(itemObject, subjectRead && bodyRead, attached, attachmentsRead, out deliveredUtc);
                if (bodyBudget != null)
                {
                    body = bodyBudget.SpendOnBody(body, out bool cut);
                    bodyTruncated = cut ? true : (bool?)null;
                }
            }

            return new ComMailBrief(
                entryId,
                storeName ?? string.Empty,
                storeId,
                resolvedFolderName,
                folderKind,
                subject,
                senderName,
                senderAddress,
                receivedHint ?? deliveredUtc ?? ReceivedUtc(itemObject),
                isRead,
                hasAttachments,
                size,
                body,
                messageClass,
                bodyTruncated,
                folderEntryId,
                string.IsNullOrEmpty(folderPath) ? null : folderPath,
                searchFields,
                TryGetNonEmptyString(() => (string?)item.ConversationID));
        }

        /// <summary>When a mail came in, in UTC; null for one that never did.</summary>
        private static DateTime? ReceivedUtc(object item) => MomentOf(item, DeliveryTimeColumn, () => (DateTime)((dynamic)item).ReceivedTime);

        /// <summary>
        /// A moment of an opened item in UTC, from the MAPI property. Outlook's own properties give local time, in
        /// which one hour comes twice when summer time ends, so <paramref name="onTheClock"/> is asked only when the
        /// item does not have the property.
        /// </summary>
        private static DateTime? MomentOf(object item, string property, Func<DateTime> onTheClock)
        {
            return ComDateValue.FromTableValue(TryGetProperty(item, property)) ?? ComDateValue.FromItemValue(TryGetDateTime(onTheClock));
        }

        internal static ComItemDetail SnapshotDetail(object itemObject, bool includeHeaders, bool includeBody, bool includeHtml = false)
        {
            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            int? itemClass = ComObjects.TryGetValue(() => (int)item.Class);
            string? subject = TryGetString(() => (string?)item.Subject);
            DateTime? received = ReceivedUtc(itemObject);
            DateTime? sent = MomentOf(itemObject, SubmitTimeProperty, () => (DateTime)item.SentOn);
            string? senderName = TryGetString(() => (string?)item.SenderName);
            string? senderAddress = TryGetSenderSmtp(item);
            string? conversationId = TryGetNonEmptyString(() => (string?)item.ConversationID);
            bool? isRead = ComObjects.TryGetValue(() => !(bool)item.UnRead);
            long? size = ComObjects.TryGetValue(() => (int)item.Size);

            // Outlook gives the plain text of an HTML mail in Body. When that is empty, it is made from the HTML here.
            string body = string.Empty;
            string bodyOrigin = "none";
            if (includeBody)
            {
                bool bodyRead = ComObjects.TryRead(() => (string?)item.Body, out string? nativeBody);
                if (!string.IsNullOrEmpty(nativeBody))
                {
                    body = nativeBody!;
                    bodyOrigin = "text";
                }
                else
                {
                    string? html = TryGetString(() => (string?)item.HTMLBody);
                    if (!string.IsNullOrEmpty(html))
                    {
                        body = OutlookAI.Core.AddIn.HtmlToText.Convert(html);
                        bodyOrigin = "html-converted";
                    }
                    else if (!bodyRead)
                    {
                        bodyOrigin = ComItemDetail.BodyUnreadable;
                    }
                }
            }

            long bodyTotal = body.Length;

            // On request only: the plain text does not show where a signature starts or a quote begins.
            string? htmlBody = includeHtml && ComObjects.TryRead(() => (string?)item.HTMLBody, out string? markup) ? markup ?? string.Empty : null;

            List<ComRecipientInfo> recipients = MailRecipients.Read(itemObject, out bool recipientsComplete);
            IReadOnlyList<ComAttachmentInfo> attachmentInfos = SnapshotAttachments(itemObject, out bool attachmentsComplete);

            string? folderPath = null;
            string? folderEntryId = null;
            string? storeName = null;
            object? parent = null;
            object? parentStore = null;
            try
            {
                parent = item.Parent;
                if (parent != null)
                {
                    folderPath = TryGetString(() => (string?)((dynamic)parent).FolderPath);
                    folderEntryId = TryReadFolderEntryId(parent);
                    parentStore = ((dynamic)parent).Store;
                    if (parentStore != null)
                    {
                        storeName = TryGetString(() => (string?)((dynamic)parentStore).DisplayName);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(parentStore);
                Release(parent);
            }

            string? internetMessageId = TryGetPropertyString(item, "http://schemas.microsoft.com/mapi/proptag/0x1035001F");
            string? headers = includeHeaders
                ? TryGetPropertyString(item, "http://schemas.microsoft.com/mapi/proptag/0x007D001F")
                : null;

            return new ComItemDetail(
                entryId,
                storeName,
                folderPath,
                itemClass,
                subject,
                senderName,
                senderAddress,
                received,
                sent,
                recipients,
                body,
                bodyTotal,
                bodyOrigin,
                attachmentInfos,
                size,
                isRead,
                conversationId,
                internetMessageId,
                headers,
                htmlBody,
                folderEntryId,
                recipientsComplete,
                attachmentsComplete);
        }

        /// <summary>
        /// The paths of all folders of one store. Needed for a shared mailbox and for an item that the index has under
        /// its folder's name alone: the index leaves out the folders above it there.
        /// </summary>
        public ComFolderPathList ListFolderPaths(string storeDisplayName, string? storeEntryId, int absoluteWalkCap)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            if (absoluteWalkCap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(absoluteWalkCap));
            }

            return _runner.Run(() =>
            {
                object? store = null;
                object? root = null;
                try
                {
                    store = FindStore(storeDisplayName, storeEntryId, out _);
                    root = store == null ? null : ((dynamic)store).GetRootFolder();
                    return root == null ? new ComFolderPathList(Array.Empty<string>()) : PathsFrom(root, absoluteWalkCap);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    return new ComFolderPathList(Array.Empty<string>(), incomplete: true);
                }
                finally
                {
                    Release(root);
                    Release(store);
                }
            });
        }

        /// <summary>
        /// The paths of the folders below this one. Runs on the STA thread; internal so that a test can hand it folders
        /// of its own.
        /// </summary>
        internal static ComFolderPathList PathsFrom(object root, int absoluteWalkCap)
        {
            List<string> paths = new List<string>();
            List<IReadOnlyList<string>> names = new List<IReadOnlyList<string>>();
            FolderWalk walk = new FolderWalk(
                folder =>
                {
                    paths.Add(folder.Path);
                    names.Add(folder.Names);
                    return true;
                },
                () => paths.Count < absoluteWalkCap);
            walk.Below(root);
            return new ComFolderPathList(paths, walk.LeftOut > 0 || walk.NotRead.Count > 0, names);
        }

        /// <summary>
        /// How deep a <see cref="FolderWalk"/> goes. A tree without an end would overflow the stack, which ends the
        /// process.
        /// </summary>
        public const int FolderWalkDepthGuard = 64;

        /// <summary>
        /// The order of folders and stores in a listing: by name, without regard to capitals, and then by position. Two
        /// folders side by side can have the same name. Without the position they could change places between two pages
        /// of <c>list_folders</c>, and one would be listed twice and the other never.
        /// </summary>
        public static int CompareSiblings((string Name, int Index) a, (string Name, int Index) b)
        {
            int byName = string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
            return byName != 0 ? byName : a.Index.CompareTo(b.Index);
        }

        private static string? TryGetSenderSmtp(dynamic item)
        {
            // PR_SENDER_SMTP_ADDRESS. For a sender in Exchange, SenderEmailAddress gives an X.500 name and no mail
            // address.
            string? smtp = TryGetPropertyString(item, "http://schemas.microsoft.com/mapi/proptag/0x5D01001F");
            if (!string.IsNullOrEmpty(smtp))
            {
                return smtp;
            }

            return TryGetString(() => (string?)item.SenderEmailAddress);
        }

        /// <summary>PR_MAPPING_SIGNATURE.</summary>
        private const string MappingSignatureSchema = "http://schemas.microsoft.com/mapi/proptag/0x0FF80102";

        /// <summary>PR_EMSMDB_SECTION_UID, also called PidTagExchangeProfileSectionId.</summary>
        private const string ExchangeProfileSectionSchema = "http://schemas.microsoft.com/mapi/proptag/0x3D150102";

        /// <summary>
        /// A binary property in hexadecimal; null when the object does not have it or it does not read.
        /// </summary>
        private static string? TryGetPropertyBinaryHex(object owner, string schemaName)
        {
            byte[]? bytes = BinaryValue(TryGetProperty(owner, schemaName));
            return bytes == null || bytes.Length == 0 ? null : Hex.Upper(bytes);
        }

        private static string? TryGetPropertyString(object owner, string schemaName) => TryGetProperty(owner, schemaName) as string;

        private static long? TryGetPropertyLong(object owner, string schemaName) => TryGetProperty(owner, schemaName) as int?;

        private static object? TryGetProperty(object owner, string schemaName)
        {
            return ComObjects.TryRead(() => ComObjects.GetProperty(owner, schemaName), out object? value) ? value : null;
        }

        /// <summary><see cref="ComObjects.IsCallFailure"/>.</summary>
        public static bool IsComCallFailure(Exception ex) => ComObjects.IsCallFailure(ex);

        /// <summary><see cref="ComObjects.IsRefusal"/>.</summary>
        internal static bool IsRefusal(Exception ex) => ComObjects.IsRefusal(ex);

        private static int FindTableColumn(dynamic table, string columnName)
        {
            object? columns = null;
            try
            {
                columns = table.Columns;
                dynamic cols = (dynamic)columns!;
                int count = cols.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? column = null;
                    try
                    {
                        column = cols[i];
                        string name = (string)((dynamic)column!).Name;
                        if (string.Equals(name, columnName, StringComparison.OrdinalIgnoreCase))
                        {
                            return i - 1;
                        }
                    }
                    finally
                    {
                        Release(column);
                    }
                }

                return -1;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return -1;
            }
            finally
            {
                Release(columns);
            }
        }

        private static string EscapeDaslValue(string value)
        {
            return value.Replace("'", "''");
        }

        /// <summary>
        /// Selects every item of a folder, because every item has a PR_MESSAGE_CLASS. For the two measurements below.
        /// </summary>
        private const string EveryItemFilter = "@SQL=(\"http://schemas.microsoft.com/mapi/proptag/0x001A001E\" like '%')";

        /// <summary>
        /// For a live test: sorts a folder's table by each of these properties in turn and reports what Outlook did. It
        /// shows whether <see cref="SweepSortProperties"/> still names properties that Outlook sorts by. Opens no item
        /// and changes nothing.
        /// <para>
        /// Each try gets a table of its own. In one that was sorted before, the date of the first row would not show
        /// what the next sort did.
        /// </para>
        /// </summary>
        /// <param name="storeDisplayName">The store, by its name.</param>
        /// <param name="folderPath">The folder's path within the store; the Inbox when null or empty.</param>
        /// <param name="sortProperties">
        /// The properties to try, in order; <see cref="DateSortProperties"/> when null or empty.
        /// </param>
        public ComTableSortProbe ProbeTableSort(
            string storeDisplayName,
            IReadOnlyList<string>? folderPath,
            IReadOnlyList<string>? sortProperties = null)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            IReadOnlyList<string> properties = sortProperties != null && sortProperties.Count > 0
                ? sortProperties
                : DateSortProperties;

            return _runner.Run(() =>
            {
                object? folderObject = null;
                try
                {
                    folderObject = ResolveProbeFolder(storeDisplayName, folderPath);
                    string folderLabel = TryGetString(() => (string?)((dynamic)folderObject!).Name) ?? "?";

                    ProbeOneTable(folderObject!, EveryItemFilter, null, out int rowCount, out ComTableSortAttempt baseline);
                    List<ComTableSortAttempt> attempts = new List<ComTableSortAttempt>();
                    for (int i = 0; i < properties.Count; i++)
                    {
                        ProbeOneTable(folderObject!, EveryItemFilter, properties[i], out int _, out ComTableSortAttempt attempt);
                        attempts.Add(attempt);
                    }

                    return new ComTableSortProbe(storeDisplayName, folderLabel, rowCount, baseline, attempts);
                }
                finally
                {
                    Release(folderObject);
                }
            });
        }

        /// <summary>
        /// One try on a new table: adds the column, sorts by it and reads the first row. The two are caught apart,
        /// because the question is which of them fails.
        /// </summary>
        private void ProbeOneTable(
            object folderObject,
            string filter,
            string? sortProperty,
            out int rowCount,
            out ComTableSortAttempt attempt)
        {
            rowCount = -1;
            object? table = null;
            bool columnAdded = false;
            string? columnError = null;
            bool sortApplied = false;
            string? sortError = null;
            DateTime? firstRowUtc = null;
            string? firstRowEntryId = null;

            try
            {
                dynamic folder = folderObject;
                table = folder.GetTable(filter);
                dynamic t = (dynamic)table!;

                try
                {
                    rowCount = (int)t.GetRowCount();
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    rowCount = -1;
                }

                if (sortProperty != null)
                {
                    object? columns = null;
                    object? column = null;
                    try
                    {
                        columns = t.Columns;
                        column = ((dynamic)columns!).Add(sortProperty);
                        columnAdded = true;
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        columnError = Describe(ex);
                    }
                    finally
                    {
                        Release(column);
                        Release(columns);
                    }

                    try
                    {
                        t.Sort(sortProperty, true);
                        sortApplied = true;
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        sortError = Describe(ex);
                    }
                }

                int entryIdIndex = FindTableColumn(t, "EntryID");
                int dateIndex = FindDateColumn(t, out string? dateProperty);
                if (!(bool)t.EndOfTable)
                {
                    object? row = null;
                    try
                    {
                        row = t.GetNextRow();
                        object[] values = (object[])((dynamic)row!).GetValues();
                        if (entryIdIndex >= 0 && entryIdIndex < values.Length)
                        {
                            firstRowEntryId = values[entryIdIndex] as string;
                        }

                        firstRowUtc = ReadRowDate(values, dateIndex, dateProperty);
                    }
                    finally
                    {
                        Release(row);
                    }
                }
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                sortError = sortError ?? Describe(ex);
            }
            finally
            {
                Release(table);
            }

            attempt = new ComTableSortAttempt(
                sortProperty, columnAdded, columnError, sortApplied, sortError, firstRowEntryId, firstRowUtc);
        }

        /// <summary>The folder that a measurement is about: the one named, or the store's Inbox.</summary>
        private object ResolveProbeFolder(string storeDisplayName, IReadOnlyList<string>? folderPath)
        {
            if (folderPath != null && folderPath.Count > 0)
            {
                object? walked = WalkToFolder(storeDisplayName, folderPath, out string? walkError);
                if (walked == null)
                {
                    throw new InvalidOperationException(
                        "Folder '" + string.Join("/", folderPath) + "' was not found in store '"
                        + storeDisplayName + "' (" + (walkError ?? "unknown") + ").");
                }

                return walked;
            }

            dynamic? store = FindStore(storeDisplayName, null, out string? storeError);
            if (store == null)
            {
                throw new InvalidOperationException("Store '" + storeDisplayName + "' was not found in Outlook (" + storeError + ").");
            }

            try
            {
                // Looked up without making one.
                string? storeId = TryGetString(() => (string?)store.StoreID);
                ComSpecialFolderStore special = new ComSpecialFolderStore((object)store, _namespace!, storeId);
                if (SpecialFolders.Resolve(special, SpecialFolders.OlFolderInbox, out object? inbox, out _)
                    != DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException(
                        "Store '" + storeDisplayName + "' has no Inbox that can be opened without creating one - "
                        + "name a folder to probe instead.");
                }

                return inbox!;
            }
            finally
            {
                Release(store);
            }
        }

        /// <summary>
        /// For a live test: gives the received time of one item as the folder's table has it, as
        /// <see cref="ComDateValue"/> reads it, and as the opened item has it. Together they show whether a table gives
        /// local time or UTC, which the value itself does not say. Changes nothing, and returns nothing of the mail's
        /// content.
        /// </summary>
        /// <param name="storeDisplayName">The store, by its name.</param>
        /// <param name="folderPath">The folder's path within the store; the Inbox when null or empty.</param>
        /// <param name="maxRowsExamined">
        /// How many rows to try for one that has both an EntryID and a date. A draft has no received time.
        /// </param>
        public ComTableDateKindProbe ProbeTableDateKind(
            string storeDisplayName,
            IReadOnlyList<string>? folderPath = null,
            int maxRowsExamined = 50)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            return _runner.Run(() =>
            {
                object? folderObject = null;
                object? table = null;
                try
                {
                    folderObject = ResolveProbeFolder(storeDisplayName, folderPath);
                    dynamic folder = folderObject!;
                    string folderLabel = TryGetString(() => (string?)folder.Name) ?? "?";
                    string? storeId = TryGetString(() => (string?)folder.StoreID);

                    table = folder.GetTable(EveryItemFilter);
                    dynamic t = (dynamic)table!;

                    int dateIndex = TryAddDateColumn(t, out string? dateProperty);
                    int entryIdIndex = FindTableColumn(t, "EntryID");
                    if (dateIndex < 0 || entryIdIndex < 0)
                    {
                        return ComTableDateKindProbe.Failed(
                            storeDisplayName,
                            folderLabel,
                            0,
                            "the table would not carry both an EntryID and a received-date column, so no item can "
                            + "be read two ways.");
                    }

                    int examined = 0;
                    while (!(bool)t.EndOfTable && examined < maxRowsExamined)
                    {
                        object? row = null;
                        try
                        {
                            examined++;
                            row = t.GetNextRow();
                            object[] values = (object[])((dynamic)row!).GetValues();
                            if (entryIdIndex >= values.Length
                                || !(values[entryIdIndex] is string entryId)
                                || entryId.Length == 0
                                || dateIndex >= values.Length
                                || !(values[dateIndex] is DateTime rawTableValue))
                            {
                                continue;
                            }

                            return ReadItemBothWays(
                                storeDisplayName, folderLabel, storeId, entryId, rawTableValue,
                                ReadRowDate(values, dateIndex, dateProperty), examined);
                        }
                        finally
                        {
                            Release(row);
                        }
                    }

                    return ComTableDateKindProbe.Failed(
                        storeDisplayName,
                        folderLabel,
                        examined,
                        "no row in the first " + examined.ToString(CultureInfo.InvariantCulture)
                        + " carried both an EntryID and a date, so there was nothing to read two ways.");
                }
                finally
                {
                    Release(table);
                    Release(folderObject);
                }
            });
        }

        /// <summary>Opens the item of a row and reads its own received time beside that of the row.</summary>
        private ComTableDateKindProbe ReadItemBothWays(
            string storeDisplayName,
            string folderLabel,
            string? storeId,
            string entryId,
            DateTime rawTableValue,
            DateTime? tableThroughHelper,
            int rowsExamined)
        {
            object? item = null;
            try
            {
                item = OpenItem(entryId, storeId);
                DateTime? itemRaw = TryGetDateTime(() => (DateTime)((dynamic)item!).ReceivedTime);
                return new ComTableDateKindProbe(
                    storeDisplayName,
                    folderLabel,
                    rowsExamined,
                    entryId,
                    rawTableValue,
                    rawTableValue.Kind.ToString(),
                    tableThroughHelper,
                    itemRaw,
                    itemRaw.HasValue ? itemRaw.Value.Kind.ToString() : "none",
                    ComDateValue.FromItemValue(itemRaw),
                    (int)TimeZoneInfo.Local.GetUtcOffset(rawTableValue).TotalMinutes,
                    itemRaw.HasValue
                        ? null
                        : "the item this row names has no readable ReceivedTime, so only the table half was read.");
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return ComTableDateKindProbe.Failed(
                    storeDisplayName, folderLabel, rowsExamined,
                    "the item the row names could not be opened: " + Describe(ex));
            }
            finally
            {
                Release(item);
            }
        }

        /// <summary>The type, the HRESULT and the message of a COM failure.</summary>
        private static string Describe(Exception ex)
        {
            string hresult = ex is COMException com
                ? " (0x" + com.HResult.ToString("X8", CultureInfo.InvariantCulture) + ")"
                : string.Empty;
            return ex.GetType().Name + hresult + ": " + ex.Message;
        }

        /// <summary>
        /// For the live tests: reads every mail of a store, with its text. Only for the small test mailbox, because in
        /// a large one it takes very long.
        /// </summary>
        public IReadOnlyList<ComWalkedItem> WalkStoreMailItems(string storeDisplayName)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            return _runner.Run(() =>
            {
                List<ComWalkedItem> result = new List<ComWalkedItem>();
                dynamic? store = FindStore(storeDisplayName, null, out string? storeError);
                if (store == null)
                {
                    throw new InvalidOperationException("Store not found by display name (" + storeError + ").");
                }

                object? root = null;
                try
                {
                    root = store.GetRootFolder();
                    FolderWalk walk = new FolderWalk(folder =>
                    {
                        AddMails(folder, result);
                        return true;
                    });
                    walk.From(root!);
                    if (walk.NotRead.Count > 0)
                    {
                        throw new InvalidOperationException(
                            "Outlook did not open every folder: " + ComNotRead.Join(walk.NotRead));
                    }
                }
                finally
                {
                    Release(root);
                    Release(store);
                }

                return (IReadOnlyList<ComWalkedItem>)result;
            });
        }

        private static void AddMails(WalkedFolder folder, List<ComWalkedItem> result)
        {
            object? items = null;
            try
            {
                items = ((dynamic)folder.Folder).Items;
                dynamic itemCollection = items!;
                int itemCount = itemCollection.Count;
                for (int i = 1; i <= itemCount; i++)
                {
                    object? item = null;
                    try
                    {
                        item = itemCollection[i];
                        if (!IsMailItem(item!))
                        {
                            continue;
                        }

                        dynamic mail = item!;

                        string entryId = (string)mail.EntryID;
                        string? subject = TryGetString(() => (string?)mail.Subject);
                        string? body = TryGetString(() => (string?)mail.Body);
                        result.Add(new ComWalkedItem(entryId, subject, body, ReceivedUtc(item), folder.Path, OlMailItemClass));
                    }
                    finally
                    {
                        Release(item);
                    }
                }
            }
            finally
            {
                Release(items);
            }
        }

        private static ComOpenResult Snapshot(object? itemObject)
        {
            if (itemObject == null)
            {
                throw new InvalidOperationException("GetItemFromID returned null.");
            }

            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            string? subject = TryGetString(() => (string?)item.Subject);
            DateTime? received = ReceivedUtc(itemObject);
            int? itemClass = ComObjects.TryGetValue(() => (int)item.Class);
            return new ComOpenResult(entryId, subject, received, itemClass);
        }

        /// <summary>
        /// A text, with an empty one given as null. Outlook gives an empty ConversationID for an item without a
        /// conversation, and <c>thread</c> refuses an empty one, so the answer has to leave it out.
        /// </summary>
        private static string? TryGetNonEmptyString(Func<string?> getter)
        {
            string? value = TryGetString(getter);
            return string.IsNullOrWhiteSpace(value) ? null : value;
        }

        /// <summary><see cref="ComObjects.TryGetString"/>.</summary>
        internal static string? TryGetString(Func<string?> getter) => ComObjects.TryGetString(getter);

        /// <summary>
        /// A moment; null when Outlook refuses it, and for 4501-01-01, by which Outlook means "none".
        /// </summary>
        private static DateTime? TryGetDateTime(Func<DateTime> getter)
        {
            return ComObjects.TryRead(getter, out DateTime value) && value.Year < 4500 ? value : (DateTime?)null;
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
                            LeaveOutcome = leave.Reason + "; " + leave.OthersAttached.ToString(CultureInfo.InvariantCulture) + " other session(s) attached";
                        }

                        return leave;
                    },
                    out RegistryAccess access);
                LastRegistryAccess = access.ToString();

                if (_composeSurfacePin != null && _ownPinWindow == 0 && StartedOutlook && verdict.OthersAttached == 0)
                {
                    // This session's pin whose window did not read was never recorded, so no other session will close
                    // it.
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

        internal static void Release(object? comObject) => ComObjects.Release(comObject);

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
    }
}
