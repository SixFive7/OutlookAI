// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Office.Tools;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;
using OutlookAI.TaskPane;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI
{
    public partial class ThisAddIn
    {
        /// <summary>How often a start that found setup at work looks whether it is done.</summary>
        private const int SetupWatchMs = 2000;

        /// <summary>
        /// Without this a screen reader hears that the pane says something, and not what. Windows Forms gives it a label's
        /// text only in a program built for .NET 4.8, and takes the add-in for one built for 4.0, because VSTO makes its
        /// application domain without saying which. It holds in that domain alone, and Windows Forms looks at it once.
        /// </summary>
        static ThisAddIn()
        {
            foreach (string improvements in new[] { "", ".2", ".3" })
                AppContext.SetSwitch("Switch.UseLegacyAccessibilityFeatures" + improvements, false);
        }

        private System.Windows.Forms.Timer _setupWatch;
        private Outlook.Inspectors _inspectors;
        private Outlook.Explorers _explorers;
        private readonly List<HookedExplorer> _hookedExplorers = new List<HookedExplorer>();
        private readonly RequestLeftBehind _requestLeft = new RequestLeftBehind();
        private readonly System.Diagnostics.Stopwatch _clock = System.Diagnostics.Stopwatch.StartNew();
        private Ribbon _ribbon;

        /// <summary>The ribbon's callbacks, once Office has asked for them; the automation surface reads the toggle through them.</summary>
        internal Ribbon RibbonCallbacks => _ribbon;

        internal Microsoft.Office.Core.IRibbonUI RibbonUI { get; set; }

        // Created on Outlook's main UI thread during startup; lets code that may run on a
        // non-UI thread (the COMAddIn.Object automation surface — out-of-process COM calls
        // arrive on RPC worker threads) marshal UI work onto the UI thread. Never shown.
        private System.Windows.Forms.Control _uiMarshalControl;

        internal System.Windows.Forms.Control UiMarshalControl
        {
            get { return _uiMarshalControl; }
        }

        /// <summary>
        /// Releases a COM reference through OutlookAI.Core's <see cref="ComObjects.Release"/>, and
        /// never throws: a release that fails is logged, because the add-in releases in finally
        /// blocks inside Outlook's own process, where an exception would replace the one that matters.
        /// </summary>
        internal static void ReleaseCom(object obj)
        {
            try { ComObjects.Release(obj); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("ReleaseCom: " + ex.Message); }
        }

        /// <summary>The name of the profile this Outlook runs with; null when it does not say. On Outlook's UI thread.</summary>
        internal static string RunningProfile()
        {
            Outlook.NameSpace session = null;
            try
            {
                session = Globals.ThisAddIn.Application.Session;
                return session.CurrentProfileName;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("RunningProfile: " + ex.Message);
                return null;
            }
            finally
            {
                ReleaseCom(session);
            }
        }

        internal CustomTaskPane FindPaneForWindow(object window)
        {
            foreach (CustomTaskPane pane in this.CustomTaskPanes)
            {
                object paneWindow = null;
                try
                {
                    paneWindow = pane.Window;
                    if (ComObjects.SameObject(paneWindow, window))
                        return pane;
                }
                catch (Exception ex) { System.Diagnostics.Debug.WriteLine("FindPaneForWindow: " + ex.Message); }
                finally
                {
                    ReleaseCom(paneWindow);
                }
            }
            return null;
        }

        private void InvalidateRibbonToggle()
        {
            if (_ribbon != null)
            {
                _ribbon.InvalidateAll("btnAICompose");
                _ribbon.InvalidateAll("btnAIInline");
            }
        }

        private void TaskPane_VisibleChanged(object sender, EventArgs e)
        {
            InvalidateRibbonToggle();
        }

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            // OutlookAI Settings can open while setup is at work, so these two do not wait for the start-up.
            MakeUiMarshalControl();
            // Outlook does not raise the add-in's Shutdown event when it closes, only this one.
            ((Outlook.ApplicationEvents_11_Event)Application).Quit += SettingsDialog.CloseIfOpen;

            if (InstallerRunning.Now())
                StartUpOnceSetupIsDone();
            else
                StartUp();
        }

        /// <summary>
        /// Outlook opened while setup, or the uninstaller, is at work. Nothing starts under it: the updater
        /// would fetch the version that is being installed, and the pass over the AI apps would run beside
        /// setup's own. The start-up runs as soon as it is done, unless it was the uninstaller, after which no
        /// install folder is recorded. The ribbon's buttons work meanwhile. Until 2026-12-28 such an Outlook had
        /// no start-up at all, and setup can take minutes: it fetches the mail server's .NET runtime.
        /// </summary>
        private void StartUpOnceSetupIsDone()
        {
            _setupWatch = new System.Windows.Forms.Timer { Interval = SetupWatchMs };
            _setupWatch.Tick += (sender, e) =>
            {
                if (InstallerRunning.Now())
                    return;
                StopSetupWatch();
                try
                {
                    if (McpClientRegistrar.InstalledDirectory() != null)
                        StartUp();
                }
                catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Start-up after setup: " + ex.Message); }
            };
            _setupWatch.Start();
        }

        private void StopSetupWatch()
        {
            _setupWatch?.Dispose();
            _setupWatch = null;
        }

        private void MakeUiMarshalControl()
        {
            try
            {
                _uiMarshalControl = new System.Windows.Forms.Control();
                var forceHandle = _uiMarshalControl.Handle; // force creation on the UI thread
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("UI marshal control: " + ex.Message);
                _uiMarshalControl = null;
            }
        }

        private void StartUp()
        {
            // No Claude Code warm-up here any more (Q182 (a), decided by the maintainer 2026-11-18). Every
            // Outlook start - the ones OutlookAI's mail server makes for an agent included - ran a whole
            // Claude Code session from inside OUTLOOK.EXE, in system32 when Outlook was started over COM,
            // and it did not stay warm: on 2026-11-15 it sent the prompt "-" to the model and exited
            // 3.3 s later. Nor does any request warm one up for the next since 224 (a), 2026-11-30: each
            // starts its own process (ClaudeService.ExecutePrompt).
            UpdateService.Start();
            ThemeService.StartWatching();

            // Keep the user's Outlook tuning (search / caching / OST headroom) applied.
            // Registry-only, idempotent, and never throws out of its public surface, but
            // guard anyway: tuning must never be able to break add-in startup.
            try { OutlookTuningService.ReconcileOnStartup(); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Tuning reconcile: " + ex.Message); }

            // What an earlier OutlookAI locked by policy unlocks by itself (question 293 (b), 2026-12-31). Off the UI thread, because
            // it reads every account of every profile first; registry alone, like the reconcile above, and after it, because a
            // reconcile at the start takes away the sign that Outlook has to restart.
            System.Threading.Tasks.Task.Run(() => OutlookTuningService.UnlockEarlierPolicy());

            // Keep the mail server registered in the AI apps on this PC as OutlookAI Settings say, at
            // every Outlook start - the maintainer's "re-done if need be on every install, update and
            // launch" (Q250, Q252, 2026-12-15). Off the UI thread, unlike the tuning reconcile above:
            // it runs RegisterAI, which reads every app it knows and writes only where an entry
            // differs, and Outlook startup must not wait on it. Where the mail server's .NET runtime is
            // missing, because setup could not download it, this pass fetches that first, which can
            // take minutes. It touches no COM and no
            // Outlook object model, so running it on a worker thread does not disturb the add-in's
            // COM ownership rules.
            try
            {
                System.Threading.Tasks.Task.Run(() => McpRegistrationService.ReconcileClients(McpClientPass.Launch));
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("MCP client reconcile start: " + ex.Message); }

            // Windows can be open already: Outlook opened while setup was at work, which can take minutes, or the add-in was
            // switched on later. Each is listened to as one that opens from now on, so that its pane goes when it closes.
            _inspectors = this.Application.Inspectors;
            _inspectors.NewInspector += Inspectors_NewInspector;
            try
            {
                for (int i = 1; i <= _inspectors.Count; i++)
                    Inspectors_NewInspector(_inspectors[i]);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Mail windows open at the start: " + ex.Message);
            }

            try
            {
                _explorers = this.Application.Explorers;
                _explorers.NewExplorer += Explorers_NewExplorer;
                for (int i = 1; i <= _explorers.Count; i++)
                    Explorers_NewExplorer(_explorers[i]);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Explorer event hookup failed: " + ex.Message);
            }

            // Last, once everything above has run: the start-up stamp.
            WriteStartupStamp();
        }

        /// <summary>
        /// Tells OutlookAI's mail server that the add-in has finished starting inside this Outlook (Q175 (a),
        /// decided by the maintainer 2026-11-18): this process's id, then the time. The server opens no
        /// mailbox in an Outlook that started less than about 20 s ago, or whose add-in has not stamped its
        /// start, or whose main thread is busy - on 2026-11-15 an Outlook started for an agent deadlocked
        /// because mailboxes were opened while its add-ins were still starting. The server takes the pair
        /// as this Outlook's only when the id is this process's and the time is not before it started, so a
        /// reader between the two writes sees no stamp rather than a wrong one. Registry only, and it never
        /// throws: a stamp that cannot be written costs the server a longer wait, never this start.
        /// </summary>
        private static void WriteStartupStamp()
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(AddInServerContract.AddInKeyPath))
                {
                    if (key == null)
                        return;
                    int processId;
                    using (var self = System.Diagnostics.Process.GetCurrentProcess())
                        processId = self.Id;
                    key.SetValue(AddInServerContract.AddInStartupProcessIdValueName, processId, Microsoft.Win32.RegistryValueKind.DWord);
                    key.SetValue(
                        AddInServerContract.AddInStartupCompleteUtcValueName,
                        DateTime.UtcNow.ToString("o", System.Globalization.CultureInfo.InvariantCulture),
                        Microsoft.Win32.RegistryValueKind.String);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Start-up stamp: " + ex.Message);
            }
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            StopSetupWatch();

            try { SettingsDialog.CloseIfOpen(); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Settings close on shutdown: " + ex.Message); }

            try { _uiMarshalControl?.Dispose(); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("UI marshal dispose: " + ex.Message); }
            _uiMarshalControl = null;

            UpdateService.Stop();
            ThemeService.StopWatching();

            if (_inspectors != null)
                _inspectors.NewInspector -= Inspectors_NewInspector;

            if (_explorers != null)
                _explorers.NewExplorer -= Explorers_NewExplorer;

            foreach (var hooked in _hookedExplorers)
            {
                try { hooked.StopListening(); }
                catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Unhook explorer: " + ex.Message); }
                ReleaseCom(hooked.Explorer);
            }
            _hookedExplorers.Clear();

            ReleaseCom(_inspectors);
            _inspectors = null;
            ReleaseCom(_explorers);
            _explorers = null;
        }

        /// <summary>
        /// A main window the add-in listens to. Outlook does not say from which window a reply's events come, and the active
        /// one can be another, with a reply of its own; so each window has handlers that know theirs.
        /// </summary>
        private sealed class HookedExplorer
        {
            private readonly Outlook.ExplorerEvents_10_InlineResponseEventHandler _opened;
            private readonly Outlook.ExplorerEvents_10_InlineResponseCloseEventHandler _closed;

            internal HookedExplorer(Outlook.Explorer explorer, ThisAddIn addIn)
            {
                Explorer = explorer;
                _opened = item => addIn.Explorer_InlineResponse(explorer, item);
                _closed = () => addIn.Explorer_InlineResponseClose(explorer);
                var events = (Outlook.ExplorerEvents_10_Event)explorer;
                events.InlineResponse += _opened;
                events.InlineResponseClose += _closed;
            }

            internal Outlook.Explorer Explorer { get; }

            internal void StopListening()
            {
                var events = (Outlook.ExplorerEvents_10_Event)Explorer;
                events.InlineResponse -= _opened;
                events.InlineResponseClose -= _closed;
            }
        }

        /// <summary>The add-in's own reference to a main window, or null while it does not listen to it.</summary>
        private HookedExplorer FindHooked(Outlook.Explorer explorer)
        {
            foreach (var hooked in _hookedExplorers)
            {
                if (ComObjects.SameObject(hooked.Explorer, explorer))
                    return hooked;
            }
            return null;
        }

        private bool HookExplorer(Outlook.Explorer explorer)
        {
            try
            {
                if (FindHooked(explorer) != null)
                    return false;
                var hooked = new HookedExplorer(explorer, this);
                var events = (Outlook.ExplorerEvents_10_Event)explorer;

                // Mirror the Inspector close pattern: when the Explorer window closes, dispose its
                // inline pane (stops the pane's timer + unsubscribes it from theme changes), unhook
                // the events, drop it from _hookedExplorers, and release the RCW. Unlike inspector
                // panes, the inline pane does not own the explorer RCW, so we always release here.
                Outlook.ExplorerEvents_10_CloseEventHandler closeHandler = null;
                closeHandler = () =>
                {
                    try
                    {
                        hooked.StopListening();
                        events.Close -= closeHandler;
                        RemovePaneForWindow(explorer);
                        bool wasTracked = UnhookExplorer(explorer);
                        // Release only if we removed it from _hookedExplorers here, so we never
                        // double-release an explorer the shutdown path already released.
                        if (wasTracked)
                            ReleaseCom(explorer);
                    }
                    catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Explorer close cleanup: " + ex.Message); }
                };
                events.Close += closeHandler;

                _hookedExplorers.Add(hooked);
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("HookExplorer failed: " + ex.Message);
                return false;
            }
        }

        private bool UnhookExplorer(Outlook.Explorer explorer)
        {
            bool removed = false;
            for (int i = _hookedExplorers.Count - 1; i >= 0; i--)
            {
                if (ComObjects.SameObject(_hookedExplorers[i].Explorer, explorer))
                {
                    _hookedExplorers.RemoveAt(i);
                    removed = true;
                }
            }
            return removed;
        }

        private void Explorers_NewExplorer(Outlook.Explorer explorer)
        {
            // _hookedExplorers takes ownership when hooked (released at shutdown); otherwise
            // release this RCW so an already-hooked / failed-hook explorer doesn't leak.
            if (!HookExplorer(explorer))
                ReleaseCom(explorer);
        }

        private void Inspectors_NewInspector(Outlook.Inspector inspector)
        {
            try
            {
                var events = (Outlook.InspectorEvents_10_Event)inspector;
                var watch = new System.Windows.Forms.Timer { Interval = PaneForNewWindow.LookEveryMs };
                var opened = new PaneForNewWindow(() => IsOnTheScreen(inspector), () => ShowTaskPaneForInspector(inspector) != null);

                Outlook.InspectorEvents_10_ActivateEventHandler activateHandler = null;
                Outlook.InspectorEvents_10_CloseEventHandler closeHandler = null;

                activateHandler = () =>
                {
                    opened.Activated();
                    StopWhenDone();
                };
                watch.Tick += (sender, e) =>
                {
                    opened.Look();
                    StopWhenDone();
                };
                closeHandler = () =>
                {
                    opened.Closed();
                    StopWhenDone();
                    events.Close -= closeHandler;

                    // The pane (if present) owns the inspector RCW and releases it on dispose;
                    // release here only when no pane took ownership, to avoid over-releasing.
                    if (!RemovePaneForWindow(inspector))
                        ReleaseCom(inspector);
                };

                events.Activate += activateHandler;
                events.Close += closeHandler;
                watch.Start();

                void StopWhenDone()
                {
                    if (!opened.IsDone)
                        return;
                    events.Activate -= activateHandler;
                    watch.Dispose();
                }
            }
            catch
            {
                if (ShowTaskPaneForInspector(inspector) != true)
                    ReleaseCom(inspector);
            }
        }

        private static bool IsOnTheScreen(Outlook.Inspector inspector)
        {
            IntPtr window = NativeWindows.WindowOf(inspector);
            return window != IntPtr.Zero && NativeWindows.IsWindowVisible(window);
        }

        /// <summary>Gives the window its pane. True when it has one, false when its mail needs none, null when that failed.</summary>
        private bool? ShowTaskPaneForInspector(Outlook.Inspector inspector)
        {
            Outlook.MailItem mailItem = null;
            try
            {
                // The ribbon's button works before the add-in listens to the window. A pane it opened stays as it was left.
                if (FindPaneForWindow(inspector) != null)
                    return true;

                object rawItem = inspector.CurrentItem;
                mailItem = rawItem as Outlook.MailItem;
                if (mailItem == null)
                {
                    ReleaseCom(rawItem);
                    return false;
                }
                if (mailItem.Sent)
                    return false;

                var taskPaneControl = new AITaskPane(mailItem, inspector: inspector);
                var customTaskPane = this.CustomTaskPanes.Add(taskPaneControl, "AI Assistant", inspector);
                customTaskPane.Width = taskPaneControl.PreferredHostWidth;
                customTaskPane.VisibleChanged += TaskPane_VisibleChanged;
                customTaskPane.Visible = true;
                if (_requestLeft.OpenedInAWindow(taskPaneControl, _clock.Elapsed))
                    taskPaneControl.SayTheRequestLeft();
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("ShowTaskPaneForInspector error: " + ex.Message);
                return null;
            }
            finally
            {
                ReleaseCom(mailItem);
            }
        }

        private bool RemovePaneForWindow(object window)
        {
            try
            {
                var pane = FindPaneForWindow(window);
                if (pane != null)
                {
                    pane.VisibleChanged -= TaskPane_VisibleChanged;
                    this.CustomTaskPanes.Remove(pane);
                    return true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("RemovePaneForWindow: " + ex.Message);
            }
            return false;
        }

        /// <param name="explorer">The window the reply opened in; the add-in's own reference, which it keeps.</param>
        private void Explorer_InlineResponse(Outlook.Explorer explorer, object item)
        {
            try
            {
                if (!(item is Outlook.MailItem))
                    return;

                var existingPane = FindPaneForWindow(explorer);
                if (existingPane != null)
                {
                    if (existingPane.Control is AITaskPane ctrl)
                    {
                        EndRequestOf(ctrl);
                        ctrl.ResetForNewEmail(item);
                        if (_requestLeft.ReplyIsBack(ctrl))
                            ctrl.SayTheRequestLeft();
                    }
                    existingPane.Visible = true;
                    return;
                }

                var taskPaneControl = new AITaskPane(item, explorer: explorer);
                var customTaskPane = this.CustomTaskPanes.Add(taskPaneControl, "AI Assistant", explorer);
                customTaskPane.Width = taskPaneControl.PreferredHostWidth;
                customTaskPane.VisibleChanged += TaskPane_VisibleChanged;
                customTaskPane.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("InlineResponse error: " + ex.Message);
            }
        }

        private void Explorer_InlineResponseClose(Outlook.Explorer explorer)
        {
            try
            {
                var pane = FindPaneForWindow(explorer);
                if (pane != null)
                {
                    // The reply is gone, the pane is only hidden: its request must not outlive it.
                    if (pane.Control is AITaskPane ctrl)
                        EndRequestOf(ctrl);
                    pane.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("InlineResponseClose error: " + ex.Message);
            }
        }

        /// <summary>Ends the request of a pane whose reply left the reading pane, and has the right pane say so.</summary>
        private void EndRequestOf(AITaskPane pane)
        {
            if (pane.EndRequestWithItsReply())
                (_requestLeft.Ended(pane, _clock.Elapsed) as AITaskPane)?.SayTheRequestLeft();
        }

        /// <param name="context">The window, a reference of its own: a new pane keeps it, and with a pane there already it is let go of here.</param>
        public void ToggleTaskPane(object context)
        {
            try
            {
                var existingPane = FindPaneForWindow(context);
                if (existingPane != null)
                {
                    existingPane.Visible = !existingPane.Visible;
                    ReleaseCom(context);
                    return;
                }

                var asInspector = context as Outlook.Inspector;
                var asExplorer = context as Outlook.Explorer;

                if (asInspector != null)
                {
                    Outlook.MailItem mailItem = null;
                    try
                    {
                        object rawItem = asInspector.CurrentItem;
                        mailItem = rawItem as Outlook.MailItem;
                        if (mailItem == null)
                        {
                            ReleaseCom(rawItem);
                        }
                        else if (!mailItem.Sent)
                        {
                            var taskPaneControl = new AITaskPane(mailItem, inspector: asInspector);
                            var customTaskPane = this.CustomTaskPanes.Add(taskPaneControl, "AI Assistant", asInspector);
                            customTaskPane.Width = taskPaneControl.PreferredHostWidth;
                            customTaskPane.VisibleChanged += TaskPane_VisibleChanged;
                            customTaskPane.Visible = true;
                        }
                    }
                    finally
                    {
                        ReleaseCom(mailItem);
                    }
                }
                else if (asExplorer != null)
                {
                    Outlook.MailItem inlineItem = null;
                    try
                    {
                        object rawInline = asExplorer.ActiveInlineResponse;
                        inlineItem = rawInline as Outlook.MailItem;
                        if (inlineItem == null)
                        {
                            ReleaseCom(rawInline);
                        }
                        else
                        {
                            var taskPaneControl = new AITaskPane(inlineItem, explorer: FindHooked(asExplorer)?.Explorer ?? asExplorer);
                            var customTaskPane = this.CustomTaskPanes.Add(taskPaneControl, "AI Assistant", asExplorer);
                            customTaskPane.Width = taskPaneControl.PreferredHostWidth;
                            customTaskPane.VisibleChanged += TaskPane_VisibleChanged;
                            customTaskPane.Visible = true;
                        }
                    }
                    finally
                    {
                        ReleaseCom(inlineItem);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("ToggleTaskPane error: " + ex.Message);
            }
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            _ribbon = new Ribbon();
            return _ribbon;
        }

        // Exposes a small automation object on COMAddIn.Object so out-of-process callers
        // (unattended verification, future tooling) can open/close the settings dialog and
        // read tuning state without driving the ribbon UI.
        private AddInAutomation _automation;

        protected override object RequestComAddInAutomationService()
        {
            if (_automation == null)
                _automation = new AddInAutomation();
            return _automation;
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
