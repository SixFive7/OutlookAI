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

        // Made on Outlook's UI thread, so that a call from another thread can get there. Never shown.
        private System.Windows.Forms.Control _uiMarshalControl;

        internal System.Windows.Forms.Control UiMarshalControl
        {
            get { return _uiMarshalControl; }
        }

        /// <summary>
        /// Releases a COM reference. Never throws: it is called in finally blocks, where an exception would replace the one that
        /// matters.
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
        /// For an Outlook opened while setup, or the uninstaller, is at work, which can take minutes. Nothing starts under it: the
        /// updater would fetch the version that is being installed, and the pass over the AI apps would run beside setup's own. The
        /// start-up runs once it is done, unless no install folder is recorded then, as after the uninstaller. The ribbon's buttons
        /// work meanwhile.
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
            UpdateService.Start();
            ThemeService.StartWatching();

            // Tuning must never break the add-in's start.
            try { OutlookTuningService.ReconcileOnStartup(); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Tuning reconcile: " + ex.Message); }

            // Off the UI thread, because it reads every account of every profile. After the reconcile, which at a start takes away the
            // sign that Outlook has to restart.
            System.Threading.Tasks.Task.Run(() => OutlookTuningService.UnlockEarlierPolicy());

            // Off the UI thread: RegisterAI reads every AI app it knows, and where the mail server's .NET runtime is missing this pass
            // fetches it first, which can take minutes. It uses no Outlook object, so a worker thread may run it.
            try
            {
                System.Threading.Tasks.Task.Run(() => McpRegistrationService.ReconcileClients(McpClientPass.Launch));
            }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("MCP client reconcile start: " + ex.Message); }

            // Windows can be open already: Outlook opened while setup was at work, or the add-in was switched on later. Each is
            // listened to like one that opens from now on, so that its pane goes when it closes.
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

            // Last, because it says that everything above has run.
            WriteStartupStamp();
        }

        /// <summary>
        /// Tells OutlookAI's mail server that the add-in has finished starting in this Outlook: this process's id, then the time.
        /// The server waits for it before it opens a mailbox in an Outlook that has just started, because mailboxes opened while the
        /// add-ins still start can deadlock Outlook. The server takes the pair only when the id is this process's and the time is not
        /// before its start, so a reader between the two writes sees no stamp. One that cannot be written only makes the server wait
        /// longer.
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

                // Unlike a mail window's pane, the one here does not own the reference to its window, so that is released here.
                Outlook.ExplorerEvents_10_CloseEventHandler closeHandler = null;
                closeHandler = () =>
                {
                    try
                    {
                        hooked.StopListening();
                        events.Close -= closeHandler;
                        RemovePaneForWindow(explorer);
                        bool wasTracked = UnhookExplorer(explorer);
                        // Only when it was still listed: otherwise the shutdown has released it.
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
            // A window that is listened to is released when it closes, or at the shutdown.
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

                    // The pane owns the reference to its window and releases it when it goes. Without a pane it is released here.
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

        /// <param name="context">The window, a reference of its own: the pane of a mail window keeps it, and with a pane there already it is let go of here.</param>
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
