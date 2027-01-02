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

        /// <summary>
        /// Another reference to the same COM object, as Office hands one out: whoever takes it lets go of it, whatever becomes of
        /// the first one.
        /// </summary>
        internal static object AnotherReference(object obj)
        {
            if (obj == null)
                return null;
            IntPtr unknown = Marshal.GetIUnknownForObject(obj);
            try { return Marshal.GetObjectForIUnknown(unknown); }
            finally { Marshal.Release(unknown); }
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
            // A person writes mail and opens OutlookAI Settings while setup is at work too, so what those need is there at once.
            MakeUiMarshalControl();
            // Outlook does not raise the add-in's Shutdown event when it closes, only this one.
            ((Outlook.ApplicationEvents_11_Event)Application).Quit += SettingsDialog.CloseIfOpen;
            ThemeService.StartWatching();
            ListenToWindows();

            if (InstallerRunning.Now())
                StartUpOnceSetupIsDone();
            else
                StartUp();
        }

        /// <summary>
        /// For an Outlook opened while setup, or the uninstaller, is at work, which can take minutes. The updater would fetch the
        /// version that is being installed, the pass over the AI apps would run beside setup's own, and the tuning would write
        /// settings while the uninstaller has them set aside. So these start once it is done, unless no install folder is recorded
        /// then, as after the uninstaller. Each mail has its pane meanwhile.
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

            // Last, because it says that the add-in has started.
            WriteStartupStamp();
        }

        /// <summary>
        /// Gives the mails their panes. Windows are open already when a person switches the add-in on in an Outlook that runs. Each is
        /// listened to like one that opens from now on, so that its pane goes when it closes.
        /// </summary>
        private void ListenToWindows()
        {
            try
            {
                _inspectors = this.Application.Inspectors;
                _inspectors.NewInspector += Inspectors_NewInspector;
                for (int i = 1; i <= _inspectors.Count; i++)
                    Inspectors_NewInspector(_inspectors[i]);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Mail windows: " + ex.Message);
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
                System.Diagnostics.Debug.WriteLine("Main windows: " + ex.Message);
            }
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
                int processId;
                using (var self = System.Diagnostics.Process.GetCurrentProcess())
                    processId = self.Id;
                WindowsRegistry.Live.Write(AddInServerContract.AddInKeyPath, AddInServerContract.AddInStartupProcessIdValueName, processId);
                WindowsRegistry.Live.Write(AddInServerContract.AddInKeyPath, AddInServerContract.AddInStartupCompleteUtcValueName,
                    DateTime.UtcNow.ToString("o", System.Globalization.CultureInfo.InvariantCulture));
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

        private bool HookExplorer(Outlook.Explorer explorer)
        {
            try
            {
                if (_hookedExplorers.Exists(hookedBefore => ComObjects.SameObject(hookedBefore.Explorer, explorer)))
                    return false;
                var hooked = new HookedExplorer(explorer, this);
                var events = (Outlook.ExplorerEvents_10_Event)explorer;

                Outlook.ExplorerEvents_10_CloseEventHandler closeHandler = null;
                closeHandler = () =>
                {
                    try
                    {
                        hooked.StopListening();
                        events.Close -= closeHandler;
                    }
                    catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Main window closing: " + ex.Message); }

                    RemovePaneForWindow(explorer);
                    // Only when it was still listed: otherwise the shutdown has released it.
                    if (_hookedExplorers.Remove(hooked))
                        ReleaseCom(explorer);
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
                var opened = new PaneForNewWindow(() => IsOnTheScreen(inspector), () => ShowTaskPaneForInspector(inspector));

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
                    try
                    {
                        opened.Closed();
                        StopWhenDone();
                        events.Close -= closeHandler;
                    }
                    catch (Exception ex) { System.Diagnostics.Debug.WriteLine("Mail window closing: " + ex.Message); }

                    RemovePaneForWindow(inspector);
                    ReleaseCom(inspector);
                };

                events.Activate += activateHandler;
                events.Close += closeHandler;
                watch.Start();

                void StopWhenDone()
                {
                    if (!opened.IsDone)
                        return;
                    watch.Dispose();
                    events.Activate -= activateHandler;
                }
            }
            catch
            {
                ShowTaskPaneForInspector(inspector);
                ReleaseCom(inspector);
            }
        }

        private static bool IsOnTheScreen(Outlook.Inspector inspector)
        {
            IntPtr window = NativeWindows.WindowOf(inspector);
            return window != IntPtr.Zero && NativeWindows.IsWindowVisible(window);
        }

        /// <summary>Gives the window its pane, when its mail is one that is being written. False when that failed.</summary>
        private bool ShowTaskPaneForInspector(Outlook.Inspector inspector)
        {
            object item = null;
            try
            {
                // The ribbon's button can have been first. A pane it opened stays as it was left.
                if (FindPaneForWindow(inspector) != null)
                    return true;

                item = inspector.CurrentItem;
                if (item is Outlook.MailItem mail && !mail.Sent)
                {
                    AITaskPane pane = MakePane(item, inspector: inspector);
                    if (_requestLeft.OpenedInAWindow(pane, _clock.Elapsed))
                        pane.SayTheRequestLeft();
                }
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("ShowTaskPaneForInspector error: " + ex.Message);
                return false;
            }
            finally
            {
                ReleaseCom(item);
            }
        }

        /// <summary>Makes the pane of a window and shows it: of a mail's own window, or of a main window with a reply in it.</summary>
        private AITaskPane MakePane(object mail, Outlook.Inspector inspector = null, Outlook.Explorer explorer = null)
        {
            object window = (object)inspector ?? explorer;
            var control = new AITaskPane(mail, inspector, explorer);
            try
            {
                CustomTaskPane pane = CustomTaskPanes.Add(control, "AI Assistant", window);
                pane.Width = control.PreferredHostWidth;
                pane.VisibleChanged += TaskPane_VisibleChanged;
                pane.Visible = true;
                return control;
            }
            catch
            {
                // Half made it would count as the window's pane, and the next look would make no other. And it listens to the
                // theme, the prompts and the updater, which would keep it until Outlook closes.
                RemovePaneForWindow(window);
                control.Dispose();
                throw;
            }
        }

        private void RemovePaneForWindow(object window)
        {
            try
            {
                var pane = FindPaneForWindow(window);
                if (pane != null)
                {
                    pane.VisibleChanged -= TaskPane_VisibleChanged;
                    this.CustomTaskPanes.Remove(pane);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("RemovePaneForWindow: " + ex.Message);
            }
        }

        /// <param name="explorer">The window the reply opened in; the add-in's own reference, which it keeps.</param>
        /// <param name="item">The reply, which is let go of here: the pane asks its window for it again.</param>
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

                MakePane(item, explorer: explorer);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("InlineResponse error: " + ex.Message);
            }
            finally
            {
                ReleaseCom(item);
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

        /// <param name="context">The window, a reference that is let go of here.</param>
        public void ToggleTaskPane(object context)
        {
            object reply = null;
            try
            {
                var existingPane = FindPaneForWindow(context);
                if (existingPane != null)
                {
                    existingPane.Visible = !existingPane.Visible;
                }
                else if (context is Outlook.Inspector inspector)
                {
                    ShowTaskPaneForInspector(inspector);
                }
                else if (context is Outlook.Explorer explorer)
                {
                    reply = explorer.ActiveInlineResponse;
                    if (reply is Outlook.MailItem)
                        MakePane(reply, explorer: explorer);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("ToggleTaskPane error: " + ex.Message);
            }
            finally
            {
                ReleaseCom(reply);
                ReleaseCom(context);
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
