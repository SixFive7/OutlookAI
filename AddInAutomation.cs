// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI
{
    /// <summary>
    /// What another program can ask of the add-in through COMAddIn.Object: to open and close OutlookAI Settings, whether Outlook
    /// has to restart, and to read and press a compose window's AI Assistant toggle without driving the ribbon.
    /// </summary>
    [ComVisible(true)]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IAddInAutomation
    {
        void OpenSettings();
        void CloseSettings();
        bool IsSettingsOpen();
        bool GetRestartNeeded();

        /// <summary>
        /// The compose ribbon's AI Assistant toggle for the open compose window showing the item with
        /// <paramref name="entryId"/>, as the ribbon's own getPressed callback answers Office: whether
        /// that window's pane shows. False when no such window is open.
        /// </summary>
        bool IsAIAssistantPressed(string entryId);

        /// <summary>That window's toggle pressed, as a click presses it: its pane shown, or hidden.</summary>
        void ToggleAIAssistant(string entryId);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class AddInAutomation : IAddInAutomation
    {
        // A call from another process arrives on an RPC thread. A window made there has no message loop, so it would show and
        // never answer.
        private static void OnUiThread(Action action)
        {
            var ui = Globals.ThisAddIn?.UiMarshalControl;
            try
            {
                if (ui != null && !ui.IsDisposed && ui.InvokeRequired)
                {
                    ui.Invoke(action);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Automation marshal: " + ex.Message);
                return;
            }
            action();
        }

        public void OpenSettings()
        {
            string problem = null;
            OnUiThread(() => problem = TaskPane.SettingsDialog.ShowSettings());
            // The caller is a program, so it is told and no box waits for a click.
            if (problem != null)
                throw new InvalidOperationException(problem);
        }

        public void CloseSettings()
        {
            OnUiThread(() => TaskPane.SettingsDialog.CloseIfOpen());
        }

        public bool IsSettingsOpen()
        {
            return TaskPane.SettingsDialog.IsOpen;
        }

        public bool GetRestartNeeded()
        {
            return Services.OutlookTuningService.GetRestartNeeded();
        }

        // Through the ribbon's own callbacks, with a control whose Context is the window, so that these bind as Office's own calls
        // do. A callback that throws leaves the answer false.
        public bool IsAIAssistantPressed(string entryId)
        {
            bool pressed = false;
            OnUiThread(() => WithInspectorShowing(entryId, inspector =>
            {
                Ribbon ribbon = Globals.ThisAddIn.RibbonCallbacks;
                pressed = ribbon != null && ribbon.GetAIAssistantPressed(new WindowOnlyRibbonControl(inspector));
            }));
            return pressed;
        }

        public void ToggleAIAssistant(string entryId)
        {
            OnUiThread(() => WithInspectorShowing(entryId, inspector =>
                Globals.ThisAddIn.RibbonCallbacks?.OnAIAssistantToggle(new WindowOnlyRibbonControl(inspector), false)));
        }

        // Hands work the open mail window whose item has entryId, where there is one.
        private static void WithInspectorShowing(string entryId, Action<Outlook.Inspector> work)
        {
            if (string.IsNullOrEmpty(entryId))
                return;

            Outlook.Inspectors inspectors = Globals.ThisAddIn.Application.Inspectors;
            try
            {
                int count = inspectors.Count;
                for (int i = 1; i <= count; i++)
                {
                    Outlook.Inspector inspector = inspectors[i];
                    object item = null;
                    try
                    {
                        item = inspector.CurrentItem;
                        var mail = item as Outlook.MailItem;
                        if (mail != null && string.Equals(mail.EntryID, entryId, StringComparison.OrdinalIgnoreCase))
                        {
                            work(inspector);
                            return;
                        }
                    }
                    finally
                    {
                        ThisAddIn.ReleaseCom(item);
                        ThisAddIn.ReleaseCom(inspector);
                    }
                }
            }
            finally
            {
                ThisAddIn.ReleaseCom(inspectors);
            }
        }
    }

    /// <summary>A ribbon control with the window as its Context, which is all the ribbon's callbacks read of one.</summary>
    internal sealed class WindowOnlyRibbonControl : Microsoft.Office.Core.IRibbonControl
    {
        private readonly object _window;

        internal WindowOnlyRibbonControl(object window)
        {
            _window = window;
        }

        public string Id => string.Empty;

        /// <summary>A reference of its own each time, as Office hands it out: the callbacks let go of it.</summary>
        public object Context
        {
            get
            {
                IntPtr window = Marshal.GetIUnknownForObject(_window);
                try
                {
                    return Marshal.GetObjectForIUnknown(window);
                }
                finally
                {
                    Marshal.Release(window);
                }
            }
        }

        public string Tag => string.Empty;
    }
}
