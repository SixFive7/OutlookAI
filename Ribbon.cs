// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Tools;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI
{
    [ComVisible(true)]
    public class Ribbon : Office.IRibbonExtensibility
    {
        private readonly List<Office.IRibbonUI> _ribbonUIs = new List<Office.IRibbonUI>();

        public string GetCustomUI(string ribbonID)
        {
            // Compose Inspectors keep the original XML untouched; the Explorer gets its own
            // copy extended with the OutlookAI Settings group on the main Mail tab.
            if (ribbonID == "Microsoft.Outlook.Mail.Compose")
                return GetResourceText("OutlookAI.Ribbon.xml");
            if (ribbonID == "Microsoft.Outlook.Explorer")
                return GetResourceText("OutlookAI.RibbonExplorer.xml");

            return string.Empty;
        }

        public void OnRibbonLoad(Office.IRibbonUI ribbonUI)
        {
            _ribbonUIs.Add(ribbonUI);
            Globals.ThisAddIn.RibbonUI = ribbonUI;
        }

        internal void InvalidateAll(string controlId)
        {
            foreach (var ui in _ribbonUIs)
            {
                try { ui.InvalidateControl(controlId); } catch { }
            }
        }

        // control.Context is a VARIANT - the window the ribbon belongs to - and the add-in embeds its interop
        // types, so it is typed dynamic. Handed on as it is, it makes the whole call bound at run time and its
        // result dynamic too: GetAIAssistantPressed's pane.Visible then bound against VSTO's own pane class,
        // which is internal, the binder fell back to object, which has no Visible, and the callback threw on
        // every refresh of the ribbon of a window with the pane - so the toggle never showed the pane as open
        // (stream K2's trace of OUTLOOK.EXE, 2026-11-20). Cast to object, both calls bind when this compiles;
        // T1 RibbonCallbackBindingTests holds every use of the context to that.
        // Each read of the context hands the add-in a reference to the window, and Outlook keeps a closed mail's window
        // behind, hidden, for as long as one is held: until .NET next collects its garbage, which is not soon in Outlook.
        // So both callbacks let go of it, and of the control, which holds the window too.
        public void OnAIAssistantToggle(Office.IRibbonControl control, bool pressed)
        {
            Globals.ThisAddIn.ToggleTaskPane((object)control.Context);
            ThisAddIn.ReleaseCom(control);
        }

        public bool GetAIAssistantPressed(Office.IRibbonControl control)
        {
            object window = (object)control.Context;
            try
            {
                CustomTaskPane pane = Globals.ThisAddIn.FindPaneForWindow(window);
                return pane != null && pane.Visible;
            }
            finally
            {
                ThisAddIn.ReleaseCom(window);
                ThisAddIn.ReleaseCom(control);
            }
        }

        public void OnOpenSettings(Office.IRibbonControl control)
        {
            string problem = TaskPane.SettingsDialog.ShowSettings();
            if (problem != null)
                MessageBox.Show(problem, "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private static string GetResourceText(string resourceName)
        {
            using (Stream stream = typeof(Ribbon).Assembly.GetManifestResourceStream(resourceName))
            {
                if (stream == null) return string.Empty;
                using (var reader = new StreamReader(stream))
                    return reader.ReadToEnd();
            }
        }
    }
}
