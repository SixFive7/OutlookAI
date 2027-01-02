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
            // Only the main window's ribbon has the OutlookAI Settings group.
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

        // Context is the window the ribbon belongs to, and dynamic, because the add-in embeds its interop types. Cast to object,
        // the calls bind when this compiles. Uncast they bind at run time, against VSTO's own pane class, which is internal, and
        // GetAIAssistantPressed throws. T1 RibbonCallbackBindingTests holds every use of Context to the cast.
        // Each read of Context hands over a reference to the window, and Outlook keeps a closed mail's window behind, hidden, while
        // one is held: until .NET next collects its garbage. So both callbacks let go of it, and of the control, which holds it too.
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
