// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Drawing;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The mouse wheel, turned where the pointer happens to be, scrolls the page. Windows gives it to the control under the
    /// pointer, and two kinds keep it: a closed list takes its next entry, and a box of several lines takes it also when it has
    /// nothing to scroll. Every other control passes it on by itself.
    /// </summary>
    internal static class PageWheel
    {
        /// <summary>Has every list and every box below <paramref name="parent"/> give the page the wheel it has no use for.</summary>
        public static void PassOnFrom(Control parent)
        {
            foreach (Control child in parent.Controls)
            {
                PassOnFrom(child);
                if (child is ComboBox || (child is TextBox box && box.Multiline))
                    child.MouseWheel += OnWheel;
            }
        }

        /// <summary>
        /// In OutlookAI Settings every entry of a list is stored at once, so scrolling a page past a closed list would choose
        /// something nobody clicked. An open list scrolls itself, and so does a box that holds more than it shows.
        /// </summary>
        private static void OnWheel(object sender, MouseEventArgs e)
        {
            var under = (Control)sender;
            if (under is ComboBox list ? list.DroppedDown : NativeWindows.HoldsMoreThanItShows(under.Handle))
                return;
            ((HandledMouseEventArgs)e).Handled = true;
            for (Control up = under.Parent; up != null; up = up.Parent)
            {
                if (up is ScrollableControl page && page.AutoScroll)
                {
                    page.AutoScrollPosition = new Point(-page.AutoScrollPosition.X, -page.AutoScrollPosition.Y - e.Delta);
                    return;
                }
            }
        }
    }
}
