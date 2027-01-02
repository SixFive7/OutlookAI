// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Threading;
using System.Windows.Forms;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// Gets work onto a control's UI thread. The theme, the updater and the stored prompts raise their events on any thread, and
    /// what waits for a request has to come back to it.
    /// </summary>
    internal static class UiThread
    {
        /// <summary>
        /// Hands <paramref name="work"/> to <paramref name="control"/>'s UI thread and does not wait for it, so that a busy UI thread
        /// does not hold up the thread of the event. Skipped for a control that has no window, or is going
        /// (<paramref name="disposing"/>, its owner's own flag).
        /// <para>
        /// What the work throws ends here. Out in the message loop, Windows Forms would show a window of its own for it, with a
        /// button that ends Outlook.
        /// </para>
        /// </summary>
        internal static void Post(Control control, bool disposing, Action work)
        {
            if (disposing || control.IsDisposed || !control.IsHandleCreated)
                return;
            try { control.BeginInvoke((Action)WithoutAnException); }
            catch (InvalidOperationException) { }

            void WithoutAnException()
            {
                try { work(); }
                catch (Exception ex) { Debug.WriteLine("Work on the UI thread: " + ex); }
            }
        }

        /// <summary>
        /// The first line of every handler that waits. What follows a wait goes on where it was only when the thread says where
        /// that is, and the thread of an add-in's click does not: Windows Forms leaves its word for it with the part of the process
        /// the add-in runs in (its AppDomain), and Outlook's own message loop calls in from another.
        /// <para>
        /// It has to be in the handler itself: an async method takes back what it set as it returns to its caller, so further down
        /// it would leave everything above it to go on on a pool thread.
        /// </para>
        /// </summary>
        internal static void ComeBackHere()
        {
            if (!(SynchronizationContext.Current is WindowsFormsSynchronizationContext))
                SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
        }
    }
}
