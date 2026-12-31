// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Threading;
using System.Windows.Forms;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// Hands work to a control's UI thread without waiting for it (survey group A12): the one way the
    /// pane and OutlookAI Settings take an event that may arrive on another thread - ThemeService raises
    /// its change from SystemEvents and its registry watcher, UpdateService from its poll and the worker a
    /// manual check runs on, PromptStore from whoever saved - and touch their controls. Fire-and-forget,
    /// so a busy UI thread cannot stall the thread that raised the event, and a control already gone, or
    /// going, is simply skipped. Five handlers spelled this out for themselves until the code-sharing
    /// refactor's stage S4.
    /// </summary>
    internal static class UiThread
    {
        /// <summary>
        /// Queues <paramref name="work"/> on <paramref name="control"/>'s UI thread, unless the control is
        /// disposed, being disposed (<paramref name="disposing"/>, the owner's own flag), or has no handle.
        /// </summary>
        internal static void Post(Control control, bool disposing, Action work)
        {
            if (disposing || control.IsDisposed || !control.IsHandleCreated)
                return;
            try { control.BeginInvoke(work); }
            catch (ObjectDisposedException) { }
            catch (InvalidOperationException) { }
        }

        /// <summary>
        /// The first line of every handler that waits: what follows a wait goes on where it was only when the thread says
        /// where that is, and the thread of an add-in's click does not. Windows Forms leaves its word for it with the part
        /// of the process the add-in runs in (its AppDomain), and Outlook's own message loop calls in from another.
        /// <para>
        /// It has to be the handler itself. An async method takes back what it set as it returns to its caller, so one
        /// further down leaves everything above it to go on on a pool thread. Until 2026-12-28 it stood in the method that
        /// runs a request: the answer went in on Outlook's thread, and the automatic signature after it did not
        /// (measured in a stand-in for the add-in's host).
        /// </para>
        /// </summary>
        internal static void ComeBackHere()
        {
            if (!(SynchronizationContext.Current is WindowsFormsSynchronizationContext))
                SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
        }
    }
}
