// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Which pane tells the person that a request ended because its reply left the reading pane. A reply leaves it when it
    /// is closed, when another mail is opened, and when it is popped out into a window of its own, which has a pane of its
    /// own. Outlook reports the leaving and the new window apart and does not promise an order, so a window that opens
    /// within <see cref="PoppedOutWithin"/> of it, before or after, is taken for the reply's. Without one, the pane in the
    /// reading pane says it when a reply is there again. Said once. Pure: the caller brings the clock and the panes.
    /// </summary>
    public sealed class RequestLeftBehind
    {
        /// <summary>How far apart a reply's leaving and a window's opening still are one thing.</summary>
        public static readonly TimeSpan PoppedOutWithin = TimeSpan.FromSeconds(5);

        // Weak: a pane that has closed is not kept for this.
        private readonly WeakReference _window = new WeakReference(null);
        private readonly WeakReference _reading = new WeakReference(null);
        private TimeSpan _openedAt;
        private TimeSpan _endedAt;

        /// <summary>A request of the pane in the reading pane ended with its reply. The window's pane that has to say so now, or null.</summary>
        public object? Ended(object readingPane, TimeSpan now)
        {
            object? window = now - _openedAt <= PoppedOutWithin ? _window.Target : null;
            _window.Target = null;
            _reading.Target = window == null ? readingPane : null;
            _endedAt = now;
            return window;
        }

        /// <summary>A mail opened in a window of its own. Whether its pane has to say it.</summary>
        public bool OpenedInAWindow(object windowPane, TimeSpan now)
        {
            bool says = _reading.Target != null && now - _endedAt <= PoppedOutWithin;
            if (says)
                _reading.Target = null;
            _window.Target = says ? null : windowPane;
            _openedAt = now;
            return says;
        }

        /// <summary>A reply is in the reading pane again. Whether its pane has to say it.</summary>
        public bool ReplyIsBack(object readingPane)
        {
            if (!ReferenceEquals(_reading.Target, readingPane))
                return false;
            _reading.Target = null;
            return true;
        }
    }
}
