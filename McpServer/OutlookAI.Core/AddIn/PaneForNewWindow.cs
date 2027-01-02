// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// When a mail's window that just opened gets its pane. Outlook says once that such a window became the active one,
    /// but not of every window. It shows the next mail in the window of the last one, and when that one closed while
    /// another program was in front, it never says it of a mail that opens there behind that program, not even once a
    /// person comes to it (Office LTSC 2024). So the window is looked at as well, until it is on the screen. A window
    /// that stays hidden, as OutlookAI's mail server and other programs open one to write in a mail, gets no pane.
    /// Pure: the caller brings the window and the pane.
    /// </summary>
    public sealed class PaneForNewWindow
    {
        /// <summary>
        /// How long between two looks at the window, in milliseconds. They serve the windows of which Outlook says
        /// nothing; its own word comes within a second (93 windows, Office LTSC 2024). Half a second is less than a
        /// person needs to come to one, and a look is two short questions, too few to notice on the thread that Outlook
        /// works on.
        /// </summary>
        public const int LookEveryMs = 500;

        /// <summary>
        /// How often a pane is tried that cannot be made: for five seconds, in which Outlook is done with opening the
        /// mail. What still fails then fails every time, and is not tried again for as long as the window is open. The
        /// number is a guess: no pane was seen to fail.
        /// </summary>
        public const int MostTries = 10;

        private readonly Func<bool> _isOnTheScreen;
        private readonly Func<bool> _give;
        private int _tries;
        private bool _giving;

        /// <param name="isOnTheScreen">Whether the window shows.</param>
        /// <param name="give">Makes the pane, for a mail that needs one; false when that failed.</param>
        public PaneForNewWindow(Func<bool> isOnTheScreen, Func<bool> give)
        {
            _isOnTheScreen = isOnTheScreen ?? throw new ArgumentNullException(nameof(isOnTheScreen));
            _give = give ?? throw new ArgumentNullException(nameof(give));
        }

        /// <summary>Whether nothing is left to do: the window has its pane, needs none, cannot get one, or has closed.</summary>
        public bool IsDone { get; private set; }

        /// <summary>
        /// Outlook says that the window became the active one. While a pane is made, Windows can hand Outlook's thread the
        /// next look or this word, and a second pane must not come of it.
        /// </summary>
        public void Activated()
        {
            if (IsDone || _giving)
                return;
            _giving = true;
            try
            {
                if (_give() || ++_tries >= MostTries)
                    IsDone = true;
            }
            finally
            {
                _giving = false;
            }
        }

        /// <summary>A look at the window, every <see cref="LookEveryMs"/> while it is open and not done.</summary>
        public void Look()
        {
            if (!IsDone && _isOnTheScreen())
                Activated();
        }

        /// <summary>The window has closed.</summary>
        public void Closed()
        {
            IsDone = true;
        }
    }
}
