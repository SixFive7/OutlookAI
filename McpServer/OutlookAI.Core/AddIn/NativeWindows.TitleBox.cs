// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    // The part of NativeWindows only Core's code compiles - the testbed's scripts compile NativeWindows.cs
    // alone, in C# 5 - like NativeWindows.OleWindow.cs.
    public static partial class NativeWindows
    {
        /// <summary>How the class of the boxes above a mail's text begins; read from Outlook LTSC 2024, where it is RichEdit20WPT.</summary>
        private const string MailBoxClassPrefix = "RichEdit20W";

        /// <summary>The number of the title's box among the controls of a mail's window, read from Outlook LTSC 2024 on 2026-12-28.</summary>
        internal const int TitleBoxId = 4101;

        /// <summary><c>GetAncestor</c>: the window the control is in, its own owner left out.</summary>
        private const uint GA_ROOT = 2;

        /// <summary>
        /// The text in the title's box of <paramref name="window"/> while the person is typing there; null at any other time.
        /// Outlook gives the mail that title only when the box loses the keyboard or the mail is saved (measured 2026-12-28),
        /// so until then the mail's own Subject is the title from before. Only the thread of the window can ask.
        /// </summary>
        /// <param name="window">The mail's window.</param>
        public static string? TitleBeingTyped(IntPtr window)
        {
            IntPtr box = GetFocus();
            if (window == IntPtr.Zero || box == IntPtr.Zero || GetDlgCtrlID(box) != TitleBoxId || GetAncestor(box, GA_ROOT) != window
                || !ClassNameOf(box).StartsWith(MailBoxClassPrefix, StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            StringBuilder text = new StringBuilder(GetWindowTextLengthW(box) + 1);
            _ = GetWindowTextW(box, text, text.Capacity);
            return text.ToString();
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetFocus();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint flags);

        [DllImport("user32.dll")]
        internal static extern int GetDlgCtrlID(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int GetWindowTextLengthW(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowTextW(IntPtr hWnd, StringBuilder text, int maxCount);
    }
}
