// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// The language the words of a search are asked in: the number Windows Search takes as the third argument of
    /// <c>CONTAINS</c> and cuts the words by. It is this PC's system language, the one for programs that do not use
    /// Unicode: of seven numbers it alone found every mail that names no language on the test guest, where it differed from both
    /// the user's regional format and the keyboard (question 260, Q8). A mail that names one, or shows it by its text, is cut in
    /// that, so a word with a digit or a mark is asked in more numbers (<see cref="WsSqlBuilder"/>).
    /// </summary>
    internal static class SearchLanguage
    {
        /// <summary>English (United States), also for a Windows that names no language: 0 would let Windows choose another one.</summary>
        internal const int English = 1033;

        internal static int OfThisPc()
        {
            int language = GetSystemDefaultLCID();
            return language > 0 ? language : English;
        }

        [DllImport("kernel32.dll")]
        private static extern int GetSystemDefaultLCID();
    }
}
