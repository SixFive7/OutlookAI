using System.Runtime.InteropServices;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// The language the words of a search are asked in: the number Windows Search takes as the third argument of
    /// <c>CONTAINS</c> and cuts the words by. It is this PC's system language, the one for programs that do not use
    /// Unicode, because that is the number that found every mail on the test guest, where it differed from both the user's
    /// regional format and the keyboard (question 260; <see cref="WsSqlBuilder"/> has the numbers).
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
