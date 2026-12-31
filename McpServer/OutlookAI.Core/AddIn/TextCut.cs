// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The one way to cut a text short (Q154). An emoji is two characters in .NET, and half of one is no text: it reaches
    /// whoever reads it as a question mark or a box.
    /// </summary>
    public static class TextCut
    {
        /// <summary>
        /// The first <paramref name="most"/> characters of a text, one fewer where the last of them is the first half of an
        /// emoji, and <paramref name="mark"/> behind them. A text that is no longer comes back as it is, without the mark.
        /// </summary>
        public static string Start(string text, int most, string mark = "")
        {
            if (text.Length <= most)
            {
                return text;
            }

            int keep = most > 0 && char.IsHighSurrogate(text[most - 1]) ? most - 1 : most;
            return text.Substring(0, keep) + mark;
        }
    }
}
