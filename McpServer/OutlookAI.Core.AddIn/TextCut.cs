// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>A text cut short, or cut into lines.</summary>
    public static class TextCut
    {
        /// <summary>
        /// The first <paramref name="most"/> characters of a text, one fewer where the last of them is the first half of an
        /// emoji, and <paramref name="mark"/> behind them. A text that is no longer comes back as it is, without the mark.
        /// The one way to cut a text short: an emoji is two characters in .NET, and half of one reaches whoever reads it as
        /// a question mark or a box.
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

        /// <summary>
        /// A tooltip's text in lines of at most 80 characters, where its words allow it: Windows breaks a tooltip only at the
        /// edge of the screen, and a quick button's holds the whole prompt.
        /// </summary>
        public static string TipLines(string text) =>
            Regex.Replace(text, @"([^\n]{1,80})(?:([ \t]+)(?=\S)|(?=\n|$))", line => line.Groups[1].Value + (line.Groups[2].Success ? "\n" : ""));
    }
}
