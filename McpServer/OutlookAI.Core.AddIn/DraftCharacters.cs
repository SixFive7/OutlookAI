// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The letters and digits of a text, in upper case: what two readings of the same words have in common, whoever wrote them
    /// down. Word and Outlook put spaces, line breaks, tags and list marks of their own into what they store, and never
    /// change a letter.
    /// </summary>
    internal static class DraftCharacters
    {
        /// <summary>What Outlook writes behind a link's words in a text without HTML: <c>words &lt;http://...&gt;</c>.</summary>
        internal const string LinkAddress = @"<(?:https?|mailto|file|ftp|tel):[^<>\r\n\v]*>";

        private const char FirstSymbol = '\uF000';

        private const char LastSymbol = '\uF0FF';

        /// <summary>The letters and digits of a text.</summary>
        internal static string Of(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            StringBuilder kept = new StringBuilder(text!.Length);
            foreach (char c in text)
            {
                Append(kept, c);
            }

            return kept.ToString();
        }

        /// <summary>The letters and digits a person would see of an HTML fragment or document.</summary>
        internal static string OfHtml(string? html) => StoredBody.OfHtml(html ?? string.Empty).All;

        /// <summary>The letters and digits of a text as Outlook wrote it, without the addresses of its links.</summary>
        internal static string WithoutLinkAddresses(string? text) =>
            Of(Regex.Replace(text ?? string.Empty, LinkAddress, string.Empty, RegexOptions.CultureInvariant | RegexOptions.IgnoreCase));

        /// <summary>Adds <paramref name="c"/> when it is a letter or a digit.</summary>
        internal static void Append(StringBuilder kept, char c)
        {
            if (c >= FirstSymbol && c <= LastSymbol)
            {
                // A character of a symbol font, such as the smiley Outlook makes of ":)": Word gives it from this range, and a
                // stored text the letter that has its place in the font.
                c = (char)(c - FirstSymbol);
            }

            if (char.IsLetterOrDigit(c))
            {
                kept.Append(char.ToUpperInvariant(c));
            }
        }
    }
}
