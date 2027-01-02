// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The text a table holds, as one short value that is the same for the table in an HTML body and for the Word table it
    /// became. The mail server knows a table it wrote itself by it: that one goes when its body is replaced, and any other
    /// table of the draft stays. Changing one word in a table gives another value, and so does moving a word to the cell
    /// beside it; changing its look does not.
    /// </summary>
    public static class TableContent
    {
        /// <summary>What Word ends each cell with, and each row once more.</summary>
        private const char CellEnd = '\a';

        private static readonly Regex CellEndInHtml = new Regex(@"</t[dh]\s*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>
        /// The value for the text of a table's cells, or null when they hold nothing to know it by. Several ends of cells in a
        /// row count as one: Word writes more of them than HTML, for the rows and for cells that were merged.
        /// </summary>
        public static string? Of(string? cellText)
        {
            StringBuilder kept = new StringBuilder();
            bool nextCell = false;
            foreach (char c in cellText ?? string.Empty)
            {
                nextCell |= c == CellEnd && kept.Length > 0;

                // Spaces and what only shows where a word may break are written differently by Word and HTML.
                if (!char.IsWhiteSpace(c) && !char.IsControl(c)
                    && char.GetUnicodeCategory(c) != UnicodeCategory.Format && c != '\u2011')
                {
                    _ = nextCell ? kept.Append(CellEnd).Append(c) : kept.Append(c);
                    nextCell = false;
                }
            }

            return kept.Length == 0 ? null : Hex.Sha256Lower(Encoding.UTF8.GetBytes(kept.ToString()));
        }

        /// <summary>
        /// The values of the outermost tables in <paramref name="html"/>, in their order: a body as the server's
        /// normaliser leaves it, in which every tag is closed and no other <c>&lt;</c> stands.
        /// </summary>
        public static IReadOnlyList<string> InHtml(string? html)
        {
            string text = html ?? string.Empty;
            List<string> tables = new List<string>();
            int depth = 0;
            int start = 0;
            for (int at = text.IndexOf('<'); at >= 0; at = text.IndexOf('<', at + 1))
            {
                if (IsTag(text, at, "<table"))
                {
                    if (depth++ == 0)
                    {
                        start = at;
                    }
                }
                else if (depth > 0 && IsTag(text, at, "</table") && --depth == 0
                    && Of(HtmlToText.Characters(CellEndInHtml.Replace(text.Substring(start, at - start), CellEnd.ToString()))) is { } value)
                {
                    tables.Add(value);
                }
            }

            return tables;
        }

        private static bool IsTag(string text, int at, string tag)
        {
            int end = at + tag.Length;
            return end < text.Length && string.Compare(text, at, tag, 0, tag.Length, StringComparison.OrdinalIgnoreCase) == 0
                && (text[end] == '>' || text[end] == '/' || char.IsWhiteSpace(text[end]));
        }
    }
}
