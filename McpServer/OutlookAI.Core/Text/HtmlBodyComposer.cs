// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Text;

namespace OutlookAI.Core.Text
{
    /// <summary>
    /// Composes the HTML of a draft without Word: the new text goes at the top of the body, above the signature and the quoted mail. And
    /// two small readers for the draft tools: a list of recipients, and the number of pictures in a body.
    /// </summary>
    public static class HtmlBodyComposer
    {
        /// <summary>A plain text as HTML: its special characters escaped, each line break a &lt;br&gt;, all of it in one div.</summary>
        public static string ToHtmlFragment(string plainText)
        {
            if (plainText == null)
            {
                throw new ArgumentNullException(nameof(plainText));
            }

            StringBuilder sb = new StringBuilder(plainText.Length + 32);
            sb.Append("<div>");
            for (int i = 0; i < plainText.Length; i++)
            {
                char c = plainText[i];
                switch (c)
                {
                    case '&':
                        sb.Append("&amp;");
                        break;
                    case '<':
                        sb.Append("&lt;");
                        break;
                    case '>':
                        sb.Append("&gt;");
                        break;
                    case '"':
                        sb.Append("&quot;");
                        break;
                    case '\r':
                        if (i + 1 < plainText.Length && plainText[i + 1] == '\n')
                        {
                            i++;
                        }

                        sb.Append("<br>");
                        break;
                    case '\n':
                        sb.Append("<br>");
                        break;
                    default:
                        sb.Append(c);
                        break;
                }
            }

            sb.Append("</div>");
            return sb.ToString();
        }

        /// <summary>
        /// Puts <paramref name="fragmentHtml"/> right behind the opening &lt;body ...&gt; tag, or before everything when there is none. An empty
        /// body gives a small document with the fragment alone.
        /// </summary>
        public static string InsertAtBodyTop(string? existingHtml, string fragmentHtml)
        {
            if (fragmentHtml == null)
            {
                throw new ArgumentNullException(nameof(fragmentHtml));
            }

            if (string.IsNullOrWhiteSpace(existingHtml))
            {
                return "<html><body>" + fragmentHtml + "</body></html>";
            }

            string html = existingHtml!;
            int bodyOpen = FindBodyTagStart(html);
            if (bodyOpen >= 0)
            {
                int tagEnd = html.IndexOf('>', bodyOpen);
                if (tagEnd >= 0)
                {
                    return html.Substring(0, tagEnd + 1) + fragmentHtml + html.Substring(tagEnd + 1);
                }
            }

            return fragmentHtml + html;
        }

        private static int FindBodyTagStart(string html)
        {
            // The first "<body" with a space or '>' behind it. That is enough for the HTML Outlook makes, whose body tag has plain attributes only.
            int from = 0;
            while (true)
            {
                int idx = html.IndexOf("<body", from, StringComparison.OrdinalIgnoreCase);
                if (idx < 0)
                {
                    return -1;
                }

                int after = idx + 5;
                if (after >= html.Length)
                {
                    return -1;
                }

                char next = html[after];
                if (next == '>' || char.IsWhiteSpace(next))
                {
                    return idx;
                }

                from = idx + 1;
            }
        }

        /// <summary>The recipients in a list, which may be parted by ';' and by ','.</summary>
        public static System.Collections.Generic.IReadOnlyList<string> SplitRecipients(string? recipients)
        {
            if (string.IsNullOrWhiteSpace(recipients))
            {
                return Array.Empty<string>();
            }

            string[] raw = recipients!.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries);
            System.Collections.Generic.List<string> result = new System.Collections.Generic.List<string>(raw.Length);
            foreach (string entry in raw)
            {
                string trimmed = entry.Trim();
                if (trimmed.Length > 0)
                {
                    result.Add(trimmed);
                }
            }

            return result;
        }

        /// <summary>
        /// How many <c>&lt;img&gt;</c> elements a body has: whether a change to a draft loses one of its pictures is seen by this number.
        /// <c>&lt;image&gt;</c> is none of them.
        /// </summary>
        public static int CountInlineImages(string? html)
        {
            if (string.IsNullOrEmpty(html))
            {
                return 0;
            }

            int count = 0;
            int at = 0;
            while (true)
            {
                int found = html!.IndexOf("<img", at, StringComparison.OrdinalIgnoreCase);
                if (found < 0)
                {
                    return count;
                }

                at = found + 4;
                if (at >= html.Length)
                {
                    return count;
                }

                char next = html[at];
                if (char.IsWhiteSpace(next) || next == '>' || next == '/')
                {
                    count++;
                }
            }
        }
    }
}
