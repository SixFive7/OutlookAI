// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>A stored HTML body, cut at the first of Outlook's two markers.</summary>
    internal sealed class StoredBody
    {
        private StoredBody(
            string before, string after, bool marked, bool signature, bool quote, bool otherQuote, bool blockquote, int linkedPictures)
        {
            LinkedPictures = linkedPictures;
            Before = before;
            After = after;
            Marked = marked;
            Signature = signature;
            Quote = quote;
            QuotedByAnotherProgram = !quote && otherQuote;
            Blockquote = !quote && blockquote;
        }

        /// <summary>
        /// Whether an attribute is how another mail program marks the mail it quotes: Outlook on the web and on a phone, Gmail,
        /// and Thunderbird and Apple Mail. Word shows none of these marks.
        /// </summary>
        private static bool IsMarkOfAnotherProgram(KeyValuePair<string, string> attribute) => attribute.Key switch
        {
            "id" => attribute.Value.IndexOf("divRplyFwdMsg", StringComparison.OrdinalIgnoreCase) >= 0,
            "class" => attribute.Value.IndexOf("gmail_quote", StringComparison.OrdinalIgnoreCase) >= 0,
            "type" => string.Equals(attribute.Value.Trim(), "cite", StringComparison.OrdinalIgnoreCase),
            _ => false,
        };

        /// <summary>The characters above the first marker: the draft's own text. All of them when there is no marker.</summary>
        internal string Before { get; }

        /// <summary>The characters from the first marker on.</summary>
        internal string After { get; }

        internal bool Marked { get; }

        /// <summary>
        /// True when it has the signature's (<c>_MailAutoSig</c>) and that is the draft's own, as
        /// <see cref="ComposeDocument.HasItsOwnSignature"/> has it: one with words of the quoted mail above it is its sender's.
        /// </summary>
        internal bool Signature { get; }

        /// <summary>True when it has the quoted mail's (<c>_MailOriginal</c>).</summary>
        internal bool Quote { get; }

        /// <summary>True when the quoted mail has the mark of another mail program and none of Outlook's.</summary>
        internal bool QuotedByAnotherProgram { get; }

        /// <summary>
        /// True when a part of it stands in a <c>&lt;blockquote&gt;</c> and the quoted mail has no mark of Outlook's. Gmail,
        /// Thunderbird and Apple Mail put the mail they quote in one, and Word keeps it where it drops their marks.
        /// </summary>
        internal bool Blockquote { get; }

        /// <summary>
        /// How many pictures above the quoted mail are only a link to a file. A picture of the mail itself has <c>cid:</c>
        /// there. Who gets the mail sees none of these, and can read where the file lies.
        /// </summary>
        internal int LinkedPictures { get; }

        private static bool IsLinkToAFile(KeyValuePair<string, string> attribute) =>
            attribute.Key == "src" && attribute.Value.TrimStart().StartsWith("file:", StringComparison.OrdinalIgnoreCase);

        internal string All => Before + After;

        /// <summary>
        /// Reads a body once, from front to back. Not read: what stands before <c>&lt;body&gt;</c>, comments - Word puts
        /// field codes and drawings in them - styles, scripts and titles, and the bullets and numbers Word writes out for
        /// programs that know no lists, between <c>&lt;![if !supportLists]&gt;</c> and <c>&lt;![endif]&gt;</c>.
        /// </summary>
        internal static StoredBody OfHtml(string html)
        {
            StringBuilder before = new StringBuilder();
            StringBuilder after = new StringBuilder();
            bool signature = false;
            bool ownSignature = false;
            bool quote = false;
            bool otherQuote = false;
            bool blockquote = false;
            int linkedPictures = 0;
            int bodyTag = html.IndexOf("<body", StringComparison.OrdinalIgnoreCase);
            int at = bodyTag < 0 ? 0 : bodyTag;
            while (at < html.Length)
            {
                if (html[at] != '<')
                {
                    int next = html.IndexOf('<', at);
                    int end = next < 0 ? html.Length : next;
                    StringBuilder kept = signature || quote ? after : before;
                    foreach (char c in HtmlToText.DecodeEntities(html.Substring(at, end - at)))
                    {
                        DraftCharacters.Append(kept, c);
                    }

                    at = end;
                    continue;
                }

                if (Is(html, at, "<!--"))
                {
                    at = Past(html, "-->", at + 4);
                    continue;
                }

                if (Is(html, at, "<![if !supportLists]>"))
                {
                    at = Past(html, "<![endif]>", at);
                    continue;
                }

                if (!StartsATag(html, at))
                {
                    // A bare "<" of the text.
                    at++;
                    continue;
                }

                Match whole = HtmlTag.Any.Match(html, at);
                int close = whole.Success ? at + whole.Length : html.Length;
                string? silent = SilentElement(html, at);
                if (silent != null)
                {
                    at = Past(html, "</" + silent, close);
                    int end = html.IndexOf('>', Math.Min(at, html.Length - 1));
                    at = end < 0 ? html.Length : Math.Max(at, end + 1);
                    continue;
                }

                // Outlook's markers are names of its own, stored as an anchor and as a style of every span in them.
                int length = close - at;
                if (!signature && html.IndexOf(ComposeDocument.SignatureBookmark, at, length, StringComparison.Ordinal) >= 0)
                {
                    signature = true;
                    ownSignature = after.Length == 0;
                }

                quote |= html.IndexOf(ComposeDocument.OriginalBookmark, at, length, StringComparison.Ordinal) >= 0;
                otherQuote = otherQuote || HtmlTag.Attributes(whole.Value).Any(IsMarkOfAnotherProgram);
                blockquote |= Is(html, at, "<blockquote");
                if (!quote && !otherQuote && Is(html, at, "<img") && HtmlTag.Attributes(whole.Value).Any(IsLinkToAFile))
                {
                    linkedPictures++;
                }

                at = close;
            }

            return new StoredBody(before.ToString(), after.ToString(), signature || quote, ownSignature, quote, otherQuote, blockquote, linkedPictures);
        }

        private static bool Is(string html, int at, string what) =>
            string.Compare(html, at, what, 0, what.Length, StringComparison.OrdinalIgnoreCase) == 0;

        private static bool StartsATag(string html, int at)
        {
            char next = at + 1 < html.Length ? html[at + 1] : ' ';
            return (next >= 'A' && next <= 'Z') || (next >= 'a' && next <= 'z') || next == '/' || next == '!' || next == '?';
        }

        private static int Past(string html, string what, int from)
        {
            int found = html.IndexOf(what, Math.Min(from, html.Length), StringComparison.OrdinalIgnoreCase);
            return found < 0 ? html.Length : found + what.Length;
        }

        /// <summary>The name of an element whose content is not text of the mail, or null.</summary>
        private static string? SilentElement(string html, int at)
        {
            foreach (string name in new[] { "style", "script", "title" })
            {
                if (Is(html, at + 1, name))
                {
                    int end = at + 1 + name.Length;
                    if (end >= html.Length || !char.IsLetterOrDigit(html[end]))
                    {
                        return name;
                    }
                }
            }

            return null;
        }
    }
}
