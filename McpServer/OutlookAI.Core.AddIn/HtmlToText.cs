// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Mail HTML as readable plain text, for where Outlook gives no text of its own (<c>MailItem.Body</c>). Every pattern has a
    /// time limit, so a mail made to hang it comes out less clean and does not hang.
    /// </summary>
    public static class HtmlToText
    {
        private static readonly TimeSpan RegexTimeout = TimeSpan.FromSeconds(2);

        private static readonly Regex RemovableBlocks = new Regex(
            @"<(script|style|head|title)\b[^>]*>.*?</\1\s*>",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline | RegexOptions.Compiled,
            RegexTimeout);

        private static readonly Regex Comments = new Regex(
            @"<!--.*?-->",
            RegexOptions.Singleline | RegexOptions.Compiled,
            RegexTimeout);

        private static readonly Regex LineBreakTags = new Regex(
            @"<\s*(br|/p|/div|/tr|/li|/h[1-6]|/table|/blockquote)\b[^>]*>",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            RegexTimeout);

        private static readonly Regex ListItemTags = new Regex(
            @"<\s*li\b[^>]*>",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            RegexTimeout);

        /// <summary>The tags that change how letters look and leave them in one word, those of Word's own namespaces among them.</summary>
        private static readonly Regex TagsInsideAWord = new Regex(
            @"(?=</?(?:a|abbr|acronym|b|bdi|bdo|big|cite|code|del|dfn|em|font|i|ins|kbd|label|mark|nobr|q|s|samp|small|span|strike|strong"
                + @"|sub|sup|time|tt|u|var|wbr|[a-z][a-z0-9]*:[a-z]+)[\s/>])" + HtmlTag.Pattern,
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            RegexTimeout);

        private static readonly Regex SpaceRuns = new Regex(
            @"[ \t]{2,}",
            RegexOptions.Compiled,
            RegexTimeout);

        private static readonly Regex BlankLineRuns = new Regex(
            @"(\r?\n[ \t]*){3,}",
            RegexOptions.Compiled,
            RegexTimeout);

        /// <summary>Converts an HTML fragment/document to readable plain text.</summary>
        public static string Convert(string? html)
        {
            if (string.IsNullOrEmpty(html))
            {
                return string.Empty;
            }

            string text = html!;
            try
            {
                text = RemovableBlocks.Replace(text, string.Empty);
                text = Comments.Replace(text, string.Empty);
                text = LineBreakTags.Replace(text, "\n");
                text = ListItemTags.Replace(text, "\n- ");
                text = TagsInsideAWord.Replace(text, string.Empty);
                text = HtmlTag.Any.Replace(text, " ");
                text = DecodeEntities(text);
                text = SpaceRuns.Replace(text, " ");
                text = TrimLineEnds(text);
                text = BlankLineRuns.Replace(text, "\n\n");
            }
            catch (RegexMatchTimeoutException)
            {
                // Out of time: what is done so far stands.
            }

            return text.Trim();
        }

        /// <summary>
        /// The characters of an HTML fragment without its tags, a space where each stood: no line breaks and no list
        /// marks are made up, as <see cref="Convert"/> does for a reader.
        /// </summary>
        internal static string Characters(string html)
        {
            try
            {
                return DecodeEntities(HtmlTag.Any.Replace(html, " "));
            }
            catch (RegexMatchTimeoutException)
            {
                return string.Empty;
            }
        }

        private static string TrimLineEnds(string text)
        {
            string[] lines = text.Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                lines[i] = lines[i].TrimEnd().TrimEnd('\r');
            }

            return string.Join("\n", lines);
        }

        /// <summary>
        /// How many characters after its <c>&amp;</c> the end of a letter's code is looked for: the longest name .NET knows has
        /// 8, and a number may have zeros in front of it. Without an end the look would run on through the whole mail at every
        /// <c>&amp;</c> in it.
        /// </summary>
        private const int LongestEntity = 32;

        /// <summary>The text with every letter HTML spells by a name or a number as that letter, and a no-break space as a plain one.</summary>
        internal static string DecodeEntities(string text)
        {
            StringBuilder sb = new StringBuilder(text.Length);
            int i = 0;
            while (i < text.Length)
            {
                char c = text[i];
                if (c != '&')
                {
                    sb.Append(c);
                    i++;
                    continue;
                }

                int semicolon = text.IndexOf(';', i + 1, Math.Min(LongestEntity, text.Length - i - 1));
                if (semicolon < 0)
                {
                    sb.Append(c);
                    i++;
                    continue;
                }

                string entity = text.Substring(i + 1, semicolon - i - 1);
                string? decoded = DecodeEntity(entity);
                if (decoded == null)
                {
                    sb.Append(c);
                    i++;
                    continue;
                }

                sb.Append(decoded);
                i = semicolon + 1;
            }

            return sb.ToString().Replace('\u00A0', ' ');
        }

        /// <summary>
        /// The letter HTML spells by this name or number, or null when it spells none. The names are .NET's, as wherever else
        /// OutlookAI reads HTML, and the six that HTML has in capitals too. A number is read here: .NET lets a space and a
        /// sign through, and the .NET Framework, on which the add-in runs, leaves the number of an emoji as it is written.
        /// </summary>
        internal static string? DecodeEntity(string entity)
        {
            if (entity.Length > 1 && entity[0] == '#')
            {
                string number = entity.Substring(1);
                bool isHex = number.Length > 1 && (number[0] == 'x' || number[0] == 'X');
                if (isHex)
                {
                    number = number.Substring(1);
                }

                int codePoint = CodePointOf(number, isHex);
                if (codePoint >= 0x80 && codePoint <= 0x9F)
                {
                    // Written by programs that took a byte of windows-1252 for the letter's number; every browser reads it so.
                    return SignatureText.CodePage(1252).GetString(new[] { (byte)codePoint });
                }

                if (codePoint > 0 && codePoint <= 0x10FFFF
                    && (codePoint < 0xD800 || codePoint > 0xDFFF))
                {
                    return char.ConvertFromUtf32(codePoint);
                }

                return null;
            }

            string name = entity is "AMP" or "LT" or "GT" or "QUOT" or "COPY" or "REG" ? entity.ToLowerInvariant() : entity;
            string letter = WebUtility.HtmlDecode("&" + name + ";");
            return letter.Length == 1 ? letter : null;
        }

        /// <summary>
        /// The number that a character reference's digits spell, hexadecimal after <c>&amp;#x</c> and decimal after <c>&amp;#</c>,
        /// or -1 when a character is no digit or the number passes the last code point. Not .NET's own parsing, which lets
        /// spaces and a sign through: to a browser "&amp;# 65;" is no letter.
        /// </summary>
        private static int CodePointOf(string digits, bool hex)
        {
            if (digits.Length == 0)
            {
                return -1;
            }

            int value = 0;
            foreach (char c in digits)
            {
                int digit = hex ? Hex.DigitValue(c) : (c >= '0' && c <= '9' ? c - '0' : -1);
                if (digit < 0)
                {
                    return -1;
                }

                value = (value * (hex ? 16 : 10)) + digit;
                if (value > 0x10FFFF)
                {
                    return -1;
                }
            }

            return value;
        }
    }
}
