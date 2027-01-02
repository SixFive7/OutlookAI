// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>One reference an HTML signature makes to a file next to it.</summary>
    public sealed class SignatureHtmlReference
    {
        /// <summary>Creates the description.</summary>
        public SignatureHtmlReference(string attribute, string value, string? fileName)
        {
            Attribute = attribute;
            Value = value;
            FileName = fileName;
        }

        /// <summary>src, href or background.</summary>
        public string Attribute { get; }

        /// <summary>The value as written (percent-encoded as Word writes it).</summary>
        public string Value { get; }

        /// <summary>The file in the signature's picture folder it names, or null when it names something else.</summary>
        public string? FileName { get; }
    }

    /// <summary>
    /// The HTML rendition, edited in place: its references to the pictures in the signature's folder
    /// (<see cref="SignaturePictureFolder"/>), and the replacing of text however HTML spells it (entities, white space
    /// over several lines), which never reaches into markup, comments, styles or scripts.
    /// </summary>
    public static class SignatureHtml
    {
        private static readonly Regex Protected = new Regex(
            @"<!--.*?-->|<(?<block>style|script|head|title|xml)\b[^>]*>.*?</\k<block>\s*>|" + HtmlTag.Pattern,
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex Entity = new Regex(
            "&(?<e>#?[a-zA-Z0-9]+);", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>
        /// The references a signature's HTML makes in <c>src</c>, <c>href</c> and <c>background</c>, each with the file
        /// it names in the folder <paramref name="pictureFolder"/>, decoded from the way Word writes it
        /// (<c>My%20Sig_files/image001.png</c>).
        /// </summary>
        public static IReadOnlyList<SignatureHtmlReference> References(string html, string pictureFolder)
        {
            return SignaturePictureFolder.References(html)
                .Select(r => new SignatureHtmlReference(r.Key, r.Value, ResourceFileOf(r.Value, pictureFolder)))
                .ToList();
        }

        /// <summary>
        /// The file a reference names in the folder <paramref name="pictureFolder"/>, or null. <c>Name_files/x</c> and
        /// <c>Name_files\x</c> both count, percent-encoded or not; a path that leaves the folder does not.
        /// </summary>
        public static string? ResourceFileOf(string reference, string pictureFolder)
        {
            return SignaturePictureFolder.FileInFolder(reference) is KeyValuePair<string, string> named
                && string.Equals(named.Key, pictureFolder, StringComparison.OrdinalIgnoreCase)
                ? named.Value
                : null;
        }

        /// <summary>
        /// True for a picture by the address <c>//host/logo.png</c>: a browser reads it as a web address, Windows and Outlook
        /// as a file on the computer 'host', which is asked for it and may be offered the person's sign-in.
        /// </summary>
        public static bool IsHostAddress(SignatureHtmlReference reference)
        {
            return reference.Attribute != "href" && reference.Value.Replace('\\', '/').StartsWith("//", StringComparison.Ordinal);
        }

        /// <summary>True when a reference points at a local file outside the signature's own folder (a bare <c>logo.png</c>).</summary>
        public static bool IsStrayLocalReference(SignatureHtmlReference reference)
        {
            if (reference.FileName != null || reference.Attribute == "href")
            {
                return false;
            }

            string value = reference.Value;
            return value.Length > 0 && value.IndexOf(':') < 0 && !value.StartsWith("#", StringComparison.Ordinal)
                && !IsHostAddress(reference);
        }

        /// <summary>
        /// The relative reference Word writes for a file of the signature's picture folder:
        /// <c>Name_files/file</c>, spaces and other unsafe characters percent-encoded.
        /// </summary>
        public static string ReferenceFor(string pictureFolder, string fileName)
        {
            return Uri.EscapeDataString(pictureFolder) + "/" + Uri.EscapeDataString(fileName);
        }

        /// <summary>
        /// Replaces visible text in place: every occurrence of <paramref name="find"/>, however HTML spells it, outside
        /// tags, comments, styles and scripts, and never a part of a letter's name or number: the 16 of <c>&amp;#160;</c> is
        /// no text. One that markup splits is left as it is and counted. The replacement is HTML-encoded, with
        /// <c>&lt;br&gt;</c> for a line break.
        /// </summary>
        public static SignatureTextReplacement ReplaceText(string html, string find, string replace)
        {
            if (html == null)
            {
                throw new ArgumentNullException(nameof(html));
            }

            if (string.IsNullOrEmpty(find))
            {
                throw new ArgumentException("find must not be empty.", nameof(find));
            }

            List<KeyValuePair<int, int>> blocked = Spans(Protected.Matches(html).Cast<Match>());
            List<KeyValuePair<int, int>> letters = Spans(
                Entity.Matches(html).Cast<Match>().Where(m => HtmlToText.DecodeEntity(m.Groups["e"].Value) != null));
            bool IsInsideALetter(int place) => letters.Any(letter => letter.Key < place && place < letter.Value);
            Regex pattern = new Regex(FindPattern(find, html), RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));
            List<Match> accepted = new List<Match>();
            foreach (Match match in pattern.Matches(html))
            {
                int start = match.Index;
                int end = match.Index + match.Length;
                if (match.Length > 0 && !blocked.Any(b => start < b.Value && end > b.Key) && !IsInsideALetter(start) && !IsInsideALetter(end))
                {
                    accepted.Add(match);
                }
            }

            // What stands between two pieces of text may be a break or nothing at all (a letter in bold inside a word),
            // so the text is counted both ways.
            int shown = new[] { " ", string.Empty }.Max(
                between => Occurrences(Collapse(HtmlToText.Characters(Protected.Replace(html, between))), Collapse(find)));
            if (accepted.Count == 0)
            {
                return new SignatureTextReplacement(html, 0, shown);
            }

            // Only what HTML itself reserves is escaped: other characters go in as they are, and the
            // file's own charset decides how they are stored (SignatureText.EncodeHtml), as Word does it.
            string encoded = Text.HtmlBodyComposer.Escape(replace ?? string.Empty)
                .Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "<br>\r\n");
            StringBuilder result = new StringBuilder(html.Length + accepted.Count * encoded.Length);
            int at = 0;
            foreach (Match match in accepted)
            {
                result.Append(html, at, match.Index - at).Append(encoded);
                at = match.Index + match.Length;
            }

            result.Append(html, at, html.Length - at);
            return new SignatureTextReplacement(result.ToString(), accepted.Count, Math.Max(0, shown - accepted.Count));
        }

        /// <summary>
        /// A regex matching <paramref name="find"/> however <paramref name="html"/> spells it: each letter as itself, or by any
        /// name or number the file has for it.
        /// </summary>
        private static string FindPattern(string find, string html)
        {
            ILookup<string, string> entities = Entity.Matches(html).Cast<Match>().Select(m => m.Groups["e"].Value).Distinct()
                .ToLookup(entity => HtmlToText.DecodeEntity(entity) ?? string.Empty, entity => "&" + entity + ";", StringComparer.Ordinal);
            string space = "(?:" + string.Join("|", new[] { "[" + SignatureText.Spaces + @"\r\n]" }.Concat(
                entities.Where(e => e.Key.Length == 1 && SignatureText.IsSpace(e.Key[0])).SelectMany(e => e))) + ")+";
            StringBuilder pattern = new StringBuilder(find.Length * 12);
            bool inSpace = false;
            for (int i = 0; i < find.Length; i++)
            {
                char ch = find[i];
                if (SignatureText.IsSpace(ch))
                {
                    if (!inSpace)
                    {
                        pattern.Append(space);
                        inSpace = true;
                    }

                    continue;
                }

                inSpace = false;
                string unit = char.IsSurrogatePair(find, i) ? find.Substring(i++, 2) : ch.ToString();
                List<string> forms = entities[unit].ToList();
                if (unit == "&")
                {
                    // Written as itself it is one wherever it does not begin a letter's name or number.
                    forms.Add(string.Concat(entities.Where(e => e.Key.Length > 0).SelectMany(e => e).Select(letter => "(?!" + letter + ")")) + "&");
                }
                else if (unit != "<")
                {
                    // Written as itself a "<" is the beginning of a tag, so it is looked for by its names and numbers only.
                    forms.Add(Regex.Escape(unit));
                }

                // A letter the file has in no spelling matches nothing. Left out, it would match a text without it.
                pattern.Append(forms.Count > 0 ? "(?:" + string.Join("|", forms) + ")" : "(?!)");
            }

            return pattern.ToString();
        }

        private static List<KeyValuePair<int, int>> Spans(IEnumerable<Match> matches) =>
            matches.Select(m => new KeyValuePair<int, int>(m.Index, m.Index + m.Length)).ToList();

        private static int Occurrences(string text, string find)
        {
            int count = 0;
            for (int at = text.IndexOf(find, StringComparison.Ordinal); at >= 0; at = text.IndexOf(find, at + find.Length, StringComparison.Ordinal))
            {
                count++;
            }

            return count;
        }

        private static string Collapse(string text)
        {
            return Regex.Replace(text.Replace('\u00A0', ' '), @"\s+", " ", RegexOptions.None, TimeSpan.FromSeconds(2));
        }
    }
}
