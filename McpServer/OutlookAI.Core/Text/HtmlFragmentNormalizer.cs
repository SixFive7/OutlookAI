// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Text
{
    /// <summary>What became of the HTML an agent gave for a body.</summary>
    public sealed class HtmlNormalizationResult
    {
        internal HtmlNormalizationResult(string html, IReadOnlyList<string> adjustments, bool hasVisibleContent)
        {
            Html = html;
            Adjustments = adjustments;
            HasVisibleContent = hasVisibleContent;
        }

        /// <summary>The HTML that can go into the draft, without html, head or body around it.</summary>
        public string Html { get; }

        /// <summary>
        /// Everything that was changed, in words, so that the answer can tell the agent what became of its HTML. At most
        /// <see cref="HtmlFragmentNormalizer.MaxReportedAdjustments"/>; one more says how many others there are.
        /// </summary>
        public IReadOnlyList<string> Adjustments { get; }

        /// <summary>False when nothing of it shows: it was empty, or held only what is taken out.</summary>
        public bool HasVisibleContent { get; }
    }

    /// <summary>
    /// Makes the <c>body_html</c> of a draft fit for a mail. An agent writes it, so nothing of it goes in as it is: a tag that is not closed
    /// may not swallow the signature or the quoted mail, nothing may load from the internet or pass for one of Outlook's own markers, and no
    /// text may hide from the person who checks the draft by looking at it.
    /// <list type="bullet">
    /// <item>The elements in the list stay. Of any other the tag goes and its text stays; a <c>section</c>, a <c>header</c> and other blocks
    /// of a page become a <c>div</c>, so that their texts do not run together.</item>
    /// <item><c>script</c>, <c>style</c>, <c>iframe</c>, <c>object</c>, <c>link</c>, <c>meta</c> and their like go with what is in them: that
    /// is code or something to load, and no text.</item>
    /// <item><c>img</c> goes: its picture would have to be loaded or attached.</item>
    /// <item>Of a <c>style</c> attribute stays what changes only how a text looks (<see cref="InlineStyle"/>). Text that hardly shows all the
    /// same, white on white or a pixel high, gets a colour or a size that can be read. <c>id</c>, <c>name</c>, <c>class</c>, <c>title</c> and
    /// every <c>on*</c> go; <c>id</c> and <c>name</c> because <c>_MailAutoSig</c> and <c>_MailOriginal</c> mark where Outlook's signature
    /// and the quoted mail begin, <c>title</c> because its text shows only under the mouse.</item>
    /// <item>An <c>href</c> stays when it is http, https, mailto or tel, or names no scheme and no other computer.</item>
    /// <item>Broken HTML is repaired and never refused: a loose <c>&lt;</c> is escaped, tags that are open are closed, end tags without a
    /// beginning go, and a loose <c>li</c>, <c>tr</c> or <c>td</c> gets the list or the table it needs.</item>
    /// </list>
    /// </summary>
    public static class HtmlFragmentNormalizer
    {
        /// <summary>The longest <c>body_html</c> that is taken.</summary>
        public const int MaxInputChars = 512 * 1024;

        /// <summary>How many different changes are named; of the rest only the number.</summary>
        public const int MaxReportedAdjustments = 20;

        // These stay.
        private static readonly HashSet<string> Allowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "h1", "h2", "h3", "h4", "h5", "h6",
            "p", "div", "span", "br", "hr",
            "strong", "b", "em", "i", "u", "s", "strike", "sub", "sup", "small",
            "code", "pre", "blockquote",
            "ol", "ul", "li", "dl", "dt", "dd",
            "table", "thead", "tbody", "tfoot", "tr", "th", "td", "caption", "colgroup", "col",
            "a",
        };

        // These go in under another name. Word writes the changes it tracks as del and ins, and a view of those can leave out what was deleted.
        private static readonly Dictionary<string, string> Renamed = Renames();

        private static Dictionary<string, string> Renames()
        {
            var renamed = new Dictionary<string, string>(StringComparer.Ordinal) { ["del"] = "s", ["ins"] = "u" };
            foreach (string block in new[]
            {
                "section", "article", "header", "footer", "main", "aside", "nav", "address", "figure", "figcaption", "hgroup", "details",
                "summary", "fieldset", "legend", "form", "center", "dialog",
            })
            {
                renamed[block] = "div";
            }

            return renamed;
        }

        // These go, with everything inside them.
        private static readonly HashSet<string> DropWithContent = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "script", "style", "iframe", "object", "embed", "applet", "frame", "frameset",
            "noframes", "noscript", "template", "svg", "math", "link", "meta", "base",
            "head", "title", "map", "area", "audio", "video", "source", "track", "canvas",
        };

        // Of those, the ones that never have an end tag.
        private static readonly HashSet<string> WithoutEndTag = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "embed", "frame", "link", "meta", "base", "area", "source", "track",
        };

        private static readonly HashSet<string> VoidElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "br", "hr", "col",
        };

        private static readonly HashSet<string> GlobalAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "style", "dir", "lang",
        };

        private static readonly HashSet<string> TableAttributes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "align", "valign", "width", "height", "bgcolor", "border", "cellpadding", "cellspacing",
            "colspan", "rowspan", "nowrap", "span",
        };

        private static readonly HashSet<string> TableElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "table", "thead", "tbody", "tfoot", "tr", "th", "td", "caption", "colgroup", "col",
        };

        // White space stands between the tags in these, and is no text.
        private static readonly HashSet<string> WithoutText = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "table", "thead", "tbody", "tfoot", "tr", "colgroup", "ol", "ul", "dl",
        };

        // An open <p> ends where one of these begins.
        private static readonly HashSet<string> ClosesOpenParagraph = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "hr", "pre", "blockquote",
            "ol", "ul", "dl", "li", "dt", "dd", "table", "thead", "tbody", "tfoot", "tr", "th", "td", "caption",
        };

        private static readonly string[] SafeUrlSchemes = { "http:", "https:", "mailto:", "tel:" };

        /// <summary>The HTML as it can go into a draft. Broken HTML is repaired, and nothing but its length is refused.</summary>
        /// <exception cref="ArgumentException">It is longer than <see cref="MaxInputChars"/>.</exception>
        public static HtmlNormalizationResult Normalize(string? html)
        {
            if (html == null) html = string.Empty;
            if (html.Length > MaxInputChars)
            {
                throw new ArgumentException(
                    "body_html is " + html.Length.ToString(CultureInfo.InvariantCulture) +
                    " characters; the maximum is " + MaxInputChars.ToString(CultureInfo.InvariantCulture) +
                    ". Shorten the message or attach the long content instead.",
                    nameof(html));
            }

            var notes = new AdjustmentLog();
            var output = new StringBuilder(html.Length + 64);
            var open = new OpenElements();
            var neverClosed = new HashSet<string>(StringComparer.Ordinal);
            bool sawVisible = false;

            int i = 0;
            while (i < html.Length)
            {
                char c = html[i];
                if (c != '<')
                {
                    int next = html.IndexOf('<', i);
                    if (next < 0) next = html.Length;
                    string text = html.Substring(i, next - i);
                    if (AppendText(text, output, open, notes)) sawVisible = true;
                    i = next;
                    continue;
                }

                if (StartsWith(html, i, "<!--"))
                {
                    int close = neverClosed.Contains("!--") ? -1 : html.IndexOf("-->", i + 2, StringComparison.Ordinal);
                    if (close >= 0)
                    {
                        i = close + 3;
                        notes.Add("removed an HTML comment");
                        continue;
                    }

                    // What stands behind it would be lost with it.
                    neverClosed.Add("!--");
                    close = html.IndexOf('>', i);
                    i = close < 0 ? html.Length : close + 1;
                    notes.Add("removed an HTML comment that is not closed, up to its first \">\"");
                    continue;
                }

                if (StartsWith(html, i, "<!") || StartsWith(html, i, "<?"))
                {
                    int close = html.IndexOf('>', i);
                    i = close < 0 ? html.Length : close + 1;
                    notes.Add("removed a document-type or processing declaration");
                    continue;
                }

                bool isEnd = StartsWith(html, i, "</");
                int nameStart = i + (isEnd ? 2 : 1);
                if (nameStart >= html.Length || !IsNameStart(html[nameStart]))
                {
                    // No tag but a "<" in a text, as in "5 < 6".
                    output.Append("&lt;");
                    sawVisible = true;
                    notes.Add("escaped a stray \"<\"");
                    i++;
                    continue;
                }

                int nameEnd = nameStart;
                while (nameEnd < html.Length && IsNameChar(html[nameEnd])) nameEnd++;
                string name = html.Substring(nameStart, nameEnd - nameStart).ToLowerInvariant();

                int tagEnd = FindTagEnd(html, nameEnd, notes);
                string rawAttributes = html.Substring(nameEnd, Math.Max(0, tagEnd - nameEnd));
                int afterTag = tagEnd < html.Length ? tagEnd + 1 : html.Length;

                if (isEnd && name != "br")
                {
                    CloseTag(Renamed.TryGetValue(name, out string? closes) ? closes : name, output, open, notes);
                    i = afterTag;
                    continue;
                }

                // Every browser makes a line break of </br> too.
                bool selfClosed = IsClosedByItself(rawAttributes);
                if (DropWithContent.Contains(name))
                {
                    int end = WithoutEndTag.Contains(name) || selfClosed || neverClosed.Contains(name) ? -1 : EndOfElement(html, afterTag, name);
                    if (end < 0 && !WithoutEndTag.Contains(name) && !selfClosed)
                    {
                        neverClosed.Add(name);
                        notes.Add("removed <" + name + ">, which is not closed; what stands behind it was kept");
                    }
                    else
                    {
                        notes.Add("removed <" + name + ">" + (end < 0 ? string.Empty : " and its contents"));
                    }

                    i = end < 0 ? afterTag : end;
                    continue;
                }

                if (Renamed.TryGetValue(name, out string? renamed))
                {
                    notes.Add("turned <" + name + "> into <" + renamed + ">");
                    name = renamed;
                }

                if (!Allowed.Contains(name))
                {
                    if (name == "img")
                        notes.Add("removed <img> (images are not accepted in body_html)");
                    else if (name == "html" || name == "body")
                        notes.Add("removed the <" + name + "> wrapper");
                    else
                        notes.Add("unwrapped unsupported <" + name + "> (its text was kept)");
                    i = afterTag;
                    continue;
                }

                ApplyImplicitCloses(name, output, open, notes);
                EnsureAncestors(name, output, open, notes);

                output.Append('<').Append(name);
                TextLook look = AppendAttributes(name, rawAttributes, open, output, notes);
                output.Append('>');

                if (VoidElements.Contains(name))
                {
                    if (name == "hr") sawVisible = true;
                }
                else if (!selfClosed)
                {
                    open.Add(name, look);
                    if (name == "table" || name == "td" || name == "th") sawVisible = true;
                }
                else
                {
                    output.Append("</").Append(name).Append('>');
                }

                i = afterTag;
            }

            for (int k = open.Count - 1; k >= 0; k--)
            {
                output.Append("</").Append(open[k]).Append('>');
                notes.Add("closed an unclosed <" + open[k] + ">");
            }

            return new HtmlNormalizationResult(output.ToString(), notes.ToList(), sawVisible);
        }

        /// <summary>Whether a tag ends in a slash of its own, not in that of an address without quotes: <c>&lt;a href=https://example.com/&gt;</c>.</summary>
        private static bool IsClosedByItself(string rawAttributes)
        {
            int slash = rawAttributes.Length - 1;
            return slash >= 0 && rawAttributes[slash] == '/'
                && (slash == 0 || char.IsWhiteSpace(rawAttributes[slash - 1]) || rawAttributes[slash - 1] == '"' || rawAttributes[slash - 1] == '\'');
        }

        /// <summary>Adds a text, and says whether there is something of it to read.</summary>
        private static bool AppendText(string text, StringBuilder output, OpenElements open, AdjustmentLog notes)
        {
            bool visible = false;
            for (int i = 0; i < text.Length; i++)
            {
                if (!char.IsWhiteSpace(text[i])) { visible = true; break; }
            }

            if (visible)
            {
                // Text cannot stand in a table or a list itself: it gets the cell or the item it needs.
                EnsureAncestors("#text", output, open, notes);
            }
            else if (open.Count > 0 && WithoutText.Contains(open[open.Count - 1]))
            {
                return false; // Word's import goes wrong on white space between these tags.
            }

            bool letters = visible && HasLetters(text);
            string style = letters && ShowsNothing(open.Look) ? StyleThatShows(open.Look, notes) : string.Empty;
            output.Append(style.Length == 0 ? style : "<span style=\"" + style + "\">");
            AppendEscapedText(text, output, notes);
            output.Append(style.Length == 0 ? style : "</span>");
            return letters;
        }

        private static bool ShowsNothing(TextLook look) => look.IsInvisible || look.IsTooSmall;

        /// <summary>Whether there is something to read in a text, not only the space that keeps a row of a table apart.</summary>
        private static bool HasLetters(string text)
        {
            foreach (char c in UnseenCharacters.Without(WebUtility.HtmlDecode(text)))
            {
                if (!char.IsWhiteSpace(c) && char.GetUnicodeCategory(c) is not (UnicodeCategory.Format or UnicodeCategory.NonSpacingMark))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>What a text needs to be seen that has the colour of its background, or letters nobody can read.</summary>
        private static string StyleThatShows(TextLook look, AdjustmentLog notes)
        {
            string style = string.Empty;
            if (look.IsInvisible)
            {
                style = "color:" + look.ReadableInk;
                notes.Add("gave text in the colour of its background a colour that shows");
            }

            if (look.IsTooSmall)
            {
                style += (style.Length > 0 ? "; " : string.Empty) + "font-size:11pt";
                notes.Add("gave text too small to read a size that can be read");
            }

            return style;
        }

        private static void AppendEscapedText(string text, StringBuilder output, AdjustmentLog notes)
        {
            string all = WithUnseenAsThemselves(text);
            text = UnseenCharacters.Without(all);
            bool some = text.Length != all.Length;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '&')
                {
                    int len = EntityLength(text, i);
                    if (len == 0) { output.Append("&amp;"); continue; }
                    output.Append(text, i, len);
                    i += len - 1;
                }
                else if (c == '<') output.Append("&lt;");
                else if (c == '>') output.Append("&gt;");
                else output.Append(c);
            }

            if (some) notes.Add("removed characters that a mail does not show");
        }

        /// <summary>
        /// The text with each character that a mail does not show as the character itself where it was written as an entity: what
        /// stands in front of it says whether it stays, as with an emoji.
        /// </summary>
        private static string WithUnseenAsThemselves(string text)
        {
            StringBuilder? written = null;
            int copied = 0;
            for (int i = text.IndexOf('&'); i >= 0; i = text.IndexOf('&', i + 1))
            {
                int len = EntityLength(text, i);
                string letter = len == 0 ? string.Empty : WebUtility.HtmlDecode(text.Substring(i, len));
                if (UnseenCharacters.Without(letter).Length == letter.Length) continue;
                written = (written ?? new StringBuilder(text.Length)).Append(text, copied, i - copied).Append(letter);
                copied = i + len;
            }

            return written == null ? text : written.Append(text, copied, text.Length - copied).ToString();
        }

        private static int EntityLength(string text, int start)
        {
            int i = start + 1;
            if (i < text.Length && text[i] == '#')
            {
                i++;
                if (i < text.Length && (text[i] == 'x' || text[i] == 'X')) i++;
                int digits = 0;
                while (i < text.Length && Uri.IsHexDigit(text[i])) { i++; digits++; }
                if (digits > 0 && i < text.Length && text[i] == ';') return i - start + 1;
                return 0;
            }

            int letters = 0;
            while (i < text.Length && IsNameChar(text[i]) && letters < 32) { i++; letters++; }
            if (letters > 0 && i < text.Length && text[i] == ';') return i - start + 1;
            return 0;
        }

        private static void CloseTag(string name, StringBuilder output, OpenElements open, AdjustmentLog notes)
        {
            int at = open.LastIndexOf(name);
            if (at < 0)
            {
                notes.Add("dropped a stray </" + name + ">");
                return;
            }

            for (int k = open.Count - 1; k > at; k--)
            {
                output.Append("</").Append(open[k]).Append('>');
                notes.Add("closed a mis-nested <" + open[k] + ">");
                open.RemoveAt(k);
            }

            output.Append("</").Append(name).Append('>');
            open.RemoveAt(at);
        }

        private static void ApplyImplicitCloses(string name, StringBuilder output, OpenElements open, AdjustmentLog notes)
        {
            while (open.Count > 0)
            {
                string top = open[open.Count - 1];
                bool close =
                    (name == "li" && top == "li") ||
                    ((name == "dt" || name == "dd") && (top == "dt" || top == "dd")) ||
                    ((name == "td" || name == "th") && (top == "td" || top == "th")) ||
                    (name == "tr" && (top == "td" || top == "th" || top == "tr")) ||
                    ((name == "thead" || name == "tbody" || name == "tfoot") &&
                        (top == "td" || top == "th" || top == "tr" || top == "thead" || top == "tbody" || top == "tfoot")) ||
                    (top == "p" && ClosesOpenParagraph.Contains(name));

                if (!close) break;
                output.Append("</").Append(top).Append('>');
                open.RemoveAt(open.Count - 1);
            }
        }

        private static void EnsureAncestors(string name, StringBuilder output, OpenElements open, AdjustmentLog notes)
        {
            string top = open.Count > 0 ? open[open.Count - 1] : string.Empty;

            if (name == "li")
            {
                if (top != "ul" && top != "ol")
                {
                    output.Append("<ul>");
                    open.Add("ul");
                    notes.Add("added the missing <ul> around a stray <li>");
                }
                return;
            }

            if (name == "dt" || name == "dd")
            {
                if (top != "dl") { output.Append("<dl>"); open.Add("dl"); notes.Add("added the missing <dl>"); }
                return;
            }

            if (name == "td" || name == "th")
            {
                if (top != "tr") { EnsureAncestors("tr", output, open, notes); output.Append("<tr>"); open.Add("tr"); notes.Add("added the missing <tr>"); }
                return;
            }

            if (name == "tr" || name == "thead" || name == "tbody" || name == "tfoot" || name == "caption" || name == "colgroup")
            {
                if (!open.Contains("table")) { output.Append("<table>"); open.Add("table"); notes.Add("added the missing <table>"); }
                return;
            }

            if (name == "#text")
            {
                if (top == "ul" || top == "ol") { output.Append("<li>"); open.Add("li"); notes.Add("wrapped loose list text in <li>"); }
                else if (top == "dl") { output.Append("<dd>"); open.Add("dd"); notes.Add("wrapped loose list text in <dd>"); }
                else if (top == "table" || top == "thead" || top == "tbody" || top == "tfoot" || top == "tr")
                {
                    EnsureAncestors("td", output, open, notes);
                    output.Append("<td>");
                    open.Add("td");
                    notes.Add("wrapped loose table text in <td>");
                }
            }
        }

        /// <summary>Writes the attributes that stay and returns how text in the element looks by them, which begins as the text around it does.</summary>
        private static TextLook AppendAttributes(string element, string raw, OpenElements open, StringBuilder output, AdjustmentLog notes)
        {
            TextLook around = open.Look;
            TextLook look = element == "small" ? around.OfSize(around.Points / 1.2) : around;
            string painted = element == "td" || element == "th" ? open.PaintOfTheRow() : string.Empty;

            // A style's background goes before bgcolor, in whatever order they stand.
            foreach ((string name, string value) in ReadAttributes(raw).OrderBy(a => a.Name == "bgcolor" ? 0 : 1))
            {
                string? emitted = SanitizeAttribute(element, name, value, around, ref look, notes);
                if (emitted != null && name == "style" && painted.Length > 0 && look.HasPaperOf(around))
                {
                    emitted += "; " + painted;
                    painted = string.Empty;
                }

                if (emitted != null)
                {
                    output.Append(' ').Append(name).Append("=\"").Append(emitted).Append('"');
                }
            }

            output.Append(painted.Length > 0 && look.HasPaperOf(around) ? " style=\"" + painted + "\"" : string.Empty);
            return look;
        }

        /// <summary>The attributes of a tag as they are written; of two with the same name the first, as in a browser.</summary>
        private static List<(string Name, string Value)> ReadAttributes(string raw)
        {
            var attributes = new List<(string Name, string Value)>();
            int i = 0;
            while (i < raw.Length)
            {
                while (i < raw.Length && (char.IsWhiteSpace(raw[i]) || raw[i] == '/')) i++;
                if (i >= raw.Length) break;
                if (!IsNameStart(raw[i])) { i++; continue; }

                int nameStart = i;
                while (i < raw.Length && (IsNameChar(raw[i]) || raw[i] == ':')) i++;
                string name = raw.Substring(nameStart, i - nameStart).ToLowerInvariant();

                while (i < raw.Length && char.IsWhiteSpace(raw[i])) i++;
                string value = string.Empty;
                if (i < raw.Length && raw[i] == '=')
                {
                    i++;
                    while (i < raw.Length && char.IsWhiteSpace(raw[i])) i++;
                    if (i < raw.Length && (raw[i] == '"' || raw[i] == '\''))
                    {
                        char quote = raw[i++];
                        int valueStart = i;
                        while (i < raw.Length && raw[i] != quote) i++;
                        value = raw.Substring(valueStart, i - valueStart);
                        if (i < raw.Length) i++;
                    }
                    else
                    {
                        int valueStart = i;
                        while (i < raw.Length && !char.IsWhiteSpace(raw[i]) && raw[i] != '>') i++;
                        value = raw.Substring(valueStart, i - valueStart);
                    }
                }

                if (!attributes.Exists(a => a.Name == name)) attributes.Add((name, value));
            }

            return attributes;
        }

        private static string? SanitizeAttribute(string element, string name, string value, TextLook around, ref TextLook look, AdjustmentLog notes)
        {
            // What the attribute says, not how it is written: otherwise the ampersand of ?a=1&amp;b=2 would be escaped twice, and the
            // checks below would not see an address or a style that is written in character codes.
            value = WebUtility.HtmlDecode(value);
            if (name.StartsWith("on", StringComparison.Ordinal))
            {
                notes.Add("removed the event handler attribute " + name);
                return null;
            }

            if (name == "id" || name == "name")
            {
                // A forged _MailAutoSig or _MailOriginal would move the line between the draft, the signature and the quoted mail, by which
                // both Outlook and the add-in go.
                notes.Add("removed the " + name + " attribute (reserved for Outlook's own markers)");
                return null;
            }

            if (name == "style")
            {
                string style = InlineStyle.Keep(value, around, ref look, notes.Add);
                return style.Length == 0 ? null : EscapeAttribute(style);
            }

            if (name == "href")
            {
                if (element != "a") { notes.Add("removed href from <" + element + ">"); return null; }
                string trimmed = value.Trim();
                if (trimmed.Length == 0) return null;
                if (trimmed.StartsWith("#", StringComparison.Ordinal))
                {
                    notes.Add("removed an in-page link (there is no page to jump to in a mail)");
                    return null;
                }
                bool safe = false;
                for (int k = 0; k < SafeUrlSchemes.Length; k++)
                {
                    if (trimmed.StartsWith(SafeUrlSchemes[k], StringComparison.OrdinalIgnoreCase)) { safe = true; break; }
                }

                // "\\host\share" and "//host/share" are files on another computer, and Windows signs in there to open one.
                if (!safe && trimmed.Length > 1 && trimmed[0] is '/' or '\\' && trimmed[1] is '/' or '\\')
                {
                    notes.Add("removed a link to another computer on the network");
                    return null;
                }

                if (!safe && trimmed.IndexOf(':') < 0) safe = true; // Another address without a scheme does no harm.
                if (!safe)
                {
                    notes.Add("removed a link with an unsupported URL scheme");
                    return null;
                }
                return EscapeAttribute(trimmed);
            }

            if (GlobalAttributes.Contains(name)) return EscapeAttribute(value);

            if (name == "bgcolor" && TableElements.Contains(element))
            {
                string asRead = value.Trim().ToLowerInvariant();
                string paper = asRead;
                string? why = InlineStyle.ReadPaper(name, ref paper, around, ref look);
                if (why == null) return EscapeAttribute(paper == asRead ? value : paper);
                notes.Add(why);
                return null;
            }

            if (TableElements.Contains(element) && TableAttributes.Contains(name)) return EscapeAttribute(value);

            if ((element == "ol" || element == "ul" || element == "li") && (name == "start" || name == "type" || name == "value"))
                return EscapeAttribute(value);

            notes.Add("removed the unsupported attribute " + name);
            return null;
        }

        private static string EscapeAttribute(string value)
        {
            return HtmlBodyComposer.Escape(value).Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');
        }

        /// <summary>Where the element ends whose tag ends at <paramref name="from"/>, behind its end tag; -1 when it has none.</summary>
        private static int EndOfElement(string html, int from, string name)
        {
            string closing = "</" + name;
            int at = from;
            while ((at = html.IndexOf(closing, at, StringComparison.OrdinalIgnoreCase)) >= 0)
            {
                int after = at + closing.Length;
                if (after >= html.Length || !IsNameChar(html[after]))
                {
                    int close = html.IndexOf('>', at);
                    return close < 0 ? html.Length : close + 1;
                }

                at = after;
            }

            return -1;
        }

        /// <summary>Where a tag ends: at the first ">" that is not in the quotes of an attribute.</summary>
        private static int FindTagEnd(string html, int from, AdjustmentLog notes)
        {
            for (int i = from; i < html.Length; i++)
            {
                char c = html[i];
                if (c == '>')
                {
                    return i;
                }

                if (c != '"' && c != '\'')
                {
                    continue;
                }

                int close = html.IndexOf(c, i + 1);
                int end = html.IndexOf('>', i + 1, (close < 0 ? html.Length : close) - i - 1);
                if (end >= 0 && (close < 0 || (close + 1 < html.Length && !EndsAValue(html[close + 1]))))
                {
                    // The quote that comes next is another one's: this one was never closed, and the text up to there is no attribute.
                    notes.Add("repaired a tag with a quote that is not closed");
                    return end;
                }

                if (close < 0)
                {
                    break;
                }

                i = close;
            }

            return html.Length;

            static bool EndsAValue(char c) => char.IsWhiteSpace(c) || c == '>' || c == '/';
        }

        private static bool StartsWith(string s, int at, string value)
        {
            return at + value.Length <= s.Length && string.CompareOrdinal(s, at, value, 0, value.Length) == 0;
        }

        private static bool IsNameStart(char c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
        }

        private static bool IsNameChar(char c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';
        }

        /// <summary>The elements that are open, outermost first, with how text looks in each.</summary>
        private sealed class OpenElements
        {
            private readonly List<string> _names = new List<string>();
            private readonly List<TextLook> _looks = new List<TextLook>();

            internal int Count => _names.Count;

            internal string this[int index] => _names[index];

            /// <summary>How text looks that comes now.</summary>
            internal TextLook Look => _looks.Count == 0 ? TextLook.OfAMail : _looks[_looks.Count - 1];

            internal void Add(string name) => Add(name, Look);

            internal void Add(string name, TextLook look)
            {
                _names.Add(name);
                _looks.Add(look);
            }

            internal void RemoveAt(int index)
            {
                _names.RemoveAt(index);
                _looks.RemoveAt(index);
            }

            /// <summary>
            /// The background that a cell has from its row or from the head of its table, as a style for the cell itself: it has to be there
            /// for a white text on it to show, and of a cell's own it is certain that Word paints it. Empty when there is none.
            /// </summary>
            internal string PaintOfTheRow()
            {
                int table = _names.LastIndexOf("table");
                return table < 0 || _looks[table].HasPaperOf(Look) ? string.Empty : "background:" + Look.PaperCode;
            }

            internal bool Contains(string name) => _names.Contains(name);

            internal int LastIndexOf(string name) => _names.LastIndexOf(name);
        }

        private sealed class AdjustmentLog
        {
            private readonly List<string> _order = new List<string>();
            private readonly Dictionary<string, int> _counts = new Dictionary<string, int>(StringComparer.Ordinal);

            internal void Add(string message)
            {
                if (_counts.TryGetValue(message, out int count))
                {
                    _counts[message] = count + 1;
                    return;
                }
                _counts[message] = 1;
                _order.Add(message);
            }

            internal IReadOnlyList<string> ToList()
            {
                var result = new List<string>(Math.Min(_order.Count, MaxReportedAdjustments + 1));
                for (int i = 0; i < _order.Count && i < MaxReportedAdjustments; i++)
                {
                    string message = _order[i];
                    int count = _counts[message];
                    result.Add(count > 1
                        ? message + " (x" + count.ToString(CultureInfo.InvariantCulture) + ")"
                        : message);
                }
                if (_order.Count > MaxReportedAdjustments)
                {
                    result.Add("and " + (_order.Count - MaxReportedAdjustments).ToString(CultureInfo.InvariantCulture) +
                               " further adjustment(s) not listed");
                }
                return result;
            }
        }
    }
}
