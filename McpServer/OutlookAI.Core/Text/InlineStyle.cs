// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.Text
{
    /// <summary>
    /// The <c>style</c> of an element of <c>body_html</c>: what of it goes into the mail.
    /// <para>
    /// The person checks the draft by looking at it, so a style may not hide text from them. And Word reads styles of its own that nobody
    /// sees: a field, which can fetch a picture or a file (<c>mso-field-code</c>), a colour over the colour that stands there
    /// (<c>mso-themecolor</c>), text to leave out (<c>mso-list:Ignore</c>). Those cannot all be listed, so what stays is the list: a
    /// property goes in when it is known to change only how a text looks or where it stands, with a value that can be read.
    /// </para>
    /// </summary>
    internal static class InlineStyle
    {
        private const int MaxChars = 1024;

        /// <summary>What a property's value may be.</summary>
        private enum Value
        {
            /// <summary>Anything that is no address and no function.</summary>
            Plain,

            /// <summary>Lengths that leave the text where a person sees it.</summary>
            Distance,

            /// <summary>The same, and one of them moves it to the left or the right, on top of what the elements around it do.</summary>
            Left,

            /// <summary>Room between letters or words that does not press them onto each other.</summary>
            Spacing,

            /// <summary>A height that shows whole letters.</summary>
            LineHeight,

            FontSize,
            Font,
            Family,
            Ink,
            Paper,
            Display,
            Visibility,
            Hide,
        }

        private static readonly Dictionary<string, Value> Kept = Known();

        private static Dictionary<string, Value> Known()
        {
            var known = new Dictionary<string, Value>(StringComparer.Ordinal)
            {
                ["color"] = Value.Ink,
                ["background"] = Value.Paper,
                ["background-color"] = Value.Paper,
                ["font-size"] = Value.FontSize,
                ["font"] = Value.Font,
                ["line-height"] = Value.LineHeight,
                ["letter-spacing"] = Value.Spacing,
                ["word-spacing"] = Value.Spacing,
                ["display"] = Value.Display,
                ["visibility"] = Value.Visibility,
                ["mso-hide"] = Value.Hide,
            };
            foreach (string name in new[] { "vertical-align", "mso-margin-top-alt", "mso-margin-bottom-alt" })
            {
                known[name] = Value.Distance;
            }

            known["text-indent"] = Value.Left;
            foreach (string name in new[] { "margin", "padding" })
            {
                known[name] = known[name + "-left"] = Value.Left;
                known[name + "-top"] = known[name + "-right"] = known[name + "-bottom"] = Value.Distance;
            }

            foreach (string name in new[]
            {
                "font-family", "mso-ascii-font-family", "mso-hansi-font-family", "mso-fareast-font-family", "mso-bidi-font-family",
            })
            {
                known[name] = Value.Family;
            }

            // Not among them: mso-line-height-rule. With "exactly" Word shows of taller letters only what fits in the line, in the
            // elements inside too; without it the line grows with its letters.
            const string plain =
                "font-weight font-style font-variant font-stretch text-align text-align-last text-justify text-decoration "
                + "text-decoration-line text-decoration-style text-decoration-color text-decoration-thickness text-underline text-underline-offset "
                + "text-transform text-autospace white-space word-break word-wrap overflow-wrap hyphens direction width height min-width "
                + "max-width min-height box-sizing float clear list-style list-style-type list-style-position table-layout caption-side empty-cells "
                + "border-collapse border-spacing border-radius page-break-before page-break-after page-break-inside break-before break-after "
                + "break-inside layout-grid-mode tab-stops -ms-text-size-adjust -webkit-text-size-adjust "
                + "mso-pagination mso-outline-level mso-cellspacing mso-table-lspace mso-table-rspace mso-padding-alt "
                + "mso-bidi-font-weight mso-bidi-font-style mso-ansi-language mso-fareast-language mso-bidi-language mso-border-alt";
            foreach (string name in plain.Split(' '))
            {
                known[name] = Value.Plain;
            }

            foreach (string side in new[] { "border", "border-top", "border-right", "border-bottom", "border-left" })
            {
                known[side] = known[side + "-width"] = known[side + "-style"] = known[side + "-color"] = Value.Plain;
                known["mso-" + side + "-alt"] = Value.Plain;
            }

            return known;
        }

        /// <summary>The declarations of <paramref name="style"/> that stay, as they were written; a colour that is see-through is written as what it makes.</summary>
        /// <param name="style">What the attribute says, with its character references read.</param>
        /// <param name="around">How the text around the element looks.</param>
        /// <param name="look">How the text in the element looks; what the declarations change of it is changed here.</param>
        /// <param name="note">Gets a line for each that does not stay.</param>
        internal static string Keep(string style, TextLook around, ref TextLook look, Action<string> note)
        {
            var kept = new StringBuilder();
            foreach (string part in style.Split(';'))
            {
                string declaration = part.Trim();
                int colon = declaration.IndexOf(':');
                if (colon < 0)
                {
                    continue;
                }

                string name = declaration.Substring(0, colon).Trim().ToLowerInvariant();
                string value = Important.Replace(declaration.Substring(colon + 1), string.Empty).Trim().ToLowerInvariant();
                string asRead = value;
                TextLook changed = look;
                string? why = WhyNot(name, ref value, around, ref changed);
                if (why != null)
                {
                    note(why);
                    continue;
                }

                declaration = value == asRead ? declaration : name + ":" + value;
                if (kept.Length + declaration.Length + 2 > MaxChars)
                {
                    note("shortened an over-long style attribute");
                    break;
                }

                look = changed;
                kept.Append(kept.Length > 0 ? "; " : string.Empty).Append(declaration);
            }

            return kept.ToString();
        }

        private static readonly Regex Important = new Regex(@"\s*!\s*important\s*$", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        private static readonly Regex Name = new Regex("^[a-z-]{1,40}$", RegexOptions.CultureInvariant);

        /// <summary>Everything in parentheses but a colour, and the signs by which a style writes one word as another.</summary>
        private static readonly Regex MoreThanAValue = new Regex(@"(?<!(?:^|[^a-z-])rgba?)\(|[\\@:{}<>]|/\*", RegexOptions.CultureInvariant);

        private static readonly Regex Loads = new Regex("url|expression|script|image|import|behavior|binding", RegexOptions.CultureInvariant);

        /// <summary>Why a declaration does not stay, for the answer to the AI; null when it does.</summary>
        private static string? WhyNot(string name, ref string value, TextLook around, ref TextLook look)
        {
            if (name.StartsWith("mso-field", StringComparison.Ordinal) || name.StartsWith("mso-element", StringComparison.Ordinal))
            {
                return "removed " + (Name.IsMatch(name) ? name : "mso-field-code") + ", by which Word makes a field or a frame of text";
            }

            bool known = Kept.TryGetValue(name, out Value kind);
            if (Loads.IsMatch(name) || (MoreThanAValue.IsMatch(value) && Loads.IsMatch(Regex.Replace(value, @"\s|\\|/\*.*?\*/", string.Empty))))
            {
                return "removed a CSS declaration that loads or executes something";
            }

            if (!known)
            {
                return Name.IsMatch(name)
                    ? "removed the style property " + name + " (not one of those that are kept)"
                    : "removed a style property that cannot be read";
            }

            if (MoreThanAValue.IsMatch(value))
            {
                return Unreadable(name);
            }

            switch (kind)
            {
                case Value.Display:
                    return value.Contains("none", StringComparison.Ordinal) ? Hides(name) : null;
                case Value.Visibility:
                    return value is "visible" or "inherit" ? null : Hides(name);
                case Value.Hide:
                    return value == "none" ? null : Hides(name);
                case Value.Ink:
                    return ReadInk(name, ref value, ref look);
                case Value.Paper:
                    return ReadPaper(name, ref value, around, ref look);
                case Value.FontSize:
                    return ReadSize(name, value, around, ref look);
                case Value.Font:
                    return ReadFont(name, value, around, ref look);
                case Value.Family:
                    look = value == "inherit" ? look : look with { IsInSigns = NamesAFontOfSigns(value) };
                    return null;
                case Value.LineHeight:
                    return ReadLineHeight(name, value, look.Points);
                case Value.Spacing:
                    return value is "normal" or "inherit" ? null : ReadLengths(name, value, look.Points, -1.5, 50);
                case Value.Distance:
                    return ReadLengths(name, value, look.Points, FarthestLeft, FarthestRight);
                case Value.Left:
                    return ReadLengths(name, value, look.Points, FarthestLeft, FarthestRight) ?? ReadLeft(name, value, ref look);
                default:
                    return null;
            }
        }

        /// <summary>Where text can begin and still be seen, in points from where the mail begins.</summary>
        private const double FarthestLeft = -100;

        private const double FarthestRight = 400;

        /// <summary>A percentage of a length is one of the window, about 600 points.</summary>
        private const double Window = 600;

        private static readonly char[] Spaces = { ' ', '\t', '\r', '\n', '\f' };

        private static string Hides(string name) => "removed " + name + ", which hides text: what was hidden now shows";

        private static string Unreadable(string name) => "removed " + name + ": its value is not one that Word reads";

        private static string? ReadInk(string name, ref string value, ref TextLook look)
        {
            if (value is "auto" or "initial" or "windowtext")
            {
                look = look.WithAutomaticInk();
                return null;
            }

            if (value is "inherit" or "currentcolor")
            {
                return null;
            }

            if (!TextLook.TryColour(value, out Color ink))
            {
                return value == "transparent" ? Hides(name) : Unreadable(name);
            }

            if (ink.A == 0)
            {
                return Hides(name);
            }

            look = look.WithInk(ink);
            value = ink.A == 255 ? value : look.InkCode;
            return null;
        }

        /// <summary>The background of an element. Word may not read one that is see-through, or take it for a full one, so <paramref name="value"/> becomes what it makes.</summary>
        internal static string? ReadPaper(string name, ref string value, TextLook around, ref TextLook look)
        {
            string tight = Regex.Replace(value, @"\s*([(),/])\s*", "$1");
            foreach (string part in tight.Split(Spaces, StringSplitOptions.RemoveEmptyEntries).Prepend(tight))
            {
                if (TextLook.TryColour(part, out Color paper))
                {
                    look = look.OnThatOf(around).On(paper);
                    value = paper.A == 255 ? value : paper.A == 0 ? "transparent" : look.PaperCode;
                    return null;
                }
            }

            if (value is not ("none" or "transparent" or "inherit" or "initial"))
            {
                return Unreadable(name);
            }

            look = look.OnThatOf(around);
            return null;
        }

        private static string? ReadSize(string name, string value, TextLook around, ref TextLook look)
        {
            double? size = value == "inherit" ? around.Points : SizeOf(value, around.Points);
            if (size == null)
            {
                return Unreadable(name);
            }

            look = look.OfSize(size.Value);
            return null;
        }

        /// <summary><c>font: bold 11pt/1.4 Calibri</c>: the size counts here, and the height of the lines behind it.</summary>
        private static string? ReadFont(string name, string value, TextLook around, ref TextLook look)
        {
            string[] words = Regex.Replace(value, @"\s*/\s*", "/").Split(Spaces, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < words.Length; i++)
            {
                // A number alone is how bold it is.
                string[] sizes = words[i].Split('/');
                if (sizes[0].All(char.IsAsciiDigit) && sizes[0] != "0")
                {
                    continue;
                }

                if (SizeOf(sizes[0], around.Points) is double size)
                {
                    string? why = sizes.Length > 1 ? ReadLineHeight(name, sizes[1], size) : null;
                    look = why == null ? look.OfSize(size) with { IsInSigns = NamesAFontOfSigns(string.Join(" ", words.Skip(i + 1))) } : look;
                    return why;
                }
            }

            return value is "inherit" or "initial" ? null : Unreadable(name);
        }

        private static readonly string[] FontsOfSigns =
        {
            "symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "marlett", "mt extra", "zapfdingbats", "ms outlook",
            "ms reference specialty", "bookshelf symbol 7",
        };

        /// <summary>Whether a list of fonts has one that draws a sign for each letter.</summary>
        private static bool NamesAFontOfSigns(string families) =>
            families.Split(',').Any(family => FontsOfSigns.Contains(family.Trim(' ', '\t', '\r', '\n', '\f', '"', '\''), StringComparer.Ordinal));

        /// <summary>A size of letters in points, or null when it is none. The words are HTML's own, in the sizes Word gives them.</summary>
        private static double? SizeOf(string value, double around)
        {
            switch (value)
            {
                case "xx-small": case "x-small": return 7.5;
                case "small": return 10;
                case "medium": case "initial": return 12;
                case "large": return 13.5;
                case "x-large": return 18;
                case "xx-large": return 24;
                case "xxx-large": return 36;
                case "smaller": return around / 1.2;
                case "larger": return around * 1.2;
                default: return TryPoints(value, around, around, out double points) && points >= 0 ? points : null;
            }
        }

        /// <summary>A line lower than half its letters cuts them off: Word shows what fits in it.</summary>
        private static string? ReadLineHeight(string name, string value, double size)
        {
            if (value is "normal" or "inherit" or "initial")
            {
                return null;
            }

            // A number alone is so many times the size of the letters.
            bool times = double.TryParse(value, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out double height);
            if (!times && !TryPoints(value, size, size, out height))
            {
                return Unreadable(name);
            }

            return (times ? height * size : height) < size / 2 ? Hides(name) : null;
        }

        /// <summary>One length or more, each between two bounds in points; a word such as "auto" or "middle" moves nothing out of sight.</summary>
        private static string? ReadLengths(string name, string value, double size, double least, double most)
        {
            foreach (string part in value.Split(Spaces, StringSplitOptions.RemoveEmptyEntries))
            {
                if (part.All(c => char.IsAsciiLetterLower(c) || c == '-'))
                {
                    continue;
                }

                if (!TryPoints(part, size, Window, out double points))
                {
                    return Unreadable(name);
                }

                if (points < least || points > most)
                {
                    return Hides(name);
                }
            }

            return null;
        }

        /// <summary>
        /// How far a margin, a padding or an indent moves the text, on top of what the elements around it do: each of them may be fine and
        /// all together put it where nobody looks.
        /// </summary>
        private static string? ReadLeft(string name, string value, ref TextLook look)
        {
            // Of a margin's four lengths the last is the left one's; of fewer the second, or the only one.
            string[] sides = value.Split(Spaces, StringSplitOptions.RemoveEmptyEntries);
            string own = sides.Length == 4 ? sides[3] : sides.Take(2).LastOrDefault() ?? string.Empty;
            double left = TryPoints(own, look.Points, Window, out double points) ? look.Left + points : look.Left;
            if (left < FarthestLeft || left > FarthestRight)
            {
                return Hides(name);
            }

            look = look with { Left = left };
            return null;
        }

        private static readonly Regex Length = new Regex(@"^(?<number>[+-]?[0-9]*\.?[0-9]+)(?<unit>pt|px|in|cm|mm|pc|q|em|rem|ex|ch|%)?$", RegexOptions.CultureInvariant);

        /// <param name="letters">The size of the letters, in points, of which "em" is one.</param>
        /// <param name="whole">What 100% is, in points.</param>
        private static bool TryPoints(string value, double letters, double whole, out double points)
        {
            points = 0;
            Match length = Length.Match(value);
            if (!length.Success
                || !double.TryParse(length.Groups["number"].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
            {
                return false;
            }

            points = number * length.Groups["unit"].Value switch
            {
                "pt" => 1,
                "in" => 72,
                "cm" => 72 / 2.54,
                "mm" => 72 / 25.4,
                "q" => 72 / 101.6,
                "pc" => 12,
                "em" or "rem" => letters,
                "ex" or "ch" => letters / 2,
                "%" => whole / 100,
                _ => 0.75, // A pixel, which a number alone is too.
            };
            return true;
        }
    }
}
