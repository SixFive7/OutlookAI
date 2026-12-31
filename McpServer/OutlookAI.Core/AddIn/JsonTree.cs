// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// THE ONE JSON GRAMMAR OF OUTLOOKAI.CORE.ADDIN (Q154): a reader that turns a JSON text into plain
    /// .NET values, and the same grammar run without building anything, which tells where a value ends.
    /// <see cref="McpConfigEditor"/> validates and walks Claude Code's configuration with the second -
    /// the file it splices byte for byte - and RegisterAI's answers (Q246) are read with the first. Until
    /// 2026-12-15 the editor carried a scanner of its own beside this reader, which repeated the
    /// grammar's string, number and literal rules; it is gone.
    /// <para>
    /// Values: an object becomes a <see cref="Dictionary{TKey,TValue}"/> of string to value, an array a
    /// <see cref="List{T}"/>, a string a <see cref="string"/>, a number a <see cref="double"/>,
    /// <c>true</c> and <c>false</c> a <see cref="bool"/>, and <c>null</c> null. Framework-neutral: the
    /// add-in runs on .NET Framework 4.8, where there is no <c>System.Text.Json</c>, and the mail server
    /// on .NET 11, where there is no <c>JavaScriptSerializer</c>.
    /// </para>
    /// <para>
    /// Strict, as the editor's validator always was: a string holds no raw control character and only
    /// the escapes JSON defines, a <c>\u</c> escape takes exactly four hexadecimal digits
    /// (<see cref="Hex.TryDecode"/>), and a number is JSON's grammar, no more. Between tokens, white
    /// space is what <see cref="char.IsWhiteSpace(char)"/> says it is - the editor's rule since it was
    /// written, kept so that no configuration it accepted becomes unreadable. Nesting is bounded at
    /// <see cref="MaxDepth"/>, so no text can exhaust the stack. Pure: no I/O.
    /// </para>
    /// </summary>
    public static class JsonTree
    {
        /// <summary>The deepest nesting accepted, objects and arrays counted together - the editor's bound.</summary>
        public const int MaxDepth = 200;

        /// <summary>Reads <paramref name="text"/> as exactly one JSON value.</summary>
        /// <exception cref="FormatException">The text is not one well-formed JSON value, or a number in it is too large for a double.</exception>
        public static object? Parse(string text)
        {
            if (text == null)
                throw new FormatException("There is no text to read.");

            int i = SkipWhitespace(text, 0);
            object? value = ReadValue(text, ref i, 0, build: true);
            i = SkipWhitespace(text, i);
            if (i != text.Length)
                throw Malformed(text, i, "more text follows the value");
            return value;
        }

        /// <summary>
        /// Where the value that begins at <paramref name="start"/> ends: the index just past it, read by the
        /// full grammar without building anything. False when no well-formed value begins there.
        /// </summary>
        public static bool TrySkipValue(string text, int start, out int end)
        {
            end = -1;
            if (text == null || start < 0 || start >= text.Length)
                return false;
            try
            {
                int i = start;
                ReadValue(text, ref i, 0, build: false);
                end = i;
                return true;
            }
            catch (FormatException)
            {
                return false;
            }
        }

        /// <summary>
        /// The string literal that begins at <paramref name="start"/> (its opening quote), decoded, and the
        /// index just past its closing quote. False when no well-formed string begins there.
        /// </summary>
        public static bool TryReadString(string text, int start, out string value, out int end)
        {
            value = "";
            end = -1;
            if (text == null || start < 0 || start >= text.Length || text[start] != '"')
                return false;
            try
            {
                int i = start;
                value = ReadString(text, ref i, build: true)!;
                end = i;
                return true;
            }
            catch (FormatException)
            {
                return false;
            }
        }

        /// <summary>The index of the first character at or after <paramref name="i"/> that is not white space.</summary>
        public static int SkipWhitespace(string text, int i)
        {
            while (i < text.Length && char.IsWhiteSpace(text[i]))
                i++;
            return i;
        }

        /// <summary>The member <paramref name="name"/> of <paramref name="value"/> when that is an object holding it, else null.</summary>
        public static object? Member(object? value, string name)
        {
            return value is Dictionary<string, object?> members && members.TryGetValue(name, out object? member) ? member : null;
        }

        /// <summary>The member <paramref name="name"/> when it is a string, else null.</summary>
        public static string? Text(object? value, string name)
        {
            return Member(value, name) as string;
        }

        /// <summary>The member <paramref name="name"/> when it is a whole number that fits an int, else null.</summary>
        public static int? Integer(object? value, string name)
        {
            if (Member(value, name) is double number && number >= int.MinValue && number <= int.MaxValue && Math.Floor(number) == number)
                return (int)number;
            return null;
        }

        /// <summary>The member <paramref name="name"/> when it is a number, whole or not, else null.</summary>
        public static double? Number(object? value, string name)
        {
            return Member(value, name) as double?;
        }

        /// <summary>The member <paramref name="name"/> when it is an array, else an empty list.</summary>
        public static IReadOnlyList<object?> Items(object? value, string name)
        {
            return Member(value, name) as List<object?> ?? (IReadOnlyList<object?>)Array.Empty<object?>();
        }

        // ===== The grammar, once. With build false nothing is allocated and null is returned. =====

        private static object? ReadValue(string text, ref int i, int depth, bool build)
        {
            if (i >= text.Length)
                throw Malformed(text, i, "a value was expected");

            char c = text[i];
            switch (c)
            {
                case '{':
                    return ReadObject(text, ref i, depth + 1, build);
                case '[':
                    return ReadArray(text, ref i, depth + 1, build);
                case '"':
                    return ReadString(text, ref i, build);
                case 't':
                    ReadLiteral(text, ref i, "true");
                    return build ? (object)true : null;
                case 'f':
                    ReadLiteral(text, ref i, "false");
                    return build ? (object)false : null;
                case 'n':
                    ReadLiteral(text, ref i, "null");
                    return null;
                default:
                    return ReadNumber(text, ref i, build);
            }
        }

        private static Dictionary<string, object?>? ReadObject(string text, ref int i, int depth, bool build)
        {
            if (depth > MaxDepth)
                throw Malformed(text, i, "it nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture));

            Dictionary<string, object?>? members = build ? new Dictionary<string, object?>(StringComparer.Ordinal) : null;
            i = SkipWhitespace(text, i + 1);
            if (i < text.Length && text[i] == '}')
            {
                i++;
                return members;
            }

            while (true)
            {
                if (i >= text.Length || text[i] != '"')
                    throw Malformed(text, i, "a member name was expected");
                string? name = ReadString(text, ref i, build);

                i = SkipWhitespace(text, i);
                if (i >= text.Length || text[i] != ':')
                    throw Malformed(text, i, "':' was expected");
                i = SkipWhitespace(text, i + 1);

                // A repeated name keeps its last value, as most readers do.
                object? value = ReadValue(text, ref i, depth, build);
                if (members != null)
                    members[name!] = value;

                i = SkipWhitespace(text, i);
                if (i >= text.Length)
                    throw Malformed(text, i, "the object is not closed");
                if (text[i] == '}')
                {
                    i++;
                    return members;
                }
                if (text[i] != ',')
                    throw Malformed(text, i, "',' or '}' was expected");
                i = SkipWhitespace(text, i + 1);
            }
        }

        private static List<object?>? ReadArray(string text, ref int i, int depth, bool build)
        {
            if (depth > MaxDepth)
                throw Malformed(text, i, "it nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture));

            List<object?>? items = build ? new List<object?>() : null;
            i = SkipWhitespace(text, i + 1);
            if (i < text.Length && text[i] == ']')
            {
                i++;
                return items;
            }

            while (true)
            {
                object? item = ReadValue(text, ref i, depth, build);
                if (items != null)
                    items.Add(item);
                i = SkipWhitespace(text, i);
                if (i >= text.Length)
                    throw Malformed(text, i, "the array is not closed");
                if (text[i] == ']')
                {
                    i++;
                    return items;
                }
                if (text[i] != ',')
                    throw Malformed(text, i, "',' or ']' was expected");
                i = SkipWhitespace(text, i + 1);
            }
        }

        private static string? ReadString(string text, ref int i, bool build)
        {
            int start = i;
            i++; // the opening quote
            StringBuilder? sb = build ? new StringBuilder() : null;
            while (i < text.Length)
            {
                char c = text[i];
                if (c == '"')
                {
                    i++;
                    return sb?.ToString();
                }

                if (c < ' ')
                    throw Malformed(text, i, "a string holds a raw control character");

                if (c != '\\')
                {
                    sb?.Append(c);
                    i++;
                    continue;
                }

                if (i + 1 >= text.Length)
                    break;
                char e = text[i + 1];
                switch (e)
                {
                    case '"': sb?.Append('"'); break;
                    case '\\': sb?.Append('\\'); break;
                    case '/': sb?.Append('/'); break;
                    case 'b': sb?.Append('\b'); break;
                    case 'f': sb?.Append('\f'); break;
                    case 'n': sb?.Append('\n'); break;
                    case 'r': sb?.Append('\r'); break;
                    case 't': sb?.Append('\t'); break;
                    case 'u':
                        if (i + 6 > text.Length || !Hex.TryDecode(text.Substring(i + 2, 4), out byte[] unit))
                            throw Malformed(text, i, "a \\u escape needs four hexadecimal digits");
                        sb?.Append((char)((unit[0] << 8) | unit[1]));
                        i += 4;
                        break;
                    default:
                        throw Malformed(text, i, "a string holds an escape JSON does not define");
                }

                i += 2;
            }

            throw Malformed(text, start, "a string is not closed");
        }

        private static void ReadLiteral(string text, ref int i, string literal)
        {
            if (i + literal.Length > text.Length || string.CompareOrdinal(text, i, literal, 0, literal.Length) != 0)
                throw Malformed(text, i, "an unknown word stands where a value was expected");
            i += literal.Length;
        }

        private static object? ReadNumber(string text, ref int i, bool build)
        {
            int start = i;
            if (i < text.Length && text[i] == '-')
                i++;

            if (i >= text.Length || !IsDigit(text[i]))
                throw Malformed(text, start, "a value was expected");
            if (text[i] == '0')
                i++;
            else
                while (i < text.Length && IsDigit(text[i])) i++;

            if (i < text.Length && text[i] == '.')
            {
                i++;
                if (i >= text.Length || !IsDigit(text[i]))
                    throw Malformed(text, i, "a number's fraction has no digit");
                while (i < text.Length && IsDigit(text[i])) i++;
            }

            if (i < text.Length && (text[i] == 'e' || text[i] == 'E'))
            {
                i++;
                if (i < text.Length && (text[i] == '+' || text[i] == '-'))
                    i++;
                if (i >= text.Length || !IsDigit(text[i]))
                    throw Malformed(text, i, "a number's exponent has no digit");
                while (i < text.Length && IsDigit(text[i])) i++;
            }

            if (!build)
                return null;

            // Too large for a double: the .NET Framework refuses it with an OverflowException, .NET makes it infinite.
            if (!double.TryParse(text.Substring(start, i - start), NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                || double.IsInfinity(number))
                throw Malformed(text, start, "a number is too large");
            return number;
        }

        private static bool IsDigit(char c)
        {
            return c >= '0' && c <= '9';
        }

        private static FormatException Malformed(string text, int at, string what)
        {
            return new FormatException("Not well-formed JSON at offset " + at.ToString(CultureInfo.InvariantCulture)
                + " of " + text.Length.ToString(CultureInfo.InvariantCulture) + ": " + what + ".");
        }
    }
}
