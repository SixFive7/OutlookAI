using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A JSON text read into plain .NET values, for a document another program wrote whole: an object
    /// becomes a <see cref="Dictionary{TKey,TValue}"/> of string to value, an array a
    /// <see cref="List{T}"/>, a string a <see cref="string"/>, a number a <see cref="double"/>,
    /// <c>true</c> and <c>false</c> a <see cref="bool"/>, and <c>null</c> null.
    /// <para>
    /// <b>Why it exists beside <see cref="McpConfigEditor"/>'s scanner.</b> That one finds spans in a
    /// file it must rewrite byte for byte, and builds no values. RegisterAI's answers (Q246) are read,
    /// never written back, and they nest - a list of results, each with an entry before and after and a
    /// list of advice - so they are read into values instead. Framework-neutral for the same reason as
    /// the scanner: the add-in runs on .NET Framework 4.8, where there is no <c>System.Text.Json</c>, and
    /// the mail server on .NET 11, where there is no <c>JavaScriptSerializer</c>, and both read the same
    /// documents with this one class.
    /// </para>
    /// <para>
    /// Strict: one value, then only white space; a string holds no raw control character and only the
    /// escapes JSON defines; a <c>\u</c> escape takes exactly four hexadecimal digits, as the scanner's
    /// reader does (<see cref="Hex.TryDecode"/>). Anything else is a <see cref="FormatException"/>
    /// naming the offset. Nesting is bounded at <see cref="MaxDepth"/>, so no document can exhaust the
    /// stack. Pure: no I/O.
    /// </para>
    /// </summary>
    public static class JsonTree
    {
        /// <summary>The deepest nesting accepted, objects and arrays counted together.</summary>
        public const int MaxDepth = 64;

        /// <summary>Reads <paramref name="text"/> as exactly one JSON value.</summary>
        /// <exception cref="FormatException">The text is not one well-formed JSON value.</exception>
        public static object? Parse(string text)
        {
            if (text == null)
                throw new FormatException("There is no text to read.");

            int i = SkipWhitespace(text, 0);
            object? value = ReadValue(text, ref i, 0);
            i = SkipWhitespace(text, i);
            if (i != text.Length)
                throw Malformed(text, i, "more text follows the value");
            return value;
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

        /// <summary>The member <paramref name="name"/> when it is an array, else an empty list.</summary>
        public static IReadOnlyList<object?> Items(object? value, string name)
        {
            return Member(value, name) as List<object?> ?? (IReadOnlyList<object?>)Array.Empty<object?>();
        }

        private static object? ReadValue(string text, ref int i, int depth)
        {
            if (i >= text.Length)
                throw Malformed(text, i, "a value was expected");

            char c = text[i];
            switch (c)
            {
                case '{':
                    return ReadObject(text, ref i, depth + 1);
                case '[':
                    return ReadArray(text, ref i, depth + 1);
                case '"':
                    return ReadString(text, ref i);
                case 't':
                    ReadLiteral(text, ref i, "true");
                    return true;
                case 'f':
                    ReadLiteral(text, ref i, "false");
                    return false;
                case 'n':
                    ReadLiteral(text, ref i, "null");
                    return null;
                default:
                    return ReadNumber(text, ref i);
            }
        }

        private static Dictionary<string, object?> ReadObject(string text, ref int i, int depth)
        {
            if (depth > MaxDepth)
                throw Malformed(text, i, "it nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture));

            var members = new Dictionary<string, object?>(StringComparer.Ordinal);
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
                string name = ReadString(text, ref i);

                i = SkipWhitespace(text, i);
                if (i >= text.Length || text[i] != ':')
                    throw Malformed(text, i, "':' was expected");
                i = SkipWhitespace(text, i + 1);

                // A repeated name keeps its last value, as most readers do; RegisterAI writes none.
                members[name] = ReadValue(text, ref i, depth);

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

        private static List<object?> ReadArray(string text, ref int i, int depth)
        {
            if (depth > MaxDepth)
                throw Malformed(text, i, "it nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture));

            var items = new List<object?>();
            i = SkipWhitespace(text, i + 1);
            if (i < text.Length && text[i] == ']')
            {
                i++;
                return items;
            }

            while (true)
            {
                items.Add(ReadValue(text, ref i, depth));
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

        private static string ReadString(string text, ref int i)
        {
            int start = i;
            i++; // the opening quote
            var sb = new StringBuilder();
            while (i < text.Length)
            {
                char c = text[i];
                if (c == '"')
                {
                    i++;
                    return sb.ToString();
                }

                if (c < ' ')
                    throw Malformed(text, i, "a string holds a raw control character");

                if (c != '\\')
                {
                    sb.Append(c);
                    i++;
                    continue;
                }

                if (i + 1 >= text.Length)
                    break;
                char e = text[i + 1];
                switch (e)
                {
                    case '"': sb.Append('"'); break;
                    case '\\': sb.Append('\\'); break;
                    case '/': sb.Append('/'); break;
                    case 'b': sb.Append('\b'); break;
                    case 'f': sb.Append('\f'); break;
                    case 'n': sb.Append('\n'); break;
                    case 'r': sb.Append('\r'); break;
                    case 't': sb.Append('\t'); break;
                    case 'u':
                        if (i + 6 > text.Length || !Hex.TryDecode(text.Substring(i + 2, 4), out byte[] unit))
                            throw Malformed(text, i, "a \\u escape needs four hexadecimal digits");
                        sb.Append((char)((unit[0] << 8) | unit[1]));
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

        private static double ReadNumber(string text, ref int i)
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

            return double.Parse(text.Substring(start, i - start), NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        private static int SkipWhitespace(string text, int i)
        {
            while (i < text.Length && (text[i] == ' ' || text[i] == '\t' || text[i] == '\n' || text[i] == '\r'))
                i++;
            return i;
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
