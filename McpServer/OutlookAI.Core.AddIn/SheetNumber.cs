// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A number of an Excel cell, shown by the cell's number format: decimals, thousands, percent, the signs and words
    /// around it, dates and times. Written the same on every PC - 1,234.50 and 2026-12-28 - because the file does not say
    /// which country's Excel it was made with. A format this does not know shows the number itself.
    /// </summary>
    internal sealed class SheetNumber
    {
        internal static readonly SheetNumber General = new SheetNumber("", "", "", null, 0);

        private readonly string _before;
        private readonly string _number;
        private readonly string _after;
        private readonly SheetNumber? _negative;
        private readonly int _power;
        private readonly string _date = "";
        private readonly bool _elapsed;

        private SheetNumber(string before, string number, string after, SheetNumber? negative, int power)
        {
            _before = before;
            _number = number;
            _after = after;
            _negative = negative;
            _power = power;
        }

        private SheetNumber(string date, bool elapsed)
            : this("", "", "", null, 0)
        {
            _date = date;
            _elapsed = elapsed;
        }

        /// <summary>A format that Excel knows by its number alone.</summary>
        internal static SheetNumber BuiltIn(int id)
        {
            switch (id)
            {
                case 1: return Of("0");
                case 2: return Of("0.00");
                case 3: return Of("#,##0");
                case 4: return Of("#,##0.00");
                case 9: return Of("0%");
                case 10: return Of("0.00%");
                case 11: return Of("0.00E+00");
                case 18: case 20: case 32: return Of("hh:mm");
                case 19: case 21: case 33: return Of("hh:mm:ss");

                // The four behind 22 are a date in a Japanese or Korean Excel and a time in a Chinese one, which the file does not say.
                case 22: case 34: case 35: case 55: case 56: return Of("yyyy-mm-dd hh:mm");
                case 37: case 38: return Of("#,##0;(#,##0)");
                case 39: case 40: return Of("#,##0.00;(#,##0.00)");
                case 45: case 47: return Of("mm:ss");
                case 46: return Of("[h]:mm:ss");
                case 48: return Of("0.0E+0");
                default:
                    // 14 to 17 are dates everywhere, the others in East Asia.
                    return (id >= 14 && id <= 17) || (id >= 27 && id <= 36) || (id >= 50 && id <= 58) ? Of("yyyy-mm-dd") : General;
            }
        }

        /// <summary>A format as the file writes it: <c>#,##0.00;[Red]-#,##0.00</c>.</summary>
        internal static SheetNumber Of(string code)
        {
            string[] sections = Sections(code);

            // Which section is for which number is then said in them, and is not read here.
            if (sections.Any(HasCondition))
                return General;
            SheetNumber positive = Section(sections[0]);

            // The second is for what is below zero.
            if (positive._date.Length > 0 || positive._number.Length == 0 || sections.Length < 2)
                return positive;
            SheetNumber negative = Section(sections[1]);
            if (negative._number.Length == 0)
                return positive;
            if (negative._before.Trim() == positive._before.Trim() && negative._after.Trim() == positive._after.Trim())
            {
                // At most a colour says in Excel that it is below zero, and a text has none.
                negative = new SheetNumber("-" + negative._before, negative._number, negative._after, null, negative._power);
            }

            return new SheetNumber(positive._before, positive._number, positive._after, negative, positive._power);
        }

        /// <summary>The number of a cell, as text.</summary>
        /// <param name="from1904">Whether the file counts its days from 1904.</param>
        internal string Show(string value, bool from1904)
        {
            if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) || double.IsInfinity(number) || double.IsNaN(number))
                return value;
            if (_date.Length > 0)
                return Date(number, from1904) ?? Plain(number);
            if (_number.Length == 0)
                return Plain(number);

            SheetNumber format = number < 0 && _negative != null ? _negative : this;
            double size = Math.Abs(number) * Math.Pow(10, format._power);
            string sign = number < 0 && _negative == null ? "-" : "";
            return (sign + format._before + size.ToString(format._number, CultureInfo.InvariantCulture) + format._after).Trim();
        }

        /// <summary>Fifteen digits, as Excel has them: a sum that is 0.3 is stored as 0.30000000000000004.</summary>
        private static string Plain(double number)
        {
            return number.ToString("G15", CultureInfo.InvariantCulture);
        }

        private string? Date(double number, bool from1904)
        {
            if (_elapsed)
            {
                if (Math.Abs(number) > 1000000)
                    return null;
                double seconds = Math.Round(Math.Abs(number) * 86400);
                TimeSpan time = TimeSpan.FromSeconds(seconds);
                return (number < 0 ? "-" : "") + ((long)time.TotalHours).ToString(CultureInfo.InvariantCulture)
                    + time.ToString(@"\:mm\:ss", CultureInfo.InvariantCulture);
            }

            // Excel counts a 29 February 1900 that never was, day 60, so its days before that are one off from .NET's. Its first
            // day has the number 1, and the number 0 when it counts from 1904.
            double day = from1904 ? number + 1462 : number < 60 ? number + 1 : number;
            if (day < 0 || day >= 2958466 || (number < (from1904 ? 0 : 1) && _date.StartsWith("y", StringComparison.Ordinal)))
                return null;

            // .NET has no moment after the last second of the year 9999, which a file may have for "no end".
            var moment = new DateTime(DateTime.FromOADate(Math.Min(day, 2958465.99999)).AddMilliseconds(500).Ticks / TimeSpan.TicksPerSecond * TimeSpan.TicksPerSecond);
            string text = moment.ToString(_date, CultureInfo.InvariantCulture);
            return !from1904 && number >= 60 && number < 61 ? text.Replace("1900-02-28", "1900-02-29") : text;
        }

        private static bool HasCondition(string section)
        {
            return section.Contains("[<") || section.Contains("[>") || section.Contains("[=");
        }

        private static string[] Sections(string code)
        {
            var sections = new List<string>();
            int start = 0;
            bool quoted = false;
            for (int i = 0; i < code.Length; i++)
            {
                if (code[i] == '\\')
                    i++;
                else if (code[i] == '"')
                    quoted = !quoted;
                else if (code[i] == ';' && !quoted)
                {
                    sections.Add(code.Substring(start, i - start));
                    start = i + 1;
                }
            }

            sections.Add(code.Substring(start));
            return sections.ToArray();
        }

        private static SheetNumber Section(string code)
        {
            var before = new StringBuilder();
            var number = new StringBuilder();
            var after = new StringBuilder();
            var letters = new StringBuilder();
            bool elapsed = false;
            int power = 0;
            for (int i = 0; i < code.Length; i++)
            {
                char c = code[i];
                StringBuilder around = number.Length == 0 ? before : after;
                switch (c)
                {
                    case '"':
                        int close = code.IndexOf('"', i + 1);
                        close = close < 0 ? code.Length : close;
                        around.Append(code, i + 1, close - i - 1);
                        i = close;
                        break;
                    case '\\':
                        if (++i < code.Length)
                            around.Append(code[i]);
                        break;
                    case '_':
                        // As wide as the character behind it, or, with a star, filled up with it: room, not text.
                        i++;
                        around.Append(' ');
                        break;
                    case '*':
                        i++;
                        break;
                    case '[':
                        int end = code.IndexOf(']', i);
                        end = end < 0 ? code.Length : end;
                        string inside = code.Substring(i + 1, end - i - 1);
                        if (inside.StartsWith("$", StringComparison.Ordinal))
                            around.Append(inside.Substring(1).Split('-')[0]);
                        else if (inside.Length > 0 && inside.Trim('h', 'H', 'm', 'M', 's', 'S').Length == 0)
                            elapsed = true;
                        i = end;
                        break;
                    case '0':
                    case '#':
                    case '?':
                        // Room for a digit after the number has ended is a fraction or something else that is not read.
                        if (after.Length > 0)
                            return General;
                        number.Append(c == '?' ? '#' : c);
                        break;
                    case '.':
                        number.Append(c);
                        break;
                    case ',':
                        if (number.Length > 0)
                            number.Append(c);
                        break;
                    case '%':
                        power += 2;
                        around.Append(c);
                        break;
                    case 'E':
                        if (number.Length > 0 && i + 1 < code.Length && (code[i + 1] == '+' || code[i + 1] == '-'))
                        {
                            number.Append(c).Append(code[++i]);
                            break;
                        }

                        return General;
                    case 'G':
                    case '@':
                        // "General" and text.
                        return General;
                    default:
                        if ("yYdDhHmMsSaApP".IndexOf(c) >= 0)
                            letters.Append(char.ToLowerInvariant(c));
                        else if (letters.Length == 0)
                            around.Append(c);
                        break;
                }
            }

            string pattern = number.ToString();
            if (letters.Length > 0 || elapsed)
                return DateOf(letters.ToString(), elapsed);
            if (pattern.IndexOf('0') < 0 && pattern.IndexOf('#') < 0)
                return General;

            // A comma behind the last digit leaves out three of them; one between digits groups them.
            while (pattern.EndsWith(",", StringComparison.Ordinal))
            {
                power -= 3;
                pattern = pattern.Substring(0, pattern.Length - 1);
            }

            int point = pattern.IndexOf('.');
            string whole = point < 0 ? pattern : pattern.Substring(0, point);
            bool grouped = whole.IndexOf(',') >= 0;
            whole = whole.Replace(",", "").Replace("#", "");
            whole = whole.Length == 0 ? "0" : whole;
            whole = grouped ? "#," + (whole.Length < 3 ? "##0" : whole) : whole;
            return new SheetNumber(before.ToString(), whole + (point < 0 ? "" : pattern.Substring(point).Replace(",", "")), after.ToString(), null, power);
        }

        /// <summary>
        /// The date or time a format asks for, written year first. "m" is the month, or, beside hours or seconds, the
        /// minutes; which of its parts show is what counts, not their order.
        /// </summary>
        private static SheetNumber DateOf(string letters, bool elapsed)
        {
            if (elapsed)
                return new SheetNumber("elapsed", elapsed: true);
            bool time = letters.IndexOf('h') >= 0 || letters.IndexOf('s') >= 0;
            bool day = letters.IndexOf('y') >= 0 || letters.IndexOf('d') >= 0 || (!time && letters.IndexOf('m') >= 0);
            string clock = letters.IndexOf('h') < 0 ? "mm:ss" : letters.IndexOf('s') >= 0 ? "HH:mm:ss" : "HH:mm";
            if (!day && !time)
                return General;
            string date = letters.IndexOf('d') < 0 ? "yyyy-MM" : "yyyy-MM-dd";
            return new SheetNumber(day && time ? "yyyy-MM-dd " + clock : day ? date : clock, elapsed: false);
        }
    }
}
