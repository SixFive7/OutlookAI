// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.Text
{
    /// <summary>
    /// How the text in an element looks, as far as it says whether a person can read it: its colour, the colour behind it, its size, its
    /// place and its font. What an element does not say itself it has from the one around it.
    /// </summary>
    internal readonly struct TextLook
    {
        /// <summary>A mail as Word starts it: text in the colour that always shows, on white, 11 points.</summary>
        internal static readonly TextLook OfAMail = new TextLook { Paper = Color.White, Points = 11 };

        /// <summary>Text of 8 pixels is 6 points and can be read; below this nobody reads it, or even sees that it is text.</summary>
        private const double SmallestPoints = 5;

        /// <summary>How much lighter one of two colours has to be than the other. Light grey on white has 1.6, white on white 1.</summary>
        private const double LeastContrast = 1.25;

        /// <summary>Null for the automatic colour, which Word makes light on a dark background.</summary>
        private Color? Ink { get; init; }

        private Color Paper { get; init; }

        internal double Points { get; init; }

        /// <summary>How far to the right its first line begins, in points: what the elements around each other give together.</summary>
        internal double Left { get; init; }

        /// <summary>Whether its font draws a sign for each letter, as Wingdings does.</summary>
        internal bool IsInSigns { get; init; }

        internal TextLook WithAutomaticInk() => this with { Ink = null };

        /// <param name="ink">One that is see-through counts as what it makes with the background.</param>
        internal TextLook WithInk(Color ink) => this with { Ink = Over(ink, Paper) };

        /// <param name="paper">One that is see-through counts as what it makes with the background there was.</param>
        internal TextLook On(Color paper) => this with { Paper = Over(paper, Paper) };

        internal TextLook OnThatOf(TextLook other) => this with { Paper = other.Paper };

        internal TextLook OfSize(double points) => this with { Points = points };

        /// <summary>Whether its text has the colour of what is behind it, or nearly.</summary>
        internal bool IsInvisible => Ink is Color ink && Contrast(ink, Paper) < LeastContrast;

        internal bool IsTooSmall => Points < SmallestPoints;

        /// <summary>Black or white: the one that shows on what is behind the text.</summary>
        internal string ReadableInk => Contrast(Color.Black, Paper) >= Contrast(Color.White, Paper) ? "black" : "white";

        internal string PaperCode => Code(Paper);

        internal string InkCode => Ink is Color ink ? Code(ink) : "windowtext";

        internal bool HasPaperOf(TextLook other) => Paper.ToArgb() == other.Paper.ToArgb();

        private static string Code(Color colour) => "#" + (colour.ToArgb() & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);

        private static Color Over(Color top, Color below)
        {
            return top.A == 255 ? top : Color.FromArgb(Mixed(top.R, below.R), Mixed(top.G, below.G), Mixed(top.B, below.B));

            int Mixed(int one, int other) => ((one * top.A) + (other * (255 - top.A))) / 255;
        }

        private static double Contrast(Color one, Color other)
        {
            double a = Light(one) + 0.05;
            double b = Light(other) + 0.05;
            return Math.Max(a, b) / Math.Min(a, b);
        }

        /// <summary>How light a colour is to the eye, from 0 to 1.</summary>
        private static double Light(Color colour)
        {
            return (0.2126 * Part(colour.R)) + (0.7152 * Part(colour.G)) + (0.0722 * Part(colour.B));

            static double Part(byte value)
            {
                double part = value / 255.0;
                return part <= 0.04045 ? part / 12.92 : Math.Pow((part + 0.055) / 1.055, 2.4);
            }
        }

        private static readonly Regex Rgb = new Regex(
            @"^rgba?\(\s*(?<r>[0-9.]+%?)[\s,]+(?<g>[0-9.]+%?)[\s,]+(?<b>[0-9.]+%?)\s*(?:[,/]\s*(?<a>[0-9.]+%?)\s*)?\)$", RegexOptions.CultureInvariant);

        private static readonly Regex Hex = new Regex(
            "^(?:#(?<short>[0-9a-f]{3,4})|#?(?<long>[0-9a-f]{6})|#(?<long>[0-9a-f]{8}))$", RegexOptions.CultureInvariant);

        /// <summary>A colour by its name, as #rgb or #rrggbb, or as rgb(), each also with how see-through it is.</summary>
        /// <param name="value">In lower case, without white space around it.</param>
        internal static bool TryColour(string value, out Color colour)
        {
            Match hex = Hex.Match(value);
            if (hex.Success)
            {
                string digits = hex.Groups["long"].Success ? hex.Groups["long"].Value : string.Concat(hex.Groups["short"].Value.Select(c => new string(c, 2)));
                int Two(int at) => int.Parse(digits.AsSpan(at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                colour = Color.FromArgb(digits.Length == 8 ? Two(6) : 255, Two(0), Two(2), Two(4));
                return true;
            }

            Match rgb = Rgb.Match(value);
            if (rgb.Success && TryPart(rgb.Groups["r"].Value, 1, out int r) && TryPart(rgb.Groups["g"].Value, 1, out int g)
                && TryPart(rgb.Groups["b"].Value, 1, out int b) && TryPart(rgb.Groups["a"].Success ? rgb.Groups["a"].Value : "1", 255, out int a))
            {
                colour = Color.FromArgb(a, r, g, b);
                return true;
            }

            // HTML writes grey both ways, .NET one way. A colour of Windows, such as "window", differs from PC to PC.
            colour = Color.FromName(value.Replace("grey", "gray", StringComparison.Ordinal));
            return colour.IsKnownColor && !colour.IsSystemColor && colour.A == 255;

            static bool TryPart(string text, double times, out int part)
            {
                bool percent = text.EndsWith('%');
                bool ok = double.TryParse(text.TrimEnd('%'), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out double number);
                part = (int)Math.Round(Math.Min(255, percent ? number * 2.55 : number * times));
                return ok;
            }
        }
    }
}
