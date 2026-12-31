// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Contacts
{
    /// <summary>
    /// The filter of <c>list_contacts</c>. Every word of it stands somewhere in the contact's listed fields, in any case and with
    /// or without accents. Words that hold only digits and what people put between them are one telephone number, together:
    /// its digits stand in the digits of one of the contact's numbers, whatever spaces and brackets either has. Without its
    /// leading zeros, so that a number given without a country code is found however it was written. A number may also be part of
    /// a name, such as a company called after its house number. Pure.
    /// </summary>
    internal sealed class ContactFilter
    {
        private const string BetweenDigits = "+()-./";

        private readonly List<Part> _parts;

        private ContactFilter(List<Part> parts)
        {
            _parts = parts;
        }

        /// <summary>The filter a text asks for; every contact fits an empty one.</summary>
        public static ContactFilter Of(string? text)
        {
            List<Part> parts = new List<Part>();
            bool inNumber = false;
            foreach (string word in (text ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
            {
                if (!word.Any(char.IsLetterOrDigit))
                {
                    // A dash between two names or two halves of a number says nothing by itself.
                    continue;
                }

                bool number = word.All(c => IsDigit(c) || BetweenDigits.IndexOf(c) >= 0);
                if (!number || !inNumber)
                {
                    parts.Add(new Part());
                }

                Part part = parts[parts.Count - 1];
                part.Words.Add(Fold(word));
                part.Digits = number ? part.Digits + Digits(word) : null;
                inNumber = number;
            }

            foreach (Part part in parts)
            {
                part.Digits = part.Digits?.TrimStart('0');
            }

            return new ContactFilter(parts);
        }

        /// <summary>Whether a contact fits.</summary>
        public bool Fits(ComContactRow row)
        {
            if (_parts.Count == 0)
            {
                return true;
            }

            ILookup<bool, string> values = row.Values.ToLookup(v => ContactFields.Find(v.Key)?.IsNumber == true, v => v.Value);
            List<string> numbers = values[true].Select(Digits).ToList();
            List<string> names = values[false].Select(Fold).ToList();
            List<string> texts = names.Concat(values[true].Select(Fold)).ToList();
            return _parts.All(part => part.Digits == null
                ? texts.Any(text => text.Contains(part.Words[0]))
                : (part.Digits.Length > 0 && numbers.Any(number => number.Contains(part.Digits)))
                    || part.Words.All(word => names.Any(name => name.Contains(word))));
        }

        /// <summary>The letters that are written with a plain one where their accent is left out, but are no letter with an accent to Unicode.</summary>
        private static readonly Dictionary<char, string> PlainLetters = new Dictionary<char, string>
        {
            ['\u00D8'] = "O", ['\u0141'] = "L", ['\u0110'] = "D", ['\u00DF'] = "SS", ['\u1E9E'] = "SS", ['\u00C6'] = "AE",
        };

        /// <summary>A text without case and accents.</summary>
        private static string Fold(string text)
        {
            string split;
            try
            {
                split = text.Normalize(NormalizationForm.FormD);
            }
            catch (ArgumentException)
            {
                // Half a character: Outlook cuts the texts of its table off.
                split = text;
            }

            StringBuilder folded = new StringBuilder(split.Length);
            foreach (char c in split)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                {
                    char upper = char.ToUpperInvariant(c);
                    folded.Append(PlainLetters.TryGetValue(upper, out string? plain) ? plain : upper.ToString());
                }
            }

            return folded.ToString();
        }

        private static string Digits(string text)
        {
            return new string(text.Where(IsDigit).ToArray());
        }

        private static bool IsDigit(char c)
        {
            return c >= '0' && c <= '9';
        }

        /// <summary>One word, or the words of one number.</summary>
        private sealed class Part
        {
            public List<string> Words { get; } = new List<string>();

            /// <summary>The number's digits; null for a word.</summary>
            public string? Digits { get; set; } = string.Empty;
        }
    }
}
