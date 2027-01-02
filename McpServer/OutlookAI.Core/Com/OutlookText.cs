// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The letters and digits of a draft's text as Outlook gives it for a plain-text or rich-text draft, for the read-back
    /// (<see cref="DraftReadBack"/>). Outlook writes things into such a text that nobody asked for: the address behind the
    /// words of a link, the number or bullet of a list, the place of a file or picture. And what Word shows with a letter
    /// of a symbol font, such as the smiley it makes of ":)", Outlook writes with other characters.
    /// <para>
    /// Each such addition is known here by its form, and each may be there or not. None is left out beforehand: what was
    /// asked can hold the same thing in its own words, and a text with a list and a table in it is compared as strictly as
    /// any other.
    /// </para>
    /// </summary>
    internal sealed class OutlookText
    {
        /// <summary>
        /// In this order: a link's address; <c>&lt;&lt; File: name &gt;&gt;</c>; a letter of a symbol font as Word gives
        /// it; and, at the start of a line, the mark of a list. Such a mark is letters and digits that end in a full stop
        /// or a bracket, or the lone "o" of a bullet, with a tab or spaces after it. A table's first cell has a tab after
        /// it too, and is not one. In a plain-text draft there is one space after it, and only a number, one letter or a
        /// Roman number counts there: "Dhr. " is a word.
        /// </summary>
        private static readonly Regex Additions = new Regex(
            DraftCharacters.LinkAddress + @"|<<[^<>\r\n\v]*>>|[\uF000-\uF0FF]|(?<=^|[\r\n\v])[ \t]*(?:"
                + @"(?:(?:\(?[0-9A-Z]{1,5}[.)]){1,4}|o)(?:\t| {2,})|(?:(?:\(?(?:[0-9]{1,5}|[A-Z]|[IVXLCDM]{1,5})[.)]){1,4}|o) )",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        /// <summary>
        /// Where each addition with a letter or digit in it starts in <see cref="Characters"/>, and where it ends.
        /// </summary>
        private readonly Dictionary<int, int> _additions;

        private OutlookText(string characters, Dictionary<int, int> additions)
        {
            Characters = characters;
            _additions = additions;
        }

        /// <summary>Every letter and digit, in upper case.</summary>
        internal string Characters { get; }

        /// <summary>The same without what Outlook may have written in by itself.</summary>
        internal string WithoutAdditions
        {
            get
            {
                StringBuilder kept = new StringBuilder(Characters.Length);
                int at = 0;
                foreach (KeyValuePair<int, int> addition in _additions.OrderBy(a => a.Key))
                {
                    kept.Append(Characters, at, addition.Key - at);
                    at = addition.Value;
                }

                return kept.Append(Characters, at, Characters.Length - at).ToString();
            }
        }

        /// <summary>Reads a text as Outlook gave it.</summary>
        internal static OutlookText Of(string? text)
        {
            string all = text ?? string.Empty;
            StringBuilder kept = new StringBuilder(all.Length);
            Dictionary<int, int> additions = new Dictionary<int, int>();
            int at = 0;
            foreach (Match addition in Additions.Matches(all))
            {
                Append(kept, all, at, addition.Index);
                at = addition.Index + addition.Length;
                int start = kept.Length;
                Append(kept, all, addition.Index, at);
                if (kept.Length > start)
                {
                    additions[start] = kept.Length;
                }
            }

            Append(kept, all, at, all.Length);
            return new OutlookText(kept.ToString(), additions);
        }

        /// <summary>
        /// The ways the same words may stand in another reading of the same draft: with what Outlook wrote in, and without.
        /// </summary>
        internal static IReadOnlyList<string> WordsOf(string? text)
        {
            OutlookText read = Of(text);
            return read._additions.Count == 0 ? new[] { read.Characters } : new[] { read.Characters, read.WithoutAdditions };
        }

        /// <summary>
        /// Every place where <paramref name="part"/> can end when it starts at <paramref name="from"/>, each addition
        /// either taken as a part of it or passed over; none when it does not stand there.
        /// </summary>
        internal IReadOnlyCollection<int> EndsOf(string part, int from)
        {
            HashSet<int> ends = new HashSet<int>();
            HashSet<(int At, int Done)> passed = new HashSet<(int, int)>();
            Stack<(int At, int Done)> open = new Stack<(int, int)>();
            open.Push((from, 0));
            while (open.Count > 0)
            {
                (int at, int done) = open.Pop();
                while (true)
                {
                    if (_additions.TryGetValue(at, out int past) && passed.Add((past, done)))
                    {
                        open.Push((past, done));
                    }

                    if (done == part.Length)
                    {
                        _ = ends.Add(at);
                        break;
                    }

                    if (at == Characters.Length || Characters[at] != part[done])
                    {
                        break;
                    }

                    at++;
                    done++;
                }
            }

            return ends;
        }

        /// <summary>Whether <paramref name="part"/> stands somewhere from <paramref name="from"/> on.</summary>
        internal bool Has(string part, int from)
        {
            for (int at = from; at <= Characters.Length; at++)
            {
                if (EndsOf(part, at).Count > 0)
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>Whether <paramref name="part"/> is what the text ends with.</summary>
        internal bool EndsWith(string part)
        {
            return new OutlookText(
                Reversed(Characters),
                _additions.ToDictionary(a => Characters.Length - a.Value, a => Characters.Length - a.Key)).EndsOf(Reversed(part), 0).Count > 0;
        }

        private static string Reversed(string text)
        {
            char[] characters = text.ToCharArray();
            Array.Reverse(characters);
            return new string(characters);
        }

        private static void Append(StringBuilder kept, string text, int from, int to)
        {
            for (int i = from; i < to; i++)
            {
                DraftCharacters.Append(kept, text[i]);
            }
        }
    }
}
