// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One character of a new text, with the format it is to have. Without a run or a line nothing is asked for.</summary>
    internal readonly struct FormattedChar
    {
        public FormattedChar(char character, DraftRun? run, DraftLine? line)
        {
            Char = character;
            Run = run;
            Line = line;
        }

        public char Char { get; }

        /// <summary>The run whose format it has.</summary>
        public DraftRun? Run { get; }

        /// <summary>The line it stands in, whose place in a list that line's paragraph has.</summary>
        public DraftLine? Line { get; }

        public bool IsMark => Char == '\n' || Char == '\r' || Char == '\v';
    }

    /// <summary>
    /// A text that takes its format along when it is cut and joined (<see cref="DraftWritePlan"/>). One made of a plain
    /// string asks for no format.
    /// </summary>
    internal sealed class FormattedText
    {
        public static readonly FormattedText Empty = new FormattedText(new FormattedChar[0]);

        private readonly List<FormattedChar> _chars;

        private FormattedText(IEnumerable<FormattedChar> chars) => _chars = chars.ToList();

        public IReadOnlyList<FormattedChar> Chars => _chars;

        public int Length => Chars.Count;

        public static implicit operator FormattedText(string? text) =>
            new FormattedText((text ?? string.Empty).Select(c => new FormattedChar(c, null, null)));

        public static FormattedText operator +(FormattedText first, FormattedText second) =>
            new FormattedText(first.Chars.Concat(second.Chars));

        /// <summary>The lines under each other, each with a line break behind it that belongs to it, but the last.</summary>
        public static FormattedText Of(IReadOnlyList<DraftLine> lines)
        {
            List<FormattedChar> chars = new List<FormattedChar>();
            for (int i = 0; i < lines.Count; i++)
            {
                chars.AddRange(lines[i].Runs.SelectMany(r => r.Text.Select(c => new FormattedChar(c, r, lines[i]))));
                if (i < lines.Count - 1)
                {
                    chars.Add(new FormattedChar('\n', null, lines[i]));
                }
            }

            return new FormattedText(chars);
        }

        public FormattedText Substring(int start) => Substring(start, Length - start);

        public FormattedText Substring(int start, int length) => new FormattedText(_chars.GetRange(start, length));

        public bool StartsWith(char character) => Length > 0 && Chars[0].Char == character;

        public bool EndsWith(char character) => Length > 0 && Chars[Length - 1].Char == character;

        public FormattedText TrimStart(char character) => new FormattedText(Chars.SkipWhile(c => c.Char == character));

        public FormattedText TrimEnd(char character)
        {
            int length = Length;
            while (length > 0 && Chars[length - 1].Char == character)
            {
                length--;
            }

            return Substring(0, length);
        }

        public FormattedText Trim(char character) => TrimStart(character).TrimEnd(character);

        public FormattedText Replace(char character, char by) =>
            new FormattedText(Chars.Select(c => c.Char == character ? new FormattedChar(by, c.Run, c.Line) : c));

        public override string ToString() => string.Concat(Chars.Select(c => c.Char));
    }
}
