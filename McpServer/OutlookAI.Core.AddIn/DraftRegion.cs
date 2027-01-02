// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A draft, or a part of one, as the pane's AI reads it: its lines in <see cref="DraftMarkdown"/>, with where each
    /// character of them stands in the document, so that an answer can be compared with it (<see cref="DraftRewrite"/>).
    /// </summary>
    internal sealed class DraftRegion
    {
        /// <summary>What Word answers for a stretch that is partly bold.</summary>
        internal const int Mixed = 9999999;

        /// <summary>wdListNoNumbering, wdListBullet, wdListSimpleNumbering and wdListPictureBullet.</summary>
        private const int NoList = 0;
        private const int Bullets = 2;
        private const int Numbers = 3;
        private const int PictureBullets = 6;

        /// <summary>wdListNumberStyleBullet and wdListNumberStylePictureBullet; every other is a number.</summary>
        private const int BulletStyle = 23;
        private const int PictureBulletStyle = 249;

        private static readonly Regex LinkCode = new Regex(
            @"^\s*HYPERLINK\s+""(?<to>(?:https?://|mailto:)[^""\s]+)""(?:\s*\\l\s+""(?<place>[^""]*)"")?", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase,
            TimeSpan.FromSeconds(5));

        private DraftRegion(
            int start, int end, bool startsInsideALine, bool endsInsideALine, bool isPartOfALine, IReadOnlyList<DraftLine> lines, IReadOnlyList<At> chars)
        {
            StartsInsideALine = startsInsideALine;
            EndsInsideALine = endsInsideALine;
            IsPartOfALine = isPartOfALine;
            Start = start;
            End = end;
            Lines = lines;
            Chars = chars;
        }

        /// <summary>One character of the lines and where it is in the document.</summary>
        internal readonly struct At
        {
            public At(FormattedChar shown, int position, int start, int end, bool isSoftBreak = false)
            {
                IsSoftBreak = isSoftBreak;
                Shown = shown;
                Position = position;
                Start = start;
                End = end;
            }

            public FormattedChar Shown { get; }

            /// <summary>The document position of the character itself.</summary>
            public int Position { get; }

            /// <summary>What goes when it goes: the character, or the whole field it is the result of.</summary>
            public int Start { get; }

            /// <summary>Just past it.</summary>
            public int End { get; }

            /// <summary>A line's end that is no paragraph's: Shift+Enter.</summary>
            public bool IsSoftBreak { get; }
        }

        public int Start { get; }

        public int End { get; }

        /// <summary>Whether text that is not in it stands before it on its first line, as with a selection.</summary>
        public bool StartsInsideALine { get; }

        /// <summary>Whether text that is not in it follows it on its last line.</summary>
        public bool EndsInsideALine { get; }

        /// <summary>Whether it is less than one whole line, whose place in a list is then not said.</summary>
        public bool IsPartOfALine { get; }

        /// <summary>The lines as the AI is shown them.</summary>
        public IReadOnlyList<DraftLine> Lines { get; }

        /// <summary>Every character of <see cref="Lines"/>, a line break behind each line that has one.</summary>
        public IReadOnlyList<At> Chars { get; }

        /// <summary>The text the AI reads.</summary>
        public string Markdown => DraftMarkdown.Write(Lines);

        private sealed class Glyph
        {
            public string Text = string.Empty;
            public int Start;
            public int End;
            public int[] Positions = new int[0];
            public string? Link;
            public bool IsObject;
            public bool IsMark;
            public bool IsSoftBreak;
        }

        /// <summary>
        /// Reads <c>[start, end)</c>, in which <paramref name="objects"/> stand, or answers null when Word's text and its
        /// positions do not run together there: the draft is then read and written without format, as text.
        /// </summary>
        public static DraftRegion? Read(object document, int start, int end, IReadOnlyList<DraftObject> objects)
        {
            List<Glyph> glyphs = new List<Glyph>();
            int at = start;
            foreach (DraftObject found in objects)
            {
                if (!ReadStretch(document, at, found.Start, glyphs))
                {
                    return null;
                }

                glyphs.Add(new Glyph
                {
                    Text = DraftWriteOptions.TokenOf(found, o => WordRange.RangeText(document, o.Start, o.End), ObjectTokens.WholeNote),
                    Start = found.Start,
                    End = found.End,
                    IsObject = true,
                });
                if (found.Kind == DraftObjectKind.Table)
                {
                    // What follows a table is a paragraph of its own.
                    glyphs.Add(new Glyph { Text = "\n", Start = found.End, End = found.End, IsMark = true });
                }

                at = found.End;
            }

            if (!ReadStretch(document, at, end, glyphs))
            {
                return null;
            }

            bool[] bold = new bool[end - start];
            bool[] italic = new bool[end - start];
            at = start;
            foreach (DraftObject? found in objects.Cast<DraftObject?>().Concat(new DraftObject?[] { null }))
            {
                int until = found?.Start ?? end;
                ReadToggle(document, at, until, range => (int)range.Bold, bold, start);
                ReadToggle(document, at, until, range => (int)range.Italic, italic, start);
                at = found?.End ?? end;
            }

            bool startsInside = start > 0 && IsText(document, start - 1);
            bool endsInside = IsText(document, end);
            bool partOfALine = (startsInside || endsInside) && !glyphs.Any(g => g.IsMark);
            List<DraftLine> lines = new List<DraftLine>();
            List<At> chars = new List<At>();
            for (int i = 0; i <= glyphs.Count;)
            {
                int mark = i;
                while (mark < glyphs.Count && !glyphs[mark].IsMark)
                {
                    mark++;
                }

                List<Glyph> line = glyphs.GetRange(i, mark - i);
                int lineStart = line.Count > 0 ? line[0].Start : mark < glyphs.Count ? glyphs[mark].Start : end;
                bool ofATable = line.Count > 0 && line[line.Count - 1].IsObject && mark < glyphs.Count && glyphs[mark].Start == glyphs[mark].End;

                // Each paragraph is asked for itself: what Word says of a list and plain text together is not relied on.
                bool ownParagraph = end > start && !partOfALine && !ofATable
                    && (i > 0 ? !glyphs[i - 1].IsSoftBreak : StartsAParagraph(document, lineStart));
                (DraftListKind kind, int level, int number) = ownParagraph ? PlaceInList(document, lineStart) : (DraftListKind.None, 0, 0);
                DraftLine shown = DraftMarkdown.Showable(new DraftLine(
                    line.SelectMany(g => RunsOf(g, n => bold[n - start], n => italic[n - start])), kind, level, number));
                lines.Add(shown);
                List<FormattedChar> formats = shown.Runs.SelectMany(r => r.Text.Select(c => new FormattedChar(c, r, shown))).ToList();
                int next = 0;
                foreach (Glyph glyph in line)
                {
                    for (int n = 0; n < glyph.Text.Length; n++)
                    {
                        chars.Add(new At(formats[next++], glyph.IsObject ? glyph.Start : glyph.Positions[n], glyph.Start, glyph.End));
                    }
                }

                if (mark < glyphs.Count)
                {
                    chars.Add(new At(
                        new FormattedChar('\n', null, shown), glyphs[mark].Start, glyphs[mark].Start, glyphs[mark].End, glyphs[mark].IsSoftBreak));
                }

                i = mark + 1;
            }

            return new DraftRegion(start, end, startsInside, endsInside, partOfALine, lines, chars);
        }

        private static IEnumerable<DraftRun> RunsOf(Glyph glyph, Func<int, bool> bold, Func<int, bool> italic)
        {
            if (glyph.IsObject)
            {
                yield return new DraftRun(glyph.Text, false, false, null, isObject: true);
                yield break;
            }

            for (int from = 0, end; from < glyph.Text.Length; from = end)
            {
                (bool Bold, bool Italic) format = (bold(glyph.Positions[from]), italic(glyph.Positions[from]));
                for (end = from + 1; end < glyph.Text.Length && (bold(glyph.Positions[end]), italic(glyph.Positions[end])) == format; end++)
                {
                }

                yield return new DraftRun(glyph.Text.Substring(from, end - from), format.Bold, format.Italic, glyph.Link);
            }
        }

        /// <summary>
        /// The place in a list of the paragraph at <paramref name="position"/>, as <see cref="DraftLine"/> has it: the kind,
        /// how deep, and an item's number.
        /// </summary>
        public static (DraftListKind Kind, int Level, int Number) PlaceInList(object document, int position)
        {
            return InListFormat(document, position, position, format =>
            {
                int type = (int)format.ListType;
                if (type == NoList)
                {
                    return (DraftListKind.None, 0, 0);
                }

                int level = (int)format.ListLevelNumber;
                bool bulleted = type == Bullets || type == PictureBullets || (type != Numbers && HasABullet((object)format, level));
                return (bulleted ? DraftListKind.Bulleted : DraftListKind.Numbered, Math.Max(0, level - 1), (int)format.ListValue);
            });
        }

        /// <summary>
        /// Whether the items of this level have a bullet. Word calls nearly every list one with levels
        /// (wdListOutlineNumbering), also the plain bullets of a mail and the ones it makes itself, so only the level
        /// says it.
        /// </summary>
        private static bool HasABullet(object format, int level)
        {
            object? template = null;
            object? levels = null;
            object? own = null;
            try
            {
                template = ((dynamic)format).ListTemplate;
                if (template == null)
                {
                    return false;
                }

                levels = ((dynamic)template).ListLevels;
                own = ((dynamic)levels!)[level];
                int style = (int)((dynamic)own!).NumberStyle;
                return style == BulletStyle || style == PictureBulletStyle;
            }
            finally
            {
                ComObjects.Release(own);
                ComObjects.Release(levels);
                ComObjects.Release(template);
            }
        }

        private static T InListFormat<T>(object document, int start, int end, Func<dynamic, T> read)
        {
            dynamic doc = document;
            object? range = null;
            object? format = null;
            try
            {
                range = doc.Range(start, end);
                format = ((dynamic)range!).ListFormat;
                return read(format!);
            }
            finally
            {
                ComObjects.Release(format);
                ComObjects.Release(range);
            }
        }

        /// <summary>Whether something that ends no line stands at <paramref name="position"/>.</summary>
        private static bool IsText(object document, int position) =>
            position < WordRange.GetDocumentEnd(document)
                && WordRange.RangeText(document, position, position + 1) is var text && (text.Length == 0 || !"\r\v\a".Contains(text[0]));

        /// <summary>Whether a paragraph starts at <paramref name="position"/>.</summary>
        public static bool StartsAParagraph(object document, int position) =>
            position == 0 || WordRange.RangeText(document, position - 1, position) is { Length: > 0 } before
                && (before[before.Length - 1] == '\r' || before[before.Length - 1] == '\a');

        /// <summary>
        /// The characters of a stretch without objects. A field - a link, most often - is one glyph that shows its result: its
        /// code is nothing the AI should write in. False when the text does not have one character for each position.
        /// </summary>
        private static bool ReadStretch(object document, int start, int end, List<Glyph> glyphs)
        {
            if (end <= start)
            {
                return true;
            }

            string text = WordRange.TextWithCodes(document, start, end);
            if (text.IndexOf(FieldStart) < 0)
            {
                return AddCharacters(text, start, end, glyphs);
            }

            // Asked for the codes, Word leaves the results out of the text, so a field is read by its own two ranges.
            int at = start;
            foreach ((int from, string code, string result, int resultStart, int to) in FieldsIn(document, start, end))
            {
                if (to <= at)
                {
                    // It stands in the field before it.
                    continue;
                }

                if (from < at || to > end || !IsWordsOfALine(result, resultStart, to)
                    || !AddCharacters(WordRange.TextWithCodes(document, at, from), at, from, glyphs))
                {
                    return false;
                }

                Match link = LinkCode.Match(code);
                glyphs.Add(new Glyph
                {
                    Text = result,
                    Start = from,
                    End = to,
                    Positions = Enumerable.Range(resultStart, result.Length).ToArray(),
                    Link = !link.Success ? null
                        : link.Groups["to"].Value + (link.Groups["place"].Success ? "#" + link.Groups["place"].Value : string.Empty),
                });
                at = to;
            }

            return AddCharacters(WordRange.TextWithCodes(document, at, end), at, end, glyphs);
        }

        private const char FieldStart = '\u0013';

        /// <summary>A field over more than one line, and one with another in what it shows.</summary>
        private static readonly char[] NoWordOfALine = { '\r', '\v', '\a', FieldStart, '\u0014', '\u0015' };

        /// <summary>
        /// Whether the field that ends at <paramref name="to"/> and shows <paramref name="result"/> can be read as words of a line.
        /// </summary>
        private static bool IsWordsOfALine(string result, int resultStart, int to) =>
            result.Length > 0 && result.Length == to - 1 - resultStart && result.IndexOfAny(NoWordOfALine) < 0;

        /// <summary>
        /// The fields inside <c>[start, end)</c> that cannot be read as words of a line, first to last: a link over two
        /// paragraphs, one without a word, a table of contents. Each stays as it is, as an object.
        /// </summary>
        public static IReadOnlyList<(int Start, int End)> FieldsThatAreNoPartOfALine(object document, int start, int end) =>
            FieldsIn(document, start, end)
                .Where(f => f.From >= start && f.To <= end && !IsWordsOfALine(f.Result, f.ResultStart, f.To)).Select(f => (f.From, f.To)).ToList();

        private static bool AddCharacters(string text, int start, int end, List<Glyph> glyphs)
        {
            if (text.Length != end - start || text.IndexOf(FieldStart) >= 0)
            {
                return false;
            }

            for (int i = 0; i < text.Length; i++)
            {
                bool mark = text[i] == '\r' || text[i] == '\v';
                glyphs.Add(new Glyph
                {
                    Text = mark ? "\n" : text[i].ToString(),
                    Start = start + i,
                    End = start + i + 1,
                    Positions = new[] { start + i },
                    IsMark = mark,
                    IsSoftBreak = text[i] == '\v',
                });
            }

            return true;
        }

        /// <summary>
        /// The fields that start in <c>[start, end)</c>, first to last, each with its code, its result and where that starts.
        /// The field itself has a mark before the code, one between the two and one at its end.
        /// </summary>
        private static List<(int From, string Code, string Result, int ResultStart, int To)> FieldsIn(object document, int start, int end)
        {
            List<(int From, string Code, string Result, int ResultStart, int To)> found =
                new List<(int From, string Code, string Result, int ResultStart, int To)>();
            object? range = null;
            object? fields = null;
            try
            {
                range = ((dynamic)document).Range(start, end);
                fields = ((dynamic)range!).Fields;
                int count = (int)((dynamic)fields!).Count;
                for (int i = 1; i <= count; i++)
                {
                    object? field = null;
                    object? code = null;
                    object? result = null;
                    try
                    {
                        field = ((dynamic)fields)[i];
                        code = ((dynamic)field!).Code;
                        result = ((dynamic)field).Result;
                        int resultStart = (int)((dynamic)result!).Start;
                        int resultEnd = (int)((dynamic)result).End;
                        found.Add((
                            (int)((dynamic)code!).Start - 1, (string?)((dynamic)code).Text ?? string.Empty,
                            WordRange.TextWithCodes(document, resultStart, resultEnd), resultStart, resultEnd + 1));
                    }
                    finally
                    {
                        ComObjects.Release(result);
                        ComObjects.Release(code);
                        ComObjects.Release(field);
                    }
                }
            }
            finally
            {
                ComObjects.Release(fields);
                ComObjects.Release(range);
            }

            return found.OrderBy(f => f.From).ToList();
        }

        /// <summary>Which positions are bold, or italic: Word answers for a stretch at a time, and a mixed one is halved.</summary>
        private static void ReadToggle(object document, int start, int end, Func<dynamic, int> of, bool[] into, int first)
        {
            if (end <= start)
            {
                return;
            }

            int value = Toggle(document, start, end, of);
            if (value == Mixed && end - start > 1)
            {
                int middle = start + ((end - start) / 2);
                ReadToggle(document, start, middle, of, into, first);
                ReadToggle(document, middle, end, of, into, first);
            }
            else if (value != 0 && value != Mixed)
            {
                for (int i = start; i < end; i++)
                {
                    into[i - first] = true;
                }
            }
        }

        /// <summary>0 when nothing of the stretch has the format.</summary>
        public static int Toggle(object document, int start, int end, Func<dynamic, int> of)
        {
            dynamic doc = document;
            object? range = null;
            try
            {
                range = doc.Range(start, end);
                return of(range!);
            }
            finally
            {
                ComObjects.Release(range);
            }
        }

        /// <summary>The text of <c>[start, end)</c> with a token for each of <paramref name="objects"/>.</summary>
        internal static string ReadWithTokens(object document, int start, int end, IReadOnlyList<DraftObject> objects)
        {
            StringBuilder text = new StringBuilder();
            int at = start;
            foreach (DraftObject found in objects)
            {
                text.Append(WordRange.RangeText(document, at, found.Start));
                text.Append(DraftWriteOptions.TokenOf(found, o => WordRange.RangeText(document, o.Start, o.End), ObjectTokens.WholeNote));
                if (found.Kind == DraftObjectKind.Table)
                {
                    // What follows a table is a paragraph of its own.
                    text.Append('\r');
                }

                at = found.End;
            }

            // A table can run on past the end of the draft, into a signature in one of its cells.
            return at < end ? text.Append(WordRange.RangeText(document, at, end)).ToString() : text.ToString();
        }
    }
}
