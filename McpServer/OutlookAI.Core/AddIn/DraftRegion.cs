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

        /// <summary>wdListNoNumbering, wdListBullet and wdListPictureBullet; every other is a number.</summary>
        private const int NoList = 0;
        private const int Bullets = 2;
        private const int PictureBullets = 6;

        private static readonly Regex LinkCode = new Regex(
            @"^\s*HYPERLINK\s+""(?<to>(?:https?://|mailto:)[^""\s]+)""(?:\s*\\l\s+""(?<place>[^""]*)"")?", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase,
            TimeSpan.FromSeconds(5));

        private DraftRegion(
            int start, int end, bool startsInsideALine, bool isPartOfALine, IReadOnlyList<DraftLine> lines, IReadOnlyList<At> chars)
        {
            StartsInsideALine = startsInsideALine;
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
                    Text = DraftWriteOptions.TokenOf(found, o => ComposeDocument.RangeText(document, o.Start, o.End), ObjectTokens.WholeNote),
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

            bool partOfALine = (startsInside || IsText(document, end)) && !glyphs.Any(g => g.IsMark);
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

            return new DraftRegion(start, end, startsInside, partOfALine, lines, chars);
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
            (int kind, int level, int value) = InListFormat(document, position, position, format =>
            {
                int type = (int)format.ListType;
                return type == NoList ? (NoList, 0, 0) : (type, (int)format.ListLevelNumber, (int)format.ListValue);
            });
            return kind == NoList
                ? (DraftListKind.None, 0, 0)
                : (kind == Bullets || kind == PictureBullets ? DraftListKind.Bulleted : DraftListKind.Numbered, Math.Max(0, level - 1), value);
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
            position < ComposeDocument.GetDocumentEnd(document)
                && ComposeDocument.RangeText(document, position, position + 1) is var text && (text.Length == 0 || !"\r\v\a".Contains(text[0]));

        /// <summary>Whether a paragraph starts at <paramref name="position"/>.</summary>
        public static bool StartsAParagraph(object document, int position) =>
            position == 0 || ComposeDocument.RangeText(document, position - 1, position) is { Length: > 0 } before
                && (before[before.Length - 1] == '\r' || before[before.Length - 1] == '\a');

        /// <summary>
        /// The characters of a stretch without objects. A field - a link, most often - is one glyph that shows its result: its
        /// text has a mark, its code, a mark, the result and a mark, and the code is nothing the AI should write in.
        /// </summary>
        private static bool ReadStretch(object document, int start, int end, List<Glyph> glyphs)
        {
            if (end <= start)
            {
                return true;
            }

            string text = TextWithCodes(document, start, end);
            if (text.Length != end - start)
            {
                return false;
            }

            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] != '\u0013')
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
                    continue;
                }

                int depth = 0;
                bool inCode = true;
                int from = i;
                StringBuilder code = new StringBuilder();
                StringBuilder result = new StringBuilder();
                List<int> positions = new List<int>();
                for (; i < text.Length; i++)
                {
                    if (text[i] == '\u0013')
                    {
                        depth++;
                    }
                    else if (text[i] == '\u0015' && --depth == 0)
                    {
                        break;
                    }
                    else if (text[i] == '\u0014' && depth == 1)
                    {
                        inCode = false;
                    }
                    else if (inCode)
                    {
                        _ = code.Append(text[i]);
                    }
                    else if (text[i] == '\r' || text[i] == '\v')
                    {
                        // A field over more than one paragraph is no word of a line.
                        return false;
                    }
                    else if (text[i] != '\u0014' && text[i] != '\u0015')
                    {
                        _ = result.Append(text[i]);
                        positions.Add(start + i);
                    }
                }

                if (i == text.Length || result.Length == 0)
                {
                    return false;
                }

                Match link = LinkCode.Match(code.ToString());
                glyphs.Add(new Glyph
                {
                    Text = result.ToString(),
                    Start = start + from,
                    End = start + i + 1,
                    Positions = positions.ToArray(),
                    Link = !link.Success ? null
                        : link.Groups["to"].Value + (link.Groups["place"].Success ? "#" + link.Groups["place"].Value : string.Empty),
                });
            }

            return true;
        }

        /// <summary>The text with the codes of its fields and what is hidden in it: one character for each position.</summary>
        private static string TextWithCodes(object document, int start, int end)
        {
            dynamic doc = document;
            object? range = null;
            object? retrieval = null;
            try
            {
                range = doc.Range(start, end);
                retrieval = ((dynamic)range!).TextRetrievalMode;
                ((dynamic)retrieval!).IncludeFieldCodes = true;
                ((dynamic)retrieval).IncludeHiddenText = true;
                return (string?)((dynamic)range).Text ?? string.Empty;
            }
            finally
            {
                ComObjects.Release(retrieval);
                ComObjects.Release(range);
            }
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
    }
}
