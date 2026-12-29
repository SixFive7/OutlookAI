using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Puts an answer of the pane's AI in a draft by changing only what differs from it. A line the AI left as it was is not
    /// touched, and in one it changed only the changed words are, so that everything the AI is not shown stays too: colours,
    /// fonts, underlining, a paragraph's spacing. What the answer says of bold, italics, links and lists
    /// (<see cref="DraftMarkdown"/>) becomes Word's own. Late-bound, like <see cref="ComposeDocument"/>.
    /// </summary>
    internal static class DraftRewrite
    {
        /// <summary>
        /// Writes <paramref name="answer"/> in the place of <c>[start, end)</c>, in which <paramref name="objects"/> stand under
        /// the numbers its tokens have for them. The empty lines at both ends stay, because the AI is not shown them.
        /// <paramref name="draftEnd"/> is the first position that is not the draft's, and <paramref name="markAtEnd"/> says that
        /// what follows the region would otherwise share a paragraph with its last line: a signature. A region without any
        /// paragraph of its own takes the look of what follows it, and gets <paramref name="freshLook"/> instead, over the
        /// document positions it was written to. <paramref name="formatted"/> is told of every change the text does not show,
        /// and <paramref name="unchanged"/> says that the answer was the draft, and that nothing was written.
        /// </summary>
        public static DraftWritePlan Write(
            object document, int start, int end, int draftEnd, string answer, IReadOnlyList<DraftObject> objects, bool markAtEnd,
            Action<int, int>? freshLook, Action formatted, out bool unchanged)
        {
            int before = ComposeDocument.GetDocumentEnd(document);
            bool noParagraph = end == start && markAtEnd;
            Narrow(document, objects, ref start, ref end, out bool followedByAMark);
            DraftRegion? draft = DraftRegion.Read(document, start, end, objects);
            IReadOnlyList<DraftLine> own = draft?.Lines ?? AsText(document, start, end, objects);
            IReadOnlyList<DraftLine> lines = Read(answer, own);
            unchanged = AreTheSame(lines, own);
            if (unchanged)
            {
                return DraftWritePlan.Create(objects, start, end, FormattedText.Of(lines), '\r', string.Empty);
            }

            if (draft is { StartsInsideALine: true } && lines[0].List != DraftListKind.None && draft.Lines[0].List == DraftListKind.None)
            {
                // The rest of that line, which is not in the selection, is no item.
                lines = new[] { new DraftLine(Array.Empty<DraftRun>()) }.Concat(lines).ToList();
            }

            FormattedText now = draft != null ? FormattedText.Of(lines) : string.Join("\n", lines.Select(DraftMarkdown.WithoutFormat));
            DraftWritePlan plan = DraftWritePlan.Create(objects, start, end, now, '\r', string.Empty);
            int room = ComposeDocument.MakeRoomForText(document, ref objects, plan, plan.LacksRoomAbove);
            if (room > 0)
            {
                // Everything from the table on has moved by the empty paragraph that is above it now.
                end += room;
                draftEnd += room;
                draft = draft == null ? null : DraftRegion.Read(document, start, end, objects);
                plan = DraftWritePlan.Create(objects, start, end, now, '\r', string.Empty);
            }

            if (markAtEnd && !followedByAMark && plan.Gaps[plan.Gaps.Count - 1].Text.Length > 0)
            {
                plan = DraftWritePlan.Create(objects, start, end, now, '\r', "\r");
            }

            // Back to front, so that a stretch not yet written keeps its place.
            bool any = ComposeDocument.GetDocumentEnd(document) != before;
            bool ownMarkBehind = end < Math.Min(draftEnd, ComposeDocument.GetDocumentEnd(document) - 1)
                && ComposeDocument.IsParagraphMark(document, end);
            for (int i = plan.Gaps.Count - 1; i >= 0; i--)
            {
                if (draft != null)
                {
                    // Of a last stretch without a character, the line it is in says whether its paragraph is an item.
                    DraftLine? emptied = i == plan.Gaps.Count - 1 && plan.Gaps[i].Text.Length == 0
                        ? lines.LastOrDefault(l => l.Text.Length > 0) ?? lines[lines.Count - 1]
                        : null;
                    bool aboveATable = i < objects.Count && objects[i].Kind == DraftObjectKind.Table;
                    any |= new Stretch(document, draft, plan.Gaps[i], emptied, ownMarkBehind, aboveATable, formatted).Write(noParagraph ? freshLook : null);
                }
                else
                {
                    ComposeDocument.WriteGap(document, plan.Gaps[i]);
                    any = true;
                }
            }

            unchanged = !any;
            return plan;
        }

        /// <summary>Whether <paramref name="answer"/> is what <c>[start, end)</c> holds, so that there is nothing to write.</summary>
        public static bool Repeats(object document, int start, int end, string answer, IReadOnlyList<DraftObject> objects)
        {
            Narrow(document, objects, ref start, ref end, out _);
            IReadOnlyList<DraftLine> own = DraftRegion.Read(document, start, end, objects)?.Lines ?? AsText(document, start, end, objects);
            return AreTheSame(Read(answer, own), own);
        }

        private static IReadOnlyList<DraftLine> Read(string answer, IReadOnlyList<DraftLine> draft) =>
            DraftMarkdown.Read(WithoutEmptyEnds(answer.Replace("\r\n", "\n").Replace('\r', '\n')), draft);

        /// <summary>Whether two texts are the same to whoever reads them, the empty lines at both ends aside.</summary>
        private static bool AreTheSame(IReadOnlyList<DraftLine> lines, IReadOnlyList<DraftLine> others)
        {
            IEnumerable<string> Of(IReadOnlyList<DraftLine> all) => all.SkipWhile(l => IsEmpty(l.Text)).Reverse()
                .SkipWhile(l => IsEmpty(l.Text)).Select(l => (int)l.List + "." + l.Level + ":" + string.Concat(l.Runs.Select(OfRun)));
            string OfRun(DraftRun run) => (run.Bold ? "\u0001b" : "\u0001 ") + (run.Italic ? 'i' : ' ') + run.Link + "\u0002"
                + (run.IsObject && ObjectTokens.Any.Match(run.Text) is { Success: true } token
                    ? "\u0003" + token.Groups["kind"].Value + token.Groups["n"].Value
                    : string.Concat(run.Text.Select(DraftMarkdown.Plain)));
            return ReferenceEquals(lines, others) || Of(lines).SequenceEqual(Of(others));
        }

        /// <summary>The lines as they stand, for a draft whose format cannot be read: what an answer repeats of it stays as typed.</summary>
        private static List<DraftLine> AsText(object document, int start, int end, IReadOnlyList<DraftObject> objects) =>
            ComposeDocument.ReadWithTokens(document, start, end, objects).Split('\r', '\v', '\n')
                .Select(l => new DraftLine(new[] { DraftRun.Plain(l) })).ToList();

        private static readonly char[] LineEnds = { '\r', '\v', '\n' };

        /// <summary>
        /// Whether a line shows nothing. Outlook writes an empty line in a mail as one with a hard space in it, so one with
        /// nothing but spaces is empty too.
        /// </summary>
        private static bool IsEmpty(string text) => text.All(ShowsNothing);

        private static bool ShowsNothing(char c) => c == ' ' || c == '\u00A0' || LineEnds.Contains(c);

        /// <summary>The text without the empty lines at both ends; nothing when it shows nothing.</summary>
        internal static string WithoutEmptyEnds(string text)
        {
            if (IsEmpty(text))
            {
                return string.Empty;
            }

            int start = EmptyAtTheStart(text);
            return text.Substring(start, text.Length - start - EmptyAtTheEnd(text.Substring(start)));
        }

        /// <summary>How much of the text is empty lines at its start, each with the break behind it.</summary>
        private static int EmptyAtTheStart(string text)
        {
            int first = text.TakeWhile(ShowsNothing).Count();
            return first == 0 ? 0 : text.LastIndexOfAny(LineEnds, first - 1) + 1;
        }

        /// <summary>How much of the text is empty lines at its end, each with the break in front of it.</summary>
        private static int EmptyAtTheEnd(string text)
        {
            int last = text.Length;
            while (last > 0 && ShowsNothing(text[last - 1]))
            {
                last--;
            }

            int end = text.IndexOfAny(LineEnds, last);
            return end < 0 ? 0 : text.Length - end;
        }

        /// <summary>
        /// Leaves the empty lines at both ends out of the region, but never one in an object: they are not read and not
        /// written. The last one above a table stays in it, because without it no text could go above the table.
        /// </summary>
        internal static void Narrow(
            object document, IReadOnlyList<DraftObject> objects, ref int start, ref int end, out bool followedByAMark)
        {
            int first = objects.Count > 0 ? objects[0].Start : end;
            int last = objects.Count > 0 ? objects[objects.Count - 1].End : start;
            string head = ComposeDocument.RangeText(document, start, first);
            if (objects.Count == 0 && IsEmpty(head))
            {
                // Nothing there but empty lines: the text goes on the first, and the others stay below it.
                int mark = head.IndexOfAny(LineEnds);
                followedByAMark = mark >= 0;
                int firstEnds = start + (mark >= 0 ? mark : head.Length);
                end = IsEmpty(document, start, firstEnds) ? firstEnds : start;
                return;
            }

            int empty = EmptyAtTheStart(head);
            if (empty > 0 && empty == head.Length && objects[0].Kind == DraftObjectKind.Table)
            {
                empty = empty == 1 ? 0 : head.LastIndexOfAny(LineEnds, empty - 2) + 1;
            }

            // Text and positions need not run together, so what is left out is looked at where it stands.
            start = IsEmpty(document, start, start + empty) ? start + empty : start;
            int emptyEnd = EmptyAtTheEnd(ComposeDocument.RangeText(document, Math.Max(last, start), end));
            int narrowed = end - emptyEnd;
            bool cut = emptyEnd > 0 && narrowed >= Math.Max(last, start) && IsEmpty(document, narrowed, end);
            followedByAMark = cut;
            end = cut ? narrowed : end;
        }

        private static bool IsEmpty(object document, int start, int end) =>
            ComposeDocument.RangeText(document, start, end) is string text && text.Length == end - start && IsEmpty(text);

        /// <summary>One change of the document: what stands in <c>[Start, End)</c> becomes <c>Text</c>.</summary>
        private readonly struct Change
        {
            public Change(int start, int end, string text)
            {
                Start = start;
                End = end;
                Text = text;
            }

            public int Start { get; }

            public int End { get; }

            public string Text { get; }
        }

        /// <summary>A line of a stretch, by its characters' indexes: [From, To), and the break behind it, or -1 for the last.</summary>
        private sealed class Line
        {
            public Line(int from, int to, int mark, DraftLine? place)
            {
                From = from;
                To = to;
                Mark = mark;
                Place = place;
            }

            public int From { get; }

            public int To { get; }

            public int Mark { get; }

            /// <summary>The line it is of, for its place in a list; null when the text says nothing of it.</summary>
            public DraftLine? Place { get; }

            public DraftListKind List => Place?.List ?? DraftListKind.None;

            public int Level => Place?.Level ?? 0;

            /// <summary>Its words, each with how often it is there, to tell which line became which.</summary>
            public Dictionary<string, int> Words { get; } = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            public int WordCount { get; set; }

            public string Key { get; set; } = string.Empty;

            /// <summary>
            /// What it is worth that this line stays as it is: an empty one is worth something only where it costs no line with
            /// text, however many there are of it.
            /// </summary>
            public int Weight { get; set; } = 1;

            /// <summary>How well the paragraph of this line would do for <paramref name="other"/>.</summary>
            public int Suits(Line other) => List == other.List && Level == other.Level ? 3 : List == other.List ? 2 : List == DraftListKind.None ? 1 : 0;
        }

        /// <summary>One stretch between two objects: what it holds, what it is to hold, and the way from the one to the other.</summary>
        private sealed class Stretch
        {
            private const int NoField = -1;

            /// <summary>Above this many pairs of lines, they are paired in their order and not by their words.</summary>
            private const int MostLinePairs = 250_000;

            /// <summary>What one line with text weighs in empty ones: more than there can be of those (<see cref="DraftDiff"/>).</summary>
            private const int WeightOfText = 10_000;

            private readonly object _document;
            private readonly DraftRegion _draft;
            private readonly int _start;
            private readonly int _end;
            private readonly bool _ownMarkBehind;
            private readonly bool _aboveATable;
            private readonly Action _formatted;
            private readonly List<DraftRegion.At> _old;
            private readonly List<FormattedChar> _new;
            private readonly List<Line> _oldLines;
            private readonly List<Line> _newLines;

            /// <summary>For each new character the old one it is, or -1.</summary>
            private readonly int[] _kept;

            /// <summary>Whether a new character stands in a line that differs from the draft's.</summary>
            private readonly bool[] _changed;

            /// <summary>For a new character in a line of the draft that was changed, that line as the AI was shown it.</summary>
            private readonly DraftLine?[] _shown;

            /// <summary>Where each new character ends up in the document.</summary>
            private readonly int[] _positions;

            /// <summary>For each new line the old one it takes the place of, or -1.</summary>
            private readonly int[] _oldOf;

            private readonly int[] _lineStarts;

            /// <summary>The paragraph mark that goes in the place of the document's last one, which has to take over its look.</summary>
            private DraftRegion.At? _replacesTheLast;

            /// <param name="document">The document.</param>
            /// <param name="draft">What the region held.</param>
            /// <param name="gap">What this stretch of it is to hold.</param>
            /// <param name="emptied">The line it ends in, when it holds nothing any more that says so.</param>
            /// <param name="ownMarkBehind">Whether the region ends at a paragraph mark that is the draft's.</param>
            /// <param name="aboveATable">Whether a table follows: what is written where it starts goes into its first cell.</param>
            /// <param name="formatted">Told of every change the text does not show.</param>
            public Stretch(
                object document, DraftRegion draft, DraftGap gap, DraftLine? emptied, bool ownMarkBehind, bool aboveATable, Action formatted)
            {
                _document = document;
                _draft = draft;
                _start = gap.Start;
                _end = gap.End;
                _ownMarkBehind = ownMarkBehind && _end == draft.End;
                _aboveATable = aboveATable;
                _formatted = formatted;
                _old = draft.Chars.Where(c => c.Start >= _start && c.End <= _end && c.End > c.Start && c.Shown.Run?.IsObject != true).ToList();
                _new = gap.Content.Chars.ToList();
                _oldLines = LinesOf(
                    _old.Select(c => c.Shown).ToList(),
                    draft.Chars.FirstOrDefault(c => c.Start >= _end && c.End > c.Start).Shown.Line ?? draft.Lines[draft.Lines.Count - 1]);
                _newLines = LinesOf(_new, emptied);
                _kept = Enumerable.Repeat(-1, _new.Count).ToArray();
                _changed = new bool[_new.Count];
                _shown = new DraftLine?[_new.Count];
                _positions = new int[_new.Count];
                _oldOf = Enumerable.Repeat(-1, _newLines.Count).ToArray();
                _lineStarts = new int[_newLines.Count];
            }

            /// <summary>Writes it, and says whether there was anything to write.</summary>
            public bool Write(Action<int, int>? freshLook)
            {
                Pair();
                List<Change> changes = Changes();
                int written = Place();
                int before = ComposeDocument.GetDocumentEnd(_document);
                GiveTheLastItsLook();
                foreach (Change change in Enumerable.Reverse(changes))
                {
                    ComposeDocument.PutText(_document, change.Start, change.End, change.Text);
                }

                if (ComposeDocument.GetDocumentEnd(_document) - before != written - _end)
                {
                    // Every place below is counted from what was put in.
                    throw new DraftWriteException("Outlook made something else of the new text than what it was given");
                }

                freshLook?.Invoke(_start, written);
                bool any = changes.Count > 0;
                any |= SetToggles(run => run.Bold, line => line.HidesBold, range => (int)range.Bold, (range, on) => range.Bold = on);
                any |= SetToggles(run => run.Italic, line => line.HidesItalic, range => (int)range.Italic, (range, on) => range.Italic = on);
                any |= SetLists(written);
                any |= AddLinks();
                return any;
            }

            // -------------------------------------------------------------- which line became which

            /// <summary>
            /// Pairs the lines: the ones that stayed as they are, and between those the ones that say most of the same, so that
            /// a line written anew keeps its paragraph's look. What is left over on one side was taken out, or came in. Above a
            /// table the last line of both is none, but the place where the table starts: that stays, and new lines go above the
            /// paragraph mark in front of it.
            /// </summary>
            private void Pair()
            {
                int oldLine = 0;
                int newLine = 0;
                int fixedEnd = _aboveATable && IsNone(_oldLines) && IsNone(_newLines) ? 1 : 0;
                bool IsNone(List<Line> lines) => lines.Count > 1 && lines[lines.Count - 1] is Line last && last.From == last.To;
                foreach (DraftDiff.Change change in DraftDiff.Between(
                    _oldLines.Take(_oldLines.Count - fixedEnd).Select(l => l.Key).ToList(),
                    _newLines.Take(_newLines.Count - fixedEnd).Select(l => l.Key).ToList(),
                    i => _oldLines[i].Weight))
                {
                    KeepUntil(change.Old);
                    PairByWords(change);
                    oldLine = change.Old + change.OldCount;
                    newLine = change.New + change.NewCount;
                }

                KeepUntil(_oldLines.Count);

                void KeepUntil(int until)
                {
                    for (; oldLine < until; oldLine++, newLine++)
                    {
                        _oldOf[newLine] = oldLine;
                    }
                }
            }

            private void PairByWords(DraftDiff.Change change)
            {
                int rows = change.OldCount;
                int columns = change.NewCount;
                if ((long)rows * columns > MostLinePairs)
                {
                    for (int i = 0; i < Math.Min(rows, columns); i++)
                    {
                        _oldOf[change.New + i] = change.Old + i;
                    }

                    return;
                }

                // The pairs, in order, that are worth most together. Any two lines are worth something, so none is left over on
                // both sides of the same place.
                int[,] worth = new int[rows + 1, columns + 1];
                for (int i = rows - 1; i >= 0; i--)
                {
                    for (int j = columns - 1; j >= 0; j--)
                    {
                        worth[i, j] = Math.Max(
                            worth[i + 1, j + 1] + Alike(_oldLines[change.Old + i], _newLines[change.New + j]), Math.Max(worth[i + 1, j], worth[i, j + 1]));
                    }
                }

                for (int i = 0, j = 0; i < rows && j < columns;)
                {
                    if (worth[i, j] == worth[i + 1, j + 1] + Alike(_oldLines[change.Old + i], _newLines[change.New + j]))
                    {
                        _oldOf[change.New + j++] = change.Old + i++;
                    }
                    else if (worth[i, j] == worth[i + 1, j])
                    {
                        i++;
                    }
                    else
                    {
                        j++;
                    }
                }
            }

            /// <summary>What it is worth to make the one line of the other: the words they share count most.</summary>
            private static int Alike(Line old, Line now)
            {
                int place = old.List == now.List ? old.Level == now.Level ? 3 : 2 : 0;
                if (old.WordCount == 0 || now.WordCount == 0)
                {
                    return place + (old.WordCount == now.WordCount ? 10 : 1);
                }

                int shared = old.Words.Sum(w => now.Words.TryGetValue(w.Key, out int times) ? Math.Min(times, w.Value) : 0);
                return place + (shared * 5 >= old.WordCount + now.WordCount ? 1000 + (100 * shared) : 10);
            }

            // -------------------------------------------------------------- the text

            /// <summary>What to write where, first to last.</summary>
            private List<Change> Changes()
            {
                List<Change> changes = new List<Change>();
                int old = 0;
                for (int now = 0; now < _newLines.Count;)
                {
                    int next = now;
                    while (next < _newLines.Count && _oldOf[next] < 0)
                    {
                        next++;
                    }

                    int oldNext = next < _newLines.Count ? _oldOf[next] : _oldLines.Count;
                    if (oldNext > old)
                    {
                        TakeOut(old, oldNext - 1, changes);
                    }

                    if (next > now)
                    {
                        BringIn(now, next - 1, oldNext, changes);
                    }

                    if (next == _newLines.Count)
                    {
                        return changes;
                    }

                    Line line = _oldLines[oldNext];
                    if (line.Key == _newLines[next].Key)
                    {
                        Keep(line.From, _newLines[next].From, line.To - line.From);
                    }
                    else
                    {
                        CompareWords(line, EndOf(oldNext), _newLines[next], changes);
                    }

                    old = oldNext + 1;
                    now = next + 1;
                }

                if (old < _oldLines.Count)
                {
                    TakeOut(old, _oldLines.Count - 1, changes);
                }

                return changes;
            }

            private int StartOf(int oldLine) => oldLine == 0 ? _start : _old[_oldLines[oldLine - 1].Mark].End;

            private int EndOf(int oldLine) => _oldLines[oldLine].Mark < 0 ? _end : _old[_oldLines[oldLine].Mark].Start;

            /// <summary>
            /// Takes whole lines out in such a way that the line above keeps its own paragraph mark, which holds the paragraph's
            /// look: its alignment, spacing and place in a list.
            /// </summary>
            private void TakeOut(int first, int last, List<Change> changes)
            {
                DraftRegion.At? above = first > 0 ? _old[_oldLines[first - 1].Mark] : (DraftRegion.At?)null;
                int ends = Enumerable.Range(first, last - first + 1).Where(i => _oldLines[i].Mark >= 0 && !_old[_oldLines[i].Mark].IsSoftBreak)
                    .DefaultIfEmpty(-1).First();
                if (above is { IsSoftBreak: true } soft && ends >= 0)
                {
                    // The line above is one of several in its paragraph, whose mark is the first one below it.
                    changes.Add(new Change(soft.Start, _old[_oldLines[ends].Mark].Start, string.Empty));
                    if (ends < last)
                    {
                        TakeOut(ends + 1, last, changes);
                    }
                }
                else if (last < _oldLines.Count - 1)
                {
                    changes.Add(new Change(StartOf(first), _old[_oldLines[last].Mark].End, string.Empty));
                }
                else if (above is { IsSoftBreak: false } mark && _ownMarkBehind)
                {
                    changes.Add(new Change(mark.End, _end + 1, string.Empty));
                }
                else
                {
                    // The mark behind it is not the draft's, so the one above goes instead.
                    changes.Add(new Change(above?.Start ?? _start, _end, string.Empty));
                    _replacesTheLast = above is { IsSoftBreak: false } && _end == ComposeDocument.GetDocumentEnd(_document) - 1 ? above : null;
                }
            }

            /// <summary>
            /// The document's last mark never goes. The line that comes to stand before it keeps its own look all the same: the
            /// mark gets it first. Where Word refuses, the line has the look of the last paragraph, and its text is right.
            /// </summary>
            private void GiveTheLastItsLook()
            {
                if (_replacesTheLast is not DraftRegion.At mark)
                {
                    return;
                }

                object? look = null;
                try
                {
                    On(mark.Start, mark.End, range => look = range.ParagraphFormat);
                    On(_end, _end, range => range.ParagraphFormat = look);
                    _formatted();
                }
                catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                {
                }
                finally
                {
                    ComObjects.Release(look);
                }
            }

            /// <summary>
            /// Puts new lines in as paragraphs split off the line above them, or the one below where that suits them better: a
            /// new item is then one of the list it was added to.
            /// </summary>
            private void BringIn(int first, int last, int below, List<Change> changes)
            {
                int above = first > 0 ? _oldOf[first - 1] : -1;
                bool soft = above >= 0 && _oldLines[above].Mark >= 0 && _old[_oldLines[above].Mark].IsSoftBreak
                    && Enumerable.Range(first, last - first + 1).All(i => _newLines[i].List == DraftListKind.None);
                bool under = soft || (above >= 0
                    && (below >= _oldLines.Count || _oldLines[above].Suits(_newLines[first]) >= _oldLines[below].Suits(_newLines[last])));
                string between = soft ? "\v" : "\r";
                string text = string.Join(between, Enumerable.Range(first, last - first + 1).Select(i => TextOf(_newLines[i])));
                for (int i = first; i <= last; i++)
                {
                    Mark(_newLines[i], null);
                }

                changes.Add(under ? new Change(EndOf(above), EndOf(above), between + text) : new Change(StartOf(below), StartOf(below), text + "\r"));
            }

            private string TextOf(Line line) => string.Concat(_new.GetRange(line.From, line.To - line.From).Select(c => c.Char));

            private void Mark(Line line, DraftLine? shown)
            {
                for (int i = line.From; i < line.To; i++)
                {
                    _changed[i] = true;
                    _shown[i] = shown;
                }
            }

            /// <summary>Compares two lines by their words, so that only the changed ones are written.</summary>
            private void CompareWords(Line old, int oldEnd, Line now, List<Change> changes)
            {
                Mark(now, old.Place);
                List<Word> oldWords = WordsOf(
                    old, i => _old[i].Shown, i => _old[i].End - _old[i].Start > 1 ? _old[i].Start : NoField);
                List<Word> newWords = WordsOf(now, i => _new[i], _ => NoField);
                int oldWord = 0;
                int newWord = 0;
                foreach (DraftDiff.Change change in WholeFields(
                    Joined(DraftDiff.Between(oldWords.Select(w => w.Key).ToList(), newWords.Select(w => w.Key).ToList()), oldWords), oldWords))
                {
                    KeepWords(change.Old);
                    int start = change.Old < oldWords.Count ? _old[oldWords[change.Old].From].Start : oldEnd;
                    changes.Add(new Change(
                        start,
                        change.OldCount > 0 ? _old[oldWords[change.Old + change.OldCount - 1].To - 1].End : start,
                        change.NewCount == 0
                            ? string.Empty
                            : string.Concat(Enumerable.Range(
                                newWords[change.New].From, newWords[change.New + change.NewCount - 1].To - newWords[change.New].From).Select(i => _new[i].Char))));
                    oldWord = change.Old + change.OldCount;
                    newWord = change.New + change.NewCount;
                }

                KeepWords(oldWords.Count);

                void KeepWords(int until)
                {
                    for (; oldWord < until; oldWord++, newWord++)
                    {
                        Keep(oldWords[oldWord].From, newWords[newWord].From, oldWords[oldWord].To - oldWords[oldWord].From);
                    }
                }
            }

            private void Keep(int old, int now, int count)
            {
                for (int i = 0; i < count; i++)
                {
                    _kept[now + i] = old + i;
                }
            }

            /// <summary>Two changes with only spaces and signs between them are one: a sentence written anew is not stitched.</summary>
            private List<DraftDiff.Change> Joined(IReadOnlyList<DraftDiff.Change> changes, List<Word> oldWords)
            {
                List<DraftDiff.Change> joined = new List<DraftDiff.Change>();
                foreach (DraftDiff.Change change in changes)
                {
                    DraftDiff.Change? last = joined.Count > 0 ? joined[joined.Count - 1] : (DraftDiff.Change?)null;
                    int from = last == null ? 0 : last.Value.Old + last.Value.OldCount;
                    if (last != null && Enumerable.Range(from, change.Old - from).All(i =>
                        oldWords[i].To - oldWords[i].From == 1 && !char.IsLetterOrDigit(_old[oldWords[i].From].Shown.Char)))
                    {
                        joined[joined.Count - 1] = Between(last.Value, change);
                    }
                    else
                    {
                        joined.Add(change);
                    }
                }

                return joined;
            }

            private static DraftDiff.Change Between(DraftDiff.Change first, DraftDiff.Change last) => new DraftDiff.Change(
                first.Old, last.Old + last.OldCount - first.Old, first.New, last.New + last.NewCount - first.New);

            /// <summary>
            /// A field - a link to a file, a date - cannot be written in: one the answer changed a word of goes as a whole, and
            /// one it did not touch stays, whatever number of words it shows.
            /// </summary>
            private static List<DraftDiff.Change> WholeFields(List<DraftDiff.Change> changes, List<Word> oldWords)
            {
                bool Inside(int word) => word > 0 && word < oldWords.Count && oldWords[word].Field != NoField && oldWords[word].Field == oldWords[word - 1].Field;
                List<DraftDiff.Change> whole = new List<DraftDiff.Change>();
                foreach (DraftDiff.Change change in changes)
                {
                    int before = 0;
                    while (Inside(change.Old - before))
                    {
                        before++;
                    }

                    int behind = 0;
                    while (Inside(change.Old + change.OldCount + behind))
                    {
                        behind++;
                    }

                    DraftDiff.Change wide = new DraftDiff.Change(
                        change.Old - before, change.OldCount + before + behind, change.New - before, change.NewCount + before + behind);
                    if (whole.Count > 0 && whole[whole.Count - 1].Old + whole[whole.Count - 1].OldCount > wide.Old)
                    {
                        // Two changes in one field: what the first one took along up to its end is counted anew.
                        whole[whole.Count - 1] = Between(whole[whole.Count - 1], wide);
                    }
                    else
                    {
                        whole.Add(wide);
                    }
                }

                return whole;
            }

            /// <summary>Counts out where each new character comes to stand, and returns the stretch's new end.</summary>
            private int Place()
            {
                int at = _start;
                int line = 0;
                _lineStarts[0] = at;
                for (int i = 0; i < _new.Count; i++)
                {
                    if (_kept[i] < 0)
                    {
                        _positions[i] = at++;
                    }
                    else
                    {
                        DraftRegion.At old = _old[_kept[i]];
                        _positions[i] = at + (old.Position - old.Start);
                        bool endsHere = i + 1 >= _new.Count || _kept[i + 1] < 0 || _old[_kept[i + 1]].Start != old.Start;
                        at += endsHere ? old.End - old.Start : 0;
                    }

                    if (_new[i].IsMark)
                    {
                        _lineStarts[++line] = at;
                    }
                }

                return at;
            }

            /// <summary>The lines. <paramref name="atEnd"/> is the last one's when it is empty and so says nothing itself.</summary>
            private static List<Line> LinesOf(List<FormattedChar> chars, DraftLine? atEnd)
            {
                List<Line> lines = new List<Line>();
                int from = 0;
                for (int i = 0; i <= chars.Count; i++)
                {
                    if (i < chars.Count && !chars[i].IsMark)
                    {
                        continue;
                    }

                    Line line = new Line(from, i, i < chars.Count ? i : -1, i > from || i < chars.Count ? chars[from].Line : atEnd);
                    line.Key = KeyOf(line, chars);
                    line.Weight = Enumerable.Range(line.From, line.To - line.From).Any(n => !char.IsWhiteSpace(chars[n].Char)) ? WeightOfText : 1;
                    foreach (Word word in WordsOf(line, n => chars[n], _ => NoField))
                    {
                        if (char.IsLetterOrDigit(chars[word.From].Char))
                        {
                            string text = string.Concat(chars.GetRange(word.From, word.To - word.From).Select(c => c.Char));
                            line.Words[text] = (line.Words.TryGetValue(text, out int times) ? times : 0) + 1;
                            line.WordCount++;
                        }
                    }

                    lines.Add(line);
                    from = i + 1;
                }

                return lines;
            }

            /// <summary>What two lines have in common when nothing has to be done to the one.</summary>
            private static string KeyOf(Line line, List<FormattedChar> chars)
            {
                StringBuilder key = new StringBuilder().Append((int)line.List).Append('.').Append(line.Level).Append(':');
                DraftRun? last = null;
                for (int i = line.From; i < line.To; i++)
                {
                    DraftRun? run = chars[i].Run;
                    if (run != null && (last == null || !run.HasTheFormatOf(last)))
                    {
                        _ = key.Append('\u0001').Append(run.Bold ? 'b' : ' ').Append(run.Italic ? 'i' : ' ').Append(run.Link).Append('\u0002');
                        last = run;
                    }

                    _ = key.Append(DraftMarkdown.Plain(chars[i].Char));
                }

                return key.ToString();
            }

            /// <summary>A word of a line, by its characters' indexes, and the field it is in.</summary>
            private readonly struct Word
            {
                public Word(int from, int to, string key, int field)
                {
                    From = from;
                    To = to;
                    Key = key;
                    Field = field;
                }

                public int From { get; }

                public int To { get; }

                public string Key { get; }

                public int Field { get; }
            }

            /// <summary>
            /// The words, a sign or space being one, and so is a link to the web: it goes, or comes, as a whole.
            /// <paramref name="field"/> tells which field a character is the result of.
            /// </summary>
            private static List<Word> WordsOf(Line line, Func<int, FormattedChar> at, Func<int, int> field)
            {
                List<Word> words = new List<Word>();
                for (int i = line.From; i < line.To;)
                {
                    int end = i + 1;
                    string? link = at(i).Run?.Link;
                    bool word = char.IsLetterOrDigit(at(i).Char);
                    while (end < line.To && field(end) == field(i) && at(end).Run?.Link == link
                        && (link != null || (word && char.IsLetterOrDigit(at(end).Char)) || char.IsLowSurrogate(at(end).Char)))
                    {
                        end++;
                    }

                    string text = string.Concat(Enumerable.Range(i, end - i).Select(n => DraftMarkdown.Plain(at(n).Char)));
                    words.Add(new Word(i, end, link == null ? text : link + "\u0001" + text, field(i)));
                    i = end;
                }

                return words;
            }

            // -------------------------------------------------------------- its format

            /// <summary>
            /// Makes text bold or italic, or takes it away, where the answer says something else than the draft did. New text has
            /// what its surroundings have until it is told, and also where the line had format that the AI was not told of.
            /// </summary>
            private bool SetToggles(Func<DraftRun, bool> of, Func<DraftLine, bool> hides, Func<dynamic, int> read, Action<dynamic, int> set)
            {
                bool any = false;
                for (int i = 0; i < _new.Count;)
                {
                    bool? wanted = Wanted(i);
                    int end = i + 1;
                    while (end < _new.Count && wanted != null && Wanted(end) == wanted && _positions[end] == _positions[end - 1] + 1)
                    {
                        end++;
                    }

                    if (wanted is bool on)
                    {
                        int from = _positions[i];
                        int to = _positions[end - 1] + 1;
                        int value = DraftRegion.Toggle(_document, from, to, read);
                        if (on ? value == 0 || value == DraftRegion.Mixed : value != 0)
                        {
                            On(from, to, range => set(range, on ? 1 : 0));
                            _formatted();
                            any = true;
                        }
                    }

                    i = end;
                }

                return any;

                bool? Wanted(int i)
                {
                    DraftRun? run = _new[i].Run;
                    if (run == null || !_changed[i] || (_kept[i] >= 0 && of(_old[_kept[i]].Shown.Run!) == of(run))
                        || (!of(run) && _shown[i] != null && hides(_shown[i]!)))
                    {
                        return null;
                    }

                    return of(run);
                }
            }

            /// <summary>
            /// Gives each paragraph the place in a list its line has, where Word says that it has another. Only a line that came,
            /// went or changed its place can have done that. What stands behind a soft break is a part of the paragraph above it,
            /// an item's most often, and stays that until the answer makes it an item of its own.
            /// </summary>
            private bool SetLists(int written)
            {
                if (_newLines.Count == _oldLines.Count && Enumerable.Range(0, _newLines.Count).All(i =>
                    _oldOf[i] == i && (Wanted(i) == null || (_newLines[i].List == _oldLines[i].List && _newLines[i].Level == _oldLines[i].Level))))
                {
                    return false;
                }

                for (int i = 0; i < _newLines.Count; i++)
                {
                    if (_newLines[i].List == DraftListKind.None)
                    {
                        continue;
                    }

                    // An item is a paragraph; a line may have been one of several in it. What follows it there stays with it
                    // when it was an item's already.
                    MakeAParagraphMark(StartOfLine(i) - 1);
                    if (DraftRegion.PlaceInList(_document, _lineStarts[i]).Kind == DraftListKind.None)
                    {
                        MakeAParagraphMark(_newLines[i].Mark >= 0 ? _positions[_newLines[i].Mark] : written);
                    }
                }

                List<(int Position, DraftLine Wanted, int Line)> lines = new List<(int, DraftLine, int)>();
                for (int i = 0; i < _newLines.Count; i++)
                {
                    // Of a part of a line the AI was not told whether it is an item.
                    if (Wanted(i) is { } wanted && !(wanted.List == DraftListKind.None && _draft.IsPartOfALine)
                        && (wanted.List != DraftListKind.None || DraftRegion.StartsAParagraph(_document, StartOfLine(i))))
                    {
                        lines.Add((_lineStarts[i], wanted, i));
                    }
                }

                bool any = false;
                for (int i = 0; i < lines.Count;)
                {
                    int end = i + 1;
                    while (end < lines.Count && lines[end].Line == lines[end - 1].Line + 1 && lines[end].Wanted.List == lines[i].Wanted.List)
                    {
                        end++;
                    }

                    any |= SetKind(lines.GetRange(i, end - i));
                    foreach ((int position, DraftLine wanted, _) in lines.GetRange(i, end - i).Where(t => t.Wanted.List != DraftListKind.None))
                    {
                        any |= SetLevel(position, wanted.Level);
                    }

                    i = end;
                }

                return any;
            }

            /// <summary>
            /// The line whose place in a list a new one is to have, or null when the text says nothing of it. An empty paragraph
            /// that only keeps two objects apart, or a table from what stands above it, is no item.
            /// </summary>
            private DraftLine? Wanted(int line) => _newLines[line].Place
                ?? (_newLines[line].Mark >= 0 && StartOfLine(line) == _lineStarts[line] ? Unlisted : null);

            private static readonly DraftLine Unlisted = new DraftLine(Array.Empty<DraftRun>());

            /// <summary>Where a new line starts: a stretch behind an object goes on in the line that object stands in.</summary>
            private int StartOfLine(int line) => line > 0
                ? _lineStarts[line]
                : _draft.Chars.Where(c => c.Shown.IsMark && c.End <= _start).Select(c => c.End).DefaultIfEmpty(_draft.Start).Last();

            /// <summary>
            /// Word takes a bullet away when it is asked for one that is there, so it is asked only where there is none. And asked
            /// to make a bullet of one item of a numbered list, it makes the whole list bullets, so an item leaves its list first.
            /// </summary>
            private bool SetKind(List<(int Position, DraftLine Wanted, int Line)> lines)
            {
                bool any = false;
                DraftListKind wanted = lines[0].Wanted.List;
                for (int i = 0; i < lines.Count;)
                {
                    int end = i;
                    bool ofAnother = false;
                    while (end < lines.Count && DraftRegion.PlaceInList(_document, lines[end].Position).Kind is DraftListKind kind && kind != wanted)
                    {
                        ofAnother |= kind != DraftListKind.None;
                        end++;
                    }

                    if (end == i)
                    {
                        i++;
                        continue;
                    }

                    OnList(lines[i].Position, lines[end - 1].Position + 1, format =>
                    {
                        if (ofAnother)
                        {
                            format.RemoveNumbers();
                        }

                        if (wanted == DraftListKind.Bulleted)
                        {
                            format.ApplyBulletDefault(WordTenListBehaviour);
                        }
                        else if (wanted == DraftListKind.Numbered)
                        {
                            format.ApplyNumberDefault(WordTenListBehaviour);
                        }
                    });
                    any = true;
                    i = end;
                }

                return any;
            }

            private const int WordTenListBehaviour = 2;

            private bool SetLevel(int position, int wanted)
            {
                int level = DraftRegion.PlaceInList(_document, position).Level;
                bool any = false;
                while (level != wanted)
                {
                    bool deeper = level < wanted;
                    OnList(position, position, format =>
                    {
                        if (deeper)
                        {
                            format.ListIndent();
                        }
                        else
                        {
                            format.ListOutdent();
                        }
                    });
                    any = true;
                    int now = DraftRegion.PlaceInList(_document, position).Level;
                    if (now == level || now < wanted != deeper)
                    {
                        // Word goes no further that way: nine levels are all it has.
                        break;
                    }

                    level = now;
                }

                return any;
            }

            private void MakeAParagraphMark(int position)
            {
                if (position >= 0 && ComposeDocument.RangeText(_document, position, position + 1) == "\v")
                {
                    On(position, position + 1, range => range.Text = "\r");
                }
            }

            /// <summary>Puts the addresses behind the new links, last first: each brings a code in that moves what follows it.</summary>
            private bool AddLinks()
            {
                bool any = false;
                for (int end = _new.Count; end > 0;)
                {
                    int from = end - 1;
                    string? link = _kept[from] < 0 ? _new[from].Run?.Link : null;
                    while (link != null && from > 0 && _kept[from - 1] < 0 && _new[from - 1].Run?.Link == link)
                    {
                        from--;
                    }

                    if (link != null)
                    {
                        On(_positions[from], _positions[end - 1] + 1, range =>
                        {
                            object? links = null;
                            object? added = null;
                            try
                            {
                                links = ((dynamic)_document).Hyperlinks;
                                added = ((dynamic)links!).Add(range, link);
                            }
                            finally
                            {
                                ComObjects.Release(added);
                                ComObjects.Release(links);
                            }
                        });
                        _formatted();
                        any = true;
                    }

                    end = from;
                }

                return any;
            }

            private void OnList(int start, int end, Action<dynamic> act) => On(start, end, range =>
            {
                object? format = null;
                try
                {
                    format = range.ListFormat;
                    act(format!);
                    _formatted();
                }
                finally
                {
                    ComObjects.Release(format);
                }
            });

            private void On(int start, int end, Action<dynamic> act)
            {
                object? range = null;
                try
                {
                    range = ((dynamic)_document).Range(start, end);
                    act(range!);
                }
                finally
                {
                    ComObjects.Release(range);
                }
            }
        }
    }
}
