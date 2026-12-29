using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What one stretch of the draft between two objects is to hold.</summary>
    public sealed class DraftGap
    {
        internal DraftGap(int start, int end, FormattedText content)
        {
            Start = start;
            End = end;
            Content = content;
            Text = content.ToString();
        }

        /// <summary>The stretch's first document position.</summary>
        public int Start { get; }

        /// <summary>The document position just past it - the next object, or the end of the draft region.</summary>
        public int End { get; }

        /// <summary>The text it is to hold, paragraph marks (<c>\r</c>) and line breaks (<c>\v</c>) included.</summary>
        public string Text { get; }

        /// <summary>The same with the format it is to have.</summary>
        internal FormattedText Content { get; }
    }

    /// <summary>
    /// How a new text goes into a draft that holds objects: the draft region is cut at its objects, and only the text
    /// between them is rewritten, so no object is ever inside a range that is written or deleted. Pure.
    /// <para>
    /// The text says where an object stands with its token (<see cref="ObjectTokens"/>). An object the text does not
    /// name keeps its place, below the text that comes before it; a text that names none goes above the first object. An
    /// object named out of the draft's own order keeps its place too, and <see cref="OutOfOrder"/> says so: moving one
    /// inside Word is not built. A draft that holds none any more still has a plan, for the tokens the text may bring.
    /// </para>
    /// </summary>
    public sealed class DraftWritePlan
    {
        private DraftWritePlan(
            IReadOnlyList<DraftGap> gaps, int textGap, bool lacksRoomAbove, IReadOnlyList<int> notNamed,
            IReadOnlyList<int> outOfOrder, IReadOnlyList<string> unknownTokens)
        {
            Gaps = gaps;
            TextGap = textGap;
            LacksRoomAbove = lacksRoomAbove;
            NotNamed = notNamed;
            OutOfOrder = outOfOrder;
            UnknownTokens = unknownTokens;
        }

        /// <summary>The stretches of text, in document order: one before each object and one after the last.</summary>
        public IReadOnlyList<DraftGap> Gaps { get; }

        /// <summary>
        /// The index in <see cref="Gaps"/> of the first stretch text can go into: 0, or 1 when the region starts with a
        /// table, because a write at its start would then land in the table's first cell.
        /// </summary>
        public int TextGap { get; }

        /// <summary>The region starts with a table, and the text for the place above it is in the stretch below it.</summary>
        public bool LacksRoomAbove { get; }

        /// <summary>The numbers of the objects the text did not name. They stay.</summary>
        public IReadOnlyList<int> NotNamed { get; }

        /// <summary>
        /// The numbers of the objects that do not stand in the text where it has them: those it named out of the draft's order,
        /// and the table it wants something above when there is no place for that (<see cref="LacksRoomAbove"/>).
        /// </summary>
        public IReadOnlyList<int> OutOfOrder { get; }

        /// <summary>Tokens that name no object of this draft, or one a second time. They are left out of the text.</summary>
        public IReadOnlyList<string> UnknownTokens { get; }

        /// <summary>
        /// The plan for <paramref name="text"/> in the region <c>[regionStart, regionEnd)</c> - the draft, or what is
        /// selected in it - that holds <paramref name="objects"/>: arranged (<see cref="DraftObject.Arrange"/>), each under
        /// the number the text's tokens have for it. <paramref name="lineBreak"/> is what a line break of
        /// the text becomes, and <paramref name="tail"/> what follows the text at the region's end; both as the draft's
        /// layout has it (<see cref="DraftTextLayout"/>).
        /// </summary>
        public static DraftWritePlan Create(
            IReadOnlyList<DraftObject> objects, int regionStart, int regionEnd, string text, char lineBreak, string tail) =>
            Create(objects, regionStart, regionEnd, (FormattedText)(text ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n'), lineBreak, tail);

        /// <summary>As the other, for a text whose line breaks are <c>\n</c> and that has its format with it.</summary>
        internal static DraftWritePlan Create(
            IReadOnlyList<DraftObject> objects, int regionStart, int regionEnd, FormattedText text, char lineBreak, string tail)
        {
            if (objects.Count > 0 && (objects[0].Start < regionStart || objects[objects.Count - 1].End > regionEnd))
            {
                throw new ArgumentOutOfRangeException(nameof(regionEnd), "An object reaches out of the region.");
            }

            List<string> unknown = new List<string>();
            List<Match> tokens = new List<Match>();
            List<int> named = new List<int>();
            foreach (Match match in ObjectTokens.Any.Matches(text.ToString()))
            {
                int index = int.TryParse(match.Groups["n"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int number)
                    ? IndexOf(objects, number, match.Groups["kind"].Value)
                    : -1;
                if (index < 0 || named.Contains(index))
                {
                    unknown.Add(match.Value);
                    index = -1;
                }

                tokens.Add(match);
                named.Add(index);
            }

            HashSet<int> anchors = LongestRisingRun(named);
            FormattedText[] pieces = Enumerable.Repeat(FormattedText.Empty, objects.Count + 1).ToArray();
            int gap = 0;
            int at = 0;
            for (int i = 0; i < tokens.Count; i++)
            {
                pieces[gap] += text.Substring(at, tokens[i].Index - at);
                at = tokens[i].Index + tokens[i].Length;
                if (named[i] < 0 && (tokens[i].Index == 0 || text.Chars[tokens[i].Index - 1].Char == '\n')
                    && at < text.Length && text.Chars[at].Char == '\n')
                {
                    // It had a line to itself, and the line goes with it.
                    at++;
                }

                if (anchors.Contains(named[i]))
                {
                    gap = named[i] + 1;
                }
            }

            pieces[gap] += text.Substring(at);

            int textGap = objects.Count > 0 && objects[0].Kind == DraftObjectKind.Table && objects[0].Start == regionStart ? 1 : 0;
            bool lacksRoomAbove = false;
            if (textGap == 1)
            {
                FormattedText above = pieces[0].Trim('\n');
                lacksRoomAbove = above.Length > 0;
                pieces[1] = above.Length == 0 ? pieces[1] : above + "\n" + pieces[1].TrimStart('\n');
                pieces[0] = FormattedText.Empty;
            }

            for (int i = 0; i < objects.Count; i++)
            {
                if (objects[i].Floats && !anchors.Contains(i))
                {
                    // It stands beside the text and needs no line of its own: the break in front of what comes next goes below
                    // it. The one that ends a table's line stays with the table.
                    FormattedText above = pieces[i].TrimEnd('\n');
                    above = above.Length == 0 && pieces[i].Length > 0 && i > 0 && objects[i - 1].Kind == DraftObjectKind.Table
                        ? pieces[i].Substring(0, 1)
                        : above;
                    pieces[i + 1] = pieces[i].Substring(above.Length) + pieces[i + 1];
                    pieces[i] = above;
                }
            }

            List<DraftGap> gaps = new List<DraftGap>();
            for (int i = 0; i <= objects.Count; i++)
            {
                DraftObject? before = i > 0 ? objects[i - 1] : null;
                DraftObject? after = i < objects.Count ? objects[i] : null;
                int start = before?.End ?? regionStart;
                int end = after?.Start ?? regionEnd;
                bool placed = after != null && anchors.Contains(i);
                gaps.Add(new DraftGap(start, end, Lay(pieces[i], before, after, placed, end > start, lineBreak, tail)));
            }

            return new DraftWritePlan(
                gaps,
                textGap,
                lacksRoomAbove,
                Enumerable.Range(0, objects.Count).Where(i => !named.Contains(i)).Select(i => objects[i].Number).ToList(),
                Enumerable.Range(0, objects.Count)
                    .Where(i => (i == 0 && lacksRoomAbove) || (named.Contains(i) && !anchors.Contains(i))).Select(i => objects[i].Number).ToList(),
                unknown);
        }

        private static int IndexOf(IReadOnlyList<DraftObject> objects, int number, string word)
        {
            for (int i = 0; i < objects.Count; i++)
            {
                if (objects[i].Number == number)
                {
                    return ObjectTokens.WordFor(objects[i].Kind) == word ? i : -1;
                }
            }

            return -1;
        }

        /// <summary>One stretch's text with its marks: an object the text did not place gets a paragraph of its own.</summary>
        private static FormattedText Lay(
            FormattedText piece, DraftObject? before, DraftObject? after, bool placed, bool hadText, char lineBreak, string tail)
        {
            // A table ends its own line: the break that follows its token is that end, not an empty line.
            FormattedText text = before?.Kind == DraftObjectKind.Table && piece.StartsWith('\n')
                ? piece.Substring(1)
                : piece;
            if (after == null)
            {
                return text.TrimEnd('\n').Replace('\n', lineBreak) + tail;
            }

            if (placed && after.Kind != DraftObjectKind.Table)
            {
                // The text says where this one stands, on a line of its own or in the middle of one.
                return text.Replace('\n', lineBreak);
            }

            if (after.Floats)
            {
                return text.Replace('\n', lineBreak);
            }

            // Above a table stands a paragraph, and the last break before its token is that one's mark. A table right below
            // another has none, and gets none for a text that says nothing of the two.
            bool betweenTables = after.Kind == DraftObjectKind.Table && before?.Kind == DraftObjectKind.Table;
            if (placed && text.EndsWith('\n') && (betweenTables || text.Trim('\n').Length > 0))
            {
                return text.Substring(0, text.Length - 1).Replace('\n', lineBreak) + text.Substring(text.Length - 1).Replace('\n', '\r');
            }

            if (text.Trim('\n').Length == 0)
            {
                // Nothing to say here. Two objects stay apart, and a table keeps the paragraph above it.
                bool needsMark = betweenTables ? hadText : before != null || (after.Kind == DraftObjectKind.Table && hadText);
                return !needsMark ? FormattedText.Empty : placed && text.Length > 0 ? text.Substring(text.Length - 1).Replace('\n', '\r') : "\r";
            }

            return text.TrimEnd('\n').Replace('\n', lineBreak) + "\r";
        }

        /// <summary>
        /// The longest run of <paramref name="order"/> that rises, -1 left out: the objects that can stay where they are
        /// while the others would have to move.
        /// </summary>
        private static HashSet<int> LongestRisingRun(IReadOnlyList<int> order)
        {
            int[] length = new int[order.Count];
            int[] previous = new int[order.Count];
            int best = -1;
            for (int i = 0; i < order.Count; i++)
            {
                previous[i] = -1;
                if (order[i] < 0)
                {
                    continue;
                }

                length[i] = 1;
                for (int j = 0; j < i; j++)
                {
                    if (order[j] >= 0 && order[j] < order[i] && length[j] + 1 > length[i])
                    {
                        length[i] = length[j] + 1;
                        previous[i] = j;
                    }
                }

                if (best < 0 || length[i] > length[best])
                {
                    best = i;
                }
            }

            HashSet<int> run = new HashSet<int>();
            for (int i = best; i >= 0; i = previous[i])
            {
                run.Add(order[i]);
            }

            return run;
        }
    }
}
