// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a thing in a draft is that plain text cannot hold.</summary>
    public enum DraftObjectKind
    {
        /// <summary>A picture in the line of text, embedded or linked.</summary>
        Picture,

        /// <summary>An Office object: a pasted worksheet, document or other OLE object.</summary>
        EmbeddedObject,

        Chart,

        /// <summary>Any other shape, in the line of text or beside it: SmartArt, a drawing canvas, an arrow, a text box.</summary>
        Drawing,

        /// <summary>A Word table, with whatever its cells hold.</summary>
        Table,

        /// <summary>An equation, as Insert &gt; Equation makes one.</summary>
        Equation,

        /// <summary>
        /// A link, or another of Word's fields, that runs over more than one line, holds another field or shows
        /// nothing. It counts only where an answer is compared with the draft line by line, because it is no part of a
        /// line.
        /// </summary>
        Link,
    }

    /// <summary>One object of a draft: where it stands in the document, and what it is.</summary>
    public sealed class DraftObject
    {
        private static readonly IReadOnlyDictionary<DraftObjectKind, int> Nothing = new Dictionary<DraftObjectKind, int>();

        /// <summary>An object over the document range <c>[start, end)</c>.</summary>
        public DraftObject(DraftObjectKind kind, int start, int end, string size = "")
            : this(0, kind, start, end, size, false, Nothing)
        {
        }

        private DraftObject(
            int number, DraftObjectKind kind, int start, int end, string size, bool floats, IReadOnlyDictionary<DraftObjectKind, int> inside)
        {
            if (start < 0 || end <= start)
            {
                throw new ArgumentOutOfRangeException(nameof(end), "An object covers at least one character.");
            }

            Number = number;
            Kind = kind;
            Start = start;
            End = end;
            Size = size;
            Floats = floats;
            Inside = inside;
        }

        /// <summary>
        /// A drawing, picture or text box that floats beside the text, anchored at <paramref name="anchor"/>. That
        /// position is its own: it shows no character, and the drawing goes when it goes.
        /// </summary>
        internal static DraftObject Beside(DraftObjectKind kind, int anchor, string size) =>
            new DraftObject(0, kind, anchor, anchor + 1, size, true, Nothing);

        /// <summary>1-based position among the draft's objects as it was read - the N of its token; 0 before <see cref="Arrange"/>.</summary>
        public int Number { get; }

        public DraftObjectKind Kind { get; }

        /// <summary>Its first document position.</summary>
        public int Start { get; }

        /// <summary>The document position just past it.</summary>
        public int End { get; }

        /// <summary>
        /// A shape's width and height, as <c>320x200</c>: what tells one picture from another when somebody put one in or took
        /// one out since the numbers were read. In pixels, because a saved mail has it in whole ones. Empty for a table or an
        /// equation, and when Word did not say.
        /// </summary>
        public string Size { get; }

        /// <summary>Whether it floats beside the text and so needs no line of its own.</summary>
        public bool Floats { get; }

        /// <summary>The pictures and other objects in a table's cells, by kind: they go where the table goes.</summary>
        public IReadOnlyDictionary<DraftObjectKind, int> Inside { get; }

        /// <summary>This object under the number it had before others were taken out of the draft.</summary>
        internal DraftObject WithNumber(int number) => new DraftObject(number, Kind, Start, End, Size, Floats, Inside);

        /// <summary>This object <paramref name="moved"/> positions further on.</summary>
        internal DraftObject MovedBy(int moved) => new DraftObject(Number, Kind, Start + moved, End + moved, Size, Floats, Inside);

        /// <summary>
        /// The objects in document order, numbered from 1, no two of them overlapping: a picture inside a table is part
        /// of that table, and one whose field reaches further than it does takes the field's span. The kind is the
        /// outermost thing's: a table's when there is one, else the first shape's.
        /// </summary>
        public static IReadOnlyList<DraftObject> Arrange(IEnumerable<DraftObject> found)
        {
            List<DraftObject> arranged = new List<DraftObject>();
            int counted = 0;
            foreach (DraftObject next in found.OrderBy(o => o.Start).ThenByDescending(o => o.End))
            {
                DraftObject? last = arranged.Count > 0 ? arranged[arranged.Count - 1] : null;
                if (last == null || next.Start >= last.End)
                {
                    arranged.Add(next.WithNumber(arranged.Count + 1));
                    counted = next.Start;
                    continue;
                }

                IReadOnlyDictionary<DraftObjectKind, int> inside = last.Inside;
                if (last.Kind == DraftObjectKind.Table && next.Kind != DraftObjectKind.Table && next.Start >= counted)
                {
                    // Once for a shape and the field it is in.
                    Dictionary<DraftObjectKind, int> more = inside.ToDictionary(i => i.Key, i => i.Value);
                    more[next.Kind] = (more.TryGetValue(next.Kind, out int had) ? had : 0) + 1;
                    inside = more;
                    counted = next.End;
                }

                DraftObjectKind kind = next.Kind == DraftObjectKind.Table ? DraftObjectKind.Table : last.Kind;
                arranged[arranged.Count - 1] = new DraftObject(
                    last.Number, kind, last.Start, Math.Max(last.End, next.End),
                    kind == DraftObjectKind.Table ? string.Empty : last.Size.Length > 0 ? last.Size : next.Size, false, inside);
            }

            return arranged;
        }

        /// <summary>
        /// The kinds of which <paramref name="after"/> holds fewer than <paramref name="before"/>, with how many are
        /// missing. Kind by kind, so that a table that came in cannot hide a picture that went. But what floats is a drawing
        /// while Word does not say what it is. In a draft that is opened unseen Word can refuse that at the first look and say it
        /// at a later one: such a one is still there.
        /// </summary>
        public static IReadOnlyDictionary<DraftObjectKind, int> Missing(
            IReadOnlyList<DraftObject> before, IReadOnlyList<DraftObject> after)
        {
            List<DraftObject> gone = before.ToList();
            List<DraftObject> left = after.ToList();
            void Pair(Func<DraftObject, DraftObject, bool> same) => gone = gone.Where(was =>
            {
                int at = left.FindIndex(now => same(was, now));
                if (at >= 0)
                {
                    left.RemoveAt(at);
                }

                return at < 0;
            }).ToList();

            // The surest pairs first, so that a picture in the text does not take the place of one that floats.
            Pair((was, now) => was.Kind == now.Kind && was.Floats == now.Floats);
            Pair((was, now) => was.Floats && now.Floats && (was.Kind == DraftObjectKind.Drawing || now.Kind == DraftObjectKind.Drawing));
            Pair((was, now) => was.Kind == now.Kind);
            return gone.GroupBy(o => o.Kind).ToDictionary(kind => kind.Key, kind => kind.Count());
        }

        /// <summary>"1 picture and 2 tables", for a sentence a person reads.</summary>
        public static string Describe(IReadOnlyDictionary<DraftObjectKind, int> counts)
        {
            List<string> parts = counts.OrderBy(c => c.Key).Select(c =>
                c.Value.ToString(CultureInfo.InvariantCulture) + " " + Noun(c.Key) + (c.Value == 1 ? string.Empty : "s")).ToList();
            return parts.Count < 2
                ? string.Concat(parts)
                : string.Join(", ", parts.Take(parts.Count - 1)) + " and " + parts[parts.Count - 1];
        }

        private static string Noun(DraftObjectKind kind)
        {
            switch (kind)
            {
                case DraftObjectKind.Picture: return "picture";
                case DraftObjectKind.EmbeddedObject: return "embedded object";
                case DraftObjectKind.Chart: return "chart";
                case DraftObjectKind.Table: return "table";
                case DraftObjectKind.Equation: return "equation";
                case DraftObjectKind.Link: return "link";
                default: return "drawing";
            }
        }
    }

    /// <summary>
    /// The tokens that stand in a text for what the text cannot hold: <c>[[picture:3]]</c>, <c>[[object:1]]</c>,
    /// <c>[[chart:2]]</c>, <c>[[drawing:4]]</c>, <c>[[equation:6]]</c>, <c>[[table:5]]</c>, <c>[[link:7]]</c>. A
    /// signature's RTF names its pictures the same way (<see cref="SignatureRtf"/>). Anything between the number and
    /// the closing brackets is a note for the reader.
    /// </summary>
    public static class ObjectTokens
    {
        internal const string PictureWord = "picture";

        /// <summary>The word of every kind a draft holds, as a pattern has them.</summary>
        internal const string Words = PictureWord + "|object|chart|drawing|equation|table|link";

        /// <summary>A token of any kind a draft holds.</summary>
        internal static readonly Regex Any = For(Words);

        /// <summary>An object named by itself, as an argument: a token, or only what stands in its brackets.</summary>
        private static readonly Regex Alone = new Regex(
            @"^\s*(\[\[)?(?<kind>" + Words + @"):(?<n>\d{1,9})(?<note>[^\]]*)(\]\])?\s*$",
            RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>
        /// The object of <paramref name="objects"/> that <paramref name="name"/> names - <c>table:2</c>, <c>[[table:2]]</c>
        /// or a whole token - or null. The kind has to be right (<see cref="IndexOf"/>), and a note has to be the one the token
        /// has now (<paramref name="noteOf"/>), so that a draft that changed since it was read does not lose the wrong one.
        /// <paramref name="byNumberAlone"/> says that the name had no note.
        /// </summary>
        internal static DraftObject? Find(
            string? name, IReadOnlyList<DraftObject> objects, Func<DraftObject, string> noteOf, out bool byNumberAlone)
        {
            byNumberAlone = false;
            Match match = Alone.Match(name ?? string.Empty);
            if (!match.Success)
            {
                return null;
            }

            int index = IndexOf(objects, match);
            DraftObject? found = index < 0 ? null : objects[index];
            string note = match.Groups["note"].Value.Trim();
            string whole = found == null ? string.Empty : noteOf(found).Trim();
            byNumberAlone = found != null && note.Length == 0;
            return found != null && (note.Length == 0 || IsNoteOf(note, whole)) ? found : null;
        }

        /// <summary>
        /// Where in <paramref name="objects"/> the one is that <paramref name="token"/>, a match of <see cref="Any"/>, names by its
        /// number and its kind; -1 when none is. One that floats is named by its size as well. Word gives the drawings of one
        /// paragraph another order when it saves them, and in a draft that is opened unseen it can refuse to say what one is: what an
        /// answer calls <c>[[drawing:1 80x40]]</c> can be <c>[[picture:2 80x40]]</c> to the next call.
        /// </summary>
        internal static int IndexOf(IReadOnlyList<DraftObject> objects, Match token)
        {
            if (!int.TryParse(token.Groups["n"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int number))
            {
                return -1;
            }

            List<int> all = Enumerable.Range(0, objects.Count).ToList();
            int at = all.FindIndex(i => objects[i].Number == number);
            if (at < 0)
            {
                return -1;
            }

            string word = token.Groups["kind"].Value;
            string size = token.Groups["note"].Value.Trim();
            bool CanBe(DraftObject found) => found.Floats
                && (word == WordFor(found.Kind) || word == WordFor(DraftObjectKind.Drawing) || found.Kind == DraftObjectKind.Drawing);
            if (CanBe(objects[at]) && (size.Length == 0 || objects[at].Size == size))
            {
                return at;
            }

            List<int> ofThatSize = objects[at].Floats && size.Length > 0
                ? all.FindAll(i => CanBe(objects[i]) && objects[i].Size == size)
                : new List<int>();
            return ofThatSize.Count == 1 ? ofThatSize[0] : word == WordFor(objects[at].Kind) ? at : -1;
        }

        /// <summary>A text with the tokens in it as they are without their numbers.</summary>
        internal static string Unnumbered(string text)
        {
            return Any.Replace(text, m => m.Value.Remove(m.Groups["n"].Index - m.Index, m.Groups["n"].Length));
        }

        /// <summary>The pattern of the tokens whose word is one of <paramref name="words"/>, separated by <c>|</c>.</summary>
        internal static Regex For(string words) => new Regex(
            @"\[\[(?<kind>" + words + @"):(?<n>\d+)(?<note>[^\]]*)\]\]", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>The longest table text a token carries in the draft's own text: all of it, as with any text there.</summary>
        internal const int WholeNote = int.MaxValue;

        /// <summary>The longest one in a list of what a draft holds, where it only has to tell one table from another.</summary>
        internal const int ShortNoteLimit = 200;

        private const string Shortened = " (and more)";

        /// <summary>
        /// The note the token of a table, an equation or a link carries: its text as Word gives it, a table's with <c>|</c> after a
        /// cell and <c>/</c> after a row, without the bracket that would end the token. (An empty cell reads as the end of a
        /// row.) No longer than <paramref name="limit"/>. Word writes a cell's end as <c>\r\a</c>, and in a mail with a
        /// content control in it as <c>\a</c> alone.
        /// </summary>
        public static string TableNote(string wordText, int limit = WholeNote)
        {
            string note = (wordText ?? string.Empty)
                .Replace("\r\a", "\a").Replace("\a\a", " / ").Replace("\a", " | ")
                .Replace('\r', ' ').Replace('\n', ' ').Replace('\v', ' ')
                .Replace(']', ')').Trim(' ', '/', '|');
            return note.Length == 0 ? string.Empty : " holding: " + TextCut.Start(note, limit, Shortened);
        }

        /// <summary>Whether <paramref name="note"/> is a table's note, whole or shortened, given the whole one.</summary>
        private static bool IsNoteOf(string note, string whole)
        {
            return note == whole || (note.EndsWith(Shortened, StringComparison.Ordinal)
                && whole.StartsWith(note.Substring(0, note.Length - Shortened.Length), StringComparison.Ordinal));
        }

        /// <summary>The token of object <paramref name="number"/>, with a note for the reader when there is one.</summary>
        public static string Write(DraftObjectKind kind, int number, string note = "") =>
            "[[" + WordFor(kind) + ":" + number.ToString(CultureInfo.InvariantCulture) + note + "]]";

        /// <summary>"1 picture and 2 tables", for the objects a list of tokens names.</summary>
        internal static string Describe(IReadOnlyList<string> tokens)
        {
            Dictionary<DraftObjectKind, int> counts = new Dictionary<DraftObjectKind, int>();
            foreach (DraftObjectKind kind in Enum.GetValues(typeof(DraftObjectKind)))
            {
                int count = tokens.Count(t => t.StartsWith("[[" + WordFor(kind) + ":", StringComparison.Ordinal));
                if (count > 0)
                {
                    counts[kind] = count;
                }
            }

            return DraftObject.Describe(counts);
        }

        /// <summary>What the tables among <paramref name="tokens"/> hold beside text, one entry a table: "2 pictures and 1 chart".</summary>
        internal static IReadOnlyList<string> InTables(IReadOnlyList<string> tokens) =>
            tokens.Select(t => HeldInTable.Match(t)).Where(m => m.Success).Select(m => m.Groups["in"].Value).ToList();

        private static readonly Regex HeldInTable = new Regex(
            @"^\[\[table:\d+ with (?<in>[^\]]+?)( holding: .*)?\]\]$", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        internal static string WordFor(DraftObjectKind kind)
        {
            switch (kind)
            {
                case DraftObjectKind.Picture: return PictureWord;
                case DraftObjectKind.EmbeddedObject: return "object";
                case DraftObjectKind.Chart: return "chart";
                case DraftObjectKind.Table: return "table";
                case DraftObjectKind.Equation: return "equation";
                case DraftObjectKind.Link: return "link";
                default: return "drawing";
            }
        }
    }
}
