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

        /// <summary>A chart.</summary>
        Chart,

        /// <summary>Any other shape Word keeps in the line of text: SmartArt, a drawing canvas, ink, a control.</summary>
        Drawing,

        /// <summary>A Word table, with whatever its cells hold.</summary>
        Table,
    }

    /// <summary>One object of a draft: where it stands in the document, and what it is.</summary>
    public sealed class DraftObject
    {
        /// <summary>An object over the document range <c>[start, end)</c>.</summary>
        public DraftObject(DraftObjectKind kind, int start, int end)
            : this(0, kind, start, end)
        {
        }

        private DraftObject(int number, DraftObjectKind kind, int start, int end)
        {
            if (start < 0 || end <= start)
            {
                throw new ArgumentOutOfRangeException(nameof(end), "An object covers at least one character.");
            }

            Number = number;
            Kind = kind;
            Start = start;
            End = end;
        }

        /// <summary>1-based position among the draft's objects - the N of its token; 0 before <see cref="Arrange"/>.</summary>
        public int Number { get; }

        /// <summary>What it is.</summary>
        public DraftObjectKind Kind { get; }

        /// <summary>Its first document position.</summary>
        public int Start { get; }

        /// <summary>The document position just past it.</summary>
        public int End { get; }

        /// <summary>
        /// The objects in document order, numbered from 1, no two of them overlapping: a picture inside a table is part
        /// of that table, and one whose field reaches further than it does takes the field's span. The kind is the
        /// outermost thing's: a table's when there is one, else the first shape's.
        /// </summary>
        public static IReadOnlyList<DraftObject> Arrange(IEnumerable<DraftObject> found)
        {
            List<DraftObject> arranged = new List<DraftObject>();
            foreach (DraftObject next in found.OrderBy(o => o.Start).ThenByDescending(o => o.End))
            {
                DraftObject? last = arranged.Count > 0 ? arranged[arranged.Count - 1] : null;
                if (last == null || next.Start >= last.End)
                {
                    arranged.Add(new DraftObject(arranged.Count + 1, next.Kind, next.Start, next.End));
                    continue;
                }

                DraftObjectKind kind = next.Kind == DraftObjectKind.Table ? DraftObjectKind.Table : last.Kind;
                arranged[arranged.Count - 1] = new DraftObject(last.Number, kind, last.Start, Math.Max(last.End, next.End));
            }

            return arranged;
        }

        /// <summary>
        /// The kinds of which <paramref name="after"/> holds fewer than <paramref name="before"/>, with how many are
        /// missing. Kind by kind, so that a table that came in cannot hide a picture that went.
        /// </summary>
        public static IReadOnlyDictionary<DraftObjectKind, int> Missing(
            IReadOnlyList<DraftObject> before, IReadOnlyList<DraftObject> after)
        {
            Dictionary<DraftObjectKind, int> missing = new Dictionary<DraftObjectKind, int>();
            foreach (IGrouping<DraftObjectKind, DraftObject> kind in before.GroupBy(o => o.Kind))
            {
                int gone = kind.Count() - after.Count(o => o.Kind == kind.Key);
                if (gone > 0)
                {
                    missing[kind.Key] = gone;
                }
            }

            return missing;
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
                default: return "drawing";
            }
        }
    }

    /// <summary>
    /// The tokens that stand in a text for what the text cannot hold: <c>[[picture:3]]</c>, <c>[[object:1]]</c>,
    /// <c>[[chart:2]]</c>, <c>[[drawing:4]]</c>, <c>[[table:5]]</c>. A signature's RTF names its pictures the same way
    /// (<see cref="SignatureRtf"/>, Q147). Anything between the number and the closing brackets is a note for the
    /// reader and is ignored.
    /// </summary>
    public static class ObjectTokens
    {
        internal const string PictureWord = "picture";

        /// <summary>A token of any kind a draft holds.</summary>
        internal static readonly Regex Any = For(PictureWord + "|object|chart|drawing|table");

        /// <summary>The pattern of the tokens whose word is one of <paramref name="words"/>, separated by <c>|</c>.</summary>
        internal static Regex For(string words) => new Regex(
            @"\[\[(?<kind>" + words + @"):(?<n>\d+)(?:[^\]]*)\]\]", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>The longest table text a token carries.</summary>
        internal const int TableNoteLimit = 4000;

        /// <summary>
        /// The note a table's token carries: the text of its cells as Word gives it, <c>|</c> after a cell and <c>/</c>
        /// after a row, without the bracket that would end the token. (An empty cell reads as the end of a row.)
        /// </summary>
        public static string TableNote(string wordText)
        {
            string note = (wordText ?? string.Empty)
                .Replace("\r\a\r\a", " / ").Replace("\r\a", " | ")
                .Replace('\r', ' ').Replace('\n', ' ').Replace('\v', ' ').Replace("\a", string.Empty)
                .Replace(']', ')').Trim(' ', '/', '|');
            if (note.Length > TableNoteLimit)
            {
                note = note.Substring(0, TableNoteLimit) + " (and more)";
            }

            return note.Length == 0 ? string.Empty : " holding: " + note;
        }

        /// <summary>The token of object <paramref name="number"/>, with a note for the reader when there is one.</summary>
        public static string Write(DraftObjectKind kind, int number, string note = "")
        {
            string word;
            switch (kind)
            {
                case DraftObjectKind.Picture: word = PictureWord; break;
                case DraftObjectKind.EmbeddedObject: word = "object"; break;
                case DraftObjectKind.Chart: word = "chart"; break;
                case DraftObjectKind.Table: word = "table"; break;
                default: word = "drawing"; break;
            }

            return "[[" + word + ":" + number.ToString(CultureInfo.InvariantCulture) + note + "]]";
        }
    }
}
