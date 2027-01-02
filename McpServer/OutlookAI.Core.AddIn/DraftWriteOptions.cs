// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What a write into a draft may take out of it. Nothing that is not named here ever goes; only a new draft in the place of
    /// the old one (<see cref="StartOver"/>) names what stays instead.
    /// </summary>
    public sealed class DraftWriteOptions
    {
        /// <summary>
        /// Every picture, chart, Office object, drawing, equation and table stays, and the text comes from a writer that was
        /// never told what the draft holds.
        /// </summary>
        public static readonly DraftWriteOptions KeepEverything =
            new DraftWriteOptions(Array.Empty<string>(), Array.Empty<string>());

        private readonly IReadOnlyList<string>? _asRead;
        private readonly HashSet<string>? _keep;

        /// <summary>
        /// Creates the options. A name in <paramref name="remove"/> that fits nothing in the draft refuses the write. With
        /// <paramref name="asRead"/>, the tokens of everything the names were chosen from, it is passed over instead, and
        /// nothing named goes once the draft holds something else than those: a number may then be another object's.
        /// </summary>
        public DraftWriteOptions(IReadOnlyList<string> remove, IReadOnlyList<string> ownTables, IReadOnlyList<string>? asRead = null)
        {
            Remove = remove;
            OwnTables = ownTables;
            _asRead = asRead;
        }

        private DraftWriteOptions(IEnumerable<string> keep, IReadOnlyList<string> remove)
            : this(remove, Array.Empty<string>())
        {
            _keep = new HashSet<string>(keep.Select(ObjectTokens.Unnumbered), StringComparer.Ordinal);
        }

        /// <summary>
        /// The options for a new draft in the place of the old one, which the person confirmed: every object goes but those that
        /// are what a whole token in <paramref name="keep"/> says, and the new text takes nothing over from the old one's look.
        /// The number does not count: where one that was put in since looks like one that was there, nothing tells which is which,
        /// and both stay, unless <paramref name="remove"/> names one of them by its number, "picture:1".
        /// </summary>
        public static DraftWriteOptions StartOver(IEnumerable<string> keep, IReadOnlyList<string> remove) => new DraftWriteOptions(keep, remove);

        /// <summary>Whether they are for a new draft (<see cref="StartOver"/>).</summary>
        internal bool StartsOver => _keep != null;

        /// <summary>The objects to take out, each by its token (<see cref="ObjectTokens"/>), with or without its brackets.</summary>
        public IReadOnlyList<string> Remove { get; }

        /// <summary>
        /// The tables the writer put in the draft itself, as <see cref="TableContent"/> knows them: part of the body that is
        /// being replaced, unless somebody changed one's text or put a picture in it since. Each value takes one table.
        /// </summary>
        public IReadOnlyList<string> OwnTables { get; }

        /// <summary>
        /// Whether a token in the text can only be meant as one. From a writer that was never told of any
        /// (<see cref="KeepEverything"/>) it is text like any other.
        /// </summary>
        internal bool ReadsTokens => !ReferenceEquals(this, KeepEverything);

        /// <summary>
        /// The numbers of <paramref name="objects"/> that go. <paramref name="textOf"/> gives the text of a table's cells.
        /// A name in <see cref="Remove"/> that fits none of them is a refusal, in <paramref name="refusal"/>, that says what
        /// the draft does hold. So is a number alone where the draft holds more of its kind: it may have been another one's
        /// when it was read.
        /// </summary>
        internal HashSet<int> Choose(IReadOnlyList<DraftObject> objects, Func<DraftObject, string> textOf, out string? refusal)
        {
            refusal = null;
            HashSet<int> going = new HashSet<int>();
            if (_keep != null)
            {
                going.UnionWith(objects.Where(o => !_keep.Contains(ObjectTokens.Unnumbered(TokenOf(o, textOf, ObjectTokens.WholeNote)))
                    || Remove.Contains(ObjectTokens.WordFor(o.Kind) + ":" + o.Number.ToString(CultureInfo.InvariantCulture))).Select(o => o.Number));
                return going;
            }

            bool stillAsRead = Remove.Count > 0
                && (_asRead == null || objects.Select(o => TokenOf(o, textOf, ObjectTokens.WholeNote)).SequenceEqual(_asRead));
            foreach (string name in stillAsRead ? Remove : Array.Empty<string>())
            {
                DraftObject? named = ObjectTokens.Find(
                    name, objects, o => NoteOf(o, textOf, ObjectTokens.WholeNote), out bool byNumberAlone);
                if (named == null && _asRead != null)
                {
                    continue;
                }

                string holds = objects.Count == 0
                    ? "It holds no picture, table or other object"
                    : "It holds " + string.Join(", ", objects.Select(o => TokenOf(o, textOf, ObjectTokens.ShortNoteLimit)));
                if (named == null)
                {
                    refusal = "the draft holds no " + (string.IsNullOrWhiteSpace(name) ? "object without a name" : name.Trim())
                        + " to take out. " + holds;
                    return going;
                }

                if (byNumberAlone && _asRead == null && objects.Count(o => o.Kind == named.Kind) > 1)
                {
                    refusal = "the draft holds more than one " + ObjectTokens.WordFor(named.Kind) + ", so the number in "
                        + name.Trim() + " may be another one's than you mean. "
                        + (NoteOf(named, textOf, ObjectTokens.ShortNoteLimit).Length > 0
                            ? "Name it by its whole marker. "
                            : "Outlook does not say what tells this one from the others, so only a person can take it out, in the draft's window. ")
                        + holds;
                    return going;
                }

                _ = going.Add(named.Number);
            }

            // The named ones first: one of them that holds what a table of the writer's holds is that table, and another with
            // the same text, which nobody named, stays.
            List<string> own = OwnTables.ToList();
            foreach (DraftObject table in objects
                .Where(o => o.Kind == DraftObjectKind.Table && o.Inside.Count == 0 && own.Count > 0)
                .OrderByDescending(o => going.Contains(o.Number)))
            {
                string? content = TableContent.Of(textOf(table));
                if (content != null && own.Remove(content))
                {
                    _ = going.Add(table.Number);
                }
            }

            return going;
        }

        /// <summary>
        /// The token of <paramref name="found"/>: a shape's with its size, a table's with what else its cells hold and with
        /// their text, up to <paramref name="noteLimit"/> of it, and an equation's or a link's with its text.
        /// </summary>
        internal static string TokenOf(DraftObject found, Func<DraftObject, string> textOf, int noteLimit) =>
            ObjectTokens.Write(found.Kind, found.Number, NoteOf(found, textOf, noteLimit));

        private static string NoteOf(DraftObject found, Func<DraftObject, string> textOf, int limit)
        {
            if (found.Kind != DraftObjectKind.Table && found.Kind != DraftObjectKind.Equation && found.Kind != DraftObjectKind.Link)
            {
                return found.Size.Length == 0 ? string.Empty : " " + found.Size;
            }

            return (found.Inside.Count == 0 ? string.Empty : " with " + DraftObject.Describe(found.Inside))
                + ObjectTokens.TableNote(textOf(found), limit);
        }
    }
}
