using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a write into a draft may take out of it. Nothing that is not named here ever goes.</summary>
    public sealed class DraftWriteOptions
    {
        /// <summary>Every picture, chart, Office object, drawing and table stays.</summary>
        public static readonly DraftWriteOptions KeepEverything =
            new DraftWriteOptions(Array.Empty<string>(), Array.Empty<string>());

        private readonly IReadOnlyList<string>? _asRead;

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

        /// <summary>The objects to take out, each by its token (<see cref="ObjectTokens"/>), with or without its brackets.</summary>
        public IReadOnlyList<string> Remove { get; }

        /// <summary>
        /// The tables the writer put in the draft itself, as <see cref="TableContent"/> knows them: part of the body that is
        /// being replaced, unless somebody changed one since. Each value takes one table.
        /// </summary>
        public IReadOnlyList<string> OwnTables { get; }

        /// <summary>
        /// The numbers of <paramref name="objects"/> that go. <paramref name="textOf"/> gives the text of a table's cells.
        /// A name in <see cref="Remove"/> that fits none of them is a refusal, in <paramref name="refusal"/>, that says what
        /// the draft does hold.
        /// </summary>
        internal HashSet<int> Choose(IReadOnlyList<DraftObject> objects, Func<DraftObject, string> textOf, out string? refusal)
        {
            refusal = null;
            HashSet<int> going = new HashSet<int>();
            bool stillAsRead = Remove.Count > 0
                && (_asRead == null || objects.Select(o => TokenOf(o, textOf, ObjectTokens.WholeNote)).SequenceEqual(_asRead));
            foreach (string name in stillAsRead ? Remove : Array.Empty<string>())
            {
                DraftObject? named = ObjectTokens.Find(name, objects, o => NoteOf(o, textOf, ObjectTokens.WholeNote));
                if (named == null && _asRead != null)
                {
                    continue;
                }

                if (named == null)
                {
                    refusal = "the draft holds no " + (string.IsNullOrWhiteSpace(name) ? "object without a name" : name.Trim())
                        + " to take out. "
                        + (objects.Count == 0
                            ? "It holds no picture, table or other object"
                            : "It holds " + string.Join(", ", objects.Select(o => TokenOf(o, textOf, ObjectTokens.ShortNoteLimit))));
                    return going;
                }

                _ = going.Add(named.Number);
            }

            List<string> own = OwnTables.ToList();
            foreach (DraftObject table in objects.Where(o => o.Kind == DraftObjectKind.Table && own.Count > 0 && !going.Contains(o.Number)))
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
        /// The token of <paramref name="found"/>, a table's with the text of its cells in it, up to
        /// <paramref name="noteLimit"/>.
        /// </summary>
        internal static string TokenOf(DraftObject found, Func<DraftObject, string> textOf, int noteLimit) =>
            ObjectTokens.Write(found.Kind, found.Number, NoteOf(found, textOf, noteLimit));

        private static string NoteOf(DraftObject found, Func<DraftObject, string> textOf, int limit) =>
            found.Kind == DraftObjectKind.Table ? ObjectTokens.TableNote(textOf(found), limit) : string.Empty;
    }
}
