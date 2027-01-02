// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a paragraph of a draft is in a list.</summary>
    internal enum DraftListKind
    {
        None,
        Bulleted,
        Numbered,
    }

    /// <summary>A stretch of one line in one format, or the token of an object that stands in it.</summary>
    internal sealed class DraftRun : IEquatable<DraftRun>
    {
        public DraftRun(string text, bool bold, bool italic, string? link, bool isObject = false)
        {
            Text = text;
            IsObject = isObject;
            Bold = bold;
            Italic = italic;
            Link = string.IsNullOrEmpty(link) ? null : link!.Replace("(", "%28").Replace(")", "%29").Replace(" ", "%20");
        }

        private DraftRun(DraftRun from, string text, bool bold, bool italic, string? link)
        {
            Text = text;
            IsObject = from.IsObject;
            Bold = bold;
            Italic = italic;
            Link = link;
        }

        public string Text { get; }

        public bool Bold { get; }

        public bool Italic { get; }

        /// <summary>The address behind the text, or null.</summary>
        public string? Link { get; }

        /// <summary>Whether the text is an object's token (<see cref="ObjectTokens"/>), which no mark stands in.</summary>
        public bool IsObject { get; }

        public static DraftRun Plain(string text) => new DraftRun(text, false, false, null);

        /// <summary>The same stretch without its format.</summary>
        public DraftRun WithoutFormat() => new DraftRun(this, Text, false, false, null);

        /// <summary>Another text in the same format.</summary>
        public DraftRun With(string text) => new DraftRun(this, text, Bold, Italic, Link);

        /// <summary>The same text, in only that much of its format.</summary>
        public DraftRun Only(bool bold, bool italic, bool link) => new DraftRun(this, Text, Bold && bold, Italic && italic, link ? Link : null);

        /// <summary>
        /// The same text in the format that both of <paramref name="before"/> and <paramref name="after"/> have. A space that is
        /// no link stays none: the two beside it are two links then, though to one address.
        /// </summary>
        public DraftRun Between(DraftRun before, DraftRun after) => new DraftRun(
            this, Text, before.Bold && after.Bold, before.Italic && after.Italic,
            before.Link == after.Link && (IsObject || Link == before.Link) ? before.Link : null);

        public bool HasTheFormatOf(DraftRun other) => Bold == other.Bold && Italic == other.Italic && Link == other.Link;

        public bool Equals(DraftRun? other) => other != null && Text == other.Text && IsObject == other.IsObject && HasTheFormatOf(other);

        public override bool Equals(object? obj) => Equals(obj as DraftRun);

        public override int GetHashCode() => this.Text.GetHashCode();
    }

    /// <summary>One line of a draft: its runs, and its place in a list.</summary>
    internal sealed class DraftLine
    {
        public DraftLine(IEnumerable<DraftRun> runs, DraftListKind list = DraftListKind.None, int level = 0, int number = 0)
        {
            Runs = Join(runs);
            List = list;
            Level = level;
            Number = number;
        }

        public IReadOnlyList<DraftRun> Runs { get; }

        public DraftListKind List { get; }

        /// <summary>How deep in its list, 0 at the outside.</summary>
        public int Level { get; }

        /// <summary>The number of an item of a numbered list.</summary>
        public int Number { get; }

        public string Text => string.Concat(Runs.Select(r => r.Text));

        /// <summary>The draft has something in bold here that the AI is not told of: <see cref="DraftMarkdown.Showable"/>.</summary>
        public bool HidesBold { get; private set; }

        /// <summary>The same for italics.</summary>
        public bool HidesItalic { get; private set; }

        /// <summary>The line without a format that cannot be shown.</summary>
        public DraftLine Showing(bool bold, bool italic, bool links) =>
            new DraftLine(Runs.Select(r => r.Only(bold, italic, links)), List, Level, Number)
            {
                HidesBold = !bold && Runs.Any(r => r.Bold),
                HidesItalic = !italic && Runs.Any(r => r.Italic),
            };

        /// <summary>The same place in a list; an item's number is Word's to give.</summary>
        public bool IsInTheListOf(DraftLine other) => List == other.List && Level == other.Level;

        /// <summary>
        /// One run per format, no empty one, and a space or an object in the format both its neighbours have: a bold word with
        /// a bold space behind it reads the same without, and Markdown cannot say it.
        /// </summary>
        private static IReadOnlyList<DraftRun> Join(IEnumerable<DraftRun> runs)
        {
            List<DraftRun> all = new List<DraftRun>();
            foreach (DraftRun run in runs)
            {
                for (int from = 0, end; from < run.Text.Length; from = end)
                {
                    bool blank = char.IsWhiteSpace(run.Text[from]);
                    for (end = from + 1; end < run.Text.Length && (run.IsObject || char.IsWhiteSpace(run.Text[end]) == blank); end++)
                    {
                    }

                    all.Add(from == 0 && end == run.Text.Length ? run : run.With(run.Text.Substring(from, end - from)));
                }
            }

            DraftRun plain = DraftRun.Plain(string.Empty);
            bool Blank(DraftRun run) => run.IsObject || char.IsWhiteSpace(run.Text[0]);
            for (int i = 0; i < all.Count; i++)
            {
                int end = i;
                while (end < all.Count && Blank(all[end]))
                {
                    end++;
                }

                DraftRun before = i > 0 ? all[i - 1] : plain;
                DraftRun after = end < all.Count ? all[end] : plain;
                for (; i < end; i++)
                {
                    all[i] = all[i].Between(before, after);
                }
            }

            List<DraftRun> joined = new List<DraftRun>();
            for (int i = 0, end; i < all.Count; i = end)
            {
                StringBuilder text = new StringBuilder(all[i].Text);
                for (end = i + 1; !all[i].IsObject && end < all.Count && !all[end].IsObject && all[end].HasTheFormatOf(all[i]); end++)
                {
                    _ = text.Append(all[end].Text);
                }

                joined.Add(end == i + 1 ? all[i] : all[i].With(text.ToString()));
            }

            return joined;
        }
    }

    /// <summary>
    /// The little of Markdown the pane and its AI write a draft's format in: <c>**bold**</c>, <c>*italic*</c>,
    /// <c>[text](address)</c>, and lines that start with <c>- </c> or <c>1. </c>. Pure.
    /// <para>
    /// It leans to text: what could be a person's own asterisk, bracket or dash stays one. An asterisk inside a word or a
    /// calculation is no format, a single line with a dash is no list (a mail signed "- Anna"), and a list whose numbers do
    /// not run from 1 is text, because Word would renumber it - unless the draft shows which of the two its own are. A web
    /// or mail address is a link without any mark, as it is when a person types it in Outlook, and no mark in one, or in
    /// the path of a file, is a mark.
    /// </para>
    /// </summary>
    internal static class DraftMarkdown
    {
        private static readonly TimeSpan Limit = TimeSpan.FromSeconds(5);

        private static readonly Regex Item = new Regex(
            @"^(?<indent>[ \t]*)(?:(?<bullet>[-*+\u2022])|(?<number>[0-9]{1,3})[.)])[ \t]+(?=\S)", RegexOptions.CultureInvariant, Limit);

        /// <summary>
        /// The \G stands in front of it all: with one in each alternative, .NET looks for the pattern in the whole rest of the
        /// text, at every place it is tried. What a mail address has before its @ is 64 characters at the most.
        /// </summary>
        private static readonly Regex Address = new Regex(
            @"\G(?:(?:https?://|www\.)[^\s<>\[\]""\\]*[^\s<>\[\]""\\'.,;:!?()*_]|[A-Za-z0-9](?:[A-Za-z0-9._%+-]{0,62}[A-Za-z0-9])?@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+)",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, Limit);

        /// <summary>
        /// A file's path: on a drive, or on another computer. An asterisk in it stands for any name (C:\temp\*.txt), and one
        /// at its end is the path's behind a backslash alone, because it may as well close a format.
        /// </summary>
        private static readonly Regex FilePath = new Regex(
            @"\G(?:[A-Za-z]:\\|\\\\(?=[A-Za-z0-9]))(?:[^\s<>|\[\]""]*(?:[^\s<>|\[\]""*_]|(?<=\\)\*(?!\*)))?", RegexOptions.CultureInvariant, Limit);

        private static readonly Regex ObjectToken = new Regex(@"\G" + ObjectTokens.Any, RegexOptions.CultureInvariant, Limit);

        /// <summary>What a person typed between marks that would be read as format: *NB*.</summary>
        private static readonly Regex TypedMarks = new Regex(
            @"(?<![\w*_])(?<mark>\*{1,3}|_{1,3})(?=[^\s*_])[^*_]*(?<=[^\s*_])\k<mark>(?![\w*_])", RegexOptions.CultureInvariant, Limit);

        /// <summary>The end of a link: the bracket behind its text, and its address.</summary>
        internal const string LinkEnd = @"\]\((?<to>(?:https?://|mailto:)[^\s()<>]+)\)";

        private static readonly Regex LinkTarget = new Regex(@"\G" + LinkEnd, RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, Limit);

        /// <summary>An item somebody has still to write.</summary>
        private static readonly Regex EmptyItem = new Regex(
            @"^(?<indent>[ \t]*)(?:(?<bullet>-)|(?<number>[0-9]{1,3})\.)[ \t]*$", RegexOptions.CultureInvariant, Limit);

        /// <summary>
        /// The lines of <paramref name="text"/>, read; line breaks are <c>\n</c>. With <paramref name="draft"/>, the draft it
        /// is an answer to, a line that stands there reads as what it is there, and an item is a list's when the draft has
        /// real lists, and text when a person typed the draft's lists as dashes and numbers.
        /// </summary>
        public static IReadOnlyList<DraftLine> Read(string text, IReadOnlyList<DraftLine>? draft = null)
        {
            Dictionary<string, DraftLine> known = new Dictionary<string, DraftLine>(StringComparer.Ordinal);
            IReadOnlyList<DraftLine> own = draft ?? Array.Empty<DraftLine>();
            bool lists = own.Any(l => l.List != DraftListKind.None);
            bool typed = HasTypedLists(own);
            bool oneKindOfEmpty = own.Select(l => l.Text).Where(t => Plain(t).Length == 0).Distinct().Count() < 2;
            string[] lines = text.Split('\n');
            HashSet<string> repeated = new HashSet<string>(lines.Select(Plain), StringComparer.Ordinal);
            List<(string Mark, HashSet<string> Words)> rewritten = new List<(string, HashSet<string>)>();
            Typed asTyped = new Typed(own);
            foreach (DraftLine line in own)
            {
                if (!oneKindOfEmpty && Plain(line.Text).Length == 0)
                {
                    // Which of them an empty line of the answer is cannot be told.
                    continue;
                }

                if (line.List == DraftListKind.None && line.Runs.All(r => r.HasTheFormatOf(r.WithoutFormat())))
                {
                    // Also without the backslashes it may have been shown with.
                    known[Plain(line.Text)] = line;
                }

                string shown = Plain(Write(line, typed));
                known[shown] = line;
                if (line.List == DraftListKind.None && Item.Match(line.Text) is { Success: true } mark
                    && !repeated.Contains(shown) && !repeated.Contains(Plain(line.Text)))
                {
                    // One of the answer's lines may be this one, written anew without the backslash.
                    rewritten.Add((mark.Value.Trim(), WordsOf(line.Text.Substring(mark.Length))));
                }
            }

            Match?[] items = new Match?[lines.Length];
            for (int i = 0; i < lines.Length; i++)
            {
                Match item = lists && EmptyItem.Match(lines[i]) is { Success: true } empty ? empty : Item.Match(lines[i]);
                bool stays = known.TryGetValue(Plain(lines[i]), out DraftLine? there) && there!.List == DraftListKind.None;
                items[i] = item.Success && !typed && !stays && !rewritten.Any(r => r.Mark == item.Value.Trim() && r.Words.Count > 0
                    && WordsOf(lines[i].Substring(item.Length)).Count(r.Words.Contains) * 2 >= r.Words.Count) ? item : null;
            }

            DraftLine[] read = new DraftLine[lines.Length];
            for (int i = 0; i < lines.Length; i++)
            {
                if (items[i] == null)
                {
                    read[i] = known.TryGetValue(Plain(lines[i]), out DraftLine? there) ? there! : new DraftLine(Runs(lines[i], asTyped));
                    continue;
                }

                // A list runs on over empty lines and ends at any other.
                List<int> list = new List<int>();
                int end = i;
                for (int at = i; at < lines.Length && (items[at] != null || lines[at].Trim().Length == 0); at++)
                {
                    if (items[at] != null)
                    {
                        list.Add(at);
                        end = at;
                    }
                }

                foreach ((int at, DraftLine line) in ReadList(lines, items, list, lists ? known : null, asTyped))
                {
                    read[at] = line;
                }

                for (int at = i; at <= end; at++)
                {
                    read[at] ??= new DraftLine(Runs(lines[at], asTyped));
                }

                i = end;
            }

            return read;
        }

        /// <summary>
        /// What a person typed in the draft that would read as format in an answer: a word between asterisks, which the AI is
        /// shown with backslashes and may repeat without, and an address that is no link there. Both stay what they are.
        /// </summary>
        private sealed class Typed
        {
            public static readonly Typed Nothing = new Typed(Array.Empty<DraftLine>());

            private readonly HashSet<string> _addresses = new HashSet<string>(StringComparer.Ordinal);

            private readonly List<string> _marked = new List<string>();

            public Typed(IReadOnlyList<DraftLine> draft)
            {
                foreach (DraftRun run in draft.SelectMany(l => l.Runs).Where(r => r.Link == null && !r.IsObject))
                {
                    _marked.AddRange(TypedMarks.Matches(run.Text).Cast<Match>().Select(m => m.Value).Distinct());
                    for (int i = 0; i < run.Text.Length; i++)
                    {
                        if (VerbatimAt(run.Text, i) is int length && length > 0)
                        {
                            _ = _addresses.Add(run.Text.Substring(i, length));
                            i += length - 1;
                        }
                    }
                }

                // One that is a link somewhere else in the draft becomes one, as every address does that the AI brings.
                _addresses.ExceptWith(draft.SelectMany(l => l.Runs).Where(r => r.Link != null).Select(r => r.Text));
                if (_marked.Count > 0)
                {
                    string shown = Write(draft);
                    _ = _marked.RemoveAll(m => shown.Contains(m));
                }
            }

            public bool IsTheAddress(string address) => _addresses.Contains(address);

            /// <summary>How long the stretch between marks is that stands at <paramref name="at"/> as it was typed; 0 without one.</summary>
            public int MarkedAt(string text, int at)
            {
                char Beside(int i) => i >= 0 && i < text.Length ? text[i] : ' ';
                bool Holds(char c) => char.IsLetterOrDigit(c) || c == '*' || c == '_';
                return Holds(Beside(at - 1)) ? 0 : _marked.Where(m =>
                    string.CompareOrdinal(text, at, m, 0, m.Length) == 0 && !Holds(Beside(at + m.Length))).Select(m => m.Length).DefaultIfEmpty().Max();
            }
        }

        /// <summary>
        /// A character as an AI repeats it: Outlook puts non-breaking spaces in a draft, and an answer has the other kind there.
        /// </summary>
        public static char Plain(char c) => c == '\u00A0' ? ' ' : c;

        private static HashSet<string> WordsOf(string text) => new HashSet<string>(
            Regex.Matches(text, @"\w+", RegexOptions.CultureInvariant, Limit).Cast<Match>().Select(m => m.Value), StringComparer.OrdinalIgnoreCase);

        private static string Plain(string line) => line.Replace('\u00A0', ' ').TrimEnd();

        /// <summary>
        /// The line as <see cref="Write(DraftLine, bool)"/> can show it: the same, or without the bold or the italics that
        /// Markdown has no way to say, such as half a word in italics. The line then knows what it hides.
        /// </summary>
        public static DraftLine Showable(DraftLine line)
        {
            if (MarkedUp(line.Runs) != null)
            {
                return line;
            }

            return new[] { (true, false), (false, true), (false, false) }.Select(f => line.Showing(f.Item1, f.Item2, links: true))
                .FirstOrDefault(l => MarkedUp(l.Runs) != null) ?? line.Showing(bold: false, italic: false, links: false);
        }

        /// <summary>A draft as the AI reads it.</summary>
        public static string Write(IReadOnlyList<DraftLine> lines)
        {
            bool typed = HasTypedLists(lines);
            return string.Join("\n", lines.Select(l => Write(l, typed)));
        }

        /// <summary>Whether a person made the draft's lists with dashes and numbers, two lines below each other or more.</summary>
        private static bool HasTypedLists(IReadOnlyList<DraftLine> lines) =>
            lines.All(l => l.List == DraftListKind.None)
                && Enumerable.Range(1, Math.Max(0, lines.Count - 1)).Any(i => Item.IsMatch(lines[i - 1].Text) && Item.IsMatch(lines[i].Text));

        /// <summary>
        /// A line as the AI reads it, and as <see cref="Read"/> reads back. A dash or number that starts it and is no list's
        /// has a backslash, but not in a draft whose lists are <paramref name="typed"/>.
        /// </summary>
        public static string Write(DraftLine line, bool typed = false)
        {
            string text = MarkedUp(line.Runs) ?? MarkedUp(Showable(line).Runs)
                ?? Mark(line.Showing(bold: false, italic: false, links: false).Runs, "*", escaped: true, bracketed: false);
            if (line.List != DraftListKind.None)
            {
                return Prefix(line) + text;
            }

            Match item = Item.Match(text) is { Success: true } whole ? whole : EmptyItem.Match(text);
            if (typed || !item.Success)
            {
                return text;
            }

            Group number = item.Groups["number"];
            return text.Insert(number.Success ? number.Index + number.Length : item.Groups["bullet"].Index, "\\");
        }

        /// <summary>The text alone, for a place that takes no format: a list as it would be typed, an address behind its text.</summary>
        public static string WithoutFormat(DraftLine line)
        {
            StringBuilder text = new StringBuilder();
            foreach (DraftRun run in line.Runs)
            {
                _ = text.Append(run.Text);
                if (run.Link != null && TargetOf(run.Text) != run.Link)
                {
                    _ = text.Append(" (").Append(run.Link).Append(')');
                }
            }

            return Prefix(line) + text;
        }

        private static string Prefix(DraftLine line) => line.List == DraftListKind.None
            ? string.Empty
            : new string(' ', 4 * line.Level)
                + (line.List == DraftListKind.Bulleted ? "- " : line.Number.ToString(CultureInfo.InvariantCulture) + ". ");

        /// <summary>An address that leads to itself is the same with a link behind it and without.</summary>
        private static IReadOnlyList<DraftRun> WithoutPlainAddresses(IReadOnlyList<DraftRun> runs) => new DraftLine(runs.Select(r =>
            r.Link != null && r.Link == new DraftRun(string.Empty, false, false, TargetOf(r.Text)).Link
                ? r.Only(bold: true, italic: true, link: false)
                : r)).Runs;

        /// <summary>
        /// The plainest way of writing the runs that reads back as the same, or null: marks of its own in the text are escaped
        /// only where they would be taken for format, and an address has brackets only where it would run on.
        /// </summary>
        private static string? MarkedUp(IReadOnlyList<DraftRun> runs)
        {
            IReadOnlyList<DraftRun> wanted = WithoutPlainAddresses(runs);
            foreach (bool bracketed in runs.Any(SaysItself) ? new[] { false, true } : new[] { false })
            {
                foreach (bool escaped in new[] { false, true })
                {
                    foreach (string italic in runs.Any(r => r.Italic) ? new[] { "*", "_" } : new[] { "*" })
                    {
                        string written = Mark(runs, italic, escaped, bracketed);
                        if (WithoutPlainAddresses(Runs(written, Typed.Nothing)).SequenceEqual(wanted))
                        {
                            return written;
                        }
                    }
                }
            }

            return null;
        }

        private static IEnumerable<(int At, DraftLine Line)> ReadList(
            string[] lines, Match?[] items, List<int> list, Dictionary<string, DraftLine>? known, Typed asTyped)
        {
            List<int> indents = new List<int>();
            List<int> levels = new List<int>();
            List<int> numbers = new List<int>();
            List<(int At, DraftListKind Kind, int Level, int Number)> found = new List<(int, DraftListKind, int, int)>();
            HashSet<int> own = new HashSet<int>((known?.Values ?? Enumerable.Empty<DraftLine>()).Where(l => l.List == DraftListKind.Numbered).Select(l => l.Number));
            bool holds = known != null || list.Count > 1;
            foreach (int at in list)
            {
                Match item = items[at]!;
                int indent = item.Groups["indent"].Value.Replace("\t", "    ").Length;
                while (indents.Count > 0 && indent < indents[indents.Count - 1])
                {
                    indents.RemoveAt(indents.Count - 1);
                    levels.RemoveAt(levels.Count - 1);
                    numbers.RemoveAt(numbers.Count - 1);
                }

                if (indents.Count == 0 || indent > indents[indents.Count - 1] + 1)
                {
                    // The draft's own list may start further in than at the outside.
                    levels.Add(levels.Count > 0 ? levels[levels.Count - 1] + 1 : known != null ? indent / 4 : 0);
                    indents.Add(indent);
                    numbers.Add(0);
                }

                int last = indents.Count - 1;
                int level = levels[last];
                if (item.Groups["bullet"].Success)
                {
                    numbers[last] = 0;
                    found.Add((at, DraftListKind.Bulleted, level, 0));
                    continue;
                }

                int number = int.Parse(item.Groups["number"].Value, NumberStyles.None, CultureInfo.InvariantCulture);
                bool follows = number == numbers[last] + 1 || own.Contains(number);
                if (known != null && !follows)
                {
                    // Word would give it another number: a date, or an answer to somebody's question.
                    found.Add((at, DraftListKind.None, 0, 0));
                    continue;
                }

                holds &= follows;
                numbers[last] = number;
                found.Add((at, DraftListKind.Numbered, level, number));
            }

            foreach ((int at, DraftListKind kind, int level, int number) in found)
            {
                yield return known != null && known.TryGetValue(Plain(lines[at]), out DraftLine? there)
                    ? (at, there!)
                    : holds && kind != DraftListKind.None
                    ? (at, new DraftLine(Runs(lines[at].Substring(items[at]!.Length), asTyped), kind, level, number))
                    : (at, new DraftLine(Runs(lines[at], asTyped)));
            }
        }

        // ------------------------------------------------------------------ inside a line

        /// <summary>A stretch of text, or a row of the same mark that may open or close a format.</summary>
        private sealed class Piece
        {
            public string Text = string.Empty;
            public bool IsObject;
            public char Mark;
            public int Count;
            public bool Opens;
            public bool Closes;
            public bool Bold;
            public bool Italic;
            public string? Link;
        }

        private static IReadOnlyList<DraftRun> Runs(string line, Typed typed)
        {
            List<Piece> pieces = Split(line, link: null, typed);
            List<DraftRun> runs = pieces.Select(p => new DraftRun(p.Text + new string(p.Mark, p.Count), p.Bold, p.Italic, p.Link, p.IsObject)).ToList();
            return new DraftLine(runs).Runs;
        }

        private static List<Piece> Split(string text, string? link, Typed typed)
        {
            List<Piece> pieces = new List<Piece>();
            StringBuilder plain = new StringBuilder();
            void Flush()
            {
                if (plain.Length > 0)
                {
                    pieces.Add(new Piece { Text = plain.ToString(), Link = link });
                    _ = plain.Clear();
                }
            }

            for (int i = 0; i < text.Length;)
            {
                char c = text[i];
                if (VerbatimAt(text, i) is int verbatim && verbatim > 0)
                {
                    string address = text.Substring(i, verbatim);
                    if (link != null || FilePath.IsMatch(address) || typed.IsTheAddress(address))
                    {
                        _ = plain.Append(address);
                    }
                    else
                    {
                        Flush();
                        pieces.Add(new Piece { Text = address, Link = TargetOf(address) });
                    }

                    i += verbatim;
                    continue;
                }

                if (c == '\\' && i + 1 < text.Length && IsMark(text[i + 1]))
                {
                    _ = plain.Append(text[i + 1]);
                    i += 2;
                    continue;
                }

                if (c == '[' && ObjectToken.Match(text, i) is { Success: true } token)
                {
                    Flush();
                    pieces.Add(new Piece { Text = token.Value, IsObject = true, Link = link });
                    i += token.Length;
                    continue;
                }

                if (link == null && c == '[' && LinkAt(text, i, out string inside, out string to, out int length))
                {
                    Flush();
                    pieces.AddRange(Split(inside, to, typed));
                    i += length;
                    continue;
                }

                if (c != '*' && c != '_')
                {
                    _ = plain.Append(c);
                    i++;
                    continue;
                }

                if (typed.MarkedAt(text, i) is int marked && marked > 0)
                {
                    _ = plain.Append(text, i, marked);
                    i += marked;
                    continue;
                }

                int end = i;
                while (end < text.Length && text[end] == c)
                {
                    end++;
                }

                Flush();
                pieces.Add(MarkAt(text, i, end));
                pieces[pieces.Count - 1].Link = link;
                i = end;
            }

            Flush();
            Pair(pieces);
            return pieces;
        }

        private static bool IsMark(char c) => "*_[]\\-.)+\u2022".IndexOf(c) >= 0;

        /// <summary>How long the address or file path is that starts at <paramref name="at"/>, in which a mark is no mark; 0 without one.</summary>
        private static int VerbatimAt(string text, int at)
        {
            if (text[at] != '\\' && !char.IsLetterOrDigit(text[at]))
            {
                return 0;
            }

            if (at > 0 && (char.IsLetterOrDigit(text[at - 1]) || "@.-\\/".IndexOf(text[at - 1]) >= 0
                || (at > 1 && (text[at - 1] == '\'' || text[at - 1] == '\u2019') && char.IsLetterOrDigit(text[at - 2]))))
            {
                // In the middle of a word, such as the "brien@" of o'brien@.
                return 0;
            }

            Match address = Address.Match(text, at);
            if (!address.Success)
            {
                return FilePath.Match(text, at).Length;
            }

            int length = address.Length;
            int open = address.Value.Count(c => c == '(') - address.Value.Count(c => c == ')');
            for (; open > 0 && at + length < text.Length && text[at + length] == ')'; open--)
            {
                // The bracket that closes one in the address is its own: .../Mercury_(planet).
                length++;
            }

            return length;
        }

        /// <summary>Whether the text of a link is its address, so that it is a link without a mark.</summary>
        private static bool SaysItself(DraftRun run) =>
            run.Link != null && !FilePath.IsMatch(run.Text) && VerbatimAt(run.Text, 0) == run.Text.Length
                && new DraftRun(string.Empty, false, false, TargetOf(run.Text)).Link == run.Link;

        private static string TargetOf(string address) =>
            address.IndexOf("://", StringComparison.Ordinal) > 0 ? address
            : address.StartsWith("www.", StringComparison.OrdinalIgnoreCase) ? "http://" + address
            : "mailto:" + address;

        private static bool LinkAt(string text, int at, out string inside, out string to, out int length)
        {
            inside = to = string.Empty;
            length = 0;
            for (int i = at + 1; i < text.Length; i++)
            {
                if (VerbatimAt(text, i) is int verbatim && verbatim > 0)
                {
                    // Its backslashes are its own, also the last one of a folder's path.
                    i += verbatim - 1;
                }
                else if (text[i] == '\\')
                {
                    i++;
                }
                else if (text[i] == '[')
                {
                    return false;
                }
                else if (text[i] == ']')
                {
                    Match target = LinkTarget.Match(text, i);
                    inside = text.Substring(at + 1, i - at - 1);
                    to = target.Groups["to"].Value;
                    length = i + target.Length - at;
                    return target.Success && inside.Trim().Length > 0;
                }
            }

            return false;
        }

        /// <summary>
        /// CommonMark's rule for what a row of marks can do, but one inside a word or a calculation does nothing, and two
        /// close what is bold also between the sign that ends it and a word: **Note:**text.
        /// </summary>
        private static Piece MarkAt(string text, int start, int end)
        {
            char before = start > 0 ? text[start - 1] : ' ';
            char after = end < text.Length ? text[end] : ' ';
            bool Blank(char c) => char.IsWhiteSpace(c);
            bool Sign(char c) => char.IsPunctuation(c) || char.IsSymbol(c);
            bool opens = !Blank(after) && (!Sign(after) || Blank(before) || Sign(before));
            bool closes = !Blank(before) && (!Sign(before) || Blank(after) || Sign(after) || (end - start >= 2 && ".,:;!?".IndexOf(before) >= 0));
            bool insideAWord = char.IsLetterOrDigit(before) && char.IsLetterOrDigit(after) && (text[start] == '_' || end - start == 1);
            bool isText = insideAWord || end - start > 3 || (char.IsDigit(before) && char.IsDigit(after));
            return new Piece { Mark = text[start], Count = end - start, Opens = opens && !isText, Closes = closes && !isText };
        }

        /// <summary>Pairs the marks from the inside out, as CommonMark does; one without a partner stays text.</summary>
        private static void Pair(List<Piece> pieces)
        {
            List<int> openers = new List<int>();
            for (int close = 0; close < pieces.Count; close++)
            {
                Piece closer = pieces[close];
                while (closer.Count > 0 && closer.Closes)
                {
                    int at = openers.FindLastIndex(o => pieces[o].Mark == closer.Mark && !IsThreeTogether(pieces[o], closer));
                    if (at < 0)
                    {
                        break;
                    }

                    int open = openers[at];
                    Piece opener = pieces[open];
                    int marks = opener.Count >= 2 && closer.Count >= 2 ? 2 : 1;
                    opener.Count -= marks;
                    closer.Count -= marks;
                    for (int i = open + 1; i < close; i++)
                    {
                        pieces[i].Bold |= marks == 2;
                        pieces[i].Italic |= marks == 1;
                    }

                    // Marks left between the two are text now.
                    int from = opener.Count > 0 ? at + 1 : at;
                    openers.RemoveRange(from, openers.Count - from);
                }

                if (closer.Count > 0 && closer.Opens)
                {
                    openers.Add(close);
                }
            }

            foreach (Piece piece in pieces)
            {
                // What is left inside a link has no partner outside it either.
                piece.Opens = piece.Closes = false;
            }
        }

        private static bool IsThreeTogether(Piece opener, Piece closer) =>
            (opener.Closes || closer.Opens) && (opener.Count + closer.Count) % 3 == 0 && (opener.Count % 3 != 0 || closer.Count % 3 != 0);

        /// <summary>
        /// The runs with their marks. What a link shares with the text beside it stands around the link, and so does all the
        /// format of an address that is its own link. <paramref name="bracketed"/> gives that one brackets as well.
        /// </summary>
        private static string Mark(IReadOnlyList<DraftRun> runs, string italicMark, bool escaped, bool bracketed)
        {
            List<DraftRun> parts = new List<DraftRun>();
            for (int i = 0, end; i < runs.Count; i = end)
            {
                end = i + 1;
                if (runs[i].Link == null)
                {
                    parts.AddRange(Parts(runs[i], escaped));
                    continue;
                }

                while (end < runs.Count && runs[end].Link == runs[i].Link)
                {
                    end++;
                }

                List<DraftRun> link = Enumerable.Range(i, end - i).Select(n => runs[n]).ToList();
                bool itself = !bracketed && link.Count == 1 && SaysItself(link[0]);
                bool Outside(Func<DraftRun, bool> has) =>
                    link.All(has) && (itself || (i > 0 && has(runs[i - 1])) || (end < runs.Count && has(runs[end])));
                bool bold = Outside(r => r.Bold);
                bool italic = Outside(r => r.Italic);
                parts.Add(new DraftRun(
                    itself
                        ? link[0].Text
                        : "[" + Join(link.SelectMany(r => Parts(r.Only(!bold, !italic, link: true), escaped)).ToList(), italicMark) + "](" + link[0].Link + ")",
                    bold, italic, null));
            }

            return Join(parts, italicMark);
        }

        /// <summary>
        /// A run as it is written, the spaces at both ends apart: no mark can stand between a space and what is bold, and a
        /// space is read in the format of its neighbours. So is an object.
        /// </summary>
        private static IEnumerable<DraftRun> Parts(DraftRun run, bool escaped)
        {
            string core = run.IsObject ? string.Empty : run.Text.Trim();
            if (core.Length == 0)
            {
                return new[] { run };
            }

            int before = run.Text.Length - run.Text.TrimStart().Length;
            return new[]
            {
                run.With(run.Text.Substring(0, before)),
                run.With(escaped ? Escape(core) : core),
                run.With(run.Text.Substring(before + core.Length)),
            };
        }

        /// <summary>The parts behind each other, with a mark where a format starts and where it ends.</summary>
        private static string Join(List<DraftRun> parts, string italicMark)
        {
            bool Blank(DraftRun part) => part.IsObject || part.Text.Trim().Length == 0;
            bool Has(DraftRun part, string mark) => mark == "**" ? part.Bold : part.Italic;
            StringBuilder text = new StringBuilder();
            StringBuilder blank = new StringBuilder();
            List<string> open = new List<string>();
            void Close(int from)
            {
                for (int m = open.Count - 1; m >= from; m--)
                {
                    _ = text.Append(open[m]);
                    open.RemoveAt(m);
                }
            }

            for (int i = 0; i < parts.Count; i++)
            {
                DraftRun part = parts[i];
                if (Blank(part))
                {
                    _ = blank.Append(part.Text);
                    continue;
                }

                int same = open.FindIndex(m => !Has(part, m));
                Close(same < 0 ? open.Count : same);
                _ = text.Append(blank);
                _ = blank.Clear();

                // The one that goes on longest stands outside.
                int Until(string mark)
                {
                    int end = parts.FindIndex(i, p => !Blank(p) && !Has(p, mark));
                    return end < 0 ? parts.Count : end;
                }

                foreach (string mark in new[] { "**", italicMark }.Where(m => Has(part, m) && !open.Contains(m)).OrderByDescending(Until).ToList())
                {
                    _ = text.Append(mark);
                    open.Add(mark);
                }

                _ = text.Append(part.Text);
            }

            Close(0);
            return text.Append(blank).ToString();
        }

        /// <summary>
        /// A backslash before every mark that would be one, and before a backslash that would escape what follows it. A mark
        /// right behind a path stays bare: the backslash would be read as the path's.
        /// </summary>
        private static string Escape(string text)
        {
            StringBuilder escaped = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                int verbatim = VerbatimAt(text, i);
                if (verbatim > 0)
                {
                    _ = escaped.Append(text, i, verbatim);
                    bool path = FilePath.IsMatch(text, i);
                    i += verbatim;
                    for (; path && i < text.Length && "*_[]".IndexOf(text[i]) >= 0; i++)
                    {
                        _ = escaped.Append(text[i]);
                    }

                    i--;
                    continue;
                }

                bool escape = text[i] == '\\' ? i + 1 == text.Length || IsMark(text[i + 1]) : "*_[]".IndexOf(text[i]) >= 0;
                _ = (escape ? escaped.Append('\\') : escaped).Append(text[i]);
            }

            return escaped.ToString();
        }
    }
}
