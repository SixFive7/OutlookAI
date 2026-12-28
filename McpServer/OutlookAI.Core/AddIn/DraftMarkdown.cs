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

        public string Text { get; }

        public bool Bold { get; }

        public bool Italic { get; }

        /// <summary>The address behind the text, or null.</summary>
        public string? Link { get; }

        /// <summary>Whether the text is an object's token (<see cref="ObjectTokens"/>), which no mark stands in.</summary>
        public bool IsObject { get; }

        public static DraftRun Plain(string text) => new DraftRun(text, false, false, null);

        /// <summary>The same stretch without its format.</summary>
        public DraftRun WithoutFormat() => new DraftRun(Text, false, false, null, IsObject);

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

        /// <summary>The same place in a list; an item's number is Word's to give.</summary>
        public bool IsInTheListOf(DraftLine other) => List == other.List && Level == other.Level;

        /// <summary>
        /// One run per format, no empty one, and a space or an object in the format both its neighbours have: a bold word with
        /// a bold space behind it reads the same without, and Markdown cannot say it.
        /// </summary>
        private static IReadOnlyList<DraftRun> Join(IEnumerable<DraftRun> runs)
        {
            List<DraftRun> all = runs.SelectMany(r => r.IsObject
                ? new[] { r }
                : r.Text.Select(c => new DraftRun(c.ToString(), r.Bold, r.Italic, r.Link))).ToList();
            DraftRun plain = DraftRun.Plain(string.Empty);
            bool Blank(DraftRun run) => run.IsObject || char.IsWhiteSpace(run.Text[0]);
            for (int i = 0; i < all.Count; i++)
            {
                if (!Blank(all[i]))
                {
                    continue;
                }

                int end = i;
                while (end < all.Count && Blank(all[end]))
                {
                    end++;
                }

                DraftRun before = i > 0 ? all[i - 1] : plain;
                DraftRun after = end < all.Count ? all[end] : plain;
                for (int at = i; at < end; at++)
                {
                    all[at] = new DraftRun(
                        all[at].Text, before.Bold && after.Bold, before.Italic && after.Italic,
                        before.Link == after.Link ? before.Link : null, all[at].IsObject);
                }

                i = end - 1;
            }

            List<DraftRun> joined = new List<DraftRun>();
            for (int i = 0; i < all.Count;)
            {
                int end = i + 1;
                while (!all[i].IsObject && end < all.Count && !all[end].IsObject && all[end].HasTheFormatOf(all[i]))
                {
                    end++;
                }

                joined.Add(new DraftRun(
                    string.Concat(all.Skip(i).Take(end - i).Select(r => r.Text)), all[i].Bold, all[i].Italic, all[i].Link, all[i].IsObject));
                i = end;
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
            @"^(?<indent>[ \t]*)(?:(?<bullet>[-*+\u2022])|(?<number>\d{1,3})[.)])[ \t]+(?=\S)", RegexOptions.CultureInvariant, Limit);

        private static readonly Regex Address = new Regex(
            @"\G(?:https?://|www\.)[^\s<>\[\]""]*[^\s<>\[\]""'.,;:!?()*_]|\G[A-Za-z0-9](?:[A-Za-z0-9._%+-]*[A-Za-z0-9])?@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, Limit);

        /// <summary>A file's path: on a drive, or on another computer.</summary>
        private static readonly Regex FilePath = new Regex(
            @"\G(?:[A-Za-z]:\\|\\\\(?=[A-Za-z0-9]))[^\s<>|*\[\]""]*", RegexOptions.CultureInvariant, Limit);

        /// <summary>The end of a link: the bracket behind its text, and its address.</summary>
        internal const string LinkEnd = @"\]\((?<to>(?:https?://|mailto:)[^\s()<>]+)\)";

        private static readonly Regex LinkTarget = new Regex(@"\G" + LinkEnd, RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, Limit);

        /// <summary>An item somebody has still to write.</summary>
        private static readonly Regex EmptyItem = new Regex(
            @"^(?<indent>[ \t]*)(?:(?<bullet>-)|(?<number>\d{1,3})\.)[ \t]*$", RegexOptions.CultureInvariant, Limit);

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
                    read[i] = known.TryGetValue(Plain(lines[i]), out DraftLine? there) ? there! : new DraftLine(Runs(lines[i]));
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

                foreach ((int at, DraftLine line) in ReadList(lines, items, list, lists ? known : null))
                {
                    read[at] = line;
                }

                for (int at = i; at <= end; at++)
                {
                    read[at] ??= new DraftLine(Runs(lines[at]));
                }

                i = end;
            }

            return read;
        }

        /// <summary>
        /// A character as an AI repeats it: Outlook puts non-breaking spaces in a draft, and an answer has the other kind there.
        /// </summary>
        public static char Plain(char c) => c == '\u00A0' ? ' ' : c;

        private static HashSet<string> WordsOf(string text) => new HashSet<string>(
            Regex.Matches(text, @"\w+", RegexOptions.CultureInvariant, Limit).Cast<Match>().Select(m => m.Value), StringComparer.OrdinalIgnoreCase);

        private static string Plain(string line) => line.Replace('\u00A0', ' ').TrimEnd();

        /// <summary>
        /// The line as <see cref="Write"/> can show it: the same, or its text alone when Markdown has no way to say its format.
        /// </summary>
        public static DraftLine Showable(DraftLine line)
        {
            return MarkedUp(line.Runs) != null
                ? line
                : new DraftLine(line.Runs.Select(r => r.WithoutFormat()), line.List, line.Level, line.Number);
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
            // Half a word in italics has no way of writing it: the text counts.
            string text = MarkedUp(line.Runs)
                ?? Mark(new DraftLine(line.Runs.Select(r => r.WithoutFormat())).Runs, "*", escaped: true);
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
                ? new DraftRun(r.Text, r.Bold, r.Italic, null)
                : r)).Runs;

        /// <summary>
        /// The plainest way of writing the runs that reads back as the same, or null: marks of its own in the text are escaped
        /// only where they would be taken for format.
        /// </summary>
        private static string? MarkedUp(IReadOnlyList<DraftRun> runs)
        {
            foreach (bool escaped in new[] { false, true })
            {
                foreach (string italic in new[] { "*", "_" })
                {
                    string written = Mark(runs, italic, escaped);
                    if (WithoutPlainAddresses(Runs(written)).SequenceEqual(WithoutPlainAddresses(runs)))
                    {
                        return written;
                    }
                }
            }

            return null;
        }

        private static IEnumerable<(int At, DraftLine Line)> ReadList(
            string[] lines, Match?[] items, List<int> list, Dictionary<string, DraftLine>? known)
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
                    ? (at, new DraftLine(Runs(lines[at].Substring(items[at]!.Length)), kind, level, number))
                    : (at, new DraftLine(Runs(lines[at])));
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

        private static IReadOnlyList<DraftRun> Runs(string line)
        {
            List<Piece> pieces = Split(line, link: null);
            List<DraftRun> runs = pieces.Select(p => new DraftRun(p.Text + new string(p.Mark, p.Count), p.Bold, p.Italic, p.Link, p.IsObject)).ToList();
            return new DraftLine(runs).Runs;
        }

        private static List<Piece> Split(string text, string? link)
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
                    if (link != null || FilePath.IsMatch(address))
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

                if (c == '[' && ObjectTokens.Any.Match(text, i) is { Success: true } token && token.Index == i)
                {
                    Flush();
                    pieces.Add(new Piece { Text = token.Value, IsObject = true, Link = link });
                    i += token.Length;
                    continue;
                }

                if (link == null && c == '[' && LinkAt(text, i, out string inside, out string to, out int length))
                {
                    Flush();
                    pieces.AddRange(Split(inside, to));
                    i += length;
                    continue;
                }

                if (c != '*' && c != '_')
                {
                    _ = plain.Append(c);
                    i++;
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
                if (text[i] == '\\')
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

        /// <summary>CommonMark's rule for what a row of marks can do, but one inside a word or a calculation does nothing.</summary>
        private static Piece MarkAt(string text, int start, int end)
        {
            char before = start > 0 ? text[start - 1] : ' ';
            char after = end < text.Length ? text[end] : ' ';
            bool Blank(char c) => char.IsWhiteSpace(c);
            bool Sign(char c) => char.IsPunctuation(c) || char.IsSymbol(c);
            bool opens = !Blank(after) && (!Sign(after) || Blank(before) || Sign(before));
            bool closes = !Blank(before) && (!Sign(before) || Blank(after) || Sign(after));
            bool insideAWord = char.IsLetterOrDigit(before) && char.IsLetterOrDigit(after) && (text[start] == '_' || end - start == 1);
            bool isText = insideAWord || end - start > 3 || (char.IsDigit(before) && char.IsDigit(after));
            return new Piece { Mark = text[start], Count = end - start, Opens = opens && !isText, Closes = closes && !isText };
        }

        /// <summary>Pairs the marks from the inside out, as CommonMark does; one without a partner stays text.</summary>
        private static void Pair(List<Piece> pieces)
        {
            for (int close = 0; close < pieces.Count; close++)
            {
                Piece closer = pieces[close];
                while (closer.Count > 0 && closer.Closes)
                {
                    int open = close - 1;
                    while (open >= 0 && !(pieces[open].Count > 0 && pieces[open].Opens && pieces[open].Mark == closer.Mark
                        && !IsThreeTogether(pieces[open], closer)))
                    {
                        open--;
                    }

                    if (open < 0)
                    {
                        break;
                    }

                    Piece opener = pieces[open];
                    int marks = opener.Count >= 2 && closer.Count >= 2 ? 2 : 1;
                    opener.Count -= marks;
                    closer.Count -= marks;
                    for (int i = open + 1; i < close; i++)
                    {
                        // Marks left between the two are text now.
                        pieces[i].Opens = false;
                        pieces[i].Bold |= marks == 2;
                        pieces[i].Italic |= marks == 1;
                    }
                }
            }
        }

        private static bool IsThreeTogether(Piece opener, Piece closer) =>
            (opener.Closes || closer.Opens) && (opener.Count + closer.Count) % 3 == 0 && (opener.Count % 3 != 0 || closer.Count % 3 != 0);

        private static string Mark(IReadOnlyList<DraftRun> runs, string italicMark, bool escaped)
        {
            StringBuilder text = new StringBuilder();
            for (int i = 0; i < runs.Count;)
            {
                int end = i;
                while (end < runs.Count && runs[end].Link == runs[i].Link)
                {
                    end++;
                }

                List<DraftRun> together = runs.Skip(i).Take(end - i).ToList();
                string? link = runs[i].Link;
                string shown = string.Concat(together.Select(r => r.Text));
                bool saysItself = link != null && together.Count == 1 && !FilePath.IsMatch(shown) && VerbatimAt(shown, 0) == shown.Length
                    && new DraftRun(string.Empty, false, false, TargetOf(shown)).Link == link;
                bool bracket = link != null && !saysItself;
                _ = text.Append(bracket ? "[" : string.Empty);
                List<string> open = new List<string>();
                foreach (DraftRun run in together)
                {
                    List<string> wanted = new List<string>();
                    if (run.Bold)
                    {
                        wanted.Add("**");
                    }

                    if (run.Italic)
                    {
                        wanted.Add(italicMark);
                    }

                    int same = 0;
                    while (same < open.Count && wanted.Contains(open[same]))
                    {
                        same++;
                    }

                    for (int m = open.Count - 1; m >= same; m--)
                    {
                        _ = text.Append(open[m]);
                        open.RemoveAt(m);
                    }

                    foreach (string mark in wanted.Where(m => !open.Contains(m)).ToList())
                    {
                        _ = text.Append(mark);
                        open.Add(mark);
                    }

                    _ = text.Append(escaped && !saysItself && !run.IsObject ? Escape(run.Text) : run.Text);
                }

                for (int m = open.Count - 1; m >= 0; m--)
                {
                    _ = text.Append(open[m]);
                }

                _ = text.Append(bracket ? "](" + link + ")" : string.Empty);
                i = end;
            }

            return text.ToString();
        }

        private static string Escape(string text)
        {
            StringBuilder escaped = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                int verbatim = VerbatimAt(text, i);
                if (verbatim > 0)
                {
                    _ = escaped.Append(text, i, verbatim);
                    i += verbatim - 1;
                    continue;
                }

                _ = ("*_[]\\".IndexOf(text[i]) >= 0 ? escaped.Append('\\') : escaped).Append(text[i]);
            }

            return escaped.ToString();
        }
    }
}
