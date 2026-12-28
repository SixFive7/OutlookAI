using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A Word document as far as <c>ComposeDocument</c> uses one, for tests of what a write does when it is refused, or fails
/// halfway: Word itself fails only when it wants to. Every change can be made to fail (<see cref="FailChange"/>) and every
/// read of one kind (<see cref="FailReads"/>), and it keeps an undo list and undo records. The positions and texts are the
/// ones measured in Outlook's compose window on 2026-12-26 (<c>LiveDraftObjectProbeTests</c>): a cell mark is one position
/// and two characters, an inline picture is a slash, an Office object is a field whose code the text does not show. What
/// Word really does is that test's to say, never this one's.
/// </summary>
public sealed class FakeWordDocument
{
    private const char CellMark = '\a';

    private readonly List<State> _undo = new();
    private readonly List<State> _redo = new();
    private State _now = new(Array.Empty<Mark>(), new Dictionary<string, (int, int)>());
    private int _changes;
    private int _tables;
    private bool _recording;
    private bool _recorded;
    private readonly List<WordRange> _ranges = new();

    /// <summary>
    /// One document position: what Range.Text shows for it, the table, the inline shape and the equation it is in, and the
    /// shape's size in points.
    /// </summary>
    private readonly record struct Mark(
        string Shows, int Table = 0, int Shape = 0, bool Floating = false, int Equation = 0, float Width = 0, float Height = 0);

    private sealed record State(IReadOnlyList<Mark> Marks, IReadOnlyDictionary<string, (int Start, int End)> Bookmarks);

    /// <summary>The change that fails, counted from 1 since <see cref="CountFrom"/>; 0 for none.</summary>
    public int FailChange { get; set; }

    /// <summary>Every change from <see cref="FailChange"/> on fails, undo included.</summary>
    public bool FailsForGood { get; set; }

    /// <summary>The members that fail: "InlineShapes", "OMaths", "Tables", "WordOpenXML", "UndoRecord", "Undo", "Split".</summary>
    public HashSet<string> FailReads { get; } = new();

    /// <summary>The undo that fails, counted from 1; 0 for none.</summary>
    public int FailUndo { get; set; }

    private int _undone;

    /// <summary>How many changes were made since <see cref="CountFrom"/>.</summary>
    public int Changes => _changes;

    /// <summary>What a person can undo.</summary>
    public int UndoSteps => _undo.Count;

    /// <summary>The whole document as one line: its text, its objects and its bookmarks.</summary>
    public string Everything =>
        string.Concat(_now.Marks.Select(m => (m.Table > 0 ? "t" : string.Empty) + (m.Shape > 0 ? "s" : string.Empty) + m.Shows))
        + " " + string.Join(" ", _now.Bookmarks.OrderBy(b => b.Key, StringComparer.Ordinal).Select(b => b.Key + b.Value));

    public void CountFrom() => _changes = 0;

    // ------------------------------------------------------------------ building one

    /// <summary>
    /// A draft written as a person's: <c>|</c> ends a paragraph, <c>{P}</c> is a picture and <c>{P 320x200}</c> one whose size
    /// Word says, <c>{F}</c> a paragraph with a floating drawing, <c>{O}</c> an Office object, <c>{C}</c> a chart,
    /// <c>{E x=1}</c> an equation, <c>{T a;b/c;d}</c> a table, in which <c>^</c> is a picture. A signature and a quoted mail
    /// follow when given, each with its bookmark. Word's last paragraph mark is added.
    /// </summary>
    public static FakeWordDocument Draft(string draft, string? signature = null, string? quote = null)
    {
        FakeWordDocument document = new();
        List<Mark> marks = new();
        Dictionary<string, (int, int)> bookmarks = new();
        document.Append(marks, draft);
        foreach ((string name, string? text) in new[] { ("_MailAutoSig", signature), ("_MailOriginal", quote) })
        {
            if (text != null)
            {
                int start = marks.Count;
                document.Append(marks, text);
                bookmarks[name] = (start, marks.Count);
            }
        }

        marks.Add(new Mark("\r"));
        document._now = new State(marks, bookmarks);
        return document;
    }

    private void Append(List<Mark> marks, string text)
    {
        foreach (Match part in Regex.Matches(
            text, @"\{T (?<rows>[^}]*)\}|\{P (?<w>\d+)x(?<h>\d+)\}|\{E (?<e>[^}]*)\}|\{(?<kind>[PFOC])\}|(?<c>.)", RegexOptions.Singleline))
        {
            if (part.Groups["rows"].Success)
            {
                marks.AddRange(Table(part.Groups["rows"].Value.Split('/').Select(row => row.Split(';'))));
            }
            else if (part.Groups["w"].Success)
            {
                float Points(string group) => int.Parse(part.Groups[group].Value, CultureInfo.InvariantCulture) * 0.75f;
                marks.Add(new Mark("/", Shape: 3, Width: Points("w"), Height: Points("h")));
            }
            else if (part.Groups["e"].Success)
            {
                int equation = ++_tables;
                marks.AddRange(part.Groups["e"].Value.Select(c => new Mark(c.ToString(), Equation: equation)));
            }
            else if (part.Groups["kind"].Success)
            {
                switch (part.Groups["kind"].Value)
                {
                    case "P": marks.Add(new Mark("/", Shape: 3)); break;
                    case "C": marks.Add(new Mark("/", Shape: 12)); break;
                    case "F": marks.Add(new Mark(string.Empty, Floating: true)); break;
                    default:
                        // The field's marks and code, which the text does not show, and the object in its result.
                        marks.AddRange(Enumerable.Repeat(new Mark(string.Empty, Shape: 1), 5));
                        marks.Add(new Mark("\u0001", Shape: 1));
                        marks.Add(new Mark(string.Empty, Shape: 1));
                        break;
                }
            }
            else
            {
                marks.Add(new Mark(part.Value == "|" ? "\r" : part.Value));
            }
        }
    }

    private IEnumerable<Mark> Table(IEnumerable<IEnumerable<string>> rows)
    {
        int table = ++_tables;
        foreach (IEnumerable<string> row in rows)
        {
            foreach (string cell in row)
            {
                foreach (char c in cell)
                {
                    yield return c == '^' ? new Mark("/", table, Shape: 3) : new Mark(c.ToString(), table);
                }

                yield return new Mark("\r" + CellMark, table);
            }

            yield return new Mark("\r" + CellMark, table);
        }
    }

    // ------------------------------------------------------------------ Word's members

    public WordApplication Application => new(this);

    public WordRange Content => new(this, 0, _now.Marks.Count);

    public WordBookmarks Bookmarks => new(this);

    /// <summary>Anchors a floating drawing at a position, without a character of its own there.</summary>
    public void Float(int at) => Change(now => now with { Marks = now.Marks.Select((m, i) => i == at ? m with { Floating = true } : m).ToList() });

    /// <summary>What a person selected, and Word's kind and story of it: 2 and 1 are text in the mail itself.</summary>
    public void Select(int start, int end, int type = 2, int story = 1) => _selected = (start, end, type, story);

    private (int Start, int End, int Type, int Story) _selected;

    /// <summary>The document whose window was worked in last, when that is not this one's.</summary>
    public FakeWordDocument? SelectedIn { get; set; }

    public WordList InlineShapes => Content.InlineShapes;

    public WordList Shapes => new(Floating(0, _now.Marks.Count));

    public WordList Paragraphs => Content.Paragraphs;

    public WordRange Range(int start, int end)
    {
        if (start < 0 || end < start || end > _now.Marks.Count)
        {
            throw Failure("a range out of the document");
        }

        WordRange range = new(this, start, end);
        _ranges.Add(range);
        return range;
    }

    public bool Undo(int times)
    {
        FailIf("Undo");
        if (++_undone == FailUndo)
        {
            throw Failure("Undo");
        }

        return Move(_undo, _redo, times);
    }

    public bool Redo(int times) => Move(_redo, _undo, times);

    private bool Move(List<State> from, List<State> to, int times)
    {
        if (from.Count < times)
        {
            return false;
        }

        for (int i = 0; i < times; i++)
        {
            to.Add(_now);
            _now = from[^1];
            from.RemoveAt(from.Count - 1);
        }

        return true;
    }

    // ------------------------------------------------------------------ changes

    private static COMException Failure(string what) => new(what, unchecked((int)0x800A1066));

    private void FailIf(string member)
    {
        if (FailReads.Contains(member))
        {
            throw Failure(member);
        }
    }

    /// <summary>One change: an undo step of its own, or part of the undo record that is open.</summary>
    private void Change(Func<State, State> change)
    {
        _changes++;
        if (FailChange > 0 && (_changes == FailChange || (FailsForGood && _changes > FailChange)))
        {
            throw Failure("the change " + _changes.ToString(CultureInfo.InvariantCulture));
        }

        State next = change(_now);
        if (!_recording || !_recorded)
        {
            _undo.Add(_now);
            _recorded = _recording;
        }

        _redo.Clear();
        _now = next;
    }

    /// <summary>Puts <paramref name="marks"/> in place of [start, end). What is put at a bookmark's start goes into it.</summary>
    /// <remarks>A range somebody holds moves along, as Word's do.</remarks>
    private void Replace(int start, int end, IReadOnlyList<Mark> marks)
    {
        int moved = marks.Count - (end - start);
        int Shift(int at) => at >= end && at > start ? at + moved : Math.Min(at, start + marks.Count);
        Change(now => new State(
            now.Marks.Take(start).Concat(marks).Concat(now.Marks.Skip(end)).ToList(),
            now.Bookmarks.ToDictionary(b => b.Key, b => (Shift(b.Value.Start), Shift(b.Value.End)))));
        foreach (WordRange range in _ranges)
        {
            range.Move(Shift(range.Start), Shift(range.End));
        }
    }

    /// <summary>A line feed is a paragraph to Word as well.</summary>
    private static IReadOnlyList<Mark> Marks(string text) =>
        text.Replace("\r\n", "\r", StringComparison.Ordinal).Replace('\n', '\r').Select(c => new Mark(c.ToString())).ToList();

    private IEnumerable<object> Floating(int start, int end) =>
        Enumerable.Range(start, end - start).Where(i => _now.Marks[i].Floating).Select(i => (object)Range(i, i + 1));

    private IEnumerable<(int Start, int End, int Value)> Runs(int start, int end, Func<Mark, int> of)
    {
        for (int i = start; i < end; i++)
        {
            int value = of(_now.Marks[i]);
            if (value == 0)
            {
                continue;
            }

            int from = i;
            int to = i + 1;
            bool single = _now.Marks[i].Shows == "/" && of(_now.Marks[i]) == _now.Marks[i].Shape;
            while (!single && from > 0 && of(_now.Marks[from - 1]) == value)
            {
                from--;
            }

            while (!single && to < _now.Marks.Count && of(_now.Marks[to]) == value)
            {
                to++;
            }

            yield return (from, to, value);
            i = to - 1;
        }
    }

    // ------------------------------------------------------------------ the objects Word hands out

    public sealed class WordList
    {
        private readonly List<object> _items;

        internal WordList(IEnumerable<object> items) => _items = items.ToList();

        public int Count => _items.Count;

        [System.Runtime.CompilerServices.IndexerName("At")]
        public object this[int index] => _items[index - 1];

        public object Item(int index) => _items[index - 1];
    }

    public sealed class WordApplication
    {
        private readonly FakeWordDocument _document;

        internal WordApplication(FakeWordDocument document) => _document = document;

        public WordUndoRecord UndoRecord
        {
            get
            {
                _document.FailIf("UndoRecord");
                return new WordUndoRecord(_document);
            }
        }

        public WordSelection Selection => new(_document);
    }

    public sealed class WordSelection
    {
        private readonly FakeWordDocument _document;

        internal WordSelection(FakeWordDocument document) => _document = document;

        public FakeWordDocument Document => _document.SelectedIn ?? _document;

        public int Type => _document._selected.Type;

        public WordRange Range
        {
            get
            {
                WordRange range = _document.Range(_document._selected.Start, _document._selected.End);
                range.StoryType = _document._selected.Story;
                return range;
            }
        }
    }

    public sealed class WordUndoRecord
    {
        private readonly FakeWordDocument _document;

        internal WordUndoRecord(FakeWordDocument document) => _document = document;

        public void StartCustomRecord(string name) => (_document._recording, _document._recorded) = (true, false);

        public void EndCustomRecord() => _document._recording = false;
    }

    public sealed class WordRange
    {
        private readonly FakeWordDocument _document;

        internal WordRange(FakeWordDocument document, int start, int end) => (_document, Start, End) = (document, start, end);

        public int Start { get; private set; }

        public int End { get; private set; }

        public int StoryType { get; internal set; } = 1;

        internal void Move(int start, int end) => (Start, End) = (start, end);

        public string Text
        {
            get => string.Concat(_document._now.Marks.Skip(Start).Take(End - Start).Select(m => m.Shows));
            set
            {
                IReadOnlyList<Mark> marks = Marks(value);
                _document.Replace(Start, End, marks);
                End = Start + marks.Count;
            }
        }

        public string WordOpenXML
        {
            get
            {
                _document.FailIf("WordOpenXML");
                IEnumerable<Mark> marks = _document._now.Marks.Skip(Start).Take(End - Start).ToList();
                return "<w:styles><w:tblPr/></w:styles><w:body>" + (marks.Any(m => m.Table > 0) ? "<w:tbl>" : string.Empty)
                    + (marks.Any(m => m.Equation > 0) ? "<m:oMath>" : string.Empty)
                    + (marks.Any(m => m.Shape > 0 || m.Floating) ? "<w:drawing>" : string.Empty) + "</w:body>";
            }
        }

        public WordList InlineShapes
        {
            get
            {
                _document.FailIf("InlineShapes");
                return new WordList(_document.Runs(Start, End, m => m.Shape)
                    .Select(r => (object)new WordShape(_document, r.Start, r.End, r.Value)));
            }
        }

        public WordList OMaths
        {
            get
            {
                _document.FailIf("OMaths");
                return new WordList(_document.Runs(Start, End, m => m.Equation)
                    .Select(r => (object)new WordEquation(_document, r.Start, r.End)));
            }
        }

        public WordList Fields => new(Array.Empty<object>());

        public WordList ShapeRange => new(_document.Floating(Start, End));

        public WordList Tables
        {
            get
            {
                _document.FailIf("Tables");
                return new WordList(_document.Runs(Start, End, m => m.Table)
                    .Select(r => (object)new WordTable(_document, r.Start, r.End)));
            }
        }

        public WordList Paragraphs
        {
            get
            {
                List<object> paragraphs = new();
                int from = Start;
                while (from > 0 && !_document._now.Marks[from - 1].Shows.StartsWith('\r'))
                {
                    from--;
                }

                for (int i = from; i < _document._now.Marks.Count; i++)
                {
                    if (_document._now.Marks[i].Shows.StartsWith('\r'))
                    {
                        paragraphs.Add(new WordParagraph(_document, from, i + 1));
                        from = i + 1;
                        if (from >= End)
                        {
                            break;
                        }
                    }
                }

                return new WordList(paragraphs);
            }
        }

        public int Delete()
        {
            _document.Replace(Start, End, Array.Empty<Mark>());
            End = Start;
            return 1;
        }

        public void InsertBefore(string text)
        {
            IReadOnlyList<Mark> marks = Marks(text);
            _document.Replace(Start, Start, marks);
            End += marks.Count;
        }

        /// <summary>Word's HTML converter, for paragraphs, plain text and tables.</summary>
        public void InsertFile(string path, object range, bool confirm, bool link, bool attachment)
        {
            string html = File.ReadAllText(path);
            Match body = Regex.Match(html, "<body[^>]*>(?<in>.*)</body>", RegexOptions.Singleline);
            string text = body.Success ? body.Groups["in"].Value : html;
            List<Mark> marks = new();
            foreach (Match part in Regex.Matches(text, "<table.*?</table>|<p[^>]*>(?<p>.*?)</p>", RegexOptions.Singleline))
            {
                if (part.Groups["p"].Success)
                {
                    marks.AddRange(Marks(Plain(part.Groups["p"].Value) + "\r"));
                    continue;
                }

                marks.AddRange(_document.Table(Regex.Matches(part.Value, "<tr.*?</tr>", RegexOptions.Singleline)
                    .Select(row => Regex.Matches(row.Value, "<t[dh][^>]*>(?<c>.*?)</t[dh]>", RegexOptions.Singleline)
                        .Select(cell => Plain(cell.Groups["c"].Value)))));
            }

            _document.Replace(Start, End, marks);
        }

        private static string Plain(string html) => System.Net.WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]+>", string.Empty)).Trim('\r', '\n');
    }

    public sealed class WordShape
    {
        private readonly FakeWordDocument _document;
        private readonly int _start;
        private readonly int _end;

        internal WordShape(FakeWordDocument document, int start, int end, int type) =>
            (_document, _start, _end, Type) = (document, start, end, type);

        public int Type { get; }

        public float Width => _document._now.Marks[_start].Width;

        public float Height => _document._now.Marks[_start].Height;

        public object? LinkFormat => null;

        public WordRange Range => _document.Range(_start, _end);
    }

    public sealed class WordEquation
    {
        private readonly FakeWordDocument _document;
        private readonly int _start;
        private readonly int _end;

        internal WordEquation(FakeWordDocument document, int start, int end) => (_document, _start, _end) = (document, start, end);

        public WordRange Range => _document.Range(_start, _end);
    }

    public sealed class WordTable
    {
        private readonly FakeWordDocument _document;
        private readonly int _start;
        private readonly int _end;

        internal WordTable(FakeWordDocument document, int start, int end) => (_document, _start, _end) = (document, start, end);

        public WordRange Range => _document.Range(_start, _end);

        public void Delete() => _document.Replace(_start, _end, Array.Empty<Mark>());

        /// <summary>Before its first row, which leaves the table whole and puts an empty paragraph above it.</summary>
        public WordTable Split(int beforeRow)
        {
            _document.FailIf("Split");
            _document.Replace(_start, _start, Marks("\r"));
            return this;
        }
    }

    public sealed class WordParagraph
    {
        private readonly FakeWordDocument _document;
        private readonly int _start;
        private readonly int _end;

        internal WordParagraph(FakeWordDocument document, int start, int end) => (_document, _start, _end) = (document, start, end);

        public WordRange Range => _document.Range(_start, _end);

        public object Style
        {
            set => _document.Change(now => now);
        }

        public WordBorders Borders => new();

        public void Reset() => _document.Change(now => now);
    }

    public sealed class WordBorders
    {
        public int Enable { get; set; }
    }

    public sealed class WordBookmarks
    {
        private readonly FakeWordDocument _document;

        internal WordBookmarks(FakeWordDocument document) => _document = document;

        public bool ShowHidden { get; set; }

        public FakeWordDocument Parent => _document;

        public bool Exists(string name) => ShowHidden && _document._now.Bookmarks.ContainsKey(name);

        public WordBookmark Item(string name) => new(_document, name);

        public WordBookmark Add(string name, object range)
        {
            WordRange at = (WordRange)range;
            Set(_document, name, (at.Start, at.End));
            return new WordBookmark(_document, name);
        }

        internal static void Set(FakeWordDocument document, string name, (int, int)? span)
        {
            document.Change(now =>
            {
                Dictionary<string, (int, int)> bookmarks = now.Bookmarks.ToDictionary(b => b.Key, b => b.Value);
                _ = bookmarks.Remove(name);
                if (span is { } at)
                {
                    bookmarks[name] = at;
                }

                return new State(now.Marks, bookmarks);
            });
        }
    }

    public sealed class WordBookmark
    {
        private readonly FakeWordDocument _document;
        private readonly string _name;

        internal WordBookmark(FakeWordDocument document, string name) => (_document, _name) = (document, name);

        public WordRange Range => _document.Range(_document._now.Bookmarks[_name].Start, _document._now.Bookmarks[_name].End);

        public void Delete() => WordBookmarks.Set(_document, _name, null);
    }
}
