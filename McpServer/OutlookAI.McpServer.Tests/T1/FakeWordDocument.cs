// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A Word document as far as <c>ComposeDocument</c> uses one, for tests of a write that is refused or fails halfway, which Word
/// itself does only when it wants to. Every change can be made to fail (<see cref="FailChange"/>) and every read of one kind
/// (<see cref="FailReads"/>), and it keeps an undo list and undo records. The positions and texts are those of Outlook's compose
/// window: a cell mark is one position and two characters, an inline picture is a slash, an Office object is a field whose code
/// the text does not show. What Word really does is for <c>T2/LiveDraftEditTests</c> to say, never for this one.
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
    /// One document position: what Range.Text shows for it; the table, the inline shape and the equation it is in, and the
    /// shape's size in points; what it shows when field codes are asked for; its format; for a paragraph mark, the
    /// paragraph's place in a list, whether it is centred, its style, whether it has space around it that no style gave it, and
    /// whether it runs from right to left and stands at that side; and the shape's number, from 1 in the order they were put in.
    /// </summary>
    private readonly record struct Mark(
        string Shows, int Table = 0, int Shape = 0, bool Floating = false, int Equation = 0, float Width = 0, float Height = 0,
        string? Code = null, bool Bold = false, bool Italic = false, int List = 0, int Level = 0, bool Centred = false, int Number = 0, bool Hidden = false,
        string? Style = null, bool Spaced = false, bool RightToLeft = false, bool AtTheRight = false)
    {
        public bool EndsAParagraph => Shows.StartsWith('\r');
    }

    private sealed record State(IReadOnlyList<Mark> Marks, IReadOnlyDictionary<string, (int Start, int End)> Bookmarks);

    /// <summary>The change that fails, counted from 1 since <see cref="CountFrom"/>; 0 for none.</summary>
    public int FailChange { get; set; }

    /// <summary>What a change that fails throws, where it is not Word's own refusal: a full disk is no failure of Word's.</summary>
    public Func<Exception>? FailsWith { get; set; }

    /// <summary>The members that fail: "InlineShapes", "OMaths", "Tables", "WordOpenXML", "EnhMetaFileBits", "AnchorID",
    /// "UndoRecord", "Undo", "Split", "Style", "TrackRevisions".</summary>
    public HashSet<string> FailReads { get; } = new();

    /// <summary>
    /// False when what is changed from here on is no part of the undo record that is open, though Word says that it records: the
    /// record is the one of all of Word, and a key typed in another mail is in it.
    /// </summary>
    public bool RecordGroups { get; set; } = true;

    /// <summary>Word's "Track Changes": what is taken out then stays in the document, struck through.</summary>
    public bool TrackRevisions
    {
        get
        {
            FailIf("TrackRevisions");
            return _tracks;
        }

        set
        {
            FailIf("TrackRevisions");
            _tracks = value;
        }
    }

    private bool _tracks;

    /// <summary>How many characters of text Word was asked for.</summary>
    public long CharactersRead { get; private set; }

    /// <summary>The files of the pictures, by the shape's number. One without a file is only linked, and Word draws it.</summary>
    public Dictionary<int, byte[]> Files { get; } = new();

    /// <summary>The pictures and Office objects that are a link to a file or an address, by their number: such a one has a link to break.</summary>
    public HashSet<int> Linked { get; } = new();

    /// <summary>The linked pictures whose link Word refuses to break, by their number.</summary>
    public HashSet<int> StaysLinked { get; } = new();

    /// <summary>Where a linked picture comes from, by its number, for one that is not a file on this PC.</summary>
    public Dictionary<int, string> Addresses { get; } = new();

    /// <summary>How large a linked picture is shown, in per cent of its own size, by its number; 100 for the others.</summary>
    public Dictionary<int, float> Scales { get; } = new();

    /// <summary>What Word draws of a shape in the place of its number, by the shape's number.</summary>
    public Dictionary<int, byte[]> Drawings { get; } = new();

    /// <summary>
    /// How often a shape was changed, by its number. As in Word (Office LTSC 2024), a picture gets another edit number every time, a
    /// chart keeps the one it has, and an Office object has none. An Office object's other number does not change either; here every
    /// such object has the same one, which is the worst there can be.
    /// </summary>
    public Dictionary<int, int> Edits { get; } = new();

    /// <summary>The shapes that came with the HTML of a mail, by their number: their edit number is 0.</summary>
    public HashSet<int> FromHtml { get; } = new();

    /// <summary>A Word that has other numbers for a shape at every look, which no Word that was measured does.</summary>
    public bool NewNumbersAtEveryLook { get; set; }

    /// <summary>The pictures that Word leaves out of the XML of a range that begins with them, by their number.</summary>
    public HashSet<int> LeftOutAtTheStart { get; } = new();

    private int _looks;

    /// <summary>What Word was asked that takes it long, in order: "xml 0-1" and "drawing 0-1", with the positions.</summary>
    public List<string> Slow { get; } = new();

    private int _shapes;

    /// <summary>What a range answers for a list and other paragraphs together; Word answers 5.</summary>
    public int MixedListType { get; set; } = 5;

    /// <summary>
    /// Whether a list says by its type that it is bulleted (2) or numbered (3), as Word's documentation has it. In a mail Word
    /// answers 4 for every list, also for one with levels, and only the level says which it is.
    /// </summary>
    public bool ListsSayTheirKind { get; set; }

    /// <summary>The undo that fails, counted from 1; 0 for none.</summary>
    public int FailUndo { get; set; }

    private int _undone;

    /// <summary>How many changes were made since <see cref="CountFrom"/>.</summary>
    public int Changes => _changes;

    /// <summary>What a person can undo.</summary>
    public int UndoSteps => _undo.Count;

    /// <summary>The whole document as one line: its text, its objects and its bookmarks.</summary>
    public string Everything =>
        string.Concat(_now.Marks.Select(m => (m.Table > 0 ? "t" : string.Empty) + (m.Shape > 0 ? "s" : string.Empty) + (m.Floating ? "f" : string.Empty) + m.Shows))
        + " " + string.Join(" ", _now.Bookmarks.OrderBy(b => b.Key, StringComparer.Ordinal).Select(b => b.Key + b.Value));

    /// <summary>
    /// The text with its format, a paragraph a line: <c>&lt;b&gt;</c>, <c>&lt;i&gt;</c>, a link as <c>[text|address]</c>, and
    /// <c>o1</c> or <c>n1</c> before an item of a list, with its level, <c>c</c> before a centred paragraph, and <c>~</c> where a
    /// floating drawing is anchored. What is hidden is in <c>&lt;h&gt;</c>, and <c>h</c> stands before a paragraph whose mark is.
    /// </summary>
    public string Formatted
    {
        get
        {
            StringBuilder text = new();
            string paragraph = string.Empty;
            string code = string.Empty;
            Mark last = new(string.Empty);
            foreach (Mark mark in _now.Marks)
            {
                foreach ((bool now, bool before, string tag) in new[] { (mark.Bold, last.Bold, "b>"), (mark.Italic, last.Italic, "i>"), (mark.Hidden && !mark.EndsAParagraph, last.Hidden && !last.EndsAParagraph, "h>") })
                {
                    paragraph += now == before || mark.Code != null ? string.Empty : now ? "<" + tag : "</" + tag;
                }

                code += mark.Code;
                paragraph += mark.Code == "\u0013" ? "[" : mark.EndsAParagraph ? string.Empty : mark.Floating ? "~" : mark.Shows;
                if (mark.Code == "\u0015")
                {
                    paragraph += "|" + code.Split('"')[1] + "]";
                    code = string.Empty;
                }

                if (mark.EndsAParagraph)
                {
                    _ = text.Append(mark.Hidden ? "h " : string.Empty).Append(mark.Centred ? "c " : string.Empty).Append(mark.List == BulletList ? "o" + mark.Level + " " : mark.List == NumberList ? "n" + mark.Level + " " : string.Empty)
                        .Append(paragraph).Append(mark.Table > 0 ? ';' : '\n');
                    paragraph = string.Empty;
                }

                last = mark.Code != null ? last : mark;
            }

            return text.ToString();
        }
    }

    /// <summary>
    /// What each paragraph is, as <c>text: style</c>, with what was set on it alone: "spaced", "right to left" and "at the right".
    /// </summary>
    public IReadOnlyList<string> Looks
    {
        get
        {
            List<string> looks = new();
            string text = string.Empty;
            foreach (Mark mark in _now.Marks)
            {
                if (!mark.EndsAParagraph)
                {
                    text += mark.Shows;
                    continue;
                }

                looks.Add(text + ": " + (mark.Style ?? "Normal") + (mark.Spaced ? ", spaced" : string.Empty)
                    + (mark.RightToLeft ? ", right to left" : string.Empty) + (mark.AtTheRight ? ", at the right" : string.Empty));
                text = string.Empty;
            }

            return looks;
        }
    }

    private const int BulletList = 2;
    private const int NumberList = 3;

    public void CountFrom() => _changes = 0;

    // ------------------------------------------------------------------ building one

    /// <summary>
    /// A draft written as a person's: <c>|</c> ends a paragraph, <c>{P}</c> is a picture and <c>{P 320x200}</c> one whose size
    /// Word says, <c>{F}</c> a drawing that floats beside the text, anchored there, <c>{O}</c> an Office object, <c>{C}</c> a chart,
    /// all with a size like a picture, <c>{F 320x200}</c> a picture that floats, <c>{R 600x2}</c> a line across the page,
    /// <c>{E x=1}</c> an equation, <c>{H}</c> a position Word has no character for, <c>{h}</c> an empty paragraph that is hidden,
    /// <c>{T a;b/c;d}</c> a table, in which <c>^</c> is a picture, <c>{B words}</c> bold, <c>{I words}</c> italic,
    /// <c>{L address words}</c> a link, whose words may be none or hold a <c>|</c>. <c>{o1}</c> or <c>{n1}</c> makes the paragraph
    /// it starts an item, bulleted or numbered, of that level, <c>{c}</c> centres it, <c>{w}</c> gives it the style and the space of a
    /// web page's, as a signature's has, and <c>{r}</c> has it run from right to left. A signature and a quoted mail follow when
    /// given, each with its bookmark. Word's last paragraph mark is added, with the look of the paragraph the text ends in.
    /// </summary>
    public static FakeWordDocument Draft(string draft, string? signature = null, string? quote = null)
    {
        FakeWordDocument document = new();
        List<Mark> marks = new();
        Dictionary<string, (int, int)> bookmarks = new();
        Mark last = document.Append(marks, draft);
        foreach ((string name, string? text) in new[] { ("_MailAutoSig", signature), ("_MailOriginal", quote) })
        {
            if (text != null)
            {
                int start = marks.Count;
                last = document.Append(marks, text);
                bookmarks[name] = (start, marks.Count);
            }
        }

        marks.Add(last with { Shows = "\r" });
        document._now = new State(marks, bookmarks);
        return document;
    }

    /// <summary>The start of a link's field: a mark, its code, one position a character, and a mark.</summary>
    private static IEnumerable<Mark> LinkTo(string address)
    {
        foreach (char c in "\u0013 HYPERLINK \"" + address + "\" \u0014")
        {
            yield return new Mark(string.Empty, Code: c.ToString());
        }
    }

    /// <summary>Adds the text, and says what paragraph it ends in, when that has no mark yet.</summary>
    private Mark Append(List<Mark> marks, string text)
    {
        Mark item = new(string.Empty);
        foreach (Match part in Regex.Matches(
            text,
            @"\{T (?<rows>[^}]*)\}|\{(?<sized>[POCRF]) (?<w>\d+)x(?<h>\d+)\}|\{E (?<e>[^}]*)\}|\{(?<kind>[PFOCH])\}|\{(?<how>[BI]) (?<words>[^}]*)\}"
                + @"|\{L (?<to>\S+) (?<link>[^}]*)\}|\{(?<list>[on])(?<level>\d)\}|(?<centred>\{c\})|(?<web>\{w\})|(?<right>\{r\})|(?<hidden>\{h\})|(?<c>.)",
            RegexOptions.Singleline))
        {
            if (part.Groups["rows"].Success)
            {
                marks.AddRange(Table(part.Groups["rows"].Value.Split('/').Select(row => row.Split(';'))));
            }
            else if (part.Groups["w"].Success)
            {
                float Points(string group) => int.Parse(part.Groups[group].Value, CultureInfo.InvariantCulture) * 0.75f;
                string sized = part.Groups["sized"].Value;
                marks.AddRange(sized == "O" ? Workbook(Points("w"), Points("h"))
                    : sized == "F" ? new[] { new Mark(string.Empty, Floating: true, Width: Points("w"), Height: Points("h"), Number: ++_shapes) }
                    : new[] { new Mark("/", Shape: sized == "P" ? 3 : sized == "C" ? 12 : 6, Width: Points("w"), Height: Points("h"), Number: ++_shapes) });
            }
            else if (part.Groups["e"].Success)
            {
                int equation = ++_tables;
                marks.AddRange(part.Groups["e"].Value.Select(c => new Mark(c.ToString(), Equation: equation)));
            }
            else if (part.Groups["how"].Success)
            {
                marks.AddRange(part.Groups["words"].Value.Select(c =>
                    new Mark(c.ToString(), Bold: part.Groups["how"].Value == "B", Italic: part.Groups["how"].Value == "I")));
            }
            else if (part.Groups["to"].Success)
            {
                marks.AddRange(LinkTo(part.Groups["to"].Value));
                marks.AddRange(Marks(part.Groups["link"].Value.Replace('|', '\r')));
                marks.Add(new Mark(string.Empty, Code: "\u0015"));
            }
            else if (part.Groups["list"].Success)
            {
                item = new Mark(string.Empty, List: part.Groups["list"].Value == "o" ? BulletList : NumberList, Level: part.Groups["level"].Value[0] - '0');
            }
            else if (part.Groups["hidden"].Success)
            {
                marks.Add(new Mark("\r", Hidden: true));
            }
            else if (part.Groups["centred"].Success)
            {
                item = new Mark(string.Empty, Centred: true);
            }
            else if (part.Groups["web"].Success)
            {
                item = OfTheWeb(item);
            }
            else if (part.Groups["right"].Success)
            {
                item = item with { RightToLeft = true, AtTheRight = true };
            }
            else if (part.Groups["kind"].Success)
            {
                switch (part.Groups["kind"].Value)
                {
                    case "P": marks.Add(new Mark("/", Shape: 3, Number: ++_shapes)); break;
                    case "C": marks.Add(new Mark("/", Shape: 12, Number: ++_shapes)); break;
                    case "H": marks.Add(new Mark(string.Empty)); break;
                    case "F": marks.Add(new Mark(string.Empty, Floating: true, Number: ++_shapes)); break;
                    default: marks.AddRange(Workbook(0, 0)); break;
                }
            }
            else
            {
                bool ends = part.Value == "|";
                marks.Add(ends ? item with { Shows = "\r" } : new Mark(part.Value));
                item = ends ? new Mark(string.Empty) : item;
            }
        }

        return item;
    }

    private static Mark OfTheWeb(Mark paragraph) => paragraph with { Style = "Normal (Web)", Spaced = true };

    /// <summary>The field's marks and code, which the text does not show, and the object in its result.</summary>
    private IEnumerable<Mark> Workbook(float width, float height)
    {
        Mark mark = new(string.Empty, Shape: 1, Width: width, Height: height, Number: ++_shapes);
        return Enumerable.Repeat(mark, 5).Append(mark with { Shows = "\u0001" }).Append(mark);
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
                    yield return c == '^' ? new Mark("/", table, Shape: 3, Width: 96, Height: 48, Number: ++_shapes) : new Mark(c.ToString(), table);
                }

                yield return new Mark("\r" + CellMark, table, Style: "Cell", Spaced: true);
            }

            yield return new Mark("\r" + CellMark, table, Style: "Cell", Spaced: true);
        }
    }

    // ------------------------------------------------------------------ Word's members

    public WordApplication Application => new(this);

    public WordRange Content => new(this, 0, _now.Marks.Count);

    public WordBookmarks Bookmarks => new(this);

    /// <summary>What a person types in the middle of a write: right after the change counted so, those keys at that place.</summary>
    public (int AfterChange, int At, string Keys)? TypedMeanwhile { get; set; }

    /// <summary>
    /// What a person does between two calls: asked with "begin" before an undo record begins, "end" after it ended, and "undo"
    /// after each undo.
    /// </summary>
    public Action<string>? Meanwhile { get; set; }

    /// <summary>Puts something in, written as for <see cref="Draft"/>: what a person does while the AI is at work.</summary>
    public void Put(int at, string what)
    {
        List<Mark> marks = new();
        _ = Append(marks, what);
        Replace(at, at, marks);
    }

    /// <summary>What a person types: as in Word, keys with nothing in between are one undo step together.</summary>
    public void Type(int at, string keys)
    {
        bool goesOn = _typing;
        Put(at, keys);
        if (goesOn)
        {
            _undo.RemoveAt(_undo.Count - 1);
        }

        _typing = !_recording;
    }

    private bool _typing;

    /// <summary>Anchors a floating drawing at a character, without a position of its own: nobody has seen Word do that.</summary>
    public void Float(int at) => Change(now => now with { Marks = now.Marks.Select((m, i) => i == at ? m with { Floating = true } : m).ToList() });

    public WordHyperlinks Hyperlinks => new(this);

    /// <summary>What a person selected, and Word's kind and story of it: 2 and 1 are text in the mail itself.</summary>
    public void Select(int start, int end, int type = 2, int story = 1) => _selected = (start, end, type, story);

    private (int Start, int End, int Type, int Story) _selected;

    /// <summary>The document whose window was worked in last, when that is not this one's.</summary>
    public FakeWordDocument? SelectedIn { get; set; }

    public WordList InlineShapes => Content.InlineShapes;

    /// <summary>True for the document of a draft that is opened unseen: Word has its floating drawings, and refuses to say what each is.</summary>
    public bool IsUnseen { get; set; }

    /// <summary>After how many changes such a document says it all the same; 0 for never.</summary>
    public int SaysWhatFloatsAfter { get; set; }

    private bool SaysWhatFloats => !IsUnseen || (SaysWhatFloatsAfter > 0 && _changes >= SaysWhatFloatsAfter);

    /// <summary>A range has no list of its own here: in the document of a draft opened unseen Word's is empty.</summary>
    public WordList Shapes => new(_now.Marks.Select((mark, i) => (mark, i)).Where(m => m.mark.Floating).Select(m => (object)new WordFloatingShape(this, m.i)));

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

        bool moved = Move(_undo, _redo, times);
        Meanwhile?.Invoke("undo");
        return moved;
    }

    public bool Redo(int times) => Move(_redo, _undo, times);

    private bool Move(List<State> from, List<State> to, int times)
    {
        if (from.Count < times)
        {
            return false;
        }

        _typing = false;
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
        if (FailChange > 0 && _changes == FailChange)
        {
            throw FailsWith?.Invoke() ?? Failure("the change " + _changes.ToString(CultureInfo.InvariantCulture));
        }

        State next = change(_now);
        if (!_recording || !_recorded || !RecordGroups)
        {
            _undo.Add(_now);
            _recorded = _recording;
        }

        _redo.Clear();
        _typing = false;
        _now = next;
        if (TypedMeanwhile is (int after, int at, string keys) && after == _changes)
        {
            TypedMeanwhile = null;
            Put(at, keys);
        }
    }

    /// <summary>Puts <paramref name="marks"/> in place of [start, end). What is put at a bookmark's start goes into it.</summary>
    /// <remarks>
    /// A range somebody holds moves along, as Word's do. A mark at one place, with nothing in it, goes with the text it stands in
    /// or before when that is replaced, which Word does too.
    /// </remarks>
    private void Replace(int start, int end, IReadOnlyList<Mark> marks)
    {
        start = _tracks ? end : start;
        int moved = marks.Count - (end - start);
        int Shift(int at) => at >= end && at > start ? at + moved : Math.Min(at, start + marks.Count);
        Change(now => new State(
            now.Marks.Take(start).Concat(marks).Concat(now.Marks.Skip(end)).ToList(),
            now.Bookmarks.Where(b => b.Value.Start != b.Value.End || b.Value.Start < start || b.Value.Start >= end)
                .ToDictionary(b => b.Key, b => (Shift(b.Value.Start), Shift(b.Value.End)))));
        foreach (WordRange range in _ranges)
        {
            range.Move(Shift(range.Start), Shift(range.End));
        }
    }

    /// <summary>
    /// New text in the format Word gives it: that of what it takes the place of, or of the character before it; and a new
    /// paragraph is what the one it came into is. Written where a table starts, it is in that table's first cell.
    /// </summary>
    private IReadOnlyList<Mark> Marks(string text, int start, int end)
    {
        Mark format = end > start || start == 0 || _now.Marks[start - 1].EndsAParagraph ? _now.Marks[start] : _now.Marks[start - 1];
        Mark paragraph = _now.Marks.Skip(end).First(m => m.EndsAParagraph);
        return Marks(text).Select(m => m.EndsAParagraph
            ? m with
            {
                Table = _now.Marks[start].Table, List = paragraph.List, Level = paragraph.Level, Centred = paragraph.Centred, Hidden = format.Hidden,
                Style = paragraph.Style, Spaced = paragraph.Spaced, RightToLeft = paragraph.RightToLeft, AtTheRight = paragraph.AtTheRight,
            }
            : m with { Table = _now.Marks[start].Table, Bold = format.Bold, Italic = format.Italic, Hidden = format.Hidden }).ToList();
    }

    private void Set(int start, int end, Func<Mark, Mark> to, IReadOnlyList<int>? only = null) => Change(now => now with
    {
        Marks = now.Marks.Select((m, i) => i >= start && i < end && only?.Contains(i) != false ? to(m) : m).ToList(),
    });

    /// <summary>The marks of the paragraphs [start, end) touches, as positions.</summary>
    private IReadOnlyList<int> ParagraphMarks(int start, int end)
    {
        List<int> marks = new();
        for (int i = start; i < _now.Marks.Count; i++)
        {
            if (_now.Marks[i].EndsAParagraph)
            {
                marks.Add(i);
                if (i >= end - 1)
                {
                    break;
                }
            }
        }

        return marks;
    }

    /// <summary>A line feed is a paragraph to Word as well.</summary>
    private static IReadOnlyList<Mark> Marks(string text) =>
        text.Replace("\r\n", "\r", StringComparison.Ordinal).Replace('\n', '\r').Select(c => new Mark(c.ToString())).ToList();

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

        public bool IsRecordingCustomRecord => _document._recording;

        public void StartCustomRecord(string name)
        {
            _document.Meanwhile?.Invoke("begin");
            (_document._recording, _document._recorded, _document._typing) = (true, false, false);
        }

        public void EndCustomRecord()
        {
            _document._recording = false;
            _document.Meanwhile?.Invoke("end");
        }
    }

    public sealed class WordRange
    {
        private readonly FakeWordDocument _document;

        internal WordRange(FakeWordDocument document, int start, int end) => (_document, Start, End) = (document, start, end);

        public int Start { get; private set; }

        public int End { get; private set; }

        public int StoryType { get; internal set; } = 1;

        /// <summary>A field's code, whose text is the code.</summary>
        internal bool OfCode { get; init; }

        internal void Move(int start, int end) => (Start, End) = (start, end);

        public string Text
        {
            get
            {
                // Asked for the codes of fields, Word shows them in the place of what the fields show.
                StringBuilder text = new();
                bool inResult = false;
                foreach (Mark mark in _document._now.Marks.Skip(Start).Take(End - Start))
                {
                    if (mark.Hidden && !TextRetrievalMode.IncludeHiddenText)
                    {
                        continue;
                    }

                    if (OfCode || !TextRetrievalMode.IncludeFieldCodes)
                    {
                        _ = text.Append(OfCode ? mark.Code : mark.Shows);
                        continue;
                    }

                    bool between = mark.Code == "\u0014";
                    inResult = between || (inResult && mark.Code != "\u0015");
                    _ = inResult ? text : text.Append(mark.Code ?? mark.Shows);
                }

                _document.CharactersRead += text.Length;
                return text.ToString();
            }

            set
            {
                IReadOnlyList<Mark> marks = _document.Marks(value, Start, UpToTheLastMark);
                _document.Replace(Start, UpToTheLastMark, marks);
                End = Start + marks.Count;
            }
        }

        /// <summary>The document's last paragraph mark cannot be written over or deleted.</summary>
        private int UpToTheLastMark => Math.Max(Start, Math.Min(End, _document._now.Marks.Count - 1));

        /// <summary>The look of the first paragraph; given to a range, all its paragraphs have it. It says nothing of a list.</summary>
        public object ParagraphFormat
        {
            get => new WordParagraphFormat(_document._now.Marks[_document.ParagraphMarks(Start, End)[0]].Centred);
            set => _document.Set(0, _document._now.Marks.Count, m => m with { Centred = ((WordParagraphFormat)value).Centred }, _document.ParagraphMarks(Start, End));
        }

        public WordTextRetrieval TextRetrievalMode { get; } = new();

        public WordFont Font => new(this);

        internal int Hidden
        {
            get => Toggle(m => m.Hidden);
            set => _document.Set(Start, End, m => m with { Hidden = value != 0 });
        }

        public int Bold
        {
            get => Toggle(m => m.Bold);
            set => _document.Set(Start, End, m => m with { Bold = value != 0 });
        }

        public int Italic
        {
            get => Toggle(m => m.Italic);
            set => _document.Set(Start, End, m => m with { Italic = value != 0 });
        }

        private int Toggle(Func<Mark, bool> of)
        {
            List<bool> all = _document._now.Marks.Skip(Start).Take(End - Start).Select(of).Distinct().ToList();
            return all.Count > 1 ? 9999999 : all.Count == 1 && all[0] ? -1 : 0;
        }

        public WordListFormat ListFormat => new(_document, Start, End);

        public string WordOpenXML
        {
            get
            {
                _document.FailIf("WordOpenXML");
                IEnumerable<Mark> marks = _document._now.Marks.Skip(Start).Take(End - Start).ToList();
                if (_document.Files.Count > 0)
                {
                    _document.Slow.Add("xml " + Start + "-" + End);
                    // As Word does: a picture asked for alone is not there when another stands right before it.
                    bool alone = End == Start + 1 && Start > 0 && _document._now.Marks[Start - 1].Shape > 0;
                    int first = marks.First().Number;
                    return WithPictures(marks.Where(m => !alone && !(m.Number == first && _document.LeftOutAtTheStart.Contains(first))).Where(m => m.Shape > 0 || m.Floating).GroupBy(m => m.Number).Select(g => g.First()));
                }

                return "<w:styles><w:tblPr/></w:styles><w:body>" + (marks.Any(m => m.Table > 0) ? "<w:tbl>" : string.Empty)
                    + (marks.Any(m => m.Equation > 0) ? "<m:oMath>" : string.Empty)
                    + (marks.Any(m => m.Shape > 0 || m.Floating) ? "<w:drawing>" : string.Empty) + "</w:body>";
            }
        }

        private string WithPictures(IEnumerable<Mark> shapes) => WordPicturesTests.Xml(
            string.Concat(shapes.Select(s => s.Floating ? WordPicturesTests.Inline("rId" + s.Number).Replace("wp:inline", "wp:anchor", StringComparison.Ordinal)
                : s.Shape != 3 ? "<w:drawing><wp:inline/></w:drawing>" : WordPicturesTests.Inline("rId" + s.Number))),
            shapes.Where(s => _document.Files.ContainsKey(s.Number)).Select(s => ("rId" + s.Number, s.Number + ".png", (byte[]?)_document.Files[s.Number])).ToArray());

        /// <summary>
        /// What Word draws of the shape: here its number. Of a chart it is not twice the same, byte for byte, though it looks the
        /// same: that is the part behind the line end.
        /// </summary>
        public byte[] EnhMetaFileBits
        {
            get
            {
                _document.Slow.Add("drawing " + Start + "-" + End);
                _document.FailIf("EnhMetaFileBits");
                Mark mark = _document._now.Marks.Skip(Start).First(m => m.Number > 0);
                if (_document.Drawings.TryGetValue(mark.Number, out byte[]? drawing))
                {
                    return drawing;
                }

                return Encoding.ASCII.GetBytes("drawing of " + mark.Number + (_document.Edits.TryGetValue(mark.Number, out int edit) ? ", edit " + edit : string.Empty)
                    + (mark.Shape == 12 ? "\n" + ++_document._looks : string.Empty));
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

        public WordList Fields => new(Enumerable.Range(Start, End - Start).Where(i => _document._now.Marks[i].Code == "\u0013")
            .Select(i => (object)new WordField(_document, i)));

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

        /// <summary>Of a range with nothing in it, the character behind it, as Word does.</summary>
        public int Delete()
        {
            int end = End > Start ? UpToTheLastMark : Math.Min(Start + 1, _document._now.Marks.Count - 1);
            _document.Replace(Start, end, Array.Empty<Mark>());
            End = Start;
            return 1;
        }

        public void InsertBefore(string text)
        {
            IReadOnlyList<Mark> marks = _document.Marks(text, Start, Start);
            _document.Replace(Start, Start, marks);
            End += marks.Count;
        }

        /// <summary>Word's HTML converter, for paragraphs, plain text and tables. What it makes has the look of a web page's.</summary>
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
                    marks.AddRange(Marks(Plain(part.Groups["p"].Value) + "\r").Select(OfTheWeb));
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

    /// <summary>A field: a mark, its code, a mark, what it shows, and a mark.</summary>
    public sealed class WordField
    {
        private readonly FakeWordDocument _document;
        private readonly int _start;

        internal WordField(FakeWordDocument document, int start) => (_document, _start) = (document, start);

        private int Next(string mark) => Enumerable.Range(_start, _document._now.Marks.Count - _start).First(i => _document._now.Marks[i].Code == mark);

        public WordRange Code => new(_document, _start + 1, Next("\u0014")) { OfCode = true };

        public WordRange Result => _document.Range(Next("\u0014") + 1, Next("\u0015"));
    }

    public sealed record WordParagraphFormat(bool Centred);

    public sealed class WordFont
    {
        private readonly WordRange _range;

        internal WordFont(WordRange range) => _range = range;

        public int Hidden
        {
            get => _range.Hidden;
            set => _range.Hidden = value;
        }
    }

    public sealed class WordTextRetrieval
    {
        public bool IncludeFieldCodes { get; set; }

        public bool IncludeHiddenText { get; set; }
    }

    public sealed class WordListFormat
    {
        private readonly FakeWordDocument _document;
        private readonly IReadOnlyList<int> _marks;

        internal WordListFormat(FakeWordDocument document, int start, int end) =>
            (_document, _marks) = (document, document.ParagraphMarks(start, end));

        private Mark First => _document._now.Marks[_marks[0]];

        public int ListType => _marks.Select(m => _document._now.Marks[m].List).Distinct().Count() > 1 ? _document.MixedListType
            : First.List == 0 || _document.ListsSayTheirKind ? First.List : 4;

        /// <summary>The list's levels, each with the style of its numbers: 23 is a bullet, 0 is 1, 2, 3.</summary>
        public WordListTemplate? ListTemplate => First.List == 0 ? null : new WordListTemplate(
            new WordList(Enumerable.Range(1, 9).Select(_ => (object)new WordListLevel(First.List == BulletList ? 23 : 0))));

        public int ListLevelNumber => First.Level;

        /// <summary>Which item of its list it is, counted over deeper items and up to a paragraph that is none.</summary>
        public int ListValue
        {
            get
            {
                List<Mark> before = _document._now.Marks.Take(_marks[0] + 1).Where(m => m.EndsAParagraph).Reverse()
                    .TakeWhile(m => m.List != 0 && m.Level >= First.Level).ToList();
                return before.TakeWhile(m => m.Level > First.Level || m.List == First.List).Count(m => m.Level == First.Level);
            }
        }

        public void ApplyBulletDefault(int behavior) => Apply(BulletList);

        public void ApplyNumberDefault(int behavior) => Apply(NumberList);

        public void RemoveNumbers() => Each(m => m with { List = 0, Level = 0 });

        public void ListIndent() => Each(m => m with { Level = m.Level + 1 });

        public void ListOutdent() => Each(m => m with { Level = Math.Max(1, m.Level - 1) });

        /// <summary>
        /// As in Word: asked for the kind it has, it takes the list away; asked to make an item of the other kind, it makes that of
        /// the whole list the item is in.
        /// </summary>
        private void Apply(int list)
        {
            if (_marks.All(m => _document._now.Marks[m].List == list))
            {
                RemoveNumbers();
                return;
            }

            List<int> paragraphs = Enumerable.Range(0, _document._now.Marks.Count).Where(i => _document._now.Marks[i].EndsAParagraph).ToList();
            HashSet<int> changing = _marks.ToHashSet();
            foreach (int mark in _marks.Where(m => _document._now.Marks[m].List != 0))
            {
                foreach (int step in new[] { -1, 1 })
                {
                    for (int i = paragraphs.IndexOf(mark); i >= 0 && i < paragraphs.Count
                        && _document._now.Marks[paragraphs[i]].List == _document._now.Marks[mark].List; i += step)
                    {
                        _ = changing.Add(paragraphs[i]);
                    }
                }
            }

            _document.Set(0, _document._now.Marks.Count, m => m with { List = list, Level = Math.Max(1, m.Level) }, changing.ToList());
        }

        private void Each(Func<Mark, Mark> to) => _document.Set(0, _document._now.Marks.Count, to, _marks);
    }

    public sealed record WordListTemplate(WordList ListLevels);

    public sealed record WordListLevel(int NumberStyle);

    public sealed class WordHyperlinks
    {
        private readonly FakeWordDocument _document;

        internal WordHyperlinks(FakeWordDocument document) => _document = document;

        public object Add(object range, string address)
        {
            WordRange at = (WordRange)range;
            _document.Replace(at.Start, at.End, LinkTo(address)
                .Concat(_document._now.Marks.Skip(at.Start).Take(at.End - at.Start)).Append(new Mark(string.Empty, Code: "\u0015")).ToList());
            return new object();
        }
    }

    public sealed class WordShape
    {
        private readonly FakeWordDocument _document;
        private readonly int _start;
        private readonly int _end;
        private readonly int _type;

        internal WordShape(FakeWordDocument document, int start, int end, int type) =>
            (_document, _start, _end, _type) = (document, start, end, type);

        /// <summary>A linked picture is 4 and a linked Office object 2.</summary>
        public int Type => !_document.Linked.Contains(Number) ? _type : _type == 3 ? 4 : _type == 1 ? 2 : _type;

        public float ScaleWidth => _document.Scales.TryGetValue(Number, out float scale) ? scale : 100;

        public float ScaleHeight => ScaleWidth;

        public float Width => _document._now.Marks[_start].Width;

        public float Height => _document._now.Marks[_start].Height;

        public int AnchorID
        {
            get
            {
                _document.FailIf("AnchorID");
                return Type == 1 ? 461127 : _document.NewNumbersAtEveryLook ? ++_document._looks : 1000 + _document._now.Marks[_start].Number;
            }
        }

        public int EditID => Type == 1 || _document.FromHtml.Contains(_document._now.Marks[_start].Number) ? 0
            : _type == 3 && _document.Edits.TryGetValue(_document._now.Marks[_start].Number, out int edit) ? 1 + edit : 1;

        public object? LinkFormat => _document.Linked.Contains(Number) ? new WordPictureLink(_document, Number) : null;

        private int Number => _document._now.Marks[_start].Number;

        public WordRange Range => _document.Range(_start, _end);
    }

    /// <summary>A picture's link. Broken before the picture is stored with the document, it leaves nothing, as in Word.</summary>
    public sealed class WordPictureLink
    {
        private readonly FakeWordDocument _document;
        private readonly int _picture;

        internal WordPictureLink(FakeWordDocument document, int picture) => (_document, _picture) = (document, picture);

        public string SourceFullName => _document.Addresses.TryGetValue(_picture, out string? address) ? address : @"C:\Pictures\logo.png";

        public bool SavePictureWithDocument { get; set; }

        public void BreakLink()
        {
            if (!SavePictureWithDocument)
            {
                throw new InvalidOperationException("a picture that is not stored with the document would be gone");
            }

            if (_document.StaysLinked.Contains(_picture))
            {
                throw Failure("BreakLink");
            }

            _ = _document.Linked.Remove(_picture);
        }
    }

    /// <summary>A drawing beside the text: of 60 by 30 points and of the type Office has for an AutoShape, or a picture of the size given.</summary>
    public sealed class WordFloatingShape
    {
        private readonly FakeWordDocument _document;
        private readonly int _anchor;

        internal WordFloatingShape(FakeWordDocument document, int anchor) => (_document, _anchor) = (document, anchor);

        public int Type => !_document.SaysWhatFloats ? throw Failure("Type") : _document.Linked.Contains(Number) ? 11 : _document._now.Marks[_anchor].Width > 0 ? 13 : 1;

        public object? LinkFormat => _document.Linked.Contains(Number) ? new WordPictureLink(_document, Number) : null;

        private int Number => _document._now.Marks[_anchor].Number;

        public float Width => _document._now.Marks[_anchor].Width is > 0 and float width ? width : 60;

        public float Height => _document._now.Marks[_anchor].Height is > 0 and float height ? height : 30;

        public int AnchorID => 1000 + _document._now.Marks[_anchor].Number;

        public int EditID => _document.FromHtml.Contains(_document._now.Marks[_anchor].Number) ? 0 : 1;

        public WordRange Anchor => _document.Range(_anchor, _anchor + 1);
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

        /// <summary>
        /// Before its first row, which leaves the table whole and puts an empty paragraph above it. Where one stands there, Word does
        /// nothing. Right below another table it is taken to put one in too, which was not measured.
        /// </summary>
        public WordTable Split(int beforeRow)
        {
            _document.FailIf("Split");
            if (_start == 0 || !_document._now.Marks[_start - 1].EndsAParagraph || _document._now.Marks[_start - 1].Table > 0)
            {
                _document.Replace(_start, _start, Marks("\r"));
            }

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

        /// <summary>One of Word's own styles, by its number; only Normal is known here.</summary>
        public object Style
        {
            set
            {
                _document.FailIf("Style");
                Each(m => m with { Style = (int)value == -1 ? null : throw Failure("a style that is not known here") });
            }
        }

        /// <summary>From right to left is 0 and from left to right 1, of the paragraph's mark. Set, it leaves the side as it is.</summary>
        public int ReadingOrder
        {
            get => _document._now.Marks[_end - 1].RightToLeft ? 0 : 1;
            set => Each(m => m with { RightToLeft = value == 0 });
        }

        /// <summary>The side it stands at: 0 is left, 1 the middle and 2 right.</summary>
        public int Alignment
        {
            get => _document._now.Marks[_end - 1] is var mark && mark.Centred ? 1 : mark.AtTheRight ? 2 : 0;
            set => Each(m => m with { Centred = value == 1, AtTheRight = value == 2 });
        }

        public WordBorders Borders => new();

        /// <summary>Takes off what was set on the paragraph alone, its direction among it.</summary>
        public void Reset() => Each(m => m with { Centred = false, List = 0, Level = 0, Spaced = false, RightToLeft = false, AtTheRight = false });

        private void Each(Func<Mark, Mark> to) => _document.Set(_start, _end, to);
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
