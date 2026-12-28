using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A stand-in for Word's document that holds characters alone, as far as <c>ComposeDocument</c> and the members beside it use
/// one: ranges with their text, paragraphs, and named bookmarks that move with what is written before them. Where asked,
/// some positions show no text, as a field's code does.
/// </summary>
public sealed class PlainDocument
{
    private string _characters;

    /// <summary>The character that stands for a position with no text.</summary>
    private const char NoText = '\u0001';

    public PlainDocument(string text, int hiddenAt = 0, int hidden = 0)
    {
        _characters = text.Insert(hiddenAt, new string(NoText, hidden));
        Bookmarks = new Names(this);
    }

    public string Text => Shown(_characters);

    /// <summary>Where given: what Word, or the disk, answers to taking text out and to putting a file in.</summary>
    public Func<Exception>? Refuses { get; set; }

    public Dictionary<string, (int Start, int End)> Marks { get; } = new(StringComparer.Ordinal);

    public Names Bookmarks { get; }

    public Span Content => new(this, 0, _characters.Length);

    public Lines Paragraphs => new(this);

    public Span Range(int start, int end)
    {
        Assert.InRange(start, 0, end);
        Assert.InRange(end, start, _characters.Length);
        return new Span(this, start, end);
    }

    private static string Shown(string characters) => characters.Replace(NoText.ToString(), string.Empty, StringComparison.Ordinal);

    /// <summary>What is written before a mark moves it, inside it stretches it, and over a part of it takes it away.</summary>
    private void Write(int start, int end, string text)
    {
        _characters = _characters[..start] + text + _characters[end..];
        int moved = text.Length - (end - start);
        foreach (string name in Marks.Keys.ToArray())
        {
            (int s, int e) = Marks[name];
            if (s >= end)
            {
                Marks[name] = (s + moved, e + moved);
            }
            else if (s <= start && e >= end)
            {
                Marks[name] = (s, e + moved);
            }
            else if (e > start)
            {
                Marks.Remove(name);
            }
        }
    }

    /// <summary>A range. Text written into it makes it as long as that text, as in Word.</summary>
    public sealed class Span
    {
        private readonly PlainDocument _document;

        public Span(PlainDocument document, int start, int end)
        {
            _document = document;
            Start = start;
            End = end;
        }

        public int Start { get; }

        public int End { get; private set; }

        public string Text
        {
            get => Shown(_document._characters[Start..End]);
            set
            {
                _document.Write(Start, End, value);
                End = Start + value.Length;
            }
        }

        /// <summary>The paragraphs it touches; of a range between two characters, the one it stands in.</summary>
        public Lines Paragraphs => new(_document, Start, Math.Max(End, Start + 1));

        public void InsertBefore(string text)
        {
            _document.Write(Start, Start, text);
            End += text.Length;
        }

        public void Delete()
        {
            if (_document.Refuses != null)
            {
                throw _document.Refuses();
            }

            Text = string.Empty;
        }
    }

    /// <summary>The paragraphs between two positions, each with the mark that ends it.</summary>
    public sealed class Lines
    {
        private readonly List<Span> _lines = new();

        public Lines(PlainDocument document)
            : this(document, 0, document._characters.Length)
        {
        }

        public Lines(PlainDocument document, int from, int to)
        {
            int start = 0;
            for (int i = 0; i < document._characters.Length; i++)
            {
                if (document._characters[i] == '\r')
                {
                    if (start < to && i + 1 > from)
                    {
                        _lines.Add(new Span(document, start, i + 1));
                    }

                    start = i + 1;
                }
            }
        }

        public int Count => _lines.Count;

        public Line Item(int index) => new(_lines[index - 1]);
    }

    /// <summary>One paragraph. It has no format of its own to show.</summary>
    public sealed record Line(Span Range)
    {
        public object? Style { get; set; }

        public void Reset()
        {
        }
    }

    /// <summary>One bookmark: deleting it leaves its text.</summary>
    public sealed class Mark
    {
        private readonly PlainDocument _document;
        private readonly string _name;

        public Mark(PlainDocument document, string name)
        {
            _document = document;
            _name = name;
        }

        public Span Range => new(_document, _document.Marks[_name].Start, _document.Marks[_name].End);

        public void Delete() => Assert.True(_document.Marks.Remove(_name));
    }

    public sealed class Names
    {
        private readonly PlainDocument _document;

        public Names(PlainDocument document)
        {
            _document = document;
        }

        public PlainDocument Parent => _document;

        public bool ShowHidden { get; set; }

        public bool Exists(string name) => ShowHidden && _document.Marks.ContainsKey(name);

        public Mark Item(string name) => new(_document, name);

        /// <summary>Takes any object, as Word does: the product hands its ranges over as what COM gives, untyped.</summary>
        public Mark Add(string name, object range)
        {
            Span span = Assert.IsType<Span>(range);
            _document.Marks[name] = (span.Start, span.End);
            return new Mark(_document, name);
        }
    }
}
