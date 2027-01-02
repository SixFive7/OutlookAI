// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Xml;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Reads the pictures, other objects and attachments of an open draft, on Outlook's own thread. All of it comes out
    /// of Outlook in memory: nothing is written to disk, nothing goes over the clipboard, and nothing in the draft
    /// changes.
    /// <para>
    /// <b>What takes long is read once.</b> Word needs about a second for a photo of 5 MB, so a picture is not read
    /// again as long as Word gives it the same two numbers: one it has for good, and one that is new after every change
    /// of its size, its cut or its colours. For a picture that came with the HTML of a mail that second one is 0 until
    /// somebody changes it. A chart keeps its number when its text changes, and an Office object has none, so
    /// everything but a picture is read for every request, which takes 0.1 to 0.3 seconds each (Office LTSC 2024).
    /// <see cref="ReadAhead"/> reads them one step at a time, so that Outlook can do its own work between two.
    /// </para>
    /// <para>
    /// One that cannot be read never ends a request: Claude gets its name, and the pane says so.
    /// </para>
    /// </summary>
    internal sealed class DraftFileScan
    {
        /// <summary>
        /// About how much of the page one step reads, in square points: a photo as wide as a mail, or a few dozen logos.
        /// Word takes 0.1 seconds for whatever it is asked about first, so logos go together and photos do not.
        /// </summary>
        private const double AtOnce = 150000;

        /// <summary>
        /// No wider or no higher than two pixels: a picture that only tells its sender the mail was opened, or a line.
        /// </summary>
        private const double SmallestSide = 1.5;

        /// <summary>
        /// An attachment up to this is read again for every request, so that one replaced by another of the same name and size
        /// is seen; that takes 0.02 seconds a megabyte. Of a larger one only its text could go, and it is read once.
        /// </summary>
        private const long ReadEveryTime = DraftHandover.MostMedia / 4 * 3;

        /// <summary>
        /// How much of the attachments one step reads: a tenth of a second. Each step goes through the list of all of them, so
        /// small ones go together.
        /// </summary>
        private const long FilesAtOnce = 5 * 1024 * 1024;

        /// <summary>A picture that the mail only links to: <c>wdInlineShapeLinkedPicture</c> in the text, <c>msoLinkedPicture</c> beside it.</summary>
        private const int LinkedInText = 4;

        private const int LinkedFloating = 11;

        /// <summary>
        /// How many steps ahead there may be for each thing in the draft. One is enough, and one more is for what a person
        /// changes meanwhile.
        /// </summary>
        private const int StepsForEach = 2;

        private readonly Func<ContentSource, PictureView, DrawnPicture?> _draw;
        private Dictionary<string, Held> _held = new Dictionary<string, Held>(StringComparer.Ordinal);
        private int _stepsInText;
        private int _stepsInFiles;

        /// <param name="draw">Draws a picture: PictureDrawing.Draw.</param>
        internal DraftFileScan(Func<ContentSource, PictureView, DrawnPicture?> draw)
        {
            _draw = draw;
        }

        /// <summary>Everything of the draft, in its order: what stands in the text first, then the attachments.</summary>
        /// <param name="document">The draft's Word document.</param>
        /// <param name="item">The draft; null when Outlook does not give it, and then without attachments.</param>
        public IReadOnlyList<DraftSource> Read(object document, object? item)
        {
            List<Thing> things = Things(document);
            List<File> files = Files(item);
            while (Next(things) is List<Thing> step)
                ReadObjects(document, step, things);
            foreach (File file in files.Where(NeedsReading))
                ReadFile(item!, file);

            var sources = new List<DraftSource>();
            var now = new Dictionary<string, Held>(StringComparer.Ordinal);
            foreach (Thing thing in things)
            {
                Held held = thing.IsUnknown ? Held.Nothing() : _held[thing.Key];
                if (!thing.IsUnknown)
                    now[thing.Key] = held;
                sources.Add(held.Content == null
                    ? DraftSource.ByName(thing.Name, true, 0, thing.What, held.Why)
                    : DraftSource.Object(thing.Name, thing.What, held.Content, held.View));
            }

            foreach (File file in files)
            {
                if (file.What.Length > 0)
                {
                    sources.Add(DraftSource.ByName(file.Name, false, file.Size, file.What, file.Why));
                    continue;
                }

                Held held = now[file.Key] = _held[file.Key];

                // In a reply that is not saved yet, Outlook's white square for pictures it did not fetch is among the
                // attachments as well, without what tells LookAt that it belongs to the text.
                if (held.Content != null && DraftFileReader.IsNotFetched(held.Content))
                    continue;
                sources.Add(held.Content == null
                    ? DraftSource.ByName(file.Name, false, file.Size, "file", DraftFileReader.Unreadable)
                    : DraftSource.Attachment(file.Name, held.Content));
            }

            _held = now;
            Begin();
            return sources;
        }

        /// <summary>
        /// The reading for a request begins. What was read ahead for an earlier one that was stopped is not taken for this one:
        /// the person may have changed it since.
        /// </summary>
        public void Begin()
        {
            foreach (Held held in _held.Values)
                held.JustRead = false;
            _stepsInText = 0;
            _stepsInFiles = 0;
        }

        /// <summary>
        /// Reads the next few that <see cref="Read"/> would have to read, and returns whether there may be more. The caller
        /// lets Outlook do its own work between two calls; what changes in the draft meanwhile is seen by the next. It comes to
        /// an end, also where Word or Outlook has another name for the same thing at every look: <see cref="Read"/> reads the
        /// rest.
        /// </summary>
        public bool ReadAhead(object document, object? item)
        {
            List<Thing> things = Things(document);
            if (Next(things) is List<Thing> step && _stepsInText++ < StepsForEach * things.Count)
            {
                ReadObjects(document, step, things);
                return true;
            }

            List<File> files = Files(item);
            List<File> unread = files.Where(NeedsReading).ToList();
            if (unread.Count == 0 || _stepsInFiles++ >= StepsForEach * files.Count)
                return false;
            long size = 0;
            foreach (File file in unread.TakeWhile(file => size == 0 || size + file.Size <= FilesAtOnce))
            {
                ReadFile(item!, file);
                size += file.Size;
            }

            return true;
        }

        /// <summary>
        /// The quoted mail's text, with the name of each picture or other object in the place where it stands: "[quoted
        /// picture 1]". Word itself writes a "/" there. Where that place cannot be told, the "/" stays.
        /// </summary>
        public string ReadThread(object document)
        {
            string text = ComposeDocument.ReadThreadText(document);
            if (text.Length == 0)
                return text;
            var names = new List<KeyValuePair<int, string>>();
            int start = Regions.Of(document).QuoteStart;

            // Up to where the mail was read, and how much of the text that is. Each picture needs only what is between it and the
            // one before, or a long mail would be read from its start again for every picture.
            int read = start;
            int at = 0;
            foreach (Thing thing in Things(document).Where(thing => thing.Quoted && thing.Index > 0))
            {
                string piece = thing.Start < read ? "" : WordRange.RangeText(document, read, thing.End);
                if (piece.Length == 0 || string.CompareOrdinal(text, at, piece, 0, piece.Length) != 0)
                {
                    // Word gives a piece that begins in a field or a table otherwise than in the whole.
                    piece = WordRange.RangeText(document, start, thing.End);
                    if (!text.StartsWith(piece, StringComparison.Ordinal))
                        continue;
                    at = 0;
                }

                read = thing.End;
                at += piece.Length;
                if (piece.Length > 0 && piece[piece.Length - 1] == '/')
                    names.Add(new KeyValuePair<int, string>(at - 1, thing.Name));
            }

            return WithNames(text, names);
        }

        /// <summary>Puts each name between brackets in the place of the character that stands for it.</summary>
        internal static string WithNames(string text, IReadOnlyList<KeyValuePair<int, string>> names)
        {
            var named = new StringBuilder(text.Length);
            int at = 0;
            foreach (KeyValuePair<int, string> name in names)
            {
                if (name.Key < at)
                    continue;
                named.Append(text, at, name.Key - at).Append('[').Append(name.Value).Append(']');
                at = name.Key + 1;
            }

            return named.Append(text, at, text.Length - at).ToString();
        }

        // ===== What stands in the text, and beside it =====

        /// <summary>One of the pictures and other objects that Claude gets.</summary>
        private sealed class Thing
        {
            internal string Name = "";
            internal string What = "";
            internal string Key = "";
            internal int Start;
            internal int End;
            internal double Area;
            internal bool Quoted;
            internal bool IsPicture;

            /// <summary>As long as its key is the same, it is the same.</summary>
            internal bool IsKnownByItsKey;

            /// <summary>Outlook does not say what it is.</summary>
            internal bool IsUnknown;

            /// <summary>Its place among all of Word's InlineShapes, from 1; 0 for one that floats beside the text.</summary>
            internal int Index;

            /// <summary>Its place among those that Claude gets.</summary>
            internal int Order;

            /// <summary>Of a picture that the mail only links to: what is said of it when Word did not get it; else empty.</summary>
            internal string WhyMissing = "";
        }

        /// <summary>What was read of a thing or a file; no content when it could not be read.</summary>
        private sealed class Held
        {
            internal Held(ContentSource? content, PictureView view, string why = "")
            {
                Content = content;
                View = view;
                Why = why;
            }

            internal static Held Nothing(string why = DraftFileReader.Unreadable)
            {
                return new Held(null, PictureView.Whole, why);
            }

            internal ContentSource? Content { get; }

            internal string Why { get; }

            internal PictureView View { get; }

            /// <summary>Read ahead of the request it is for, which takes it as it is.</summary>
            internal bool JustRead { get; set; } = true;
        }

        private bool NeedsReading(Thing thing)
        {
            return !thing.IsUnknown
                && (!_held.TryGetValue(thing.Key, out Held? held) || !(held.JustRead || (thing.IsKnownByItsKey && held.Content != null)));
        }

        /// <summary>
        /// The pictures and other objects in the draft's own text, under the name the text has for them, and in the quoted
        /// mail, under a name of their own. What stands in the draft's signature is the person's own and not looked at, and
        /// neither is a line across the page.
        /// </summary>
        private static List<Thing> Things(object document)
        {
            var all = new List<Thing>();
            foreach (bool floating in new[] { false, true })
            {
                object? shapes = null;
                try
                {
                    shapes = floating ? ((dynamic)document).Shapes : ((dynamic)document).InlineShapes;
                    int count = (int)((dynamic)shapes!).Count;
                    for (int i = 1; i <= count; i++)
                    {
                        Thing? thing = Look(shapes, i, floating);
                        if (thing != null)
                            all.Add(thing);
                    }
                }
                finally
                {
                    ComObjects.Release(shapes);
                }
            }

            if (all.Count == 0)
                return all;

            Regions regions = Regions.Of(document);
            IReadOnlyList<DraftObject> named = DraftObjectScan.Find(document, 0, regions.DraftEnd, selected: false, links: true);
            var inTables = new Dictionary<int, int>();
            int quoted = 0;
            int beside = 0;
            var things = new List<Thing>();
            foreach (Thing thing in all.OrderBy(thing => thing.Start))
            {
                if (thing.IsUnknown)
                {
                    thing.Name = "a picture that Outlook does not give";
                }
                else if (thing.Start >= regions.SignatureStart && thing.Start < regions.SignatureEnd)
                {
                    continue;
                }
                else if (thing.Start >= regions.QuoteStart)
                {
                    thing.Quoted = true;
                    thing.Name = "quoted " + thing.What + " " + Number(++quoted);
                }
                else if (named.FirstOrDefault(o => o.Start <= thing.Start && thing.End <= o.End) is DraftObject holder)
                {
                    string name = ObjectTokens.WordFor(holder.Kind) + ":" + Number(holder.Number);
                    if (holder.Kind == DraftObjectKind.Table)
                    {
                        inTables[holder.Number] = (inTables.TryGetValue(holder.Number, out int had) ? had : 0) + 1;
                        name = thing.What + " " + Number(inTables[holder.Number]) + " in " + name;
                    }

                    thing.Name = name;
                }
                else if (thing.Index == 0 && thing.Start < regions.DraftEnd)
                {
                    // Without a place of its own in the text, so the text has no name for it (DraftLook.Unplaced).
                    thing.Name = "floating " + thing.What + " " + Number(++beside);
                }
                else
                {
                    // Below the signature, where no text is read either.
                    continue;
                }

                thing.Order = things.Count;
                things.Add(thing);
            }

            return things;
        }

        /// <summary>One shape, or null for one that shows nothing.</summary>
        private static Thing? Look(object shapes, int index, bool floating)
        {
            object? shape = null;
            object? range = null;
            try
            {
                shape = ((dynamic)shapes)[index];
                dynamic look = (dynamic)shape!;
                int type = (int)look.Type;
                double width = (double)look.Width;
                double height = (double)look.Height;
                DraftObjectKind? kind = floating ? KindOfFloating(type) : KindInText(type);
                if (kind == null || width <= SmallestSide || height <= SmallestSide)
                    return null;
                range = floating ? look.Anchor : look.Range;
                var thing = new Thing
                {
                    What = ObjectTokens.WordFor(kind.Value),
                    IsPicture = kind == DraftObjectKind.Picture,
                    Index = floating ? 0 : index,
                    Start = (int)((dynamic)range!).Start,
                    End = (int)((dynamic)range).End,
                    Area = width * height,
                };

                // While Word fetches a linked picture it shows a grey sign in its place, and the picture then has the
                // numbers that the sign had. Only the scale changes, because the sign has other sizes of its own, and
                // one that floats does not tell its scale.
                bool linked = type == (floating ? LinkedFloating : LinkedInText);
                if (linked)
                    thing.WhyMissing = WhyMissing(shape!);
                string size = " " + Number(type) + (floating ? " floating " : " ")
                    + width.ToString("R", CultureInfo.InvariantCulture) + "x" + height.ToString("R", CultureInfo.InvariantCulture);
                try
                {
                    // Two Office objects may have the same numbers, so of what is no picture the place counts too.
                    thing.Key = "shape " + Number((int)look.AnchorID) + " " + Number((int)look.EditID) + size + (thing.IsPicture ? "" : " " + Number(index));
                    thing.IsKnownByItsKey = thing.IsPicture;
                    if (linked && floating)
                        thing.IsKnownByItsKey = false;
                    else if (linked)
                        thing.Key += " scale " + ((float)look.ScaleWidth).ToString("R", CultureInfo.InvariantCulture) + "x" + ((float)look.ScaleHeight).ToString("R", CultureInfo.InvariantCulture);
                }
                catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                {
                    thing.Key = "shape at " + Number(thing.Start) + " " + Number(index) + size;
                }

                return thing;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return new Thing { IsUnknown = true, What = ObjectTokens.PictureWord };
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(shape);
            }
        }

        /// <summary>
        /// What is said of a linked picture that Word did not get: one on the web, or in a file that is not there, or in the
        /// mail that was answered and no longer in it.
        /// </summary>
        private static string WhyMissing(object shape)
        {
            object? link = null;
            try
            {
                link = ((dynamic)shape).LinkFormat;
                string address = link == null ? "" : (string?)((dynamic)link).SourceFullName ?? "";
                return address.StartsWith("http", StringComparison.OrdinalIgnoreCase) ? DraftFileReader.OnTheWeb : DraftFileReader.Unreadable;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return DraftFileReader.Unreadable;
            }
            finally
            {
                ComObjects.Release(link);
            }
        }

        /// <summary>What an inline shape of Word's type is (<c>WdInlineShapeType</c>); null for a line across the page and the like.</summary>
        private static DraftObjectKind? KindInText(int type)
        {
            const int firstLine = 6; // wdInlineShapeHorizontalLine
            const int lastOther = 11; // wdInlineShapeOWSAnchor
            return type >= firstLine && type <= lastOther ? (DraftObjectKind?)null : DraftObjectScan.KindOf(type);
        }

        /// <summary>The same for one that floats beside the text (<c>MsoShapeType</c>).</summary>
        private static DraftObjectKind? KindOfFloating(int type)
        {
            const int line = 9; // msoLine
            return type == line ? (DraftObjectKind?)null : DraftObjectScan.KindOfFloating(type);
        }

        /// <summary>
        /// Divides them into what is read at once: pictures in the text that stand after each other, together no larger than
        /// <see cref="AtOnce"/>, and everything else by itself.
        /// </summary>
        private static IEnumerable<List<Thing>> Steps(IEnumerable<Thing> things)
        {
            List<Thing>? step = null;
            double area = 0;
            foreach (Thing thing in things)
            {
                if (step != null
                    && (!IsPictureInText(thing) || !IsPictureInText(step[0]) || step[step.Count - 1].Order + 1 != thing.Order || area + thing.Area > AtOnce))
                {
                    yield return step;
                    step = null;
                }

                if (step == null)
                {
                    step = new List<Thing>();
                    area = 0;
                }

                step.Add(thing);
                area += thing.Area;
            }

            if (step != null)
                yield return step;
        }

        private static bool IsPictureInText(Thing thing)
        {
            return thing.IsPicture && thing.Index > 0;
        }

        /// <summary>The next few that have to be read, or null when there are none.</summary>
        private List<Thing>? Next(List<Thing> things)
        {
            return Steps(things.Where(NeedsReading)).FirstOrDefault();
        }

        private void ReadObjects(object document, List<Thing> step, List<Thing> things)
        {
            if (IsPictureInText(step[0]))
                ReadStored(document, step, things);
            foreach (Thing thing in step.Where(NeedsReading))
            {
                WordPicture? stored = thing.IsPicture && thing.Index == 0 ? StoredBeside(document, thing) : null;
                _held[thing.Key] = stored != null ? new Held(stored.File, stored.View) : Drawn(document, thing);
            }
        }

        /// <summary>
        /// Reads the pictures of one step as they are stored in the mail. Word leaves some pictures out when it is
        /// asked for exactly them: a photo behind another in its paragraph, or the last one of a mail. It gives a photo
        /// with the character behind it, and the last one with what stands before it; and that it leaves one out it
        /// says in 0.03 seconds (Office LTSC 2024). So it is asked for a little more until they are there. One it never
        /// gives stays unread, and is drawn.
        /// </summary>
        private void ReadStored(object document, List<Thing> step, List<Thing> things)
        {
            int start = step[0].Start;
            int end = step[step.Count - 1].End;
            foreach (Func<(int From, int To)> part in new Func<(int From, int To)>[]
            {
                () => (start, end),
                () => (start, end + 1),
                () => (Math.Max(0, start - 1), end + 1),
                () => ParagraphsOf(document, start, end),
            })
            {
                try
                {
                    (int from, int to) = part();
                    if (ReadStored(document, from, to, step[0], things))
                        return;
                }
                catch (Exception ex) when (CannotBeRead(ex))
                {
                }
            }
        }

        /// <summary>
        /// The same for a part of the mail that has them in it, and with whatever other picture is there. False when Word does
        /// not give all it says to be there, because then nothing tells which is which.
        /// </summary>
        private bool ReadStored(object document, int from, int to, Thing known, List<Thing> things)
        {
            IReadOnlyList<WordPicture?> found = WordPictures.Read(AskWord(document, from, to, range => (string)((dynamic)range).WordOpenXML));
            if (found.Count != InlineShapesIn(document, from, to))
                return false;
            int first = known.Index - InlineShapesIn(document, from, known.Start);
            foreach (Thing thing in things.Where(thing => IsPictureInText(thing) && thing.Index >= first && thing.Index < first + found.Count && NeedsReading(thing)))
            {
                if (found[thing.Index - first] is WordPicture picture)
                    _held[thing.Key] = new Held(picture.File, picture.View);
            }

            return true;
        }

        private static int InlineShapesIn(object document, int from, int to)
        {
            return AskWord(document, from, to, range => WordRange.CountOf((object)((dynamic)range).InlineShapes));
        }

        /// <summary>From the start of the first to the end of the last paragraph of a part of the mail.</summary>
        private static (int From, int To) ParagraphsOf(object document, int start, int end)
        {
            return AskWord(document, start, end, range =>
            {
                object? paragraphs = null;
                object? first = null;
                object? last = null;
                object? from = null;
                object? to = null;
                try
                {
                    paragraphs = ((dynamic)range).Paragraphs;
                    first = ((dynamic)paragraphs!)[1];
                    last = ((dynamic)paragraphs)[(int)((dynamic)paragraphs).Count];
                    from = ((dynamic)first!).Range;
                    to = ((dynamic)last!).Range;
                    return ((int)((dynamic)from!).Start, (int)((dynamic)to!).End);
                }
                finally
                {
                    foreach (object? part in new[] { to, from, last, first, paragraphs })
                        ComObjects.Release(part);
                }
            });
        }

        /// <summary>
        /// A picture that floats beside the text, as it is stored. Its paragraph is asked, because it stands in no place of its
        /// own; with two of them there, nothing says which is which, and Word draws the paragraph.
        /// </summary>
        private static WordPicture? StoredBeside(object document, Thing thing)
        {
            try
            {
                (int from, int to) = ParagraphsOf(document, thing.Start, thing.Start);
                IReadOnlyList<WordPicture?> found = WordPictures.Read(AskWord(document, from, to, range => (string)((dynamic)range).WordOpenXML), beside: true);
                return found.Count == 1 ? found[0] : null;
            }
            catch (Exception ex) when (CannotBeRead(ex))
            {
                return null;
            }
        }

        /// <summary>
        /// One thing as Word draws it: a chart, a drawing, a workbook, or a picture whose file is not in the mail. Of one that
        /// floats, the paragraph beside which it does. Word writes the drawing of the same chart a little differently every
        /// time, though it looks the same; so what it looks like is kept, and not what Word wrote.
        /// </summary>
        private Held Drawn(object document, Thing thing)
        {
            try
            {
                (int from, int to) = thing.Index > 0 ? (thing.Start, thing.End) : ParagraphsOf(document, thing.Start, thing.Start);
                byte[] drawing = AskWord(document, from, to, range => (byte[])((dynamic)range).EnhMetaFileBits);
                if (thing.WhyMissing.Length > 0 && WordDrawing.IsSignForAMissingPicture(drawing))
                    return Held.Nothing(thing.WhyMissing);
                ContentSource content = ContentSource.Of(drawing);
                PictureView view = PictureView.Drawn(drawing);
                if (thing.IsPicture)
                    return new Held(content, view);
                return _draw(content, view) is DrawnPicture drawn
                    ? new Held(AsBefore(thing.Key, ContentSource.Of(drawn.File)), PictureView.Whole)
                    : Held.Nothing();
            }
            catch (Exception ex) when (CannotBeRead(ex))
            {
                return Held.Nothing();
            }
        }

        private static T AskWord<T>(object document, int from, int to, Func<object, T> ask)
        {
            object? range = null;
            try
            {
                range = ((dynamic)document).Range(from, to);
                return ask(range!);
            }
            finally
            {
                ComObjects.Release(range);
            }
        }

        /// <summary>Outlook refused, or a 32-bit one has no room for it.</summary>
        private static bool CannotBeRead(Exception ex)
        {
            return ComObjects.IsCallFailure(ex) || ex is OutOfMemoryException || ex is XmlException || ex is FormatException;
        }

        /// <summary>Where the parts of a mail are, by the marks Outlook has for them.</summary>
        private sealed class Regions
        {
            internal int DraftEnd;
            internal int SignatureStart = int.MaxValue;
            internal int SignatureEnd = int.MaxValue;
            internal int QuoteStart = int.MaxValue;

            internal static Regions Of(object document)
            {
                var regions = new Regions { DraftEnd = ComposeDocument.FindDraftEnd(document) };
                object? bookmarks = null;
                try
                {
                    bookmarks = ((dynamic)document).Bookmarks;
                    dynamic marks = (dynamic)bookmarks!;
                    marks.ShowHidden = true;
                    if (ComposeDocument.HasItsOwnSignature(bookmarks!))
                        (regions.SignatureStart, regions.SignatureEnd) = ComposeDocument.BookmarkSpan(bookmarks!, ComposeDocument.SignatureBookmark);
                    if ((bool)marks.Exists(ComposeDocument.OriginalBookmark))
                        regions.QuoteStart = ComposeDocument.BookmarkSpan(bookmarks!, ComposeDocument.OriginalBookmark).Start;
                    return regions;
                }
                finally
                {
                    ComObjects.Release(bookmarks);
                }
            }
        }

        // ===== The attachments =====

        /// <summary>An attachment that is not in the text.</summary>
        private sealed class File
        {
            internal string Name = "";
            internal string Key = "";
            internal int Index;
            internal long Size;

            /// <summary>What it is and why only its name goes, when that is known before it is read; else empty.</summary>
            internal string What = "";
            internal string Why = "";
        }

        private bool NeedsReading(File file)
        {
            return file.What.Length == 0
                && (!_held.TryGetValue(file.Key, out Held? held) || !(held.JustRead || (file.Size > ReadEveryTime && held.Content != null)));
        }

        private static List<File> Files(object? item)
        {
            var files = new List<File>();
            var keys = new HashSet<string>(StringComparer.Ordinal);
            if (item == null)
                return files;
            object? attachments = null;
            try
            {
                attachments = ((dynamic)item).Attachments;
                int count = (int)((dynamic)attachments!).Count;
                for (int i = 1; i <= count; i++)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = ((dynamic)attachments)[i];
                        File? file = LookAt(attachment!, i);
                        if (file == null)
                            continue;

                        // Two of one name and size are two files, also where Outlook gives neither a number.
                        while (!keys.Add(file.Key))
                            file.Key += " again";
                        files.Add(file);
                    }
                    catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                    {
                        files.Add(new File { Name = "attachment " + Number(i), Index = i, What = "file", Why = DraftFileReader.Unreadable });
                    }
                    finally
                    {
                        ComObjects.Release(attachment);
                    }
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                files.Add(new File { Name = "the attachments", What = "file", Why = DraftFileReader.Unreadable });
            }
            finally
            {
                ComObjects.Release(attachments);
            }

            return files;
        }

        /// <summary>One attachment, or null for a file that Outlook keeps for what stands in the text.</summary>
        private static File? LookAt(object attachment, int index)
        {
            const int byReference = 4; // olByReference; a file in the cloud is another, newer number.
            const int mail = 5; // olEmbeddeditem
            const int officeObject = 6; // olOLE
            const int inText = 4; // ATT_MHTML_REF
            dynamic look = (dynamic)attachment;
            if (Property(attachment, Hidden) is true || (Property(attachment, Flags) is int flags && (flags & inText) != 0))
                return null;

            // Until the mail is saved, Outlook says neither of the files that Word makes for what stands in the text.
            // They have no size then, and a mark, which a file that a person attached does not have.
            int size = (int)look.Size;
            if (size == 0 && Property(attachment, Mark) is string mark && mark.Length > 0)
                return null;

            int type = (int)look.Type;
            var file = new File { Index = index, Size = size, Name = NameOf(attachment, index) };
            // What tells it from the one that was there before, when it is too large to read every time.
            file.Key = "attachment " + Number(type) + " " + file.Name + "\n" + file.Size.ToString(CultureInfo.InvariantCulture)
                + " " + Property(attachment, Place) + " " + (Property(attachment, Changed) is DateTime changed ? changed.Ticks : 0).ToString(CultureInfo.InvariantCulture);
            switch (type)
            {
                case 1:
                    break;
                case mail:
                    (file.What, file.Why) = ("mail", "an attached mail");
                    break;
                case officeObject:
                    (file.What, file.Why) = ("object", "an object in a mail without HTML");
                    break;
                case byReference:
                default:
                    (file.What, file.Why) = ("file", "a link to a file, not the file");
                    break;
            }

            return file;
        }

        private static string NameOf(object attachment, int index)
        {
            foreach (Func<string?> name in new Func<string?>[] { () => (string?)((dynamic)attachment).FileName, () => (string?)((dynamic)attachment).DisplayName })
            {
                string? said = ComObjects.TryGetString(name);
                if (!string.IsNullOrWhiteSpace(said))
                    return said!;
            }

            return "attachment " + Number(index);
        }

        private const string Tag = "http://schemas.microsoft.com/mapi/proptag/0x";
        internal const string Data = Tag + "37010102"; // PR_ATTACH_DATA_BIN
        private const string Hidden = Tag + "7FFE000B"; // PR_ATTACHMENT_HIDDEN
        private const string Flags = Tag + "37140003"; // PR_ATTACH_FLAGS
        private const string Mark = Tag + "3712001F"; // PR_ATTACH_CONTENT_ID
        private const string Place = Tag + "0E210003"; // PR_ATTACH_NUM
        private const string Changed = Tag + "30080040"; // PR_LAST_MODIFICATION_TIME

        /// <summary>A property of an attachment; null when it has none, which Outlook answers with an error.</summary>
        private static object? Property(object attachment, string name)
        {
            return ComObjects.TryRead(() => ComObjects.GetProperty(attachment, name), out object? value) ? value : null;
        }

        /// <summary>
        /// Its bytes, straight from the mail, also of a file just attached, of one in a saved draft and of one that
        /// came with a forward: 10 MB in 0.2 seconds (Office LTSC 2024).
        /// </summary>
        private void ReadFile(object item, File file)
        {
            object? attachments = null;
            object? attachment = null;
            byte[]? data = null;
            try
            {
                attachments = ((dynamic)item).Attachments;
                attachment = ((dynamic)attachments!)[file.Index];
                data = Property(attachment!, Data) as byte[];
            }
            catch (Exception ex) when (CannotBeRead(ex))
            {
            }
            finally
            {
                ComObjects.Release(attachment);
                ComObjects.Release(attachments);
            }

            if (data == null)
            {
                _held[file.Key] = Held.Nothing();
                return;
            }

            _held[file.Key] = new Held(AsBefore(file.Key, ContentSource.Of(data)), PictureView.Whole);
        }

        /// <summary>
        /// What was read before when it is the same, so that what was made of it is not made again and memory holds it once.
        /// </summary>
        private ContentSource AsBefore(string key, ContentSource content)
        {
            return _held.TryGetValue(key, out Held? before) && before.Content != null && before.Content.Length == content.Length && before.Content.Hash() == content.Hash()
                ? before.Content
                : content;
        }

        private static string Number(int value)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }
    }
}
