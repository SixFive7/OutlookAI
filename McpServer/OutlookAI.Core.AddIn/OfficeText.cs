// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The text in a Word, Excel or PowerPoint file, read out of the file itself: no Office is started. Paragraphs and
    /// table rows are lines, the cells of a row have " | " between them. No pictures, charts or layout.
    /// <para>
    /// Word: headers, the body, footers, footnotes, endnotes and comments; what a tracked change deleted is left out, and
    /// so is text that is hidden. PowerPoint: the slides in their order, each with its notes. Excel: every sheet, each cell
    /// as Excel shows it as far as the file says how (<see cref="SheetNumber"/>); a formula's last result, and its comments.
    /// A slide, a sheet, a row or a column that the file hides is marked as hidden: the person who attaches the file may not
    /// know that it is there.
    /// </para>
    /// </summary>
    internal sealed class OfficeText
    {
        /// <summary>The most characters of text of one file: far over a million tokens, which is all that Claude takes.</summary>
        internal const int MostText = 5000000;

        private readonly OfficePackage _package;
        private readonly StringBuilder _text = new StringBuilder();

        /// <summary>The styles of a Word document whose text it does not show.</summary>
        private readonly HashSet<string> _hiddenStyles = new HashSet<string>(StringComparer.Ordinal);

        private OfficeText(OfficePackage package)
        {
            _package = package;
        }

        /// <summary>The text, or null when the archive holds no Word, Excel or PowerPoint document.</summary>
        /// <exception cref="TooMuchTextException">It holds more than <see cref="MostText"/>, or was made to look like it.</exception>
        /// <exception cref="InvalidDataException">The archive is damaged.</exception>
        /// <exception cref="System.Xml.XmlException">A part of it is.</exception>
        internal static string? Of(Stream file)
        {
            using (OfficePackage package = OfficePackage.Open(file))
            {
                string main = package.MainPart();
                if (main.Length == 0 || !package.Has(main))
                    return null;
                var reader = new OfficeText(package);
                switch (reader.RootOf(main))
                {
                    case "document":
                        reader.Document(main);
                        break;
                    case "workbook":
                        reader.Workbook(main);
                        break;
                    case "presentation":
                        reader.Presentation(main);
                        break;
                    default:
                        return null;
                }

                return reader._text.ToString().Trim();
            }
        }

        private string RootOf(string part)
        {
            using (OfficeXml? xml = _package.Read(part))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.IsStart)
                        return xml.Name;
                }
            }

            return "";
        }

        // ===== Word =====

        private void Document(string main)
        {
            IReadOnlyList<OfficePackage.Relation> relations = _package.RelationsOf(main);
            foreach (OfficePackage.Relation relation in relations)
            {
                if (relation.Is("styles"))
                    FindHiddenStyles(relation.Target);
            }

            Each(relations, "header", "Header");
            Section("", Paragraphs(main));
            Each(relations, "footer", "Footer");
            Each(relations, "footnotes", "Footnotes");
            Each(relations, "endnotes", "Endnotes");
            Each(relations, "comments", "Comments");
        }

        /// <summary>
        /// Finds the styles that hide their text: a style says so itself, or the one it is based on does. A style for a part of
        /// a table has properties for its first row and the like, which are not looked at.
        /// </summary>
        private void FindHiddenStyles(string part)
        {
            var hides = new Dictionary<string, bool>(StringComparer.Ordinal);
            var basedOn = new Dictionary<string, string>(StringComparer.Ordinal);
            string style = "";
            using (OfficeXml? xml = _package.Read(part))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.Starts("style"))
                        style = xml.Attribute("styleId") ?? "";
                    else if (xml.Starts("basedOn"))
                        basedOn[style] = xml.Attribute("val") ?? "";
                    else if (xml.Starts("vanish"))
                        hides[style] = !IsFalse(xml.Attribute("val"));
                    else if (xml.Starts("pPr") || xml.Starts("tblStylePr") || xml.Starts("rPrChange"))
                        xml.Skip();
                }
            }

            // Word takes ten styles on top of each other; a file can say more, and a circle.
            const int deepest = 20;
            foreach (string id in hides.Keys.Concat(basedOn.Keys))
            {
                string at = id;
                for (int i = 0; i < deepest && !hides.ContainsKey(at) && basedOn.TryGetValue(at, out string? under); i++)
                    at = under;
                if (hides.TryGetValue(at, out bool hidden) && hidden)
                    _hiddenStyles.Add(id);
            }
        }

        /// <summary>The parts of a kind; the first page, the even and the odd ones often have the same header.</summary>
        private void Each(IReadOnlyList<OfficePackage.Relation> relations, string kind, string title)
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficePackage.Relation relation in relations)
            {
                if (!relation.Is(kind))
                    continue;
                string text = Paragraphs(relation.Target);
                if (text.Length > 0 && seen.Add(text))
                    Section(title, text);
            }
        }

        // ===== PowerPoint =====

        private void Presentation(string main)
        {
            var parts = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (OfficePackage.Relation relation in _package.RelationsOf(main))
                parts[relation.Id] = relation.Target;

            var slides = new List<string>();
            using (OfficeXml? xml = _package.Read(main))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.Starts("sldId") && parts.TryGetValue(xml.Reference(), out string? slide))
                        slides.Add(slide);
                }
            }

            for (int i = 0; i < slides.Count; i++)
            {
                string title = "Slide " + Number(i + 1) + (IsHidden(slides[i]) ? " (hidden)" : "");
                Section(title, Paragraphs(slides[i]), evenEmpty: true);
                foreach (OfficePackage.Relation relation in _package.RelationsOf(slides[i]))
                {
                    if (relation.Is("diagramData"))
                        Section("", Paragraphs(relation.Target));
                    else if (relation.Is("notesSlide"))
                        Section("Notes of slide " + Number(i + 1), Paragraphs(relation.Target));
                }
            }
        }

        /// <summary>Whether a slide is left out when the presentation is shown.</summary>
        private bool IsHidden(string slide)
        {
            using (OfficeXml? xml = _package.Read(slide))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.IsStart)
                        return IsFalse(xml.Attribute("show"));
                }
            }

            return false;
        }

        // ===== Both =====

        /// <summary>
        /// The paragraphs and tables of a part. Word and PowerPoint call them the same: p, t, br, tbl, tr, tc.
        /// </summary>
        private string Paragraphs(string part)
        {
            var text = new StringBuilder();
            int row = 0;
            using (OfficeXml? xml = _package.Read(part))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.IsStart)
                    {
                        switch (xml.Name)
                        {
                            case "t":
                                xml.Text((piece, count) => Add(text, piece, count));
                                continue;
                            case "pPr":
                                // Tab stops are in here and are no tabs; of the rest only a list's mark is text.
                                if (IsListItem(xml))
                                    Add(text, "- ");
                                continue;
                            case "rPr":
                                SkipHiddenRun(xml);
                                continue;
                            case "sectPr":
                            case "tblPr":
                            case "tcPr":
                            case "trPr":
                            case "moveFrom":
                            case "Fallback":
                                xml.Skip();
                                continue;
                            case "fld":
                                if (xml.Attribute("type") == "slidenum")
                                    xml.Skip();
                                continue;
                            case "footnote":
                            case "endnote":
                                if (xml.Attribute("type") != null)
                                    xml.Skip();
                                else
                                    Add(text, "[" + xml.Attribute("id") + "] ");
                                continue;
                            case "comment":
                                Add(text, xml.Attribute("author") + ": ");
                                continue;
                            case "footnoteReference":
                            case "endnoteReference":
                                Add(text, "[" + (xml.Name == "footnoteReference" ? "footnote " : "endnote ") + xml.Attribute("id") + "]");
                                continue;
                            case "tab":
                                text.Append('\t');
                                continue;
                            case "noBreakHyphen":
                                text.Append('-');
                                continue;
                            case "br":
                            case "cr":
                                text.Append(row > 0 ? ' ' : '\n');
                                continue;
                            case "tr":
                                row += xml.IsEmpty ? 0 : 1;
                                continue;
                        }
                    }

                    if (xml.Ends("p"))
                        EndParagraph(text, row > 0);
                    else if (xml.Ends("tc"))
                    {
                        TrimEnd(text);
                        text.Append(" | ");
                    }
                    else if (xml.Ends("tr"))
                    {
                        row--;
                        if (text.Length >= 3 && text[text.Length - 2] == '|')
                            text.Length -= 3;
                        text.Append(row > 0 ? ' ' : '\n');
                    }
                }
            }

            return text.ToString().Trim();
        }

        /// <summary>Reads the properties of a run to their end, and the run too when they or its style hide it.</summary>
        private void SkipHiddenRun(OfficeXml xml)
        {
            if (xml.IsEmpty)
                return;
            int depth = xml.Depth;
            bool styleHides = false;
            bool? itself = null;
            while (xml.Next() && xml.Depth > depth)
            {
                // Deeper down stand the properties it had before a tracked change.
                if (xml.Depth != depth + 1)
                    continue;
                if (xml.Starts("vanish"))
                    itself = !IsFalse(xml.Attribute("val"));
                else if (xml.Starts("rStyle"))
                    styleHides = _hiddenStyles.Contains(xml.Attribute("val") ?? "");
            }

            if (itself ?? styleHides)
                SkipRest(xml, depth);
        }

        /// <summary>Goes to the end of the run or the paragraph whose properties, at <paramref name="depth"/>, were just read.</summary>
        private static void SkipRest(OfficeXml xml, int depth)
        {
            while (xml.Depth >= depth && xml.Next())
            {
            }
        }

        /// <summary>Ends a line; one with only a list's mark is empty, and of empty ones in a row one is enough.</summary>
        private static void EndParagraph(StringBuilder text, bool inRow)
        {
            int length = text.Length;
            if (length >= 2 && text[length - 1] == ' ' && text[length - 2] == '-' && (length == 2 || text[length - 3] == '\n'))
                text.Length -= 2;
            if (inRow)
                text.Append(' ');
            else if (text.Length < 2 || text[text.Length - 1] != '\n' || text[text.Length - 2] != '\n')
                text.Append('\n');
        }

        /// <summary>
        /// Reads the properties of a paragraph to their end, and the paragraph too when its style hides it. A piece in it that
        /// was made visible again goes with it.
        /// </summary>
        private bool IsListItem(OfficeXml xml)
        {
            bool item = false;
            bool hidden = false;
            if (xml.IsEmpty)
                return false;
            int depth = xml.Depth;
            while (xml.Next() && xml.Depth > depth)
            {
                item |= (xml.Starts("numId") && xml.Attribute("val") != "0") || xml.Starts("buChar") || xml.Starts("buAutoNum");
                hidden |= xml.Depth == depth + 1 && xml.Starts("pStyle") && _hiddenStyles.Contains(xml.Attribute("val") ?? "");
            }

            if (hidden)
                SkipRest(xml, depth);
            return item && !hidden;
        }

        // ===== Excel =====

        private void Workbook(string main)
        {
            var parts = new Dictionary<string, string>(StringComparer.Ordinal);
            string shared = "";
            string styles = "";
            foreach (OfficePackage.Relation relation in _package.RelationsOf(main))
            {
                parts[relation.Id] = relation.Target;
                if (relation.Is("sharedStrings"))
                    shared = relation.Target;
                else if (relation.Is("styles"))
                    styles = relation.Target;
            }

            var sheets = new List<KeyValuePair<string, string>>();
            bool from1904 = false;
            using (OfficeXml? xml = _package.Read(main))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.Starts("workbookPr"))
                        from1904 = IsTrue(xml.Attribute("date1904"));
                    else if (xml.Starts("sheet") && parts.TryGetValue(xml.Reference(), out string? part))
                    {
                        string? state = xml.Attribute("state");
                        sheets.Add(new KeyValuePair<string, string>(
                            "Sheet \"" + xml.Attribute("name") + "\"" + (state == null || state == "visible" ? "" : " (hidden)"), part));
                    }
                }
            }

            List<string> strings = SharedStrings(shared);
            List<SheetNumber> formats = Formats(styles);
            foreach (KeyValuePair<string, string> sheet in sheets)
            {
                Section(sheet.Key, "", evenEmpty: true);
                Sheet(sheet.Value, strings, formats, from1904);
                foreach (OfficePackage.Relation relation in _package.RelationsOf(sheet.Value))
                {
                    if (relation.Is("comments"))
                        Comments(relation.Target);
                }
            }
        }

        private List<string> SharedStrings(string part)
        {
            var strings = new List<string>();
            long total = 0;
            using (OfficeXml? xml = _package.Read(part))
            {
                while (xml != null && xml.Next())
                {
                    if (!xml.Starts("si"))
                        continue;
                    string text = RichText(xml);
                    strings.Add(text);

                    // An empty one costs memory too.
                    total += text.Length + 16;
                    if (total > MostText * 2L)
                        throw new TooMuchTextException();
                }
            }

            return strings;
        }

        /// <summary>The runs of a text, without the small signs that tell how a Japanese word is read.</summary>
        private static string RichText(OfficeXml xml)
        {
            if (xml.IsEmpty)
                return "";
            var text = new StringBuilder();
            int depth = xml.Depth;
            while (xml.Next() && xml.Depth > depth)
            {
                if (xml.Starts("rPh"))
                    xml.Skip();
                else if (xml.Starts("t"))
                    text.Append(xml.Text());
            }

            return text.ToString();
        }

        /// <summary>The number format of each cell style, by its number.</summary>
        private List<SheetNumber> Formats(string part)
        {
            var codes = new Dictionary<int, string>();
            var made = new Dictionary<int, SheetNumber>();
            var formats = new List<SheetNumber>();
            bool cells = false;
            using (OfficeXml? xml = _package.Read(part))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.Starts("numFmt"))
                        codes[Integer(xml.Attribute("numFmtId"))] = xml.Attribute("formatCode") ?? "";
                    else if (xml.Starts("cellXfs"))
                        cells = !xml.IsEmpty;
                    else if (xml.Ends("cellXfs"))
                        cells = false;
                    else if (cells && xml.Starts("xf"))
                    {
                        int id = Integer(xml.Attribute("numFmtId"));
                        if (!made.TryGetValue(id, out SheetNumber? format))
                            made[id] = format = codes.TryGetValue(id, out string? code) ? SheetNumber.Of(code) : SheetNumber.BuiltIn(id);
                        formats.Add(format);
                    }
                }
            }

            return formats;
        }

        private void Sheet(string part, List<string> strings, List<SheetNumber> formats, bool from1904)
        {
            int row = 0;

            // The cell it is at, and the last one that stands in the line: one without a value does not, and takes its place.
            int column = 0;
            int shown = 0;
            string hidden = "";
            var line = new StringBuilder();
            var hiddenColumns = new StringBuilder();
            using (OfficeXml? xml = _package.Read(part))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.Starts("col") && IsTrue(xml.Attribute("hidden")))
                    {
                        string first = ColumnName(Integer(xml.Attribute("min")));
                        string last = ColumnName(Integer(xml.Attribute("max")));
                        hiddenColumns.Append(hiddenColumns.Length == 0 ? "" : ", ").Append(first == last ? first : first + "-" + last);
                        Check(hiddenColumns.Length);
                    }
                    else if (xml.Ends("cols") && hiddenColumns.Length > 0)
                        Add("Hidden columns: " + hiddenColumns + "\n");
                    else if (xml.Starts("row"))
                    {
                        hidden = IsTrue(xml.Attribute("hidden")) ? " (hidden)" : "";
                        row = xml.Attribute("r") is string number ? Integer(number) : row + 1;
                        column = 0;
                        shown = 0;
                        line.Clear();
                    }
                    else if (xml.Starts("c"))
                    {
                        int at = ColumnOf(xml.Attribute("r"));
                        column = at == 0 ? column + 1 : at;
                        string value = Cell(xml, strings, formats, from1904);
                        if (value.Length == 0)
                            continue;

                        // A far cell gets its column's name in front, in place of a row of empty ones.
                        const int near = 20;
                        if (column - shown <= near)
                        {
                            for (int i = shown; i < column; i++)
                                line.Append(" | ");
                        }
                        else
                            line.Append(" | [column ").Append(ColumnName(column)).Append("] ");
                        line.Append(value.Replace('\n', ' '));
                        shown = column;
                        Check(line.Length);
                    }
                    else if (xml.Ends("row") && line.Length > 0)
                    {
                        Add(Number(row) + hidden + line + "\n");
                        line.Clear();
                    }
                }
            }
        }

        private static string Cell(OfficeXml xml, List<string> strings, List<SheetNumber> formats, bool from1904)
        {
            string type = xml.Attribute("t") ?? "n";
            int style = Integer(xml.Attribute("s"));
            if (xml.IsEmpty)
                return "";
            string? value = null;
            string formula = "";
            int depth = xml.Depth;
            while (xml.Next() && xml.Depth > depth)
            {
                if (xml.Starts("v"))
                    value = xml.Text();
                else if (xml.Starts("is"))
                    value = RichText(xml);
                else if (xml.Starts("f"))
                    formula = xml.Text();
            }

            // A program that wrote the file without Excel may have left the result out, or an empty place for the number.
            if (value == null || (value.Length == 0 && type == "n"))
                return formula.Length == 0 ? "" : "=" + formula;
            switch (type)
            {
                case "s":
                    return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index < strings.Count ? strings[index] : "";
                case "b":
                    return value == "1" ? "TRUE" : "FALSE";
                case "n":
                    return (style < formats.Count ? formats[style] : SheetNumber.General).Show(value, from1904);
                default:
                    return value;
            }
        }

        private void Comments(string part)
        {
            using (OfficeXml? xml = _package.Read(part))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.Starts("comment"))
                        Add("Comment at " + xml.Attribute("ref") + ": " + RichText(xml).Replace('\n', ' ') + "\n");
                }
            }
        }

        /// <summary>The number of the column in "BC12", from 1; 0 when there is none.</summary>
        private static int ColumnOf(string? cell)
        {
            int column = 0;
            foreach (char c in cell ?? "")
            {
                if (c < 'A' || c > 'Z' || column > 100000)
                    break;
                column = (column * 26) + (c - 'A' + 1);
            }

            return column;
        }

        private static string ColumnName(int column)
        {
            string name = "";
            for (; column > 0; column = (column - 1) / 26)
                name = (char)('A' + ((column - 1) % 26)) + name;
            return name;
        }

        // ===== The text so far =====

        private void Section(string title, string text, bool evenEmpty = false)
        {
            if (text.Length == 0 && !evenEmpty)
                return;
            if (_text.Length > 0)
                Add("\n");
            if (title.Length > 0)
                Add("## " + title + "\n");
            if (text.Length > 0)
                Add(text + "\n");
        }

        private void Add(string text)
        {
            _text.Append(text);
            Check(_text.Length);
        }

        private void Add(StringBuilder text, string piece)
        {
            text.Append(piece);
            Check(_text.Length + text.Length);
        }

        private void Add(StringBuilder text, char[] piece, int count)
        {
            text.Append(piece, 0, count);
            Check(_text.Length + text.Length);
        }

        private static void Check(int length)
        {
            if (length > MostText)
                throw new TooMuchTextException();
        }

        private static void TrimEnd(StringBuilder text)
        {
            while (text.Length > 0 && text[text.Length - 1] == ' ')
                text.Length--;
        }

        private static bool IsTrue(string? value)
        {
            return value == "1" || value == "true" || value == "on";
        }

        private static bool IsFalse(string? value)
        {
            return value == "0" || value == "false" || value == "off";
        }

        private static int Integer(string? value)
        {
            return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int number) ? number : 0;
        }

        private static string Number(int value)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }
    }
}
