// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The pictures in a piece of a mail, from the XML that Word writes for it (<c>Range.WordOpenXML</c>): the file each was
    /// put in the mail with, the part of it that shows and how it is turned. Pure.
    /// <para>
    /// This is where a photo's own bytes are. The other way, a drawing Word makes of it, takes Word five seconds and 58 MB for
    /// a photo of a phone (measured 2026-12-28), and has only the pixels of the size it is shown at.
    /// </para>
    /// </summary>
    internal static class WordPictures
    {
        /// <summary>
        /// What stands in the line of text of the piece, in its order: one entry for each of Word's own InlineShapes, null
        /// for one that is no picture, or a picture whose looks its file does not show. With <paramref name="beside"/> the
        /// same of what floats beside the text and has its anchor in it.
        /// </summary>
        /// <exception cref="XmlException">This is not what Word writes.</exception>
        internal static IReadOnlyList<WordPicture?> Read(string xml, bool beside = false)
        {
            var found = new List<Shown?>();
            var targets = new Dictionary<string, string>(StringComparer.Ordinal);
            ReadParts(xml, part =>
                part == "/word/document.xml" ? reader => ReadText(reader, found, beside)
                : part == "/word/_rels/document.xml.rels" ? reader => ReadTargets(reader, targets)
                : (Action<XmlReader>?)null);

            var files = new Dictionary<string, ContentSource?>(StringComparer.OrdinalIgnoreCase);
            foreach (Shown? shown in found)
            {
                if (shown != null && targets.TryGetValue(shown.Reference, out string? target))
                    files["/word/" + target] = null;
            }

            if (files.Count > 0)
                ReadParts(xml, part => files.ContainsKey(part) ? reader => files[part] = ReadFile(reader) : (Action<XmlReader>?)null);
            return found.ConvertAll(shown =>
                shown != null && targets.TryGetValue(shown.Reference, out string? target) && files["/word/" + target] is ContentSource file
                    ? new WordPicture(file, shown.View)
                    : null);
        }

        /// <summary>
        /// Goes through the parts, and gives each to what <paramref name="wanted"/> says for its name, which reads to its end.
        /// The others are passed over, because they are as long as the photos in the mail.
        /// </summary>
        private static void ReadParts(string xml, Func<string, Action<XmlReader>?> wanted)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                IgnoreWhitespace = true,
            };
            using (XmlReader reader = XmlReader.Create(new StringReader(xml), settings))
            {
                bool more = reader.Read();
                while (more)
                {
                    if (IsStart(reader, "part"))
                    {
                        Action<XmlReader>? read = wanted(reader.GetAttribute("name", reader.NamespaceURI) ?? "");
                        if (read == null)
                        {
                            // It stands at what comes behind the part then.
                            reader.Skip();
                            more = !reader.EOF;
                            continue;
                        }

                        read(reader);
                    }

                    more = reader.Read();
                }
            }
        }

        private static void ReadText(XmlReader reader, List<Shown?> found, bool beside)
        {
            int depth = reader.Depth;
            bool more = reader.Read();
            while (more && reader.Depth > depth)
            {
                // The same thing once more, for a Word before 2010; the text in a box, which is no part of the line; and
                // what is not asked for.
                if (IsStart(reader, "Fallback") || IsStart(reader, "txbxContent") || IsStart(reader, beside ? "inline" : "anchor"))
                {
                    reader.Skip();
                    continue;
                }

                if (IsStart(reader, beside ? "anchor" : "inline"))
                    found.Add(ReadDrawing(reader));
                else if ((IsStart(reader, "object") || IsStart(reader, "pict")) && IsBeside(reader) == beside)
                    found.Add(null);
                more = reader.Read();
            }
        }

        /// <summary>
        /// From the start of a drawing to its end. Null when it holds no picture or more than one, and when Word shows the
        /// picture in another way than its file does: in a frame of another form, or lighter, or without its colours.
        /// </summary>
        private static Shown? ReadDrawing(XmlReader reader)
        {
            if (reader.IsEmptyElement)
                return null;
            string reference = "";
            int pictures = 0;
            bool plain = true;
            var part = PictureView.Whole;
            double degrees = 0;
            bool mirrored = false;
            int depth = reader.Depth;
            int inPicture = int.MaxValue;
            while (reader.Read() && reader.Depth > depth)
            {
                if (IsStart(reader, "blip"))
                {
                    pictures++;
                    reference = Attribute(reader, "embed");
                    inPicture = reader.IsEmptyElement ? int.MaxValue : reader.Depth + 1;
                }
                else if (reader.Depth < inPicture)
                {
                    inPicture = int.MaxValue;
                }
                else if (reader.Depth == inPicture && reader.NodeType == XmlNodeType.Element && reader.LocalName != "extLst")
                {
                    plain = false;
                }

                if (IsStart(reader, "srcRect"))
                {
                    const double all = 100000;
                    part = new PictureView(Number(reader, "l") / all, Number(reader, "t") / all, Number(reader, "r") / all, Number(reader, "b") / all);
                }
                else if (IsStart(reader, "xfrm"))
                {
                    const double degree = 60000;
                    bool over = IsTrue(reader, "flipV");
                    // Top and bottom changed over is left and right changed over, turned half around.
                    mirrored = IsTrue(reader, "flipH") != over;
                    degrees = (Number(reader, "rot") / degree) + (over ? 180 : 0);
                }
                else if (IsStart(reader, "prstGeom"))
                {
                    // Rounded corners are no more than a frame.
                    plain &= Attribute(reader, "prst").EndsWith("rect", StringComparison.OrdinalIgnoreCase);
                }
                else if (IsStart(reader, "custGeom"))
                {
                    plain = false;
                }
            }

            return pictures == 1 && plain && reference.Length > 0 ? new Shown(reference, part.Turned(degrees, mirrored)) : null;
        }

        /// <summary>
        /// From the start of a drawing as Word 2007 wrote them to its end: whether it says where on the page it stands. How it
        /// looks is left to Word.
        /// </summary>
        private static bool IsBeside(XmlReader reader)
        {
            bool beside = false;
            int depth = reader.Depth;
            bool more = !reader.IsEmptyElement && reader.Read();
            while (more && reader.Depth > depth)
            {
                beside |= reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == "urn:schemas-microsoft-com:vml"
                    && (reader.GetAttribute("style") ?? "").IndexOf("position:absolute", StringComparison.Ordinal) >= 0;
                more = reader.Read();
            }

            return beside;
        }

        private static void ReadTargets(XmlReader reader, Dictionary<string, string> targets)
        {
            int depth = reader.Depth;
            while (reader.Read() && reader.Depth > depth)
            {
                if (IsStart(reader, "Relationship") && reader.GetAttribute("TargetMode") != "External")
                    targets[reader.GetAttribute("Id") ?? ""] = reader.GetAttribute("Target") ?? "";
            }
        }

        private static ContentSource? ReadFile(XmlReader reader)
        {
            if (!reader.ReadToDescendant("binaryData", reader.NamespaceURI))
                return null;
            var piece = new byte[64 * 1024];
            using (var file = new MemoryStream())
            {
                int read;
                while ((read = reader.ReadElementContentAsBase64(piece, 0, piece.Length)) > 0)
                    file.Write(piece, 0, read);
                return ContentSource.Of(file.ToArray());
            }
        }

        private static bool IsStart(XmlReader reader, string name)
        {
            return reader.NodeType == XmlNodeType.Element && reader.LocalName == name;
        }

        private static string Attribute(XmlReader reader, string name)
        {
            string value = "";
            for (bool more = reader.MoveToFirstAttribute(); more; more = reader.MoveToNextAttribute())
            {
                if (reader.LocalName == name)
                    value = reader.Value;
            }

            reader.MoveToElement();
            return value;
        }

        private static double Number(XmlReader reader, string name)
        {
            return double.TryParse(reader.GetAttribute(name), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out double value) ? value : 0;
        }

        private static bool IsTrue(XmlReader reader, string name)
        {
            string? value = reader.GetAttribute(name);
            return value == "1" || value == "true";
        }

        private sealed class Shown
        {
            internal Shown(string reference, PictureView view)
            {
                Reference = reference;
                View = view;
            }

            internal string Reference { get; }

            internal PictureView View { get; }
        }
    }

    /// <summary>A picture as it is stored in a mail, and how the mail shows it.</summary>
    internal sealed class WordPicture
    {
        internal WordPicture(ContentSource file, PictureView view)
        {
            File = file;
            View = view;
        }

        internal ContentSource File { get; }

        internal PictureView View { get; }
    }
}
