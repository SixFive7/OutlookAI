// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The parts of a Word, Excel or PowerPoint file, which is a ZIP archive with XML in it.
    /// <para>
    /// The file is somebody else's and is read inside Outlook, so nothing in it may take more than its share: a part is
    /// unpacked as it is read and never whole, and everything stops at <see cref="MostUnpacked"/>. One word of XML may
    /// not be longer than <see cref="LongestStep"/>, elements may not nest deeper than <see cref="Deepest"/>, there may be
    /// <see cref="MostSteps"/> of them, and the different names together have a limit too, because the reader keeps those, as
    /// have the long texts in attributes, because what reads them may keep those.
    /// No DTD and nothing from outside is read.
    /// </para>
    /// </summary>
    internal sealed class OfficePackage : IDisposable
    {
        private const long MostUnpacked = 200L * 1024 * 1024;
        private const long LongestStep = 4L * 1024 * 1024;
        private const int MostSteps = 5000000;
        internal const int Deepest = 500;
        private const int MostNameCharacters = 1024 * 1024;
        private const int MostAttributeCharacters = 2 * OfficeText.MostText;
        private const int MostParts = 20000;

        private readonly ZipArchive _archive;
        private readonly Dictionary<string, ZipArchiveEntry> _parts = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        private long _unpacked;
        private int _steps;
        private int _attributeCharacters;

        private OfficePackage(ZipArchive archive)
        {
            _archive = archive;
            foreach (ZipArchiveEntry entry in archive.Entries)
                _parts[entry.FullName.Replace('\\', '/').TrimStart('/')] = entry;
        }

        /// <exception cref="InvalidDataException">It is not a whole ZIP archive.</exception>
        internal static OfficePackage Open(Stream file)
        {
            if (PartsIn(file) > MostParts)
                throw new TooMuchTextException();
            file.Position = 0;
            return new OfficePackage(new ZipArchive(file, ZipArchiveMode.Read));
        }

        /// <summary>
        /// How many parts the archive's directory lists, up to one more than may be. Counted before .NET makes an object for each: what the
        /// archive says at its end of their number may be a lie, which .NET sees only when it has made them all.
        /// </summary>
        private static int PartsIn(Stream file)
        {
            const int record = 22;
            byte[] end = Bytes(file, file.Length - Math.Min(file.Length, record + ushort.MaxValue), record + ushort.MaxValue);
            for (int at = end.Length - record; at >= 0; at--)
            {
                if (end[at] != 'P' || end[at + 1] != 'K' || end[at + 2] != 5 || end[at + 3] != 6)
                    continue;
                uint directory = BitConverter.ToUInt32(end, at + 16);

                // The numbers that say that the real ones, and another place of the directory, stand elsewhere: an archive of more than
                // 65,534 parts or 4 GB.
                bool elsewhere = directory == uint.MaxValue || BitConverter.ToUInt16(end, at + 4) == ushort.MaxValue || BitConverter.ToUInt16(end, at + 10) == ushort.MaxValue;
                return elsewhere ? int.MaxValue : PartsFrom(file, directory);
            }

            throw new InvalidDataException("The archive has no end.");
        }

        private static int PartsFrom(Stream file, uint directory)
        {
            const int header = 46;
            int parts = 0;
            long at = directory;
            byte[] entry;
            while (parts <= MostParts && (entry = Bytes(file, at, header)).Length == header
                && entry[0] == 'P' && entry[1] == 'K' && entry[2] == 1 && entry[3] == 2)
            {
                // Behind it stand its name, something more, and a remark.
                at += header + BitConverter.ToUInt16(entry, 28) + BitConverter.ToUInt16(entry, 30) + BitConverter.ToUInt16(entry, 32);
                parts++;
            }

            return parts;
        }

        /// <summary>The bytes from <paramref name="from"/> on, at most <paramref name="count"/>.</summary>
        private static byte[] Bytes(Stream file, long from, int count)
        {
            var bytes = new byte[(int)Math.Max(0, Math.Min(count, file.Length - from))];
            file.Position = Math.Min(from, file.Length);
            int have = 0;
            int more;
            while (have < bytes.Length && (more = file.Read(bytes, have, bytes.Length - have)) > 0)
                have += more;
            return bytes;
        }

        public void Dispose()
        {
            _archive.Dispose();
        }

        /// <summary>The part that is the document itself, or "" when it is no Office file.</summary>
        internal string MainPart()
        {
            foreach (Relation relation in RelationsOf(""))
            {
                if (relation.Is("officeDocument"))
                    return relation.Target;
            }

            return "";
        }

        internal bool Has(string part)
        {
            return _parts.ContainsKey(part);
        }

        /// <summary>What a part refers to inside the file, in the order of the file.</summary>
        internal IReadOnlyList<Relation> RelationsOf(string part)
        {
            int slash = part.LastIndexOf('/');
            string folder = part.Substring(0, slash + 1);
            var relations = new List<Relation>();
            using (OfficeXml? xml = Read(folder + "_rels/" + part.Substring(slash + 1) + ".rels"))
            {
                while (xml != null && xml.Next())
                {
                    if (xml.Starts("Relationship") && xml.Attribute("TargetMode") != "External")
                        relations.Add(new Relation(xml.Attribute("Id") ?? "", xml.Attribute("Type") ?? "", Resolve(folder, xml.Attribute("Target") ?? "")));
                }
            }

            return relations;
        }

        /// <summary>Null when the part is not there.</summary>
        internal OfficeXml? Read(string part)
        {
            return _parts.TryGetValue(part, out ZipArchiveEntry? entry) ? new OfficeXml(new Measured(this, entry.Open())) : null;
        }

        private static string Resolve(string folder, string target)
        {
            var steps = new List<string>();
            foreach (string step in (target.StartsWith("/", StringComparison.Ordinal) ? target : folder + target).Split('/'))
            {
                if (step == ".." && steps.Count > 0)
                    steps.RemoveAt(steps.Count - 1);
                else if (step.Length > 0 && step != "." && step != "..")
                    steps.Add(step);
            }

            return string.Join("/", steps);
        }

        /// <summary>A reference from one part to another.</summary>
        internal sealed class Relation
        {
            private readonly string _type;

            internal Relation(string id, string type, string target)
            {
                Id = id;
                _type = type;
                Target = target;
            }

            internal string Id { get; }

            internal string Target { get; }

            /// <summary>By the last word of its type: the strict and the usual form differ only before that.</summary>
            internal bool Is(string kind)
            {
                return _type.EndsWith("/" + kind, StringComparison.Ordinal);
            }
        }

        /// <summary>A part as it is unpacked, counted.</summary>
        internal sealed class Measured : Stream
        {
            private readonly OfficePackage _package;
            private readonly Stream _part;
            private long _step;

            internal Measured(OfficePackage package, Stream part)
            {
                _package = package;
                _part = part;
            }

            /// <summary>The reader is at its next word.</summary>
            internal void Step()
            {
                _step = 0;
                if (++_package._steps > MostSteps)
                    throw new TooMuchTextException();
            }

            /// <summary>
            /// The text of an attribute is asked for. Short ones are not counted: a large sheet has millions, and there are no more
            /// of them than steps.
            /// </summary>
            internal string Attribute(string value)
            {
                const int isShort = 64;
                if (value.Length > isShort)
                    _package._attributeCharacters += value.Length;
                if (_package._attributeCharacters > MostAttributeCharacters)
                    throw new TooMuchTextException();
                return value;
            }

            public override int Read(byte[] buffer, int offset, int count)
            {
                int read = _part.Read(buffer, offset, count);
                _step += read;
                _package._unpacked += read;
                if (_step > LongestStep || _package._unpacked > MostUnpacked)
                    throw new TooMuchTextException();
                return read;
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing)
                    _part.Dispose();
                base.Dispose(disposing);
            }

            public override bool CanRead => true;

            public override bool CanSeek => false;

            public override bool CanWrite => false;

            public override long Length => throw new NotSupportedException();

            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

            public override void Flush()
            {
            }

            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

            public override void SetLength(long value) => throw new NotSupportedException();

            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        }

        /// <summary>The names in a part, which the reader keeps as long as it reads.</summary>
        internal sealed class Names : NameTable
        {
            private int _characters;

            public override string Add(char[] key, int start, int len)
            {
                return Get(key, start, len) ?? Counted(base.Add(key, start, len));
            }

            public override string Add(string key)
            {
                return Get(key) ?? Counted(base.Add(key));
            }

            private string Counted(string name)
            {
                _characters += name.Length;
                if (_characters > MostNameCharacters)
                    throw new TooMuchTextException();
                return name;
            }
        }
    }

    /// <summary>A file holds more than Claude would take, or was made to look like that.</summary>
    internal sealed class TooMuchTextException : Exception
    {
        internal TooMuchTextException()
            : base("The file holds too much text.")
        {
        }
    }

    /// <summary>
    /// One part, read forward, by the plain names of its elements: the prefixes and the namespaces differ between the usual
    /// and the strict form of these files, the names do not.
    /// </summary>
    internal sealed class OfficeXml : IDisposable
    {
        private readonly OfficePackage.Measured _part;
        private readonly XmlReader _reader;
        private readonly char[] _piece = new char[4096];

        internal OfficeXml(OfficePackage.Measured part)
        {
            _part = part;
            _reader = XmlReader.Create(part, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                NameTable = new OfficePackage.Names(),
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                CloseInput = true,
            });
        }

        public void Dispose()
        {
            _reader.Dispose();
        }

        /// <summary>Goes to the next element, end or text.</summary>
        internal bool Next()
        {
            _part.Step();
            if (!_reader.Read())
                return false;
            if (_reader.Depth > OfficePackage.Deepest)
                throw new TooMuchTextException();
            return true;
        }

        internal int Depth
        {
            get { return _reader.Depth; }
        }

        internal string Name
        {
            get { return _reader.LocalName; }
        }

        internal bool IsStart
        {
            get { return _reader.NodeType == XmlNodeType.Element; }
        }

        internal bool IsEmpty
        {
            get { return _reader.IsEmptyElement; }
        }

        internal bool Starts(string name)
        {
            return _reader.NodeType == XmlNodeType.Element && _reader.LocalName == name;
        }

        internal bool Ends(string name)
        {
            return _reader.LocalName == name
                && (_reader.NodeType == XmlNodeType.EndElement || (_reader.NodeType == XmlNodeType.Element && _reader.IsEmptyElement));
        }

        /// <summary>By its plain name; null when it is not there.</summary>
        internal string? Attribute(string name)
        {
            string? value = null;
            for (bool more = _reader.MoveToFirstAttribute(); more; more = _reader.MoveToNextAttribute())
            {
                if (_reader.LocalName == name && _reader.Prefix != "xmlns")
                    value = _part.Attribute(_reader.Value);
            }

            _reader.MoveToElement();
            return value;
        }

        /// <summary>Its reference to another part (<see cref="OfficePackage.Relation.Id"/>), or "".</summary>
        internal string Reference()
        {
            string value = "";
            for (bool more = _reader.MoveToFirstAttribute(); more; more = _reader.MoveToNextAttribute())
            {
                if (_reader.LocalName == "id" && _reader.NamespaceURI.Length > 0)
                    value = _part.Attribute(_reader.Value);
            }

            _reader.MoveToElement();
            return value;
        }

        /// <summary>Goes to the end of the element it is at.</summary>
        internal void Skip()
        {
            if (_reader.IsEmptyElement)
                return;
            int depth = _reader.Depth;
            while (Next() && _reader.Depth > depth)
            {
            }
        }

        /// <summary>Gives the text of the element it is at to <paramref name="take"/>, in pieces, and goes to its end.</summary>
        internal void Text(Action<char[], int> take)
        {
            if (_reader.IsEmptyElement)
                return;
            int depth = _reader.Depth;
            while (Next() && _reader.Depth > depth)
            {
                if (!_reader.CanReadValueChunk || !_reader.HasValue)
                    continue;
                int read;
                while ((read = _reader.ReadValueChunk(_piece, 0, _piece.Length)) > 0)
                {
                    _part.Step();
                    take(_piece, read);
                }
            }
        }

        /// <summary>The text of the element it is at, when that is a short one, and goes to its end.</summary>
        internal string Text()
        {
            var text = new StringBuilder();
            Text((piece, count) =>
            {
                text.Append(piece, 0, count);
                if (text.Length > LongestValue)
                    throw new TooMuchTextException();
            });
            return text.ToString();
        }

        /// <summary>A cell of Excel holds at most 32,767 characters; nothing that is read whole is longer.</summary>
        private const int LongestValue = 65536;
    }
}
