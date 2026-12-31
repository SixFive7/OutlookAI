// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What a PDF says about itself without being drawn: whether it is whole, whether it is locked, and how many pages it
    /// has. It goes to Claude as it is; this only tells which ones Anthropic would refuse, and what the pane says. Pure.
    /// <para>
    /// It walks once through the file's dictionaries, past the streams in between, and through the compressed ones that hold
    /// dictionaries themselves (object streams, PDF 1.5). The number of pages is the largest <c>/Count</c> of a
    /// <c>/Type /Pages</c>: the root of the tree has them all.
    /// </para>
    /// </summary>
    public sealed class PdfLook
    {
        /// <summary>The most that is unpacked of the object streams together; what comes after it stays unread.</summary>
        private const int MostUnpacked = 32 * 1024 * 1024;

        /// <summary>The most of one of them; about a hundred objects of some hundred bytes is what one holds.</summary>
        private const int MostOfOne = 4 * 1024 * 1024;

        private const int DeepestDictionary = 200;

        private int _unpacked;

        private PdfLook()
        {
        }

        /// <summary>Whether it has an end, which a PDF that was cut off has not.</summary>
        public bool IsWhole { get; private set; }

        /// <summary>
        /// Whether it is encrypted, also when it opens without a password: Anthropic's documentation asks for a PDF without
        /// password and encryption.
        /// </summary>
        public bool IsEncrypted { get; private set; }

        /// <summary>How many pages it has; 0 when it does not say so in a way this reads.</summary>
        public int Pages { get; private set; }

        /// <summary>Whether bytes are the start of a PDF: its mark may stand anywhere in the first 1,024.</summary>
        public static bool Is(byte[] start)
        {
            return Find(start, "%PDF-", 0, Math.Min(start.Length, 1024)) >= 0;
        }

        /// <summary>Looks through a whole PDF.</summary>
        public static PdfLook At(byte[] data)
        {
            var look = new PdfLook
            {
                IsWhole = Find(data, "startxref", Math.Max(0, data.Length - 65536), data.Length) >= 0,
            };
            look.Walk(data, data.Length, inObjectStream: false);
            return look;
        }

        private sealed class Dictionary
        {
            internal string Type = "";
            internal string Filter = "";
            internal int Count;
        }

        private void Walk(byte[] data, int end, bool inObjectStream)
        {
            var open = new Stack<Dictionary>();
            Dictionary? last = null;
            string key = "";
            int at = 0;
            while (at < end)
            {
                byte c = data[at];
                if (c == '%')
                {
                    while (at < end && data[at] != '\n' && data[at] != '\r')
                        at++;
                }
                else if (c == '(')
                    at = AfterString(data, at, end);
                else if (c == '<' && at + 1 < end && data[at + 1] == '<')
                {
                    if (open.Count == DeepestDictionary)
                        return;
                    open.Push(new Dictionary());
                    key = "";
                    at += 2;
                }
                else if (c == '>' && at + 1 < end && data[at + 1] == '>')
                {
                    if (open.Count > 0)
                    {
                        last = open.Pop();
                        if (last.Type == "Pages")
                            Pages = Math.Max(Pages, last.Count);
                    }

                    key = "";
                    at += 2;
                }
                else if (c == '/')
                {
                    string name = Word(data, ref at, end);
                    if (name == "Encrypt" && !inObjectStream)
                        IsEncrypted = true;
                    if (open.Count > 0 && key == "Type")
                        open.Peek().Type = name;

                    // A filter may be a list of names, which all end like this.
                    if (open.Count > 0 && key == "Filter" && name.EndsWith("Decode", StringComparison.Ordinal))
                        open.Peek().Filter += name;
                    else
                        key = name;
                }
                else if (c >= '0' && c <= '9')
                {
                    int number = Number(data, ref at, end);
                    if (key == "Count" && open.Count > 0)
                        open.Peek().Count = number;
                    key = "";
                }
                else if (c == 's' && open.Count == 0 && !inObjectStream && Is(data, at, "stream"))
                    at = AfterStream(data, at + 6, end, last);
                else if (IsLetter(c))
                {
                    while (at < end && IsLetter(data[at]))
                        at++;
                }
                else
                    at++;
            }
        }

        private int AfterStream(byte[] data, int at, int end, Dictionary? about)
        {
            if (at < end && data[at] == '\r')
                at++;
            if (at < end && data[at] == '\n')
                at++;
            int stop = Find(data, "endstream", at, end);
            if (stop < 0)
                return end;
            if (about != null && about.Type == "ObjStm" && about.Filter == "FlateDecode")
                WalkPacked(data, at, stop);
            return stop + 9;
        }

        private void WalkPacked(byte[] data, int start, int end)
        {
            // Two bytes in front of what .NET unpacks: the header of zlib.
            if (end - start <= 2)
                return;
            var unpacked = new MemoryStream();
            try
            {
                using (var source = new MemoryStream(data, start + 2, end - start - 2, writable: false))
                using (var inflate = new DeflateStream(source, CompressionMode.Decompress))
                {
                    var piece = new byte[16384];
                    int more;
                    while (_unpacked < MostUnpacked && unpacked.Length < MostOfOne && (more = inflate.Read(piece, 0, piece.Length)) > 0)
                    {
                        unpacked.Write(piece, 0, more);
                        _unpacked += more;
                    }
                }
            }
            catch (InvalidDataException)
            {
                // What came out of it so far is what there is.
            }

            Walk(unpacked.GetBuffer(), (int)unpacked.Length, inObjectStream: true);
        }

        private static int AfterString(byte[] data, int at, int end)
        {
            int depth = 0;
            for (; at < end; at++)
            {
                if (data[at] == '\\')
                    at++;
                else if (data[at] == '(')
                    depth++;
                else if (data[at] == ')' && --depth == 0)
                    return at + 1;
            }

            return end;
        }

        private static string Word(byte[] data, ref int at, int end)
        {
            const int longest = 32;
            int start = ++at;
            while (at < end && data[at] > ' ' && "()<>[]{}/%".IndexOf((char)data[at]) < 0)
                at++;
            return Encoding.ASCII.GetString(data, start, Math.Min(at - start, longest));
        }

        private static int Number(byte[] data, ref int at, int end)
        {
            int number = 0;
            for (; at < end && data[at] >= '0' && data[at] <= '9'; at++)
                number = number > 10000000 ? number : (number * 10) + (data[at] - '0');
            return number;
        }

        private static bool IsLetter(byte c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
        }

        private static bool Is(byte[] data, int at, string word)
        {
            if (at + word.Length > data.Length)
                return false;
            for (int i = 0; i < word.Length; i++)
            {
                if (data[at + i] != word[i])
                    return false;
            }

            return true;
        }

        private static int Find(byte[] data, string word, int from, int end)
        {
            for (int at = from; at + word.Length <= end; at++)
            {
                at = Array.IndexOf(data, (byte)word[0], at, end - at);
                if (at < 0 || at + word.Length > end)
                    return -1;
                if (Is(data, at, word))
                    return at;
            }

            return -1;
        }
    }
}
