// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A part of a message to Claude: words, a picture or a PDF. Written to Claude Code as it is read, so a large file is
    /// never a string in memory.
    /// </summary>
    public sealed class ClaudeBlock
    {
        // A multiple of three, so that the pieces of base64 join; small enough to stay out of the large object heap.
        private const int Piece = 3 * 8192;

        private readonly ContentSource? _content;
        private readonly string _type;
        private readonly string _mediaType;

        private ClaudeBlock(string? words, string type, ContentSource? content, string mediaType)
        {
            Words = words;
            _type = type;
            _content = content;
            _mediaType = mediaType;
        }

        /// <summary>The words; null for a picture or a PDF.</summary>
        public string? Words { get; }

        /// <summary>Whether it is a PDF.</summary>
        internal bool IsPdf
        {
            get { return _type == "document"; }
        }

        /// <summary>
        /// How many characters of base64 it is, which is what Claude Code counts for its limit on a request
        /// (<see cref="DraftHandover.MostMedia"/>); 0 for words.
        /// </summary>
        public long MediaCharacters
        {
            get { return _content == null ? 0 : (_content.Length + 2) / 3 * 4; }
        }

        /// <summary>
        /// Words. Claude Code takes a message whose words begin with a slash for a command of its own - "/clear" throws the
        /// conversation away (measured on 2.1.358, 2026-12-28) - so such words get a line above them.
        /// </summary>
        public static ClaudeBlock Text(string words)
        {
            bool command = words.TrimStart().StartsWith("/", StringComparison.Ordinal);
            return new ClaudeBlock(command ? "The request:\n" + words : words, "text", null, "");
        }

        /// <summary>A picture of a kind Anthropic takes.</summary>
        public static ClaudeBlock Picture(ContentSource content, string mediaType)
        {
            return new ClaudeBlock(null, "image", content, mediaType);
        }

        /// <summary>A PDF.</summary>
        public static ClaudeBlock Pdf(ContentSource content)
        {
            return new ClaudeBlock(null, "document", content, "application/pdf");
        }

        /// <summary>
        /// Writes a message as Claude Code reads it with <c>--input-format stream-json</c>: a JSON document on one line.
        /// </summary>
        /// <exception cref="ContentUnreadableException">A file could not be read, so what is written is half a message.</exception>
        internal static void WriteMessage(Stream output, IEnumerable<ClaudeBlock> blocks)
        {
            // Not disposed, because that would close stdin; what is left in it is flushed below.
            var writer = new StreamWriter(output, new UTF8Encoding(false));
            writer.Write("{\"type\":\"user\",\"message\":{\"role\":\"user\",\"content\":[");
            bool first = true;
            foreach (ClaudeBlock block in blocks)
            {
                if (!first)
                    writer.Write(',');
                first = false;
                block.Write(writer);
            }

            writer.Write("]}}\n");
            writer.Flush();
        }

        private void Write(TextWriter writer)
        {
            writer.Write("{\"type\":\"" + _type + "\",");
            if (_content == null)
            {
                writer.Write("\"text\":");
                JsonText.Write(writer, Words);
            }
            else
            {
                writer.Write("\"source\":{\"type\":\"base64\",\"media_type\":\"" + _mediaType + "\",\"data\":\"");
                WriteBase64(writer, _content);
                writer.Write("\"}");
            }

            writer.Write('}');
        }

        private static void WriteBase64(TextWriter writer, ContentSource content)
        {
            var bytes = new byte[Piece];
            var characters = new char[Piece / 3 * 4];
            using (Stream stream = content.Open())
            {
                int have;
                do
                {
                    have = 0;
                    int more;
                    while (have < Piece && (more = ContentSource.Reading(() => stream.Read(bytes, have, Piece - have))) > 0)
                        have += more;
                    writer.Write(characters, 0, Convert.ToBase64CharArray(bytes, 0, have, characters, 0));
                }
                while (have == Piece);
            }
        }
    }
}
