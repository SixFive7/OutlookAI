// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>A signature file decoded: its text and how it was stored, so a rewrite can store it the same way.</summary>
    public sealed class DecodedSignatureText
    {
        public DecodedSignatureText(string text, string encodingName, int codePage, bool hasBom, long byteLength)
        {
            Text = text;
            EncodingName = encodingName;
            CodePage = codePage;
            HasBom = hasBom;
            ByteLength = byteLength;
        }

        public string Text { get; }

        /// <summary>The encoding's web name: utf-8, utf-16, windows-1252, us-ascii...</summary>
        public string EncodingName { get; }

        /// <summary>65001 for UTF-8, 1200 for UTF-16 LE, 1252 for a Western file, and so on.</summary>
        public int CodePage { get; }

        /// <summary>True when the file started with a byte order mark.</summary>
        public bool HasBom { get; }

        public long ByteLength { get; }
    }

    /// <summary>
    /// Reads and writes the three files of a signature in the encodings they are stored in, so that a rewrite changes nothing
    /// but what it is for:
    /// <list type="bullet">
    /// <item><b>.htm</b>: a byte order mark decides, else the <c>charset</c> the document declares (Word writes
    /// <c>windows-1252</c> for a Western signature), else it is UTF-8 when the bytes are that, else the ANSI code page. A
    /// rewrite keeps the declared charset and writes a character that has no place in it as a numeric character reference; a
    /// document that declares none gets a <c>utf-8</c> declaration once it holds more than ASCII. UTF-16 takes a mark: a
    /// declaration of it that could be read without one is not true.</item>
    /// <item><b>.txt</b>: a byte order mark decides, else it is UTF-8 when the bytes are that, else ANSI. A rewrite keeps
    /// that, and goes to UTF-16 LE with a mark, as Outlook writes it, when the text no longer fits.</item>
    /// <item><b>.rtf</b>: 7-bit; anything else is written as <c>\uN?</c>. A byte above 0x7F that a file holds all the same is
    /// a letter of its code page and is read as <c>\'xx</c>, the same letter.</item>
    /// </list>
    /// </summary>
    public static class SignatureText
    {
        private static readonly Regex MetaCharset = new Regex(
            @"<meta\b[^>]*?charset\s*=\s*[""']?\s*(?<cs>[A-Za-z0-9_\-:.]+)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));

#if !NETFRAMEWORK
        static SignatureText()
        {
            // .NET knows the Windows code pages only after this; the .NET Framework always does.
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }
#endif

        /// <summary>
        /// The code page a file without a mark is read in: the one Windows gives programs that do not know Unicode, which wrote it.
        /// A Windows that has UTF-8 there is asked for that of its display language, because the bytes are no UTF-8 by then.
        /// </summary>
        public static int AnsiCodePage
        {
            get
            {
                int windows = CodePage(0).CodePage;
                if (windows != 65001)
                {
                    return windows;
                }

                int language = CultureInfo.InstalledUICulture.TextInfo.ANSICodePage;
                return language > 0 ? language : 1252;
            }
        }

        public static DecodedSignatureText ReadHtml(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            return DecodeHtml(bytes);
        }

        public static DecodedSignatureText ReadText(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            return DecodePlain(bytes);
        }

        /// <summary>
        /// Reads an .rtf as the 7-bit text it is, with two exceptions. The raw data after <c>\binN</c> must survive a rewrite
        /// unchanged, so each of its bytes becomes the one character of the same value (ISO-8859-1); and a letter some writer left
        /// as a raw byte becomes <c>\'xx</c>. So a character above 0x7F outside <c>\bin</c> data always is a real one, that an edit
        /// put in.
        /// </summary>
        public static DecodedSignatureText ReadRtf(string path) => DecodeRtf(File.ReadAllBytes(path));

        internal static DecodedSignatureText DecodeRtf(byte[] bytes)
        {
            string rtf = Latin1.GetString(bytes);
            return new DecodedSignatureText(
                IsAscii(rtf) ? rtf : SignatureRtf.EscapeRawBytes(rtf), Latin1.WebName, Latin1.CodePage, false, bytes.Length);
        }

        /// <summary>
        /// A code page by its number. All of Core and the server goes through here or through <see cref="StrictCodePage"/>: .NET
        /// knows the Windows code pages only once this class has registered them, so <see cref="Encoding"/> itself refuses whoever
        /// is the first to need one in its process. SignatureCodePageTests fails on another way in.
        /// </summary>
        internal static Encoding CodePage(int codePage) => Encoding.GetEncoding(codePage);

        /// <summary><see cref="CodePage"/>, throwing on a character or a byte the code page does not hold.</summary>
        internal static Encoding StrictCodePage(int codePage) =>
            Encoding.GetEncoding(codePage, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);

        /// <summary>ISO-8859-1: each byte the character of the same value, for reading and writing RTF.</summary>
        public static Encoding Latin1 => Encoding.GetEncoding(28591);

        /// <summary>
        /// An HTML fragment as a whole document that declares utf-8; a document (one with &lt;html&gt;) stays as it is.
        /// </summary>
        public static string EnsureHtmlDocument(string html)
        {
            if (html.IndexOf("<html", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return html;
            }

            return "<html><head><meta http-equiv=\"Content-Type\" content=\"text/html; charset=utf-8\"></head><body>\r\n"
                + html
                + "\r\n</body></html>";
        }

        public static DecodedSignatureText DecodeHtml(byte[] bytes)
        {
            if (bytes == null)
            {
                throw new ArgumentNullException(nameof(bytes));
            }

            if (TryDecodeBom(bytes, out DecodedSignatureText? marked))
            {
                return marked!;
            }

            // Looked for in the whole document, as EncodeHtml does: a declaration only one of the two sees garbles every letter.
            Encoding? declared = DeclaredEncoding(Encoding.ASCII.GetString(bytes));
            if (declared != null && !IsUtf16Or32(declared))
            {
                return new DecodedSignatureText(declared.GetString(bytes), declared.WebName, declared.CodePage, false, bytes.Length);
            }

            return DecodePlain(bytes);
        }

        public static DecodedSignatureText DecodePlain(byte[] bytes) => DecodePlain(bytes, AnsiCodePage);

        internal static DecodedSignatureText DecodePlain(byte[] bytes, int ansiCodePage)
        {
            if (bytes == null)
            {
                throw new ArgumentNullException(nameof(bytes));
            }

            if (TryDecodeBom(bytes, out DecodedSignatureText? marked))
            {
                return marked!;
            }

            if (IsAscii(bytes))
            {
                return new DecodedSignatureText(Encoding.ASCII.GetString(bytes), "us-ascii", 20127, false, bytes.Length);
            }

            try
            {
                string utf8 = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes);
                return new DecodedSignatureText(utf8, "utf-8", 65001, false, bytes.Length);
            }
            catch (DecoderFallbackException)
            {
                Encoding ansi = CodePage(ansiCodePage);
                return new DecodedSignatureText(ansi.GetString(bytes), ansi.WebName, ansi.CodePage, false, bytes.Length);
            }
        }

        /// <summary>
        /// The bytes to store an .htm as. <paramref name="previous"/> is how the file was stored before, null for a new signature.
        /// </summary>
        public static byte[] EncodeHtml(string html, DecodedSignatureText? previous)
        {
            if (html == null)
            {
                throw new ArgumentNullException(nameof(html));
            }

            if (previous != null && previous.HasBom)
            {
                return Marked(html, previous.CodePage);
            }

            Encoding? declared = DeclaredEncoding(html);
            if (IsUtf16Or32(declared))
            {
                // A file that had this declaration and was stored otherwise stays stored as it was.
                return previous != null && IsUtf16Or32(DeclaredEncoding(previous.Text))
                    ? EncodeWithReferences(html, CodePage(previous.CodePage))
                    : Marked(html, Encoding.Unicode.CodePage);
            }

            if (declared != null)
            {
                return HoldsEveryCharacter(declared) ? declared.GetBytes(html) : EncodeWithReferences(html, declared);
            }

            if (IsAscii(html))
            {
                return Encoding.ASCII.GetBytes(html);
            }

            return new UTF8Encoding(false).GetBytes(EnsureUtf8Declaration(html));
        }

        /// <summary>The bytes to store an XML file as: the way it was stored, a letter with no place there as a numeric reference.</summary>
        internal static byte[] EncodeXml(string xml, DecodedSignatureText previous) =>
            previous.HasBom ? Marked(xml, previous.CodePage) : EncodeWithReferences(xml, CodePage(previous.CodePage));

        /// <summary>
        /// The bytes to store a .txt as: in the old encoding when the text still fits it and reads back from it as it is, else,
        /// and for a new signature, UTF-16 LE with a mark, as Outlook writes it.
        /// </summary>
        public static byte[] EncodeText(string text, DecodedSignatureText? previous) => EncodeText(text, previous, AnsiCodePage);

        internal static byte[] EncodeText(string text, DecodedSignatureText? previous, int ansiCodePage)
        {
            if (text == null)
            {
                throw new ArgumentNullException(nameof(text));
            }

            if (previous != null)
            {
                if (previous.HasBom)
                {
                    return Marked(text, previous.CodePage);
                }

                if (previous.CodePage == 65001)
                {
                    return new UTF8Encoding(false).GetBytes(text);
                }

                Encoding ansi = StrictCodePage(previous.CodePage == 20127 ? ansiCodePage : previous.CodePage);
                try
                {
                    byte[] bytes = ansi.GetBytes(text);
                    if (string.Equals(DecodePlain(bytes, ansi.CodePage).Text, text, StringComparison.Ordinal))
                    {
                        return bytes;
                    }

                    // The bytes of these letters are those of other letters in UTF-8.
                }
                catch (EncoderFallbackException)
                {
                    // The text no longer fits.
                }
            }

            return Marked(text, Encoding.Unicode.CodePage);
        }

        public static byte[] EncodeRtf(string rtf)
        {
            if (rtf == null)
            {
                throw new ArgumentNullException(nameof(rtf));
            }

            return Latin1.GetBytes(IsAscii(rtf) ? rtf : SignatureRtf.EscapeNonAscii(rtf));
        }

        /// <summary>
        /// The charset an HTML document declares, as an encoding .NET has, or null. UTF-7 counts as none: no browser reads it, and
        /// .NET refuses it where the .NET Framework does not.
        /// </summary>
        public static Encoding? DeclaredEncoding(string html)
        {
            Match match = MetaCharset.Match(html ?? string.Empty);
            if (!match.Success)
            {
                return null;
            }

            try
            {
                Encoding declared = Encoding.GetEncoding(match.Groups["cs"].Value.Trim());
                return declared.CodePage == 65000 ? null : declared;
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException)
            {
                return null;
            }
        }

        /// <summary>
        /// The document with a declaration of UTF-8 in its head, which is made when there is none. One that declares a charset
        /// already stays as it is.
        /// </summary>
        public static string EnsureUtf8Declaration(string html)
        {
            if (DeclaredEncoding(html) != null)
            {
                return html;
            }

            const string meta = "<meta http-equiv=\"Content-Type\" content=\"text/html; charset=utf-8\">";
            int head = IndexOfTag(html, "head");
            if (head >= 0)
            {
                int close = html.IndexOf('>', head);
                if (close > head)
                {
                    return html.Substring(0, close + 1) + meta + html.Substring(close + 1);
                }
            }

            int root = IndexOfTag(html, "html");
            if (root >= 0)
            {
                int close = html.IndexOf('>', root);
                if (close > root)
                {
                    return html.Substring(0, close + 1) + "<head>" + meta + "</head>" + html.Substring(close + 1);
                }
            }

            return "<html><head>" + meta + "</head><body>\r\n" + html + "\r\n</body></html>";
        }

        /// <summary>
        /// The white space inside a line that counts as one and the same when text is looked for: space, tab, no-break space and
        /// the spaces of a fixed width, which the three files of a signature each spell their own way. As the inside of a regular
        /// expression's square brackets.
        /// </summary>
        internal const string Spaces = @" \t\u00A0\u2002-\u200A\u202F";

        /// <summary>Whether a character is one of <see cref="Spaces"/>.</summary>
        internal static bool IsSpace(char c)
        {
            return c == ' ' || c == '\t' || c == '\u00A0' || (c >= '\u2002' && c <= '\u200A') || c == '\u202F';
        }

        /// <summary>
        /// Finds text as a person reads it in text as a mail shows it: exactly, but for white space, where any run of it
        /// inside a line is as good as another, and for a line break, however it is written.
        /// </summary>
        internal static Regex Finder(string find)
        {
            StringBuilder pattern = new StringBuilder(find.Length * 2);
            for (int i = 0; i < find.Length; i++)
            {
                char c = find[i];
                if (IsSpace(c))
                {
                    while (i + 1 < find.Length && IsSpace(find[i + 1]))
                    {
                        i++;
                    }

                    pattern.Append('[').Append(Spaces).Append("]+");
                }
                else if (c == '\r' || c == '\n')
                {
                    if (c == '\r' && i + 1 < find.Length && find[i + 1] == '\n')
                    {
                        i++;
                    }

                    pattern.Append(@"(?:\r\n|\r|\n)");
                }
                else
                {
                    pattern.Append(Regex.Escape(c.ToString()));
                }
            }

            return new Regex(pattern.ToString(), RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));
        }

        public static bool IsAscii(string text)
        {
            foreach (char c in text)
            {
                if (c > 0x7F)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool IsAscii(byte[] bytes)
        {
            foreach (byte b in bytes)
            {
                if (b > 0x7F)
                {
                    return false;
                }
            }

            return true;
        }

        private static int IndexOfTag(string html, string tag)
        {
            Match match = Regex.Match(html, "<" + tag + @"(\s|>)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));
            return match.Success ? match.Index : -1;
        }

        private static bool TryDecodeBom(byte[] bytes, out DecodedSignatureText? decoded)
        {
            decoded = null;
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            {
                decoded = new DecodedSignatureText(Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3), "utf-8", 65001, true, bytes.Length);
            }
            else if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            {
                decoded = new DecodedSignatureText(Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2), "utf-16", 1200, true, bytes.Length);
            }
            else if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            {
                decoded = new DecodedSignatureText(
                    Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2), "unicodeFFFE", 1201, true, bytes.Length);
            }

            return decoded != null;
        }

        /// <summary>The text in UTF-8 or UTF-16, with the mark in front that says which.</summary>
        private static byte[] Marked(string text, int codePage)
        {
            Encoding encoding = codePage == 65001 ? Encoding.UTF8 : codePage == 1201 ? Encoding.BigEndianUnicode : Encoding.Unicode;
            byte[] mark = encoding.GetPreamble();
            byte[] body = encoding.GetBytes(text);
            byte[] result = new byte[mark.Length + body.Length];
            Buffer.BlockCopy(mark, 0, result, 0, mark.Length);
            Buffer.BlockCopy(body, 0, result, mark.Length, body.Length);
            return result;
        }

        /// <summary>The charsets of a file without a mark that hold all of Unicode: UTF-8 and GB18030.</summary>
        private static bool HoldsEveryCharacter(Encoding encoding)
        {
            return encoding.CodePage is 65001 or 54936;
        }

        /// <summary>Whether it is a charset in which no letter takes one byte, either way round.</summary>
        private static bool IsUtf16Or32(Encoding? encoding)
        {
            return encoding?.CodePage is 1200 or 1201 or 12000 or 12001;
        }

        /// <summary>
        /// Encodes HTML or XML in a charset that holds only some characters, writing any other as a numeric
        /// character reference - so the declaration stays true and nothing renders as a question mark. The
        /// charsets of Chinese, Japanese and Korean are of that kind too.
        /// </summary>
        private static byte[] EncodeWithReferences(string html, Encoding declared)
        {
            Encoding strict = StrictCodePage(declared.CodePage);
            try
            {
                return strict.GetBytes(html);
            }
            catch (EncoderFallbackException)
            {
                StringBuilder safe = new StringBuilder(html.Length + 64);
                for (int i = 0; i < html.Length; i++)
                {
                    char c = html[i];
                    string unit = char.IsHighSurrogate(c) && i + 1 < html.Length && char.IsLowSurrogate(html[i + 1])
                        ? html.Substring(i, 2)
                        : c.ToString();
                    if (CanEncode(strict, unit))
                    {
                        safe.Append(unit);
                    }
                    else
                    {
                        int code = unit.Length == 2 ? char.ConvertToUtf32(unit[0], unit[1]) : unit[0];
                        safe.Append("&#").Append(code.ToString(CultureInfo.InvariantCulture)).Append(';');
                    }

                    i += unit.Length - 1;
                }

                return strict.GetBytes(safe.ToString());
            }
        }

        private static bool CanEncode(Encoding strict, string unit)
        {
            try
            {
                strict.GetBytes(unit);
                return true;
            }
            catch (EncoderFallbackException)
            {
                return false;
            }
        }
    }
}
