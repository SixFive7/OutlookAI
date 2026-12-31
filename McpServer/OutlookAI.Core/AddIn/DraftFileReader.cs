// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Makes of each picture and attachment of a draft what goes to Claude: a picture drawn anew, a PDF as it is, the text of
    /// a text file and of a Word, Excel or PowerPoint file, and of anything else its name, kind and size. What a file is, is
    /// told by its content; its name only says what a file of another kind is called.
    /// <para>
    /// It keeps what it made as long as the draft has it, so that a later press or a round does no work twice. One draft has
    /// one, used by one thread at a time.
    /// </para>
    /// </summary>
    public sealed class DraftFileReader
    {
        internal const string OtherKind = "not a kind of file that Claude takes";
        internal const string OtherPicture = "a picture that OutlookAI cannot draw";
        internal const string Locked = "protected with a password";
        internal const string Damaged = "damaged";
        internal const string TooMuchText = "too much text";
        internal const string Empty = "empty";
        internal const string Unreadable = "it could not be read";
        internal const string OnTheWeb = "on the web, not fetched by Outlook";

        /// <summary>
        /// The size and the SHA-256 of the white square that Outlook puts in a reply or a forward in the place of each picture
        /// on the web that it did not fetch, called ~WRD0000.jpg (read on Office LTSC 2021 and 2024, 2026-12-29 and 30). Mail
        /// archives hold a file of that name and size from 2011 on. Where another Office has another one, Claude gets a white
        /// picture.
        /// </summary>
        private const int NotFetchedSize = 823;

        private const string NotFetchedHash = "cb0628092ddea96bb040221b5c793dbbb792a67d0621bdfba170c07374d85801";

        /// <summary>Enough to see whether a file is text, and what kind of file it is.</summary>
        private const int Look = 64 * 1024;

        private readonly Func<ContentSource, PictureView, DrawnPicture?> _draw;
        private Dictionary<string, DraftFile> _made = new Dictionary<string, DraftFile>(StringComparer.Ordinal);
        private Dictionary<string, DraftFile> _used = new Dictionary<string, DraftFile>(StringComparer.Ordinal);

        /// <param name="draw">Draws a picture: PictureDrawing.Draw, which only the add-in's build of Core has.</param>
        public DraftFileReader(Func<ContentSource, PictureView, DrawnPicture?> draw)
        {
            _draw = draw ?? throw new ArgumentNullException(nameof(draw));
        }

        /// <summary>Everything of the draft has been asked for: forgets what was not among it.</summary>
        public void Done()
        {
            _made = _used;
            _used = new Dictionary<string, DraftFile>(StringComparer.Ordinal);
        }

        /// <summary>A picture or another object in the text, by the picture that the draft shows of it.</summary>
        /// <param name="name">What the text calls it: "picture:1".</param>
        /// <param name="what">What it is, in one word: "picture", "chart".</param>
        /// <param name="picture">The picture as the draft holds it.</param>
        /// <param name="view">How the draft shows it.</param>
        public DraftFile Object(string name, string what, ContentSource picture, PictureView view)
        {
            if (IsNotFetched(picture))
                return NameOnly(name, true, 0, what, OnTheWeb);

            // The word for it is in what was made, and a drawing beside a picture can look the same as that picture.
            return Made(name, what, true, "object " + what + " " + view.Key, picture, () =>
                Drawn(name, true, picture, view, what)
                ?? DraftFile.ByName(name, true, picture.Length, picture.Hash(), what, OtherPicture));
        }

        /// <summary>Whether this is what Outlook puts in the place of a picture on the web that it did not fetch.</summary>
        internal static bool IsNotFetched(ContentSource picture)
        {
            return picture.Length == NotFetchedSize && picture.Hash() == NotFetchedHash;
        }

        /// <summary>An attachment.</summary>
        /// <param name="name">Its file name.</param>
        /// <param name="file">Its content.</param>
        public DraftFile Attachment(string name, ContentSource file)
        {
            // The name decides on a mail and on what the kind is called.
            return Made(name, Kind(name), false, "attachment " + Extension(name), file, () => Read(name, file));
        }

        /// <summary>An attached mail, or something else of which Outlook gives no file: name and size.</summary>
        public DraftFile NameOnly(string name, bool inText, long size, string what, string why)
        {
            return DraftFile.ByName(name, inText, size, Hex.Sha256Lower(Encoding.UTF8.GetBytes(name + "\n" + size)), what, why);
        }

        private DraftFile Made(string name, string what, bool inText, string how, ContentSource content, Func<DraftFile> make)
        {
            string key;
            try
            {
                key = how + " " + content.Hash();
                if (!_used.TryGetValue(key, out DraftFile? file))
                    _used[key] = file = _made.TryGetValue(key, out DraftFile? before) ? before : make();
                return file.Name == name ? file : file.Named(name);
            }
            catch (ContentUnreadableException)
            {
                return NameOnly(name, inText, content.Length, what, Unreadable);
            }
        }

        private DraftFile Read(string name, ContentSource file)
        {
            byte[] start = file.Start(Look);
            if (start.Length == 0)
                return Not(name, file, Kind(name), Empty);
            string extension = Extension(name);
            if (extension == "MSG" || extension == "EML" || (IsCompound(start) && HoldsPart(file, start, "__properties_version1.0")))
                return Not(name, file, "mail", "an attached mail");
            if (PdfLook.Is(start))
                return Pdf(name, file);
            if (SignaturePictures.IsPng(start) || SignaturePictures.IsJpeg(start) || SignaturePictures.IsGif(start) || SignaturePictures.IsBmp(start) || IsTiff(start))
                return Drawn(name, false, file, PictureView.Whole, "picture") ?? Not(name, file, "picture", OtherPicture);
            if (IsOtherPicture(start))
                return Not(name, file, "picture", OtherPicture);
            if (Begins(start, 0, "PK\u0003\u0004"))
                return Zip(name, file, start);
            if (IsCompound(start))
                return Not(name, file, Kind(name), HoldsPart(file, start, "EncryptedPackage") ? Locked : OtherKind);
            if (Begins(start, 0, "{\\rtf") || !IsText(start))
                return Not(name, file, Kind(name), OtherKind);
            return PlainText(name, file);
        }

        private DraftFile? Drawn(string name, bool inText, ContentSource picture, PictureView view, string what)
        {
            DrawnPicture? drawn = _draw(picture, view);
            if (drawn == null)
                return null;
            string pages = drawn.Pages > 1 && !inText ? ", the first of its " + drawn.Pages + " pages" : "";
            return DraftFile.Picture(name, inText, picture.Length, ContentSource.Of(drawn.File), drawn.MediaType, drawn.Width, drawn.Height, what + pages);
        }

        private static DraftFile Pdf(string name, ContentSource file)
        {
            // One that never fits is not read to count its pages.
            if ((file.Length + 2) / 3 * 4 > DraftHandover.MostMedia)
                return Not(name, file, "PDF", DraftHandover.TooLarge);
            PdfLook look = PdfLook.At(file.ToArray());
            if (look.IsEncrypted)
                return Not(name, file, "PDF", Locked);
            return look.IsWhole ? DraftFile.Pdf(name, file.Length, file, look.Pages) : Not(name, file, "PDF", Damaged);
        }

        private static DraftFile Zip(string name, ContentSource file, byte[] start)
        {
            bool named = Array.IndexOf(OfficeExtensions, Extension(name)) >= 0;
            if (!named && !BeginsLikeOffice(start))
                return Not(name, file, Kind(name), OtherKind);
            try
            {
                using (Stream stream = file.Open())
                {
                    string? text = OfficeText.Of(stream);
                    if (text == null)
                        return Not(name, file, Kind(name), named ? Damaged : OtherKind);
                    return text.Length == 0
                        ? Not(name, file, Kind(name), "without text")
                        : DraftFile.OfText(name, file.Length, text, Kind(name) + ", its text without layout and pictures");
                }
            }
            catch (TooMuchTextException)
            {
                return Not(name, file, Kind(name), TooMuchText);
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is XmlException || ex is IOException || ex is NotSupportedException)
            {
                return Not(name, file, Kind(name), Damaged);
            }
        }

        private static DraftFile PlainText(string name, ContentSource file)
        {
            if (file.Length > OfficeText.MostText * 4L)
                return Not(name, file, Kind(name), TooMuchText);
            string text = SignatureText.DecodePlain(file.ToArray()).Text;
            if (text.IndexOf('\0') >= 0)
                return Not(name, file, Kind(name), OtherKind);
            return text.Length > OfficeText.MostText ? Not(name, file, Kind(name), TooMuchText) : DraftFile.OfText(name, file.Length, text, Kind(name));
        }

        private static DraftFile Not(string name, ContentSource file, string what, string why)
        {
            return DraftFile.ByName(name, false, file.Length, file.Hash(), what, why);
        }

        // ===== What a file is =====

        private static readonly string[] OfficeExtensions =
        {
            "DOCX", "DOCM", "DOTX", "DOTM", "XLSX", "XLSM", "XLTX", "XLTM", "PPTX", "PPTM", "POTX", "POTM", "PPSX", "PPSM",
        };

        private static readonly string[] OfficeFolders = { "[Content_Types].xml", "_rels/", "docProps/", "word/", "xl/", "ppt/", "customXml/" };

        /// <summary>"DOCX", or "" when there is none that can stand in a sentence.</summary>
        private static string Extension(string name)
        {
            const int longest = 8;
            string extension = name.Substring(name.LastIndexOf('.') + 1);
            if (extension.Length == name.Length || extension.Length > longest)
                return "";
            foreach (char c in extension)
            {
                if (!((c >= '0' && c <= '9') || (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')))
                    return "";
            }

            return extension.ToUpperInvariant();
        }

        private static string Kind(string name)
        {
            string extension = Extension(name);
            return extension.Length == 0 ? "file" : extension + " file";
        }

        private static bool BeginsLikeOffice(byte[] start)
        {
            // The name of the first part stands behind thirty bytes.
            foreach (string folder in OfficeFolders)
            {
                if (Begins(start, 30, folder))
                    return true;
            }

            return false;
        }

        private static bool IsTiff(byte[] start)
        {
            return Begins(start, 0, "II*\0") || Begins(start, 0, "MM\0*");
        }

        /// <summary>WebP, and what phones make: HEIC and AVIF.</summary>
        private static bool IsOtherPicture(byte[] start)
        {
            return (Begins(start, 0, "RIFF") && Begins(start, 8, "WEBP"))
                || (Begins(start, 4, "ftyp") && (Begins(start, 8, "he") || Begins(start, 8, "mif1") || Begins(start, 8, "msf1") || Begins(start, 8, "avi")));
        }

        /// <summary>
        /// The kind of file that an Office before 2007 wrote, with parts that have names. A saved mail is one, and so is what
        /// Office makes of a file with a password.
        /// </summary>
        private static bool IsCompound(byte[] start)
        {
            return Begins(start, 0, "\u00d0\u00cf\u0011\u00e0\u00a1\u00b1\u001a\u00e1") && start.Length >= 512;
        }

        /// <summary>Whether it has a part of this name among the first of its list, the place of which stands in its header.</summary>
        private static bool HoldsPart(ContentSource file, byte[] start, string part)
        {
            const int enough = 8192;
            long at = (BitConverter.ToUInt32(start, 48) + 1L) << (BitConverter.ToUInt16(start, 30) & 15);
            return at < file.Length && HoldsName(file.Part(at, enough), part);
        }

        private static bool Begins(byte[] data, int at, string word)
        {
            if (data.Length < at + word.Length)
                return false;
            for (int i = 0; i < word.Length; i++)
            {
                if (data[at + i] != word[i])
                    return false;
            }

            return true;
        }

        private static bool HoldsName(byte[] data, string name)
        {
            byte[] bytes = Encoding.Unicode.GetBytes(name);
            for (int at = 0; at + bytes.Length <= data.Length; at += 2)
            {
                int i = 0;
                while (i < bytes.Length && data[at + i] == bytes[i])
                    i++;
                if (i == bytes.Length)
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Text by its byte order mark, or because nothing in its start is a character that text does not have.
        /// </summary>
        private static bool IsText(byte[] start)
        {
            if (Begins(start, 0, "\u00ef\u00bb\u00bf") || Begins(start, 0, "\u00ff\u00fe") || Begins(start, 0, "\u00fe\u00ff"))
                return true;
            foreach (byte b in start)
            {
                if (b < ' ' && b != '\t' && b != '\n' && b != '\r' && b != '\f' && b != 0x1b)
                    return false;
            }

            return true;
        }
    }
}
