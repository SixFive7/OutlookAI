// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Something in a draft that is not its text, ready to go to Claude: a picture, a drawing or another object in the text,
    /// or an attachment. <see cref="DraftFileReader"/> makes them. Immutable.
    /// </summary>
    public sealed class DraftFile
    {
        private DraftFile(string name, bool inText, long size, string key, string what, ClaudeBlock? content, string? text, int pages, long weight, string? onlyName)
        {
            Name = CleanName(name);
            InText = inText;
            Size = size;
            Key = key;
            What = what;
            Content = content;
            Text = text;
            Pages = pages;
            Weight = weight;
            OnlyName = onlyName;
        }

        /// <summary>What the draft's text calls it, "picture:1", or the attachment's file name.</summary>
        public string Name { get; }

        /// <summary>Whether it stands in the text, where its name marks the place.</summary>
        public bool InText { get; }

        /// <summary>The size of the original, in bytes.</summary>
        public long Size { get; }

        /// <summary>
        /// The same for two that are the same to Claude, whatever their names: made of what goes to Claude, or of the
        /// original when only its name goes.
        /// </summary>
        public string Key { get; }

        /// <summary>What it is, for Claude: "picture", "PDF of 3 pages", "TXT file"; one word for what stands in the text.</summary>
        public string What { get; }

        /// <summary>The picture or the PDF; null when it goes as text or by name only.</summary>
        public ClaudeBlock? Content { get; }

        /// <summary>The text in it; null when it goes as a picture, as a PDF or by name only.</summary>
        public string? Text { get; }

        /// <summary>How many pages it has, as far as known; 0 for all but a PDF.</summary>
        public int Pages { get; }

        /// <summary>About how many tokens it takes.</summary>
        public long Weight { get; }

        /// <summary>Why only its name goes, in a few words; null when its content goes.</summary>
        public string? OnlyName { get; }

        /// <summary>
        /// What the person knows it by once they were told that only its name went: an attachment by its name, and what stands in
        /// the text by its content alone, because its number changes with what is put in above it.
        /// </summary>
        internal string ToldAs
        {
            get { return InText ? Key : Name + "\n" + Key; }
        }

        public static DraftFile Picture(string name, bool inText, long size, ContentSource content, string mediaType, int width, int height, string what = "picture")
        {
            // Anthropic counts a picture in squares of 28 pixels.
            long weight = (long)((width + 27) / 28) * ((height + 27) / 28);
            return new DraftFile(name, inText, size, "picture " + content.Hash(), what, ClaudeBlock.Picture(content, mediaType), null, 0, weight, null);
        }

        /// <summary>A PDF, as it is.</summary>
        /// <param name="pages">How many pages it has, or 0 when that is not known.</param>
        public static DraftFile Pdf(string name, long size, ContentSource content, int pages)
        {
            string what = pages == 0 ? "PDF" : pages == 1 ? "PDF of 1 page" : "PDF of " + Number(pages) + " pages";
            return new DraftFile(name, false, size, "pdf " + content.Hash(), what, ClaudeBlock.Pdf(content), null, pages, Math.Max(1, pages) * TokensPerPage, null);
        }

        /// <summary>A file of which the text goes.</summary>
        public static DraftFile OfText(string name, long size, string text, string what)
        {
            return new DraftFile(name, false, size, "text " + Hex.Sha256Lower(Encoding.UTF8.GetBytes(text)), what, null, text, 0, text.Length / 4 + 1, null);
        }

        /// <summary>One of which only the name goes.</summary>
        /// <param name="why">Why, in a few words that can stand between brackets: "protected with a password".</param>
        public static DraftFile ByName(string name, bool inText, long size, string hash, string what, string why)
        {
            return new DraftFile(name, inText, size, "name " + hash, what, null, null, 0, 0, why);
        }

        /// <summary>The same one, of which only the name goes.</summary>
        internal DraftFile ByNameOnly(string why)
        {
            return new DraftFile(Name, InText, Size, Key, What, null, null, 0, 0, why);
        }

        internal DraftFile Named(string name)
        {
            return new DraftFile(name, InText, Size, Key, What, Content, Text, Pages, Weight, OnlyName);
        }

        /// <summary>The same one with a number behind its name, for which a long name makes room.</summary>
        internal DraftFile Numbered(int number)
        {
            return Named(TextCut.Start(Name, LongestName - 20, "...") + " (" + Number(number) + ")");
        }

        /// <summary>What a page of a PDF takes, about: its text and a picture of it.</summary>
        private const int TokensPerPage = 3000;

        private const int LongestName = 200;

        /// <summary>
        /// A name that stays on its line: the sender of a mail chose it, so characters that end a line or turn the direction
        /// of the writing do not go along.
        /// </summary>
        private static string CleanName(string name)
        {
            var clean = new StringBuilder(name.Length);
            foreach (char c in name)
            {
                bool turns = (c >= '\u200e' && c <= '\u200f') || (c >= '\u2028' && c <= '\u202e') || (c >= '\u2066' && c <= '\u2069');
                clean.Append(char.IsControl(c) || turns ? ' ' : c);
            }

            string text = clean.ToString().Trim();
            return text.Length == 0 ? "(without a name)" : TextCut.Start(text, LongestName, "...");
        }

        private static string Number(int value)
        {
            return value.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
    }
}
