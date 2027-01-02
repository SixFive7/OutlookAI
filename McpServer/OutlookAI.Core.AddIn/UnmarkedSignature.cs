// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The signature in a saved draft that has no marker for it, as plain text cannot store one. It is told by its words, which
    /// are those of a signature in the person's signature folder, standing right above the quoted mail or at the end. Otherwise
    /// it would count as the draft's own text: a new text would take its place, and a new signature would come in beside it.
    /// </summary>
    internal static class UnmarkedSignature
    {
        /// <summary>
        /// Every signature's characters, read from the folder. A file that cannot be read is left out, and so is one with no
        /// words at all, a picture alone: there is nothing to know it by.
        /// </summary>
        internal static IReadOnlyCollection<string> ReadInstalled() => CharactersOf(SignatureEnvironment.ReadCurrent().Signatures);

        /// <summary>
        /// The characters of each of <paramref name="signatures"/>, in each of its files: a mail has those of the file for its
        /// own format, and the three need not say the same.
        /// </summary>
        internal static IReadOnlyCollection<string> CharactersOf(IEnumerable<SignatureInfo> signatures)
        {
            HashSet<string> known = new HashSet<string>(
                signatures.SelectMany(signature => new[]
                {
                    CharactersOfHtml(signature.HtmlPath),
                    DraftCharacters.WithoutLinkAddresses(SignatureCatalog.TryReadPlainText(signature.TextPath)),
                    DraftCharacters.WithoutLinkAddresses(SignatureCatalog.TryReadPlainText(signature.RtfPath)),
                }),
                StringComparer.Ordinal);
            _ = known.Remove(string.Empty);
            return known;
        }

        private static string CharactersOfHtml(string? path)
        {
            try
            {
                return path == null ? string.Empty : DraftCharacters.OfHtml(SignatureText.ReadHtml(path).Text);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                return string.Empty;
            }
        }

        /// <summary>
        /// Where a signature stands in <paramref name="text"/> right above <paramref name="end"/>: from the start of its
        /// first line to the end of its last one, line end not included. Null when there is none of
        /// <paramref name="signatures"/>. Of two that fit, the longer one. A single word, somebody's first name, is as likely
        /// what the person typed to end their mail as their signature, and stays part of the text.
        /// </summary>
        internal static (int Start, int End)? Find(string? text, int end, IReadOnlyCollection<string> signatures)
        {
            int longest = 0;
            foreach (string signature in signatures)
            {
                longest = Math.Max(longest, signature.Length);
            }

            (int Start, int End)? found = null;
            string below = string.Empty;
            int lastLineEnd = -1;
            int lineEnd = Math.Min(end, text?.Length ?? 0);
            while (lineEnd > 0 && below.Length < longest)
            {
                int lineStart = lineEnd;
                while (lineStart > 0 && !IsLineEnd(text![lineStart - 1]))
                {
                    lineStart--;
                }

                string own = DraftCharacters.WithoutLinkAddresses(text!.Substring(lineStart, lineEnd - lineStart));
                if (own.Length > 0)
                {
                    lastLineEnd = lastLineEnd < 0 ? lineEnd : lastLineEnd;
                    below = own + below;
                    foreach (string signature in signatures)
                    {
                        if (string.Equals(signature, below, StringComparison.Ordinal)
                            && MoreThanOneWord.IsMatch(text.Substring(lineStart, lastLineEnd - lineStart)))
                        {
                            found = (lineStart, lastLineEnd);
                        }
                    }
                }

                lineEnd = lineStart - 1;
            }

            return found;
        }

        /// <summary>
        /// Puts Outlook's signature bookmark over the signature of an open document that has none, above its quoted mail
        /// (<see cref="UnmarkedQuote"/> first) or at its end.
        /// </summary>
        internal static bool Mark(object document, Func<IReadOnlyCollection<string>> readSignatures)
        {
            dynamic doc = document;
            object? bookmarks = null;
            object? range = null;
            object? mark = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;
                bm.ShowHidden = true;
                if (ComposeDocument.HasItsOwnSignature(bookmarks!))
                {
                    return false;
                }

                IReadOnlyCollection<string> signatures = readSignatures();
                if (signatures.Count == 0)
                {
                    return false;
                }

                string text = WordRange.ReadWholeText(document);
                int quote = UnmarkedQuote.FindHeader(text);
                (int Start, int End)? found = Find(text, quote < 0 ? text.Length : quote, signatures);
                if (found == null)
                {
                    return false;
                }

                // Its end is the character before the next line's start, which holds for a line with a link's field in it too.
                int next = found.Value.End + 1;
                int end = (next < text.Length ? UnmarkedQuote.PositionOf(document, text, next) : WordRange.GetDocumentEnd(document)) - 1;
                range = doc.Range(UnmarkedQuote.PositionOf(document, text, found.Value.Start), end);
                mark = bm.Add(ComposeDocument.SignatureBookmark, range);
                return true;
            }
            finally
            {
                ComObjects.Release(mark);
                ComObjects.Release(range);
                ComObjects.Release(bookmarks);
            }
        }

        private static readonly Regex MoreThanOneWord = new Regex(@"\w\S*\s+\S*\w", RegexOptions.CultureInvariant);

        private static bool IsLineEnd(char c) => c == '\r' || c == '\n' || c == '\v';
    }
}
