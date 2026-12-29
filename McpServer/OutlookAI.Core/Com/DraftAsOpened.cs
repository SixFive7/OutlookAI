using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// What a draft's open document held right before an update wrote in it (question 223 (a), 2026-12-28): what the update
    /// has to leave there, for the read-back after it (<see cref="DraftExpectation.OfAnUpdate"/>). It is read in the document
    /// and not from the stored draft, because the person may have the draft open: then his signature and his quoted mail are
    /// the ones in his window. And only the document knows both in every format, a rich-text draft's too.
    /// </summary>
    internal sealed class DraftAsOpened
    {
        internal DraftAsOpened(bool onScreen, string text, string? signature, string belowSignature, string? quote, string belowQuote = "")
        {
            OnScreen = onScreen;
            Text = TextAsStored = text;
            Signature = signature;
            BelowSignature = belowSignature;
            Quote = quote;
            BelowQuote = belowQuote;
        }

        /// <summary>True when the person has the draft open in a window: what was typed there is his.</summary>
        internal bool OnScreen { get; }

        /// <summary>The draft's own text, above its signature and its quoted mail.</summary>
        internal string Text { get; }

        /// <summary><see cref="Text"/> without its equations, which a stored draft has as pictures.</summary>
        internal string TextAsStored { get; private set; }

        /// <summary>
        /// <see cref="TextAsStored"/> as it was after an update that wrote a text or took something out; null before that, and
        /// after one that did neither.
        /// </summary>
        internal string? TextAfter { get; set; }

        /// <summary>
        /// The text of the draft's own signature (<see cref="ComposeDocument.HasItsOwnSignature"/>) - one character when it is a
        /// picture alone - or null when it has none.
        /// </summary>
        internal string? Signature { get; }

        /// <summary>What stands between the signature and the quoted mail, or the end; empty without a signature.</summary>
        internal string BelowSignature { get; }

        /// <summary>The quoted mail's text, its sender's signature with it, or null when there is none.</summary>
        internal string? Quote { get; }

        /// <summary>What stands below the quoted mail; empty without one.</summary>
        internal string BelowQuote { get; }

        /// <summary>How many drawings float beside the text of the whole document, as Word counts them.</summary>
        internal int Floating { get; private set; }

        /// <summary>Reads <paramref name="document"/>, whose signature and quoted mail are marked already.</summary>
        internal static DraftAsOpened Read(object document, bool onScreen)
        {
            (int Start, int End)? signature;
            (int Start, int End)? quote;
            object? bookmarks = null;
            try
            {
                bookmarks = ((dynamic)document).Bookmarks;

                // Outlook's marks are hidden bookmarks, invisible to Exists() unless ShowHidden is on.
                ((dynamic)bookmarks!).ShowHidden = true;
                signature = ComposeDocument.HasItsOwnSignature(bookmarks!)
                    ? ComposeDocument.BookmarkSpan(bookmarks!, ComposeDocument.SignatureBookmark)
                    : ((int, int)?)null;
                quote = (bool)((dynamic)bookmarks).Exists(ComposeDocument.OriginalBookmark)
                    ? ComposeDocument.BookmarkSpan(bookmarks!, ComposeDocument.OriginalBookmark)
                    : ((int, int)?)null;
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }

            int end = ComposeDocument.GetDocumentEnd(document);
            int quoteStart = quote?.Start ?? end;
            int textEnd = signature?.Start ?? quoteStart;
            string text = TextOf(document, 0, textEnd);
            return new DraftAsOpened(
                onScreen,
                text,
                signature is (int start, int signatureEnd) ? TextOf(document, start, signatureEnd) : null,
                signature is (int _, int from) && from < quoteStart ? TextOf(document, from, quoteStart) : string.Empty,
                quote == null ? null : TextOf(document, quoteStart, quote.Value.End),
                quote == null ? string.Empty : TextOf(document, quote.Value.End, end))
            {
                TextAsStored = WithoutEquations(document, textEnd, text),
                Floating = DraftObjectScan.CountFloating(document),
            };
        }

        private static string WithoutEquations(object document, int end, string text)
        {
            object? region = null;
            IReadOnlyList<(int Start, int End)> equations;
            try
            {
                region = ((dynamic)document).Range(0, end);
                equations = DraftObjectScan.EquationsIn(region!);
            }
            finally
            {
                ComObjects.Release(region);
            }

            if (equations.Count == 0)
            {
                return text;
            }

            StringBuilder kept = new StringBuilder();
            int at = 0;
            foreach ((int start, int next) in equations.OrderBy(e => e.Start))
            {
                kept.Append(start > at ? TextOf(document, at, start) : string.Empty);
                at = Math.Max(at, next);
            }

            return kept.Append(at < end ? TextOf(document, at, end) : string.Empty).ToString();
        }

        /// <summary>
        /// Whether <paramref name="document"/> still holds what was read here, every part of it: false as well when it does
        /// not answer.
        /// </summary>
        internal bool IsStillIn(object document)
        {
            try
            {
                DraftAsOpened now = Read(document, OnScreen);
                return now.Text == Text && now.Signature == Signature && now.BelowSignature == BelowSignature
                    && now.Quote == Quote && now.BelowQuote == BelowQuote;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
        }

        /// <summary>
        /// Whether what stood below the draft's text here still stands in <paramref name="document"/> after a write into the
        /// text, each part under its own mark: the quoted mail, and the signature when <paramref name="signatureStays"/>. By
        /// their letters, because Word may join or split the paragraphs where the text meets them.
        /// </summary>
        internal bool StandsBelowTheTextOf(object document, bool signatureStays)
        {
            DraftAsOpened now = Read(document, OnScreen);
            return DraftCharacters.Of(now.Quote) == DraftCharacters.Of(Quote)
                && (!signatureStays || DraftCharacters.Of(now.Signature) == DraftCharacters.Of(Signature));
        }

        private static string TextOf(object document, int start, int end)
        {
            object? range = null;
            try
            {
                range = ((dynamic)document).Range(start, end);
                return (string?)((dynamic)range!).Text ?? string.Empty;
            }
            finally
            {
                ComObjects.Release(range);
            }
        }
    }
}
