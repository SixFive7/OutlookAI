using System;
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
        internal DraftAsOpened(bool onScreen, string text, string? signature, string belowSignature, string? quote,
            bool signatureBelowQuote = false, string belowQuote = "")
        {
            OnScreen = onScreen;
            Text = text;
            Signature = signature;
            BelowSignature = belowSignature;
            Quote = quote;
            SignatureBelowQuote = signatureBelowQuote;
            BelowQuote = belowQuote;
        }

        /// <summary>True when the person has the draft open in a window: what was typed there is his.</summary>
        internal bool OnScreen { get; }

        /// <summary>The draft's own text, above its signature and its quoted mail.</summary>
        internal string Text { get; }

        /// <summary>The signature's text - one character when it is a picture alone - or null when there is no signature.</summary>
        internal string? Signature { get; }

        /// <summary>
        /// What stands between the signature and the quoted mail, or the end; empty without a signature, or with one the
        /// person put below the quoted mail.
        /// </summary>
        internal string BelowSignature { get; }

        /// <summary>
        /// The quoted mail's text, or null when there is none. It ends where a signature begins that stands in it or below it.
        /// </summary>
        internal string? Quote { get; }

        /// <summary>True when the signature stands below the start of the quoted mail: the person moved it there.</summary>
        internal bool SignatureBelowQuote { get; }

        /// <summary>What stands below the quoted mail, such a signature included; empty without a quoted mail.</summary>
        internal string BelowQuote { get; }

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
                signature = SpanOf(bookmarks!, ComposeDocument.SignatureBookmark);
                quote = SpanOf(bookmarks!, ComposeDocument.OriginalBookmark);
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }

            int end = ComposeDocument.GetDocumentEnd(document);
            int quoteStart = quote?.Start ?? end;
            bool below = signature?.Start > quoteStart;
            int textEnd = Math.Min(signature?.Start ?? end, quoteStart);
            int quoteEnd = quote == null ? end : below ? Math.Min(quote.Value.End, signature!.Value.Start) : quote.Value.End;
            return new DraftAsOpened(
                onScreen,
                TextOf(document, 0, textEnd),
                signature is (int start, int signatureEnd) ? TextOf(document, start, signatureEnd) : null,
                signature is (int _, int from) && from <= quoteStart ? TextOf(document, from, quoteStart) : string.Empty,
                quote == null ? null : TextOf(document, quoteStart, quoteEnd),
                below,
                quote == null ? string.Empty : TextOf(document, quoteEnd, end));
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

        private static (int Start, int End)? SpanOf(object bookmarks, string name)
        {
            return (bool)((dynamic)bookmarks).Exists(name) ? ComposeDocument.BookmarkSpan(bookmarks, name) : ((int, int)?)null;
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
