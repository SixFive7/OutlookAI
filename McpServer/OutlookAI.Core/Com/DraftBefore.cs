using System;
using System.Collections.Generic;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>What a saved draft held before an update wrote in it, read without an inspector (question 223, 2026-12-28).</summary>
    internal sealed class DraftBefore
    {
        /// <summary>Where the quoted mail starts in <see cref="PlainText"/>; -1 when none is known there.</summary>
        private readonly int _plainQuote;

        /// <summary>Where the signature stands in <see cref="PlainText"/>; null when none is known there.</summary>
        private readonly (int Start, int End)? _plainSignature;

        internal DraftBefore(string? html, string? plainText, IReadOnlyCollection<string> signatures)
        {
            Html = html == null ? null : StoredBody.OfHtml(html);
            PlainText = plainText;
            _plainQuote = UnmarkedQuote.FindHeader(plainText);
            _plainSignature = plainText == null
                ? null
                : UnmarkedSignature.Find(plainText, _plainQuote < 0 ? plainText.Length : _plainQuote, signatures);
        }

        /// <summary>The body of an HTML draft; null for one in another format.</summary>
        internal StoredBody? Html { get; }

        /// <summary>
        /// The text of a plain-text or rich-text draft; null for an HTML one. Outlook makes HTML of a rich-text draft too when
        /// asked, but without its markers, so there the text is as good and says what is meant.
        /// </summary>
        internal string? PlainText { get; }

        /// <summary>
        /// What the stored draft has and its open document shows nowhere, the quoted mail or the signature: null when it shows
        /// both. A new text would take the place of a part that is not marked in the document, and nothing would tell. Pure.
        /// </summary>
        internal string? NotShownIn(DraftAsOpened opened)
        {
            bool quote = Html?.Quote ?? _plainQuote >= 0;
            bool signature = Html?.SignatureFirst ?? _plainSignature != null;
            return quote && opened.Quote == null ? DraftPart.Quote
                : signature && opened.Signature == null ? DraftPart.Signature
                : null;
        }

        /// <summary>Reads what <paramref name="item"/> holds.</summary>
        internal static DraftBefore Read(object item)
        {
            bool plain = HasNoMarkers(DraftFormat.Of(item));
            return new DraftBefore(
                plain ? null : OutlookComSession.TryGetString(() => (string?)((dynamic)item).HTMLBody) ?? string.Empty,
                plain ? OutlookComSession.TryGetString(() => (string?)((dynamic)item).Body) ?? string.Empty : null,
                plain ? UnmarkedSignature.ReadInstalled() : Array.Empty<string>());
        }

        /// <summary>
        /// Whether a draft in this format gives no HTML with Outlook's markers in it. A rich-text one keeps them in its own
        /// format, where Word finds them again and nothing else reads them.
        /// </summary>
        private static bool HasNoMarkers(int format) => format == DraftFormat.Plain || format == DraftFormat.RichText;
    }
}
