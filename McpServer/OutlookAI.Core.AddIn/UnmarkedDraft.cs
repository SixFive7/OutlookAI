// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A draft in which Outlook marked no signature or no quoted mail, for <c>update_draft</c> and the pane alike: what can be
    /// told by its words gets the mark (<see cref="UnmarkedQuote"/>, <see cref="UnmarkedSignature"/>), and where the quoted
    /// mail cannot be told from the person's own text, nothing may take the place of either.
    /// </summary>
    public static class UnmarkedDraft
    {
        /// <summary>The title of a reply or a forward: a word of at most four letters and a colon, in any language.</summary>
        private static readonly Regex AnswersOrForwards = new Regex(@"^\s*\p{L}{1,4}\s?:", RegexOptions.CultureInvariant);

        /// <summary>What the pane says when a new text would take the place of the mail the draft answers.</summary>
        public const string NoNewText =
            "Outlook does not show where the mail this reply answers begins, as in a reply begun in another mail program. Select "
            + "the text to change and use \"Edit selection only\", or start the reply again with Outlook's own Reply. The draft is as it was.";

        /// <summary>What the pane says when a signature would go below the mail the draft answers.</summary>
        public const string NoSignature =
            "Outlook does not show where the mail this reply answers begins, as in a reply begun in another mail program, so the "
            + "signature would go below that. Start the reply again with Outlook's own Reply. The draft is as it was.";

        /// <summary>
        /// Puts Outlook's two marks into the open <paramref name="document"/> of <paramref name="item"/> where they can be told
        /// by the words there. Only in a plain-text or rich-text draft: in an HTML one Outlook marks both itself, and a mark of
        /// ours would be stored with the mail. Never in a reply Outlook has just made (<see cref="UnmarkedQuote.MarkWhatIsThere"/>).
        /// </summary>
        public static void Mark(object document, object? item) => Mark(document, item, UnmarkedSignature.ReadInstalled);

        /// <summary>The same with <paramref name="readSignatures"/> for the person's signature folder.</summary>
        internal static void Mark(object document, object? item, Func<IReadOnlyCollection<string>> readSignatures)
        {
            if (item == null || !DraftFormat.HasNoMarkers(DraftFormat.Of(item)))
            {
                return;
            }

            _ = UnmarkedQuote.MarkFromItsHeader(document);
            _ = UnmarkedSignature.Mark(document, readSignatures);
        }

        /// <summary>
        /// Whether the draft answers a mail that nothing in its open <paramref name="document"/> shows the start of, after
        /// <see cref="Mark"/>: a reply that was begun on a phone, in a browser or in another mail program. What shows it is what
        /// is stored of <paramref name="item"/>, because Word keeps few of the marks other programs put on a quoted mail. Where
        /// Outlook does not give that, the quoted mail of a draft with the title of a reply or a forward is not told either.
        /// </summary>
        public static bool QuoteIsNotTold(object document, object? item)
        {
            if (item == null || ComposeDocument.ReadThreadText(document).Length > 0)
            {
                return false;
            }

            switch (DraftFormat.Of(item))
            {
                case DraftFormat.Html:
                    string? title = ComObjects.TryGetString(() => MailTitle.Read(item));
                    return TryReadStoredHtml(item, out string? html)
                        ? html != null && IsQuotedByAnotherProgram(StoredBody.OfHtml(html), title)
                        : AnswersOrForwards.IsMatch(title ?? "");
                case DraftFormat.Plain:
                    return UnmarkedQuote.HasQuotedLines(WordRange.ReadWholeText(document));
                default:
                    return false;
            }
        }

        /// <summary>
        /// Whether another mail program put the mail it answers in <paramref name="body"/>, the HTML of a draft with this
        /// <paramref name="title"/>: by that program's mark, or by the <c>&lt;blockquote&gt;</c> round it, which is what is left
        /// once Word wrote the HTML. That counts only under a title that begins as a reply's or a forward's: "Re:", "Fwd:". A
        /// reply of Outlook's own from which the quoted mail is gone and whose text has a quotation is taken for one too:
        /// refusing that one costs a new draft, and not refusing the others their mail.
        /// </summary>
        internal static bool IsQuotedByAnotherProgram(StoredBody body, string? title) =>
            body.QuotedByAnotherProgram || (body.Blockquote && AnswersOrForwards.IsMatch(title ?? ""));

        /// <summary>
        /// The HTML the draft was last saved with, null for one that was never saved; false when Outlook does not give it. The
        /// open mail itself answers with what Word makes of its document.
        /// </summary>
        private static bool TryReadStoredHtml(object item, out string? html)
        {
            html = null;
            object? session = null;
            object? folder = null;
            object? stored = null;
            try
            {
                string? id = (string?)((dynamic)item).EntryID;
                if (string.IsNullOrEmpty(id))
                {
                    return true;
                }

                session = ((dynamic)item).Session;
                folder = ((dynamic)item).Parent;
                stored = ((dynamic)session!).GetItemFromID(id, (string?)((dynamic)folder!).StoreID);
                html = (string?)((dynamic)stored!).HTMLBody;
                return html != null;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
            finally
            {
                ComObjects.Release(stored);
                ComObjects.Release(folder);
                ComObjects.Release(session);
            }
        }
    }
}
